using System;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;

namespace ExcelAddInDemo.Auth
{
    /// <summary>
    /// 鑫壬报价（EXCEL_CT）统一授权守卫服务（单例）
    /// 对接 draw-mall /api/api/PluginAuth/*，提供离线 ECDSA 租约验签与定时心跳
    /// </summary>
    internal sealed class PluginAuthService : IDisposable
    {
        // 全局唯一单例
        private static readonly Lazy<PluginAuthService> _instance =
            new Lazy<PluginAuthService>(() => new PluginAuthService());

        // 获取单例实例
        public static PluginAuthService Instance => _instance.Value;

        // 复用单个 HttpClient 实例提升连接池性能
        private static readonly HttpClient _http = new HttpClient
        {
            Timeout = TimeSpan.FromSeconds(15)
        };

        // JSON 大小写不敏感序列化选项
        private static readonly JsonSerializerOptions JsonOpts = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true
        };

        // 线程安全状态锁与后台心跳定时器
        private readonly object _lockObj = new object();
        private System.Threading.Timer? _heartbeatTimer;

        // 当前内存中的认证会话状态、已验签租约与提示文本
        private LocalAuthSessionCache? _currentSession;
        private OfflineLeasePayload? _currentLease;
        private string _lastErrorMessage = "请先登录并激活鑫壬报价授权";

        /// <summary>
        /// 私有构造函数
        /// </summary>
        private PluginAuthService()
        {
        }

        /// <summary>
        /// 当前是否处于已授权可用状态
        /// </summary>
        public bool IsAuthorized
        {
            get
            {
                lock (_lockObj)
                {
                    // Release 模式下阻止调试器附加
                    if (SecurityGuard.IsUnderDebugger())
                    {
                        _lastErrorMessage = "安全守卫拦截：检测到调试器附加";
                        return false;
                    }
                    if (_currentSession == null) return false;
                    var cfg = LoadAuthConfig();
                    string hwid = HardwareFingerprint.GetDeviceHwid();
                    string pubPem = !string.IsNullOrWhiteSpace(cfg.SigningPublicKeyPem)
                        ? cfg.SigningPublicKeyPem
                        : _currentSession.PublicKeyPem;

                    // 实时执行 ECDSA 验签与时间防回拨校验
                    bool valid = SecurityGuard.TryVerifyOfflineLease(
                        pubPem,
                        _currentSession.LeasePayloadBase64,
                        _currentSession.LeaseSignatureBase64,
                        hwid,
                        cfg.PluginCode,
                        _currentSession.LastVerifiedUtcTicks,
                        out var payload,
                        out string reason);

                    if (!valid)
                    {
                        _lastErrorMessage = reason;
                        _currentLease = null;
                        return false;
                    }
                    _currentLease = payload;
                    return true;
                }
            }
        }

        /// <summary>
        /// 启动时静默恢复本地 DPAPI 加密租约，并在后台执行一次在线心跳核验
        /// </summary>
        public void InitializeSilent()
        {
            try
            {
                // 加载配置与本地加密缓存
                var cfg = LoadAuthConfig();
                var cache = SecurityGuard.LoadEncryptedSessionCache(GetCacheFilePath());
                if (cache == null) return;

                string hwid = HardwareFingerprint.GetDeviceHwid();
                string pubPem = !string.IsNullOrWhiteSpace(cfg.SigningPublicKeyPem)
                    ? cfg.SigningPublicKeyPem
                    : cache.PublicKeyPem;

                // 本地验签通过后恢复会话并开启心跳
                if (SecurityGuard.TryVerifyOfflineLease(
                    pubPem,
                    cache.LeasePayloadBase64,
                    cache.LeaseSignatureBase64,
                    hwid,
                    cfg.PluginCode,
                    cache.LastVerifiedUtcTicks,
                    out var payload,
                    out _))
                {
                    lock (_lockObj)
                    {
                        _currentSession = cache;
                        _currentLease = payload;
                        _lastErrorMessage = "已通过本地安全租约验证";
                    }
                    StartHeartbeatTimer(cfg.HeartbeatIntervalMinutes);
                    // 后台静默校验是否被管理员冻结或异地顶号
                    _ = Task.Run(() => HeartbeatOnceAsync());
                }
            }
            catch
            {
                // 静默初始化异常不阻断 Excel 启动，待点击功能时再弹窗登录
            }
        }

        /// <summary>
        /// Ribbon 功能守卫：未授权时自动弹出登录窗口并阻断当前操作
        /// </summary>
        public bool EnsureAuthorized()
        {
            // 已授权直接放行
            if (IsAuthorized) return true;

            // 未授权时弹窗引导用户登录激活（同时弹出提示框告知具体拦截原因）
            try
            {
                System.Windows.Forms.MessageBox.Show(
                    _lastErrorMessage,
                    "鑫壬报价授权提示",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Information);
                ExcelServices.ShowLoginDialog();
            }
            catch { }
            return false;
        }

        /// <summary>
        /// 使用既有登录获取到的 JWT Token 向 draw-mall 发起设备绑定并签发离线租约
        /// </summary>
        public async Task<(bool Ok, string Message)> VerifyAndBindWithJwtAsync(string account, string jwtToken)
        {
            try
            {
                // 拦截 Release 调试器与空令牌
                if (SecurityGuard.IsUnderDebugger())
                {
                    return (false, "安全守卫拦截：禁止在调试器环境下执行授权");
                }
                if (string.IsNullOrWhiteSpace(jwtToken))
                {
                    return (false, "登录令牌无效，无法校验插件授权");
                }

                var cfg = LoadAuthConfig();
                string hwid = HardwareFingerprint.GetDeviceHwid();
                string deviceName = HardwareFingerprint.GetDeviceName();
                string clientVer = typeof(PluginAuthService).Assembly.GetName().Version?.ToString() ?? "1.0.0";

                // 1. 若配置缺失公钥则从服务端拉取
                string publicKeyPem = cfg.SigningPublicKeyPem;
                if (string.IsNullOrWhiteSpace(publicKeyPem))
                {
                    string pubUrl = $"{cfg.MallBaseUrl.TrimEnd('/')}{cfg.GetPublicKeyPath}";
                    string pubRaw = await _http.GetStringAsync(pubUrl);
                    publicKeyPem = UnwrapJsonStringIfNeeded(pubRaw);
                }

                // 2. 调用 VerifyLogin 绑定本机设备并签发离线租约
                string verifyUrl = $"{cfg.MallBaseUrl.TrimEnd('/')}{cfg.VerifyLoginPath}";
                var verifyBody = new
                {
                    pluginCode = cfg.PluginCode,
                    deviceHwid = hwid,
                    deviceName = deviceName,
                    clientVersion = clientVer
                };
                var verifyResp = await PostJsonWithJwtAsync<PluginAuthVerifyResponse>(verifyUrl, jwtToken, verifyBody);
                if (verifyResp == null || !verifyResp.Authorized)
                {
                    return (false, verifyResp?.Message ?? "插件授权校验未通过");
                }

                // 3. 本地 ECDSA 验签离线租约，防止伪造响应
                long nowTicks = DateTime.UtcNow.Ticks;
                if (!SecurityGuard.TryVerifyOfflineLease(
                    publicKeyPem,
                    verifyResp.LeasePayloadBase64,
                    verifyResp.LeaseSignatureBase64,
                    hwid,
                    cfg.PluginCode,
                    nowTicks,
                    out var leasePayload,
                    out string verifyErr))
                {
                    return (false, $"服务端租约验签失败：{verifyErr}");
                }

                // 4. DPAPI 加密落盘并启动后台心跳定时器
                var newCache = new LocalAuthSessionCache
                {
                    Account = account?.Trim() ?? string.Empty,
                    JwtToken = jwtToken,
                    DeviceHwid = hwid,
                    SessionId = verifyResp.SessionId,
                    PublicKeyPem = publicKeyPem,
                    LeasePayloadBase64 = verifyResp.LeasePayloadBase64,
                    LeaseSignatureBase64 = verifyResp.LeaseSignatureBase64,
                    LastVerifiedUtcTicks = nowTicks
                };
                SecurityGuard.SaveEncryptedSessionCache(GetCacheFilePath(), newCache);

                lock (_lockObj)
                {
                    _currentSession = newCache;
                    _currentLease = leasePayload;
                    _lastErrorMessage = "登录并授权成功";
                }
                StartHeartbeatTimer(cfg.HeartbeatIntervalMinutes);
                return (true, "授权校验通过");
            }
            catch (Exception ex)
            {
                return (false, ex.Message);
            }
        }

        /// <summary>
        /// 执行一次后台在线心跳续期
        /// </summary>
        public async Task HeartbeatOnceAsync()
        {
            LocalAuthSessionCache? snapshot;
            lock (_lockObj)
            {
                snapshot = _currentSession;
            }
            if (snapshot == null || string.IsNullOrWhiteSpace(snapshot.JwtToken)) return;

            var cfg = LoadAuthConfig();
            string hbUrl = $"{cfg.MallBaseUrl.TrimEnd('/')}{cfg.HeartbeatPath}";
            var body = new
            {
                pluginCode = cfg.PluginCode,
                deviceHwid = snapshot.DeviceHwid,
                sessionId = snapshot.SessionId
            };

            try
            {
                // 向 draw-mall 发起心跳校验
                var resp = await PostJsonWithJwtAsync<PluginAuthVerifyResponse>(hbUrl, snapshot.JwtToken, body);
                if (resp == null || !resp.Authorized)
                {
                    RevokeLocalSession(resp?.Message ?? "授权已失效或在其他设备登录");
                    return;
                }

                string pubPem = !string.IsNullOrWhiteSpace(cfg.SigningPublicKeyPem) ? cfg.SigningPublicKeyPem : snapshot.PublicKeyPem;
                long nowTicks = DateTime.UtcNow.Ticks;
                if (SecurityGuard.TryVerifyOfflineLease(
                    pubPem,
                    resp.LeasePayloadBase64,
                    resp.LeaseSignatureBase64,
                    snapshot.DeviceHwid,
                    cfg.PluginCode,
                    nowTicks,
                    out _,
                    out string err))
                {
                    bool sessionStillActive;
                    lock (_lockObj)
                    {
                        // 防止请求在途期间用户注销导致会话复活
                        sessionStillActive = _currentSession != null &&
                                             string.Equals(_currentSession.SessionId, snapshot.SessionId, StringComparison.Ordinal);
                        if (sessionStillActive)
                        {
                            snapshot.LeasePayloadBase64 = resp.LeasePayloadBase64;
                            snapshot.LeaseSignatureBase64 = resp.LeaseSignatureBase64;
                            snapshot.LastVerifiedUtcTicks = nowTicks;
                            _currentSession = snapshot;
                            _lastErrorMessage = "在线心跳同步成功";
                        }
                    }
                    if (sessionStillActive)
                    {
                        SecurityGuard.SaveEncryptedSessionCache(GetCacheFilePath(), snapshot);
                    }
                }
                else
                {
                    RevokeLocalSession(err);
                }
            }
            catch (InvalidOperationException ex)
            {
                // 服务端明确拒绝（如顶号互踢或账号冻结），立即吊销本地租约
                RevokeLocalSession(ex.Message);
            }
            catch (HttpRequestException)
            {
                // 网络暂时不可用时允许在离线租约宽限期内继续使用
            }
        }

        /// <summary>
        /// 获取推送给前端展示的授权状态视图快照
        /// </summary>
        public object GetStatusSnapshot()
        {
            bool ok = IsAuthorized;
            string pluginCode = "EXCEL_CT"; // --硬编码: 默认插件编码--
            try { pluginCode = LoadAuthConfig().PluginCode; } catch { }
            lock (_lockObj)
            {
                // 组装与 CAD 端完全一致的状态视图字段
                return new
                {
                    isAuthorized = ok,
                    account = _currentSession?.Account ?? string.Empty,
                    pluginCode = pluginCode,
                    hwid = HardwareFingerprint.GetDeviceHwid(),
                    maskedHwid = HardwareFingerprint.GetMaskedHwid(),
                    deviceName = HardwareFingerprint.GetDeviceName(),
                    expireAtText = _currentLease != null ? _currentLease.ExpireAtUtc.ToLocalTime().ToString("yyyy-MM-dd HH:mm") : "-",
                    leaseExpireAtText = _currentLease != null ? _currentLease.LeaseExpireAtUtc.ToLocalTime().ToString("yyyy-MM-dd HH:mm") : "-",
                    statusMessage = _lastErrorMessage
                };
            }
        }

        /// <summary>
        /// 退出登录并清理本地加密租约
        /// </summary>
        public void Logout()
        {
            RevokeLocalSession("已退出登录，请重新登录激活");
        }

        /// <summary>
        /// 释放后台心跳定时器
        /// </summary>
        public void Dispose()
        {
            try
            {
                _heartbeatTimer?.Dispose();
                _heartbeatTimer = null;
            }
            catch { }
        }

        /// <summary>
        /// 加载 auth_config.json（优先插件目录 Resources\config，其次 data）
        /// </summary>
        private static AuthConfigModel LoadAuthConfig()
        {
            string appDir = Tool.GetAppDirectory();
            // 候选授权配置文件路径 --硬编码: 授权配置文件路径--
            string[] candidates = new string[]
            {
                Path.Combine(appDir, "Resources", "config", "auth_config.json"),
                Path.Combine(appDir, "data", "auth_config.json"),
                Path.Combine(appDir, "data", "defaults", "auth_config.json")
            };
            string? authConfigPath = Array.Find(candidates, p => !string.IsNullOrWhiteSpace(p) && File.Exists(p));

            if (string.IsNullOrWhiteSpace(authConfigPath) || !File.Exists(authConfigPath))
            {
                throw new FileNotFoundException("未找到授权配置文件 auth_config.json，请联系管理员检查插件完整性。");
            }

            // 读取并反序列化授权配置
            string json = File.ReadAllText(authConfigPath, Encoding.UTF8);
            var cfg = JsonSerializer.Deserialize<AuthConfigModel>(json, JsonOpts);
            if (cfg == null || string.IsNullOrWhiteSpace(cfg.MallBaseUrl))
            {
                throw new InvalidDataException("授权配置文件 auth_config.json 格式无效。");
            }
            return cfg;
        }

        /// <summary>
        /// 获取本地 DPAPI 加密会话文件路径 --硬编码: 本地租约文件名--
        /// </summary>
        private static string GetCacheFilePath()
        {
            return Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "XingRen",
                "XingRenQuote",
                "auth_lease.dat");
        }

        /// <summary>
        /// 吊销本地内存与磁盘会话
        /// </summary>
        private void RevokeLocalSession(string reason)
        {
            lock (_lockObj)
            {
                _currentSession = null;
                _currentLease = null;
                _lastErrorMessage = reason;
            }
            try
            {
                _heartbeatTimer?.Dispose();
                _heartbeatTimer = null;
                string cachePath = GetCacheFilePath();
                if (File.Exists(cachePath)) File.Delete(cachePath);
            }
            catch { }
        }

        /// <summary>
        /// 启动后台定时心跳检测
        /// </summary>
        private void StartHeartbeatTimer(int intervalMinutes)
        {
            int mins = Math.Max(1, intervalMinutes);
            _heartbeatTimer?.Dispose();
            _heartbeatTimer = new System.Threading.Timer(async _ =>
            {
                try
                {
                    await HeartbeatOnceAsync();
                }
                catch { }
            }, null, TimeSpan.FromMinutes(mins), TimeSpan.FromMinutes(mins));
        }

        /// <summary>
        /// 携带 JWT Bearer Token 发起 POST JSON 请求
        /// </summary>
        private static async Task<T?> PostJsonWithJwtAsync<T>(string url, string jwtToken, object payload)
        {
            using (var req = new HttpRequestMessage(HttpMethod.Post, url))
            {
                req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", jwtToken);
                req.Content = new StringContent(JsonSerializer.Serialize(payload, JsonOpts), Encoding.UTF8, "application/json");

                using (var resp = await _http.SendAsync(req))
                {
                    string bodyText = await resp.Content.ReadAsStringAsync();
                    if (!resp.IsSuccessStatusCode)
                    {
                        // 提取服务端 UserFriendlyException 错误提示
                        string errMsg = bodyText;
                        try
                        {
                            using var doc = JsonDocument.Parse(bodyText);
                            if (doc.RootElement.TryGetProperty("message", out var msgEl) ||
                                doc.RootElement.TryGetProperty("msg", out msgEl))
                            {
                                errMsg = msgEl.GetString() ?? bodyText;
                            }
                        }
                        catch { }
                        throw new InvalidOperationException(string.IsNullOrWhiteSpace(errMsg) ? $"HTTP {(int)resp.StatusCode}" : errMsg);
                    }
                    return JsonSerializer.Deserialize<T>(bodyText, JsonOpts);
                }
            }
        }

        /// <summary>
        /// 兼容返回带双引号 JSON 字符串的解包
        /// </summary>
        private static string UnwrapJsonStringIfNeeded(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
            string trimmed = raw.Trim();
            if (trimmed.StartsWith("\"") && trimmed.EndsWith("\""))
            {
                return JsonSerializer.Deserialize<string>(trimmed) ?? trimmed;
            }
            return trimmed;
        }
    }
}
