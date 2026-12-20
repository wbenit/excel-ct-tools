using System;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Runtime.CompilerServices;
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
        /// 认证会话变更事件（登录、注销、心跳刷新后触发，供模块额度缓存同步清理）
        /// </summary>
        public event Action? AuthSessionChanged;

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
                    // 初始化轻量埋点器并通知订阅方会话已恢复
                    PluginTelemetryClient.Instance.Initialize();
                    NotifyAuthSessionChanged();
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
        /// Ribbon 功能守卫：未授权时自动弹出登录窗口并阻断当前操作；通过时自动记录调用方功能频次与中文名
        /// </summary>
        public bool EnsureAuthorized([CallerMemberName] string featureName = "", string? displayName = null)
        {
            // 已授权直接放行并记录本次 Ribbon 功能频次（优先使用中文展示名）
            if (IsAuthorized)
            {
                if (!string.IsNullOrWhiteSpace(featureName))
                {
                    PluginTelemetryClient.Instance.TrackFeature(featureName, displayName ?? featureName);
                }
                return true;
            }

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
        /// 获取当前登录账号文本（未登录时返回空字符串）
        /// </summary>
        public string CurrentAccount
        {
            get
            {
                // 加锁读取当前内存会话账号
                lock (_lockObj) { return _currentSession?.Account ?? string.Empty; }
            }
        }

        /// <summary>
        /// 获取当前生效的客户端授权配置模型
        /// </summary>
        public AuthConfigModel GetAuthConfig()
        {
            // 统一复用内部配置加载逻辑
            return LoadAuthConfig();
        }

        /// <summary>
        /// 尝试提取当前已授权会话的鉴权请求头上下文；未授权时自动弹出登录窗并返回 false
        /// </summary>
        public bool TryGetAuthorizedContext(
            out string jwtToken,
            out string deviceHwid,
            out string sessionId,
            out string pluginCode,
            out string reason)
        {
            // 初始化输出参数为空字符串
            jwtToken = string.Empty;
            deviceHwid = string.Empty;
            sessionId = string.Empty;
            pluginCode = string.Empty;
            reason = string.Empty;

            // 先执行基础授权校验，未登录时自动引导登录
            if (!EnsureAuthorized())
            {
                reason = _lastErrorMessage;
                return false;
            }

            // 加锁读取内存会话中的 JWT、设备指纹与会话编号
            lock (_lockObj)
            {
                if (_currentSession == null || string.IsNullOrWhiteSpace(_currentSession.JwtToken))
                {
                    // 会话令牌缺失时引导重新登录
                    reason = "当前登录会话令牌缺失，请重新登录";
                    try { ExcelServices.ShowLoginDialog(); } catch { }
                    return false;
                }

                // 加载配置中的插件编码并组装返回上下文
                var cfg = LoadAuthConfig();
                jwtToken = _currentSession.JwtToken;
                deviceHwid = !string.IsNullOrWhiteSpace(_currentSession.DeviceHwid)
                    ? _currentSession.DeviceHwid
                    : HardwareFingerprint.GetDeviceHwid();
                sessionId = _currentSession.SessionId ?? string.Empty;
                pluginCode = cfg.PluginCode ?? string.Empty;
                return true;
            }
        }

        /// <summary>
        /// 静默读取当前已授权会话请求头上下文（未授权时不弹出登录窗口）
        /// </summary>
        public bool TryGetAuthorizedContextNoPrompt(
            out string jwtToken,
            out string deviceHwid,
            out string sessionId,
            out string pluginCode)
        {
            // 初始化输出参数为空字符串
            jwtToken = string.Empty;
            deviceHwid = string.Empty;
            sessionId = string.Empty;
            pluginCode = string.Empty;

            // 先校验离线租约是否有效，无效直接返回而不弹窗打扰
            if (!IsAuthorized)
                return false;

            // 加锁读取内存会话和设备硬件指纹
            lock (_lockObj)
            {
                if (_currentSession == null || string.IsNullOrWhiteSpace(_currentSession.JwtToken))
                    return false;

                // 加载配置读取插件编码并返回上下文
                var cfg = LoadAuthConfig();
                jwtToken = _currentSession.JwtToken;
                deviceHwid = !string.IsNullOrWhiteSpace(_currentSession.DeviceHwid)
                    ? _currentSession.DeviceHwid
                    : HardwareFingerprint.GetDeviceHwid();
                sessionId = _currentSession.SessionId ?? string.Empty;
                pluginCode = cfg.PluginCode ?? string.Empty;
                return true;
            }
        }

        /// <summary>
        /// 检查当前离线租约是否已正式开通指定细粒度功能模块（严格校验 moduleExpires[featureCode] > DateTime.Now）
        /// </summary>
        public bool HasFeatureModule(string featureCode)
        {
            // 模块编码为空时直接判定未开通
            if (string.IsNullOrWhiteSpace(featureCode))
                return false;

            // 读取当前有效租约中的功能权限配置 JSON
            string? featuresJson;
            lock (_lockObj)
            {
                featuresJson = _currentLease?.FeaturesJson;
            }
            if (string.IsNullOrWhiteSpace(featuresJson))
                return false;

            try
            {
                // 严格校验 moduleExpires 字典中对应模块的独立到期时间
                using var doc = JsonDocument.Parse(featuresJson);
                var root = doc.RootElement;
                if (root.ValueKind == JsonValueKind.Object)
                {
                    foreach (var prop in root.EnumerateObject())
                    {
                        if (string.Equals(prop.Name, "moduleExpires", StringComparison.OrdinalIgnoreCase) &&
                            prop.Value.ValueKind == JsonValueKind.Object)
                        {
                            foreach (var modExp in prop.Value.EnumerateObject())
                            {
                                if (string.Equals(modExp.Name, featureCode, StringComparison.OrdinalIgnoreCase) &&
                                    modExp.Value.ValueKind == JsonValueKind.String &&
                                    DateTime.TryParse(
                                        modExp.Value.GetString(),
                                        System.Globalization.CultureInfo.InvariantCulture,
                                        System.Globalization.DateTimeStyles.AssumeLocal,
                                        out DateTime expireAt))
                                {
                                    return expireAt > DateTime.Now;
                                }
                            }
                        }
                    }
                }
            }
            catch
            {
                // 租约功能字段解析异常时保守降级为未开通正式模块
            }

            return false;
        }

        /// <summary>
        /// 判断当前已验签会话是否具备云端公共库管理及在线查价管理员权限（默认 fail-closed 返回 false）
        /// </summary>
        public bool IsCloudAdmin
        {
            get
            {
                // 先触发 IsAuthorized 实时验签并刷新内存 _currentLease，避免心跳更新后读到旧租约
                if (!IsAuthorized) return false;
                string? featuresJson;
                // 加锁读取已验签租约中的 FeaturesJson 文本
                lock (_lockObj)
                {
                    featuresJson = _currentLease?.FeaturesJson;
                }
                if (string.IsNullOrWhiteSpace(featuresJson)) return false;

                try
                {
                    // 解析服务端 ECDSA 签名保护的 isCloudAdmin 布尔标记
                    using var doc = JsonDocument.Parse(featuresJson);
                    var root = doc.RootElement;
                    if (root.ValueKind != JsonValueKind.Object) return false;
                    // 遍历属性以兼容大小写差异
                    foreach (var prop in root.EnumerateObject())
                    {
                        if (string.Equals(prop.Name, "isCloudAdmin", StringComparison.OrdinalIgnoreCase))
                        {
                            return prop.Value.ValueKind == JsonValueKind.True;
                        }
                    }
                }
                catch
                {
                    // 租约功能字段解析异常时严格按普通客户处理
                }
                return false;
            }
        }

        /// <summary>
        /// 处理云端业务接口返回的 401/403 未授权状态：吊销本地会话并弹出登录窗口
        /// </summary>
        public void HandleUnauthorizedResponse(string reason)
        {
            // 组装友好的中文授权过期提示
            string msg = string.IsNullOrWhiteSpace(reason) ? "登录状态已失效或权限不足，请重新登录" : reason;
            // 清理本地租约缓存避免反复拦截死循环
            RevokeLocalSession(msg);
            // 弹出登录界面引导重新激活
            try
            {
                System.Windows.Forms.MessageBox.Show(
                    msg,
                    "鑫壬报价授权提示",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Information);
                ExcelServices.ShowLoginDialog();
            }
            catch { }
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

                // 2. 调用 VerifyLogin 绑定本机设备并签发离线租约（同步上报宿主 Excel 版本）
                string verifyUrl = $"{cfg.MallBaseUrl.TrimEnd('/')}{cfg.VerifyLoginPath}";
                var verifyBody = new
                {
                    pluginCode = cfg.PluginCode,
                    deviceHwid = hwid,
                    deviceName = deviceName,
                    clientVersion = clientVer,
                    hostVersion = PluginTelemetryClient.ResolveHostVersion()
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
                // 初始化轻量埋点器并通知订阅方会话已更新
                PluginTelemetryClient.Instance.Initialize();
                NotifyAuthSessionChanged();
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
                sessionId = snapshot.SessionId,
                clientVersion = typeof(PluginAuthService).Assembly.GetName().Version?.ToString() ?? "1.0.0",
                hostVersion = PluginTelemetryClient.ResolveHostVersion()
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
                        NotifyAuthSessionChanged();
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
        /// 获取插件扫码续费所需的登录态与服务端配置（仅要求已登录拿到 JWT，允许在授权到期状态下续费）
        /// </summary>
        public bool TryGetPaymentContext(
            out string mallBaseUrl,
            out string jwtToken,
            out string pluginCode,
            out string account)
        {
            mallBaseUrl = string.Empty;
            jwtToken = string.Empty;
            pluginCode = "EXCEL_CT";
            account = string.Empty;

            try
            {
                var cfg = LoadAuthConfig();
                mallBaseUrl = (cfg.MallBaseUrl ?? string.Empty).TrimEnd('/');
                pluginCode = string.IsNullOrWhiteSpace(cfg.PluginCode) ? "EXCEL_CT" : cfg.PluginCode.Trim().ToUpperInvariant();
            }
            catch
            {
                return false;
            }

            lock (_lockObj)
            {
                if (_currentSession == null || string.IsNullOrWhiteSpace(_currentSession.JwtToken))
                {
                    return false;
                }
                jwtToken = _currentSession.JwtToken;
                account = _currentSession.Account ?? string.Empty;
                return true;
            }
        }

        /// <summary>
        /// 支付成功后立刻向服务端刷新最新 ECDSA 离线租约并通知额度缓存清空（无需重启 Excel）
        /// </summary>
        public async Task<bool> ForceRefreshLeaseAsync()
        {
            await HeartbeatOnceAsync().ConfigureAwait(false);
            if (IsAuthorized)
            {
                NotifyAuthSessionChanged();
                return true;
            }

            // 若之前主授权已过期导致心跳无有效会话，回退使用当前 JWT 重新调用 VerifyLogin 签发新租约
            LocalAuthSessionCache? snapshot;
            lock (_lockObj) { snapshot = _currentSession; }
            if (snapshot == null || string.IsNullOrWhiteSpace(snapshot.JwtToken)) return false;

            try
            {
                var cfg = LoadAuthConfig();
                string verifyUrl = $"{cfg.MallBaseUrl.TrimEnd('/')}{cfg.VerifyLoginPath}";
                string hwid = string.IsNullOrWhiteSpace(snapshot.DeviceHwid)
                    ? HardwareFingerprint.GetDeviceHwid()
                    : snapshot.DeviceHwid;
                var body = new
                {
                    pluginCode = cfg.PluginCode,
                    deviceHwid = hwid,
                    deviceName = HardwareFingerprint.GetDeviceName(),
                    clientVersion = typeof(PluginAuthService).Assembly.GetName().Version?.ToString() ?? "1.0.0",
                    hostVersion = PluginTelemetryClient.ResolveHostVersion()
                };
                var resp = await PostJsonWithJwtAsync<PluginAuthVerifyResponse>(verifyUrl, snapshot.JwtToken, body).ConfigureAwait(false);
                if (resp == null || !resp.Authorized) return false;

                string pubPem = !string.IsNullOrWhiteSpace(cfg.SigningPublicKeyPem) ? cfg.SigningPublicKeyPem : snapshot.PublicKeyPem;
                long nowTicks = DateTime.UtcNow.Ticks;
                if (SecurityGuard.TryVerifyOfflineLease(
                    pubPem,
                    resp.LeasePayloadBase64,
                    resp.LeaseSignatureBase64,
                    hwid,
                    cfg.PluginCode,
                    nowTicks,
                    out var newLease,
                    out _))
                {
                    lock (_lockObj)
                    {
                        snapshot.SessionId = resp.SessionId ?? snapshot.SessionId;
                        snapshot.LeasePayloadBase64 = resp.LeasePayloadBase64;
                        snapshot.LeaseSignatureBase64 = resp.LeaseSignatureBase64;
                        snapshot.LastVerifiedUtcTicks = nowTicks;
                        _currentSession = snapshot;
                        _currentLease = newLease;
                        _lastErrorMessage = "续费成功，授权已实时生效";
                    }
                    SecurityGuard.SaveEncryptedSessionCache(GetCacheFilePath(), snapshot);
                    StartHeartbeatTimer(cfg.HeartbeatIntervalMinutes);
                    NotifyAuthSessionChanged();
                    return true;
                }
            }
            catch
            {
                // 刷新失败时交由调用方提示重试
            }
            return IsAuthorized;
        }

        /// <summary>
        /// 获取推送给前端展示的授权状态视图快照
        /// </summary>
        public object GetStatusSnapshot()
        {
            bool ok = IsAuthorized;
            // 读取配置文件中的插件编码及官网/注册/重置密码外链地址
            string pluginCode = "EXCEL_CT"; // --硬编码: 默认插件编码--
            string portalUrl = string.Empty;
            string registerUrl = string.Empty;
            string forgotPasswordUrl = string.Empty;
            try
            {
                var cfg = LoadAuthConfig();
                pluginCode = cfg.PluginCode;
                portalUrl = cfg.PortalUrl ?? string.Empty;
                registerUrl = cfg.RegisterUrl ?? string.Empty;
                forgotPasswordUrl = cfg.ForgotPasswordUrl ?? string.Empty;
            }
            catch { }
            lock (_lockObj)
            {
                // 组装与 CAD 端完全一致的状态视图字段（含配置驱动外链）
                return new
                {
                    isAuthorized = ok,
                    account = _currentSession?.Account ?? string.Empty,
                    pluginCode = pluginCode,
                    portalUrl = portalUrl,
                    registerUrl = registerUrl,
                    forgotPasswordUrl = forgotPasswordUrl,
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
        /// 退出登录：通知服务端下线并清理本地加密租约
        /// </summary>
        public void Logout()
        {
            // 先尽力通知服务端退出，再清除本地会话
            NotifyServerLogoutBestEffort(syncWaitMs: 0);
            RevokeLocalSession("已退出登录，请重新登录激活");
        }

        /// <summary>
        /// 释放后台心跳定时器并在 Excel 卸载时刷出剩余埋点与通知服务端秒级下线
        /// </summary>
        public void Dispose()
        {
            try
            {
                // 1. 最多等待 1.5 秒刷出未提交的功能频次与崩溃事件
                PluginTelemetryClient.Instance.FlushOnShutdown();
                // 2. 释放心跳定时器并通知服务端主动下线
                _heartbeatTimer?.Dispose();
                _heartbeatTimer = null;
                NotifyServerLogoutBestEffort(syncWaitMs: 1500);
            }
            catch { }
        }

        /// <summary>
        /// 尽力通知服务端当前设备主动下线（绝不抛异常阻塞 Excel 退出）
        /// </summary>
        private void NotifyServerLogoutBestEffort(int syncWaitMs)
        {
            LocalAuthSessionCache? snapshot;
            lock (_lockObj) { snapshot = _currentSession; }
            if (snapshot == null || string.IsNullOrWhiteSpace(snapshot.JwtToken)) return;

            var task = Task.Run(async () =>
            {
                try
                {
                    var cfg = LoadAuthConfig();
                    string logoutPath = string.IsNullOrWhiteSpace(cfg.LogoutPath) ? "/api/api/PluginAuth/Logout" : cfg.LogoutPath;
                    string url = $"{cfg.MallBaseUrl.TrimEnd('/')}{logoutPath}";
                    var body = new
                    {
                        pluginCode = cfg.PluginCode,
                        deviceHwid = snapshot.DeviceHwid,
                        sessionId = snapshot.SessionId,
                        clientVersion = typeof(PluginAuthService).Assembly.GetName().Version?.ToString() ?? "1.0.0",
                        hostVersion = PluginTelemetryClient.ResolveHostVersion()
                    };
                    await PostJsonWithJwtAsync<object>(url, snapshot.JwtToken, body).ConfigureAwait(false);
                }
                catch { }
            });

            if (syncWaitMs > 0)
            {
                try { task.Wait(syncWaitMs); } catch { }
            }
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
            // 统一归口至 %LOCALAPPDATA%\XingRen\XR成套报价\auth_lease.dat
            return Path.Combine(
                Tool.GetLocalDataDirectory(),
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
            // 广播会话注销或失效通知
            NotifyAuthSessionChanged();
        }

        /// <summary>
        /// 安全触发认证会话变更事件通知
        /// </summary>
        private void NotifyAuthSessionChanged()
        {
            try
            {
                // 通知模块额度客户端清理或刷新缓存
                AuthSessionChanged?.Invoke();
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
