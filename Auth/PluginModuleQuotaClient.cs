using System;
using System.Collections.Concurrent;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;

namespace ExcelAddInDemo.Auth
{
    /// <summary>
    /// 通用功能模块试用额度客户端（单例）
    /// 直接复用 draw-mall 的 /api/api/PluginQuota/Status 与 /api/api/PluginQuota/Consume 通用接口
    /// </summary>
    internal sealed class PluginModuleQuotaClient
    {
        // 辅材壳体填写模块标准编码与显示名称常量 --硬编码: 辅材壳体模块编码与默认名称--
        public const string ModuleCodeExcelAutoAuxBox = "excel_auto_aux_box";
        public const string ModuleNameExcelAutoAuxBox = "辅材壳体填写";

        // 全局唯一单例实例
        private static readonly Lazy<PluginModuleQuotaClient> _instance =
            new Lazy<PluginModuleQuotaClient>(() => new PluginModuleQuotaClient());

        // 获取全局单例
        public static PluginModuleQuotaClient Instance => _instance.Value;

        // 复用独立 HttpClient（自动开启 GZip/Deflate 解压）
        private static readonly HttpClient _http = CreateHttpClient();

        // JSON 大小写不敏感序列化选项
        private static readonly JsonSerializerOptions JsonOpts = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true
        };

        // 按模块编码隔离的最近额度状态缓存（忽略大小写）
        private readonly ConcurrentDictionary<string, PluginModuleQuotaDto> _quotaCache =
            new ConcurrentDictionary<string, PluginModuleQuotaDto>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// 任意功能模块额度状态更新通知事件（参数：模块编码、最新额度快照）
        /// </summary>
        public event Action<string, PluginModuleQuotaDto?>? QuotaUpdated;

        /// <summary>
        /// 私有构造函数：订阅认证会话变更事件以便自动清理旧账号缓存
        /// </summary>
        private PluginModuleQuotaClient()
        {
            // 切换账号或注销登录时清理历史额度缓存，防止跨账号串显
            PluginAuthService.Instance.AuthSessionChanged += OnAuthSessionChanged;
        }

        /// <summary>
        /// 构建启用自动压缩解压的复用 HttpClient 实例
        /// </summary>
        private static HttpClient CreateHttpClient()
        {
            // 开启 GZip 与 Deflate 响应解压以降低网络开销
            var handler = new HttpClientHandler
            {
                AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate
            };
            // 设置底层兜底超时 --硬编码: HttpClient 底层兜底超时秒数--
            return new HttpClient(handler)
            {
                Timeout = TimeSpan.FromSeconds(30)
            };
        }

        /// <summary>
        /// 登录态变化回调：清空全部模块缓存并通知订阅方刷新
        /// </summary>
        private void OnAuthSessionChanged()
        {
            // 清空内存缓存并广播最新状态
            var keys = _quotaCache.Keys;
            _quotaCache.Clear();
            foreach (var key in keys)
            {
                RaiseQuotaUpdated(key, GetLatestQuota(key));
            }
        }

        /// <summary>
        /// 获取指定模块最近一次缓存的额度快照（优先返回服务端最新结果，无缓存时回退本地租约）
        /// </summary>
        public PluginModuleQuotaDto? GetLatestQuota(string moduleCode)
        {
            // 规范化模块编码
            string normalized = NormalizeModuleCode(moduleCode);
            if (string.IsNullOrEmpty(normalized))
                return null;

            // 优先返回最近一次服务端同步的额度快照（确保后台取消授权/禁用试用立即生效）
            if (_quotaCache.TryGetValue(normalized, out var cached))
            {
                return cached;
            }

            // 尚未拉取服务端状态时，回退检查本地离线租约
            if (PluginAuthService.Instance.HasFeatureModule(normalized))
            {
                return BuildAuthorizedQuota(normalized);
            }

            return null;
        }

        /// <summary>
        /// 后台静默刷新指定模块的当日试用额度（优先联网校验服务端实时权限，断网时回退本地离线租约）
        /// </summary>
        public async Task<PluginModuleQuotaDto?> RefreshQuotaStatusAsync(string moduleCode)
        {
            // 校验模块编码有效性
            string normalized = NormalizeModuleCode(moduleCode);
            if (string.IsNullOrEmpty(normalized))
                return null;

            // 后台静默获取登录上下文，未登录时直接返回 null 不打扰用户
            if (!PluginAuthService.Instance.TryGetAuthorizedContextNoPrompt(
                out string jwtToken,
                out string hwid,
                out string sessionId,
                out string pluginCode))
            {
                return null;
            }

            try
            {
                // 拼接查询接口地址并附带 moduleCode 查询参数
                var cfg = PluginAuthService.Instance.GetAuthConfig();
                string baseUrl = ResolveEndpointUrl(cfg, cfg.ModuleQuotaStatusPath, "/api/api/PluginQuota/Status");
                string separator = baseUrl.Contains("?") ? "&" : "?";
                string requestUrl = $"{baseUrl}{separator}moduleCode={Uri.EscapeDataString(normalized)}";

                // 构造带统一插件鉴权头的 GET 请求
                using var req = new HttpRequestMessage(HttpMethod.Get, requestUrl);
                AttachAuthHeaders(req, jwtToken, hwid, sessionId, pluginCode);
                using var resp = await _http.SendAsync(req).ConfigureAwait(false);
                string body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
                if (!resp.IsSuccessStatusCode || string.IsNullOrWhiteSpace(body))
                {
                    return GetLatestQuota(normalized);
                }

                // 反序列化额度快照并补齐模块编码
                var dto = JsonSerializer.Deserialize<PluginModuleQuotaDto>(body, JsonOpts);
                if (dto != null)
                {
                    dto.ModuleCode = string.IsNullOrWhiteSpace(dto.ModuleCode) ? normalized : dto.ModuleCode;
                    UpdateQuotaCache(normalized, dto);
                }
                return dto ?? GetLatestQuota(normalized);
            }
            catch
            {
                // 断网或服务不可达时，若本地离线租约仍在有效期内则回退正式状态，否则返回最近缓存
                if (PluginAuthService.Instance.HasFeatureModule(normalized))
                {
                    var authQuota = BuildAuthorizedQuota(normalized);
                    UpdateQuotaCache(normalized, authQuota);
                    return authQuota;
                }
                return GetLatestQuota(normalized);
            }
        }

        /// <summary>
        /// 执行前置权限与额度核验（联网优先实时校验服务端权限；仅断网/超时且本地租约有效时离线降级放行）
        /// </summary>
        public PluginModuleQuotaDto GetQuotaStatusForCheck(string moduleCode)
        {
            // 规范化模块编码
            string normalized = NormalizeModuleCode(moduleCode);
            if (string.IsNullOrEmpty(normalized))
                throw new ArgumentException("模块编码不能为空", nameof(moduleCode));

            // 1. 校验基础插件登录与设备绑定状态（未登录时内部会弹出登录窗）
            if (!PluginAuthService.Instance.TryGetAuthorizedContext(
                out string jwtToken,
                out string hwid,
                out string sessionId,
                out string pluginCode,
                out string authReason))
            {
                throw new UnauthorizedAccessException(string.IsNullOrWhiteSpace(authReason) ? "插件未登录或授权已失效" : authReason);
            }

            // 2. 始终优先联网拉取服务端实时权限与额度（确保后台修改到期时间/关闭试用立即生效，无需手动同步）
            var cfg = PluginAuthService.Instance.GetAuthConfig();
            string baseUrl = ResolveEndpointUrl(cfg, cfg.ModuleQuotaStatusPath, "/api/api/PluginQuota/Status");
            string separator = baseUrl.Contains("?") ? "&" : "?";
            string requestUrl = $"{baseUrl}{separator}moduleCode={Uri.EscapeDataString(normalized)}";

            // 使用独立线程池任务同步等待，杜绝 WinForms/Excel UI 线程死锁
            try
            {
                return Task.Run(async () =>
                {
                    using var req = new HttpRequestMessage(HttpMethod.Get, requestUrl);
                    AttachAuthHeaders(req, jwtToken, hwid, sessionId, pluginCode);
                    using var resp = await _http.SendAsync(req).ConfigureAwait(false);
                    string body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
                    int statusCode = (int)resp.StatusCode;

                    // 处理 401/403 登录失效，自动清理租约
                    if (resp.StatusCode == HttpStatusCode.Unauthorized || resp.StatusCode == HttpStatusCode.Forbidden)
                    {
                        string msg = ExtractErrorMessage(body, "授权已过期或已在其他设备登录，请重新登录");
                        PluginAuthService.Instance.HandleUnauthorizedResponse(msg);
                        throw new UnauthorizedAccessException(msg);
                    }

                    // 处理 402 试用禁用或超额状态（不吊销登录态）
                    if (statusCode == 402 || TryParseQuotaExceededError(body, out _, out _))
                    {
                        TryParseQuotaExceededError(body, out var quotaErr, out string errMsg);
                        if (quotaErr?.Quota != null)
                        {
                            quotaErr.Quota.ModuleCode = normalized;
                            UpdateQuotaCache(normalized, quotaErr.Quota);
                            return quotaErr.Quota;
                        }
                        throw new PluginModuleQuotaExceededException(normalized, errMsg, quotaErr?.Code ?? string.Empty, null);
                    }

                    // 校验常规 HTTP 成功状态
                    if (!resp.IsSuccessStatusCode)
                    {
                        string errMsg = ExtractErrorMessage(body, $"额度查询服务异常（HTTP {statusCode}）");
                        throw new InvalidOperationException(errMsg);
                    }

                    // 解析最新额度并更新本地缓存
                    var dto = JsonSerializer.Deserialize<PluginModuleQuotaDto>(body, JsonOpts);
                    if (dto == null)
                        throw new InvalidOperationException("服务端返回的模块额度数据格式无效");

                    dto.ModuleCode = string.IsNullOrWhiteSpace(dto.ModuleCode) ? normalized : dto.ModuleCode;
                    UpdateQuotaCache(normalized, dto);
                    return dto;
                }).GetAwaiter().GetResult();
            }
            catch (Exception ex) when (ex is HttpRequestException || ex is TaskCanceledException)
            {
                // 3. 仅在真正断网/超时时，若本地签名离线租约包含未过期模块则降级离线放行
                if (PluginAuthService.Instance.HasFeatureModule(normalized))
                {
                    var authQuota = BuildAuthorizedQuota(normalized);
                    UpdateQuotaCache(normalized, authQuota);
                    return authQuota;
                }
                throw;
            }
        }

        /// <summary>
        /// 申请扣减指定功能模块的当日试用额度（联网优先校验并审计；仅断网且本地租约有效时离线放行；402 不吊销登录态）
        /// </summary>
        public PluginModuleQuotaDto? Consume(string moduleCode, string actionName, int count)
        {
            // 校验参数合法性
            string normalized = NormalizeModuleCode(moduleCode);
            if (string.IsNullOrEmpty(normalized))
                throw new ArgumentException("模块编码不能为空", nameof(moduleCode));
            if (count <= 0)
                return GetLatestQuota(normalized);

            // 1. 强校验插件登录态
            if (!PluginAuthService.Instance.TryGetAuthorizedContext(
                out string jwtToken,
                out string hwid,
                out string sessionId,
                out string pluginCode,
                out string authReason))
            {
                throw new UnauthorizedAccessException(string.IsNullOrWhiteSpace(authReason) ? "插件未登录或授权已失效" : authReason);
            }

            // 2. 构造带幂等键的扣减请求体（联网优先走服务端实时校验与计次审计）
            var cfg = PluginAuthService.Instance.GetAuthConfig();
            string url = ResolveEndpointUrl(cfg, cfg.ModuleQuotaConsumePath, "/api/api/PluginQuota/Consume");
            var payload = new PluginModuleQuotaConsumeRequest
            {
                ModuleCode = normalized,
                ActionName = string.IsNullOrWhiteSpace(actionName) ? normalized : actionName.Trim(),
                Count = count,
                IdempotencyKey = Guid.NewGuid().ToString("N")
            };
            string jsonBody = JsonSerializer.Serialize(payload, JsonOpts);

            // 3. 同步包装异步 POST 请求，避免 UI 线程死锁
            try
            {
                return Task.Run(async () =>
                {
                    using var req = new HttpRequestMessage(HttpMethod.Post, url);
                    AttachAuthHeaders(req, jwtToken, hwid, sessionId, pluginCode);
                    req.Content = new StringContent(jsonBody, Encoding.UTF8, "application/json");

                    using var resp = await _http.SendAsync(req).ConfigureAwait(false);
                    string body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
                    int statusCode = (int)resp.StatusCode;

                    // HTTP 401/403 吊销本地会话并提示重新登录
                    if (resp.StatusCode == HttpStatusCode.Unauthorized || resp.StatusCode == HttpStatusCode.Forbidden)
                    {
                        string msg = ExtractErrorMessage(body, "授权已过期或已在其他设备登录，请重新登录");
                        PluginAuthService.Instance.HandleUnauthorizedResponse(msg);
                        throw new UnauthorizedAccessException(msg);
                    }

                    // HTTP 402 或明确超限业务码：刷新缓存并抛出超限异常（绝不吊销登录态）
                    if (statusCode == 402 || TryParseQuotaExceededError(body, out _, out _))
                    {
                        TryParseQuotaExceededError(body, out var quotaErr, out string errMsg);
                        if (quotaErr?.Quota != null)
                        {
                            quotaErr.Quota.ModuleCode = normalized;
                            UpdateQuotaCache(normalized, quotaErr.Quota);
                        }
                        throw new PluginModuleQuotaExceededException(
                            normalized,
                            string.IsNullOrWhiteSpace(errMsg) ? "今日免费试用额度已用完，请开通正式模块。" : errMsg,
                            quotaErr?.Code ?? "MODULE_TRIAL_EXHAUSTED",
                            quotaErr?.Quota);
                    }

                    // 处理 429 并发限流提示
                    if (statusCode == 429)
                    {
                        throw new InvalidOperationException("当前请求过于频繁，请稍候 1~2 秒后重试。");
                    }

                    // 处理其他服务端错误
                    if (!resp.IsSuccessStatusCode)
                    {
                        string errMsg = ExtractErrorMessage(body, $"模块额度扣减失败（HTTP {statusCode}）");
                        throw new InvalidOperationException(errMsg);
                    }

                    // 反序列化扣减结果并更新缓存
                    var result = JsonSerializer.Deserialize<PluginModuleQuotaConsumeResponse>(body, JsonOpts);
                    if (result != null && !result.Success)
                    {
                        throw new InvalidOperationException(string.IsNullOrWhiteSpace(result.Message) ? "额度扣减被服务端拒绝" : result.Message);
                    }

                    var latestQuota = result?.Quota;
                    if (latestQuota != null)
                    {
                        latestQuota.ModuleCode = string.IsNullOrWhiteSpace(latestQuota.ModuleCode) ? normalized : latestQuota.ModuleCode;
                        UpdateQuotaCache(normalized, latestQuota);
                    }
                    return latestQuota;
                }).GetAwaiter().GetResult();
            }
            catch (Exception ex) when (ex is HttpRequestException || ex is TaskCanceledException)
            {
                // 4. 仅断网/超时时回退校验本地离线租约
                if (PluginAuthService.Instance.HasFeatureModule(normalized))
                {
                    var authQuota = BuildAuthorizedQuota(normalized);
                    UpdateQuotaCache(normalized, authQuota);
                    return authQuota;
                }
                throw;
            }
        }

        /// <summary>
        /// 尝试解析 HTTP 402 试用超限或禁用响应体
        /// </summary>
        public static bool TryParseQuotaExceededError(
            string responseBody,
            out PluginModuleQuotaErrorResponse? errorResponse,
            out string message)
        {
            // 初始化输出参数
            errorResponse = null;
            message = string.Empty;
            if (string.IsNullOrWhiteSpace(responseBody))
                return false;

            try
            {
                // 解析通用错误结构并校验错误码或内嵌额度标记
                var parsed = JsonSerializer.Deserialize<PluginModuleQuotaErrorResponse>(responseBody, JsonOpts);
                if (parsed == null)
                    return false;

                bool isQuotaCode =
                    string.Equals(parsed.Code, "MODULE_TRIAL_EXHAUSTED", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(parsed.Code, "MODULE_TRIAL_DISABLED", StringComparison.OrdinalIgnoreCase);

                bool hasQuotaExhausted = parsed.Quota != null && !parsed.Quota.IsAuthorized &&
                    (parsed.Quota.TrialDisabled || parsed.Quota.RemainingToday <= 0);

                if (isQuotaCode || hasQuotaExhausted)
                {
                    errorResponse = parsed;
                    message = !string.IsNullOrWhiteSpace(parsed.Message)
                        ? parsed.Message
                        : (parsed.Quota?.UpgradeTip ?? "今日免费试用额度已用完，请联系客服开通正式模块。");
                    return true;
                }
            }
            catch
            {
                // 非预期 JSON 格式交由外层按普通错误处理
            }
            return false;
        }

        /// <summary>
        /// 统一附加插件鉴权请求头
        /// </summary>
        private static void AttachAuthHeaders(
            HttpRequestMessage req,
            string jwtToken,
            string hwid,
            string sessionId,
            string pluginCode)
        {
            // 注入 Bearer JWT 令牌与设备/会话/插件标识头
            req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", jwtToken);
            req.Headers.Add("X-Device-Hwid", hwid ?? string.Empty);
            req.Headers.Add("X-Session-Id", sessionId ?? string.Empty);
            req.Headers.Add("X-Plugin-Code", pluginCode ?? string.Empty);
        }

        /// <summary>
        /// 解析接口完整 URL
        /// </summary>
        private static string ResolveEndpointUrl(AuthConfigModel cfg, string configuredPath, string fallbackPath)
        {
            // 选取有效基地址与路由路径
            string baseUrl = (cfg?.MallBaseUrl ?? string.Empty).Trim();
            if (string.IsNullOrWhiteSpace(baseUrl))
                throw new InvalidOperationException("未配置授权服务地址（mallBaseUrl）");

            string path = string.IsNullOrWhiteSpace(configuredPath) ? fallbackPath : configuredPath.Trim();
            if (path.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                path.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                return path;
            }

            return baseUrl.TrimEnd('/') + "/" + path.TrimStart('/');
        }

        /// <summary>
        /// 从服务端错误响应 JSON 中提取可读中文提示
        /// </summary>
        private static string ExtractErrorMessage(string body, string fallback)
        {
            // 响应体为空时返回默认兜底文案
            if (string.IsNullOrWhiteSpace(body))
                return fallback;

            try
            {
                // 兼容 message / Message / msg 等常见字段名
                using var doc = JsonDocument.Parse(body);
                var root = doc.RootElement;
                if (root.ValueKind == JsonValueKind.Object)
                {
                    if ((root.TryGetProperty("message", out var msgEl) ||
                         root.TryGetProperty("Message", out msgEl) ||
                         root.TryGetProperty("msg", out msgEl)) &&
                        msgEl.ValueKind == JsonValueKind.String)
                    {
                        string? msg = msgEl.GetString();
                        if (!string.IsNullOrWhiteSpace(msg))
                            return msg;
                    }
                }
            }
            catch
            {
                // 非 JSON 文本忽略解析异常
            }
            return fallback;
        }

        /// <summary>
        /// 构造正式授权状态的额度快照对象
        /// </summary>
        private static PluginModuleQuotaDto BuildAuthorizedQuota(string moduleCode)
        {
            // 正式授权模块不限制每日次数
            return new PluginModuleQuotaDto
            {
                ModuleCode = moduleCode,
                IsAuthorized = true,
                IsTrial = false,
                TrialDisabled = false
            };
        }

        /// <summary>
        /// 规范化模块编码
        /// </summary>
        private static string NormalizeModuleCode(string moduleCode)
        {
            // 去除首尾空白避免缓存键分裂
            return string.IsNullOrWhiteSpace(moduleCode) ? string.Empty : moduleCode.Trim();
        }

        /// <summary>
        /// 更新内存额度缓存并触发状态变更事件
        /// </summary>
        private void UpdateQuotaCache(string moduleCode, PluginModuleQuotaDto quota)
        {
            // 写入缓存并广播至订阅方
            if (quota == null)
                return;
            _quotaCache[moduleCode] = quota;
            RaiseQuotaUpdated(moduleCode, quota);
        }

        /// <summary>
        /// 安全触发 QuotaUpdated 事件，防止单个订阅方异常影响主流程
        /// </summary>
        private void RaiseQuotaUpdated(string moduleCode, PluginModuleQuotaDto? quota)
        {
            try
            {
                // 通知所有订阅方刷新试用提示
                QuotaUpdated?.Invoke(moduleCode, quota);
            }
            catch
            {
                // 忽略回调异常避免影响业务执行
            }
        }
    }
}
