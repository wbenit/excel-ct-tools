using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using ExcelDna.Integration;

namespace ExcelAddInDemo.Auth
{
    /// <summary>
    /// Excel 插件轻量级异步批量埋点与客户端崩溃上报器（内存聚合减压、有界队列防 OOM、不阻塞 Excel 主线程）
    /// </summary>
    public sealed class PluginTelemetryClient
    {
        // 单例实例
        private static readonly Lazy<PluginTelemetryClient> _instance =
            new(() => new PluginTelemetryClient());

        /// <summary>获取全局唯一埋点上报实例</summary>
        public static PluginTelemetryClient Instance => _instance.Value;

        // 内存队列保护上限与刷盘参数 --硬编码: 埋点队列内存上限--
        private const int MaxErrorQueueSize = 500;
        private const int FlushThresholdCount = 20;
        private const int FlushIntervalMs = 60000;

        // 短超时异步 HTTP 客户端（3 秒超时，弱网静默丢弃不干扰报价操作）
        private static readonly HttpClient _http = new() { Timeout = TimeSpan.FromSeconds(3) };

        // 功能频次内存聚合字典
        private readonly ConcurrentDictionary<string, FeatureCounter> _featureCounters =
            new(StringComparer.OrdinalIgnoreCase);

        // 客户端错误与崩溃有界队列
        private readonly ConcurrentQueue<TelemetryEventPayload> _errorQueue = new();

        private readonly object _initLock = new();
        private Timer? _flushTimer;
        private bool _initialized;
        private int _flushing;

        private PluginTelemetryClient() { }

        /// <summary>
        /// 初始化定时刷盘器并挂载全局未捕获异常监听（幂等）
        /// </summary>
        public void Initialize()
        {
            lock (_initLock)
            {
                if (_initialized) return;
                _initialized = true;

                // 注册 AppDomain 与 Task 后台未捕获异常钩子，自动收集崩溃堆栈
                AppDomain.CurrentDomain.UnhandledException += OnUnhandledException;
                TaskScheduler.UnobservedTaskException += OnUnobservedTaskException;

                // 启动每 60 秒一次的异步批量上报定时器
                _flushTimer = new Timer(_ => _ = FlushAsync(), null, FlushIntervalMs, FlushIntervalMs);
            }
        }

        /// <summary>
        /// 记录一次 Excel 插件功能调用频次与耗时（纯内存 O(1) 聚合）
        /// </summary>
        public void TrackFeature(string featureCode, string featureName = "", int durationMs = 0)
        {
            if (string.IsNullOrWhiteSpace(featureCode)) return;
            string code = featureCode.Trim();
            string name = string.IsNullOrWhiteSpace(featureName) ? code : featureName.Trim();

            // 累加同周期调用次数与耗时
            var counter = _featureCounters.GetOrAdd(code, _ => new FeatureCounter(code, name));
            counter.Add(durationMs);

            // 累计功能种类达到阈值时触发后台异步刷盘
            if (_featureCounters.Count >= FlushThresholdCount)
            {
                _ = Task.Run(() => FlushAsync());
            }
        }

        /// <summary>
        /// 记录一次客户端业务异常或崩溃事件
        /// </summary>
        public void TrackException(Exception ex, bool isCrash = false, string featureCode = "")
        {
            if (ex == null) return;
            try
            {
                // 超出内存队列上限时丢弃最旧条目防 OOM
                while (_errorQueue.Count >= MaxErrorQueueSize)
                {
                    _errorQueue.TryDequeue(out _);
                }

                _errorQueue.Enqueue(new TelemetryEventPayload
                {
                    eventType = isCrash ? "Crash" : "ClientError",
                    featureCode = featureCode ?? string.Empty,
                    featureName = featureCode ?? string.Empty,
                    hitCount = 1,
                    avgDurationMs = 0,
                    errorCode = ex.GetType().Name,
                    errorSummary = Truncate(ex.Message, 500),
                    stackTrace = Truncate(ex.ToString(), 4000),
                    occurredAt = DateTime.Now
                });

                // 崩溃事件立即尝试后台异步上报
                if (isCrash || _errorQueue.Count >= FlushThresholdCount)
                {
                    _ = Task.Run(() => FlushAsync());
                }
            }
            catch
            {
                // 埋点收集自身绝不向外抛异常
            }
        }

        /// <summary>
        /// Excel 卸载退出时同步短超时刷出剩余埋点（最多等待 1.5 秒）
        /// </summary>
        public void FlushOnShutdown()
        {
            try
            {
                _flushTimer?.Dispose();
                _flushTimer = null;
                FlushAsync().Wait(1500);
            }
            catch
            {
                // 静默忽略退出期网络失败
            }
        }

        /// <summary>
        /// 异步批量提交聚合埋点到服务端
        /// </summary>
        public async Task FlushAsync()
        {
            if (Interlocked.CompareExchange(ref _flushing, 1, 0) != 0) return;

            try
            {
                // 提取当前有效授权会话，未登录时不发送请求
                if (!PluginAuthService.Instance.TryGetAuthorizedContextNoPrompt(
                    out string jwtToken,
                    out string deviceHwid,
                    out string sessionId,
                    out string pluginCode))
                {
                    return;
                }

                var events = DrainPendingEvents();
                if (events.Count == 0) return;

                var cfg = PluginAuthService.Instance.GetAuthConfig();
                string batchPath = string.IsNullOrWhiteSpace(cfg.TelemetryBatchPath)
                    ? "/api/api/PluginMonitor/TelemetryBatch"
                    : cfg.TelemetryBatchPath;
                string url = $"{cfg.MallBaseUrl.TrimEnd('/')}{batchPath}";

                // 组装批量上报体并附加统一鉴权头
                var body = new
                {
                    pluginCode,
                    deviceHwid,
                    clientVersion = typeof(PluginTelemetryClient).Assembly.GetName().Version?.ToString() ?? "1.0.0",
                    hostVersion = ResolveHostVersion(),
                    osVersion = Environment.OSVersion.VersionString,
                    events
                };

                string json = JsonSerializer.Serialize(body);
                using var req = new HttpRequestMessage(HttpMethod.Post, url);
                req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", jwtToken);
                req.Headers.Add("X-Plugin-Code", pluginCode);
                req.Headers.Add("X-Device-Hwid", deviceHwid);
                req.Headers.Add("X-Session-Id", sessionId);
                req.Content = new StringContent(json, Encoding.UTF8, "application/json");
                await _http.SendAsync(req).ConfigureAwait(false);
            }
            catch
            {
                // 断网或服务端异常时静默丢弃
            }
            finally
            {
                Interlocked.Exchange(ref _flushing, 0);
            }
        }

        /// <summary>
        /// 获取当前 Excel 宿主版本字符串
        /// </summary>
        public static string ResolveHostVersion()
        {
            try
            {
                // 尝试读取 Excel COM 宿主版本号
                dynamic? app = ExcelDnaUtil.Application;
                string? ver = app?.Version?.ToString();
                return !string.IsNullOrWhiteSpace(ver) ? $"Excel {ver}" : "Excel";
            }
            catch
            {
                return "Excel";
            }
        }

        private List<TelemetryEventPayload> DrainPendingEvents()
        {
            var list = new List<TelemetryEventPayload>();

            // 1. 取出聚合后的本地功能频次
            foreach (var key in new List<string>(_featureCounters.Keys))
            {
                if (_featureCounters.TryRemove(key, out var counter))
                {
                    var snap = counter.TakeSnapshot();
                    if (snap != null) list.Add(snap);
                }
                if (list.Count >= 180) break;
            }

            // 2. 取出待上报错误与崩溃事件
            while (list.Count < 200 && _errorQueue.TryDequeue(out var errEvt))
            {
                list.Add(errEvt);
            }

            return list;
        }

        private void OnUnhandledException(object sender, UnhandledExceptionEventArgs e)
        {
            if (e?.ExceptionObject is Exception ex)
            {
                TrackException(ex, isCrash: true, featureCode: "AppDomainUnhandled");
            }
        }

        private void OnUnobservedTaskException(object? sender, UnobservedTaskExceptionEventArgs e)
        {
            if (e?.Exception != null)
            {
                TrackException(e.Exception, isCrash: false, featureCode: "UnobservedTask");
            }
        }

        private static string Truncate(string? value, int maxLen)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            string safe = value!;
            return safe.Length <= maxLen ? safe : safe.Substring(0, maxLen);
        }

        private sealed class FeatureCounter
        {
            private readonly object _sync = new();
            private readonly string _code;
            private readonly string _name;
            private int _hits;
            private long _totalMs;
            private DateTime _lastTime;

            public FeatureCounter(string code, string name)
            {
                _code = code;
                _name = name;
                _lastTime = DateTime.Now;
            }

            public void Add(int durationMs)
            {
                lock (_sync)
                {
                    _hits++;
                    if (durationMs > 0) _totalMs += durationMs;
                    _lastTime = DateTime.Now;
                }
            }

            public TelemetryEventPayload? TakeSnapshot()
            {
                lock (_sync)
                {
                    if (_hits <= 0) return null;
                    return new TelemetryEventPayload
                    {
                        eventType = "FeatureUsage",
                        featureCode = _code,
                        featureName = _name,
                        hitCount = _hits,
                        avgDurationMs = (int)(_totalMs / _hits),
                        occurredAt = _lastTime
                    };
                }
            }
        }

        private sealed class TelemetryEventPayload
        {
            public string eventType { get; set; } = string.Empty;
            public string featureCode { get; set; } = string.Empty;
            public string featureName { get; set; } = string.Empty;
            public int hitCount { get; set; }
            public int avgDurationMs { get; set; }
            public string errorCode { get; set; } = string.Empty;
            public string errorSummary { get; set; } = string.Empty;
            public string stackTrace { get; set; } = string.Empty;
            public DateTime occurredAt { get; set; }
        }
    }
}
