using System;
using System.Drawing;
using System.IO;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelAddInDemo.Services;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace ExcelAddInDemo.Forms
{
    /// <summary>
    /// 轻量组合式 WebView2 宿主辅助器（收敛环境初始化、双轨解包、跨线程安全回发、窗口通用动作与崩溃感知）
    /// 遵循组合优于继承原则，零侵入各类特殊 Form（如 IKeepAliveModelessForm / partial Form）
    /// </summary>
    public sealed class WebViewHostHelper : IDisposable
    {
        // 宿主窗体与 WebView2 控件引用
        private readonly Form _owner;
        private readonly WebView2 _webView;
        // 日志标识前缀（默认取窗体类名）
        private readonly string _logTag;

        // 持有当前环境对象与回调委托，便于销毁时精准解绑
        private CoreWebView2Environment? _env;
        private Action<string>? _onMessage;
        private bool _disposed;

        /// <summary>
        /// 标识底层 WebView2 子进程是否已异常退出或崩溃
        /// </summary>
        public bool IsBroken { get; private set; }

        /// <summary>
        /// 构造函数：绑定宿主窗体与 WebView2 控件，并自动在窗体关闭时释放事件订阅
        /// </summary>
        public WebViewHostHelper(Form owner, WebView2 webView, string? logTag = null)
        {
            // 保存宿主对象与日志标签
            _owner = owner ?? throw new ArgumentNullException(nameof(owner));
            _webView = webView ?? throw new ArgumentNullException(nameof(webView));
            _logTag = string.IsNullOrWhiteSpace(logTag) ? owner.GetType().Name : logTag!;

            // 监听窗体关闭事件，确保自动解绑 WebView2 环境回调防止内存泄漏
            _owner.FormClosed += OnOwnerFormClosed;
        }

        /// <summary>
        /// 异步初始化 CoreWebView2 环境、注册崩溃感知与消息监听，并导航至指定 HTML 页面
        /// </summary>
        public async Task InitializeAsync(
            string cacheFolderKey,
            string htmlFileName,
            Action<string> onRawJsonMessage,
            Action<CoreWebView2>? configureCore = null,
            string? missingFileTip = null)
        {
            try
            {
                // 记录业务消息处理回调并重置异常状态
                _onMessage = onRawJsonMessage;
                IsBroken = false;

                // 创建独立用户数据目录并初始化 WebView2 运行环境
                string userDataFolder = Tool.GetWebView2UserDataFolder(cacheFolderKey);
                _env = await CoreWebView2Environment.CreateAsync(null, userDataFolder);
                // 订阅浏览器子进程退出事件用于崩溃感知
                _env.BrowserProcessExited += OnBrowserProcessExited;

                // 确保 CoreWebView2 内核初始化完成
                await _webView.EnsureCoreWebView2Async(_env);
                var core = _webView.CoreWebView2;
                if (core == null) return;

                // 执行调用方可选的 CoreWebView2 自定义配置（如上下文菜单、虚拟域名等）
                configureCore?.Invoke(core);
                // 挂载消息接收与渲染进程崩溃监听
                core.WebMessageReceived += OnWebMessageReceived;
                core.ProcessFailed += OnProcessFailed;

                // 复用全局路径解析器定位 HTML 静态页面
                string htmlPath = Tool.ResolveHtmlResourcePath(htmlFileName);
                if (!string.IsNullOrWhiteSpace(htmlPath) && File.Exists(htmlPath))
                {
                    core.Navigate(new Uri(htmlPath).AbsoluteUri);
                }
                else
                {
                    // 资源缺失时弹窗提示并记录日志
                    string tip = string.IsNullOrWhiteSpace(missingFileTip)
                        ? $"未找到界面资源文件: {htmlFileName}"
                        : missingFileTip!;
                    LogHelper.WriteLog($"[{_logTag}] {tip} (path={htmlPath})");
                    MessageBox.Show(tip, "资源缺失", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                // 标记损坏并写入日志
                IsBroken = true;
                LogHelper.WriteLog($"[{_logTag}] 初始化 WebView2 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 跨线程安全在 UI 线程执行委托
        /// </summary>
        public void SafeInvoke(Action action)
        {
            // 窗体已销毁或句柄未创建时安全跳过
            if (_owner.IsDisposed || _owner.Disposing || !_owner.IsHandleCreated) return;
            if (_owner.InvokeRequired)
            {
                _owner.BeginInvoke(action);
            }
            else
            {
                action();
            }
        }

        /// <summary>
        /// 跨线程安全向前端投递 JSON 消息（asString=true 走 PostWebMessageAsString，false 走 PostWebMessageAsJson）
        /// </summary>
        public void PostJsonSafe(string json, bool asString = true)
        {
            // 切回 UI 线程执行底层 COM 投递
            SafeInvoke(() =>
            {
                try
                {
                    if (_webView.CoreWebView2 == null || _owner.IsDisposed) return;
                    if (asString)
                    {
                        _webView.CoreWebView2.PostWebMessageAsString(json);
                    }
                    else
                    {
                        _webView.CoreWebView2.PostWebMessageAsJson(json);
                    }
                }
                catch (Exception ex)
                {
                    LogHelper.WriteLog($"[{_logTag}] 发送 WebMessage 失败: {ex.Message}");
                }
            });
        }

        /// <summary>
        /// 统一处理无边框窗体常见控制指令（dragWindow / moveWindow / minimize / close），已处理返回 true
        /// </summary>
        public bool TryHandleCommonWindowAction(JsonElement root, string action, MiniWindowHelper? miniHelper = null)
        {
            switch (action)
            {
                // 原生标题栏拖拽（委托 Win32Interop 防幽灵捕获）
                case "dragWindow":
                    SafeInvoke(() =>
                    {
                        try { Win32Interop.TryStartBorderlessDrag(_owner.Handle); }
                        catch (Exception ex) { LogHelper.WriteLog($"[{_logTag}] 原生拖拽容错: {ex.Message}"); }
                    });
                    return true;

                // 增量坐标移动无边框窗口
                case "moveWindow":
                    int dx = root.TryGetProperty("deltaX", out var dxEl) ? dxEl.GetInt32() : 0;
                    int dy = root.TryGetProperty("deltaY", out var dyEl) ? dyEl.GetInt32() : 0;
                    if (dx != 0 || dy != 0)
                    {
                        SafeInvoke(() => _owner.Location = new Point(_owner.Left + dx, _owner.Top + dy));
                    }
                    return true;

                // 最小化（若传入 MiniWindowHelper 则切换迷你悬浮条，否则系统最小化）
                case "minimize":
                case "minimizeWindow":
                    if (miniHelper != null)
                    {
                        miniHelper.EnterMiniMode();
                    }
                    else
                    {
                        SafeInvoke(() => _owner.WindowState = FormWindowState.Minimized);
                    }
                    return true;

                // 关闭窗口
                case "close":
                case "closeWindow":
                    SafeInvoke(() => _owner.Close());
                    return true;

                default:
                    return false;
            }
        }

        /// <summary>
        /// 统一按双轨规范解包前端消息（先 TryGetWebMessageAsString，失败再兜底 WebMessageAsJson）
        /// </summary>
        public static string ExtractMessageJson(CoreWebView2WebMessageReceivedEventArgs e)
        {
            // 优先按纯字符串读取，规避部分环境直接读 WebMessageAsJson 触发 0x80040154
            string jsonString = string.Empty;
            try { jsonString = e.TryGetWebMessageAsString(); } catch { }
            // 若前端发送的是原生 JS 对象，则回退读取 WebMessageAsJson
            if (string.IsNullOrEmpty(jsonString))
            {
                try { jsonString = e.WebMessageAsJson; } catch { }
            }
            return jsonString ?? string.Empty;
        }

        /// <summary>
        /// 内部消息接收分发器
        /// </summary>
        private void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                // 解包原始 JSON 文本并转交业务回调
                string json = ExtractMessageJson(e);
                if (!string.IsNullOrEmpty(json))
                {
                    _onMessage?.Invoke(json);
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[{_logTag}] 处理前端消息异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 监听浏览器子进程异常退出事件
        /// </summary>
        private void OnBrowserProcessExited(object? sender, CoreWebView2BrowserProcessExitedEventArgs e)
        {
            // 非正常退出时记录日志并置损坏标记
            if (e.BrowserProcessExitKind == CoreWebView2BrowserProcessExitKind.Failed)
            {
                IsBroken = true;
                LogHelper.WriteLog($"[{_logTag}] WebView2 浏览器子进程异常退出 (PID={e.BrowserProcessId})");
            }
        }

        /// <summary>
        /// 监听渲染进程崩溃事件
        /// </summary>
        private void OnProcessFailed(object? sender, CoreWebView2ProcessFailedEventArgs e)
        {
            // 记录崩溃类型并标记损坏状态
            IsBroken = true;
            LogHelper.WriteLog($"[{_logTag}] WebView2 进程崩溃: {e.ProcessFailedKind}");
        }

        /// <summary>
        /// 窗体关闭时自动执行解绑释放
        /// </summary>
        private void OnOwnerFormClosed(object? sender, FormClosedEventArgs e)
        {
            Dispose();
        }

        /// <summary>
        /// 解绑全部托管事件订阅，避免跨生命周期引用泄漏
        /// </summary>
        public void Dispose()
        {
            // 幂等释放保护
            if (_disposed) return;
            _disposed = true;

            try { _owner.FormClosed -= OnOwnerFormClosed; } catch { }
            try { if (_env != null) _env.BrowserProcessExited -= OnBrowserProcessExited; } catch { }
            try
            {
                if (_webView.CoreWebView2 != null)
                {
                    _webView.CoreWebView2.WebMessageReceived -= OnWebMessageReceived;
                    _webView.CoreWebView2.ProcessFailed -= OnProcessFailed;
                }
            }
            catch { }
        }
    }
}
