using System;
using System.Drawing;
using System.IO;
using System.Text.Json;
using System.Windows.Forms;
using ExcelAddInDemo.Services;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace ExcelAddInDemo.Forms
{
    /// <summary>
    /// 「关于与更新 · 鑫壬生态中心」非模态 WebView2 窗体 (Excel-DNA + Vue3 + Element Plus)
    /// 负责视图承载与前端消息路由，核心业务逻辑均归口 ExcelServices 与 PluginEcosystemService
    /// </summary>
    public class AboutEcosystemForm : Form
    {
        // 内嵌 WebView2 控件
        private readonly WebView2 _webView;

        // 是否为启动检测到新版本后自动弹出的提醒模式
        private bool _startupToastMode;

        // 全局单例引用，防止重复打开多个相同窗体
        private static AboutEcosystemForm? _instance;

        // 统一驼峰 JSON 序列化选项
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true
        };

        /// <summary>
        /// 构造函数：初始化紧凑工业风格生态更新窗体
        /// </summary>
        public AboutEcosystemForm(bool startupToastMode = false)
        {
            _startupToastMode = startupToastMode;
            _instance = this;

            // 设置窗体标题与紧凑布局尺寸 --硬编码: 标准窗口尺寸 500x600--
            Text = "关于与更新 · 鑫壬生态";
            AutoScaleMode = AutoScaleMode.Dpi;
            ClientSize = new Size(500, 600);
            MinimumSize = new Size(460, 520);
            StartPosition = FormStartPosition.CenterScreen;
            ShowIcon = false;
            BackColor = Color.FromArgb(240, 242, 245);
            DoubleBuffered = true;

            // 支持按 ESC 快捷关闭非模态窗口
            KeyPreview = true;
            KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Escape)
                {
                    e.Handled = true;
                    Close();
                }
            };

            // 挂载填充式 WebView2 控件
            _webView = new WebView2 { Dock = DockStyle.Fill };
            Controls.Add(_webView);

            Load += OnFormLoadAsync;
            FormClosed += (s, e) =>
            {
                _instance = null;
            };
        }

        /// <summary>
        /// 打开或置顶单例「关于与更新」窗体
        /// </summary>
        public static void ShowWindow(bool startupToastMode = false)
        {
            if (_instance != null && !_instance.IsDisposed)
            {
                _instance._startupToastMode = startupToastMode;
                if (_instance.WindowState == FormWindowState.Minimized)
                {
                    _instance.WindowState = FormWindowState.Normal;
                }
                _instance.Activate();
                _instance.BringToFront();
                _instance.PushSnapshotToWebAsync(forceRemote: false);
                return;
            }

            var form = new AboutEcosystemForm(startupToastMode);
            form.Show();
        }

        /// <summary>
        /// 异步初始化隔离缓存 WebView2 环境并加载 about_ecosystem.html
        /// </summary>
        private async void OnFormLoadAsync(object? sender, EventArgs e)
        {
            try
            {
                if (IsDisposed || Disposing) return;
                // 统一使用 LocalApplicationData 隔离缓存目录
                string userDataFolder = Tool.GetWebView2UserDataFolder("WebView2_AboutEcosystem");
                var env = await CoreWebView2Environment.CreateAsync(null, userDataFolder);
                if (IsDisposed || Disposing) return;

                await _webView.EnsureCoreWebView2Async(env);
                if (IsDisposed || Disposing || _webView.CoreWebView2 == null) return;

                _webView.CoreWebView2.Settings.IsStatusBarEnabled = false;
                _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;

                // 探测本地离线 Vue3 HTML 页面路径
                string htmlPath = ResolveHtmlPath();
                if (string.IsNullOrEmpty(htmlPath) || !File.Exists(htmlPath))
                {
                    MessageBox.Show("未找到界面文件 Resources\\about_ecosystem.html，请重新安装或编译插件。", "资源缺失", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    Close();
                    return;
                }
                _webView.CoreWebView2.Navigate(new Uri(htmlPath).AbsoluteUri);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"初始化关于与更新窗体失败：{ex.Message}", "系统提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 探测 about_ecosystem.html 物理路径
        /// </summary>
        private static string ResolveHtmlPath()
        {
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string[] candidates =
            {
                Path.Combine(baseDir, "Resources", "about_ecosystem.html"),
                Path.Combine(baseDir, "publish", "Resources", "about_ecosystem.html"),
                Path.Combine(Directory.GetCurrentDirectory(), "Resources", "about_ecosystem.html")
            };
            foreach (string path in candidates)
            {
                if (File.Exists(path)) return path;
            }
            return string.Empty;
        }

        /// <summary>
        /// 处理前端发送的 JSON 指令消息
        /// </summary>
        private async void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            string reqId = string.Empty;
            try
            {
                string rawJson = e.WebMessageAsJson;
                if (string.IsNullOrWhiteSpace(rawJson)) return;
                // 若前端通过字符串二次 stringify，则尝试还原
                using var doc = JsonDocument.Parse(rawJson);
                var root = doc.RootElement;
                if (root.ValueKind == JsonValueKind.String)
                {
                    using var innerDoc = JsonDocument.Parse(root.GetString() ?? "{}");
                    await DispatchCommandAsync(innerDoc.RootElement);
                    return;
                }
                await DispatchCommandAsync(root);
            }
            catch (Exception ex)
            {
                PostJsonResponse(reqId, false, ex.Message, null);
            }
        }

        /// <summary>
        /// 按 action 分发具体生态命令至 ExcelServices
        /// </summary>
        private async System.Threading.Tasks.Task DispatchCommandAsync(JsonElement root)
        {
            string action = root.TryGetProperty("action", out var a) ? (a.GetString() ?? string.Empty) : string.Empty;
            string reqId = root.TryGetProperty("requestId", out var r) ? (r.GetString() ?? string.Empty) : string.Empty;
            JsonElement payload = root.TryGetProperty("payload", out var p) ? p : default;

            switch (action.Trim().ToUpperInvariant())
            {
                case "ECOSYSTEM_GET_STATE":
                    {
                        var snap = await ExcelServices.GetEcosystemSnapshotAsync(forceRemote: false, _startupToastMode);
                        PostJsonResponse(reqId, true, "ok", snap);
                        break;
                    }
                case "ECOSYSTEM_CHECK_NOW":
                    {
                        var snap = await ExcelServices.GetEcosystemSnapshotAsync(forceRemote: true, _startupToastMode);
                        string msg = snap.RemoteFetchOk ? "已完成最新版本检查" : (string.IsNullOrWhiteSpace(snap.RemoteFetchError) ? "未能连接更新服务器，当前展示本地缓存" : snap.RemoteFetchError);
                        PostJsonResponse(reqId, true, msg, snap);
                        break;
                    }
                case "ECOSYSTEM_SKIP_VERSION":
                    {
                        string ver = payload.ValueKind == JsonValueKind.Object && payload.TryGetProperty("version", out var v)
                            ? (v.GetString() ?? string.Empty)
                            : string.Empty;
                        if (!string.IsNullOrWhiteSpace(ver))
                        {
                            ExcelServices.SkipEcosystemVersion(ver);
                        }
                        var snap = await ExcelServices.GetEcosystemSnapshotAsync(forceRemote: false, startupToastMode: false);
                        _startupToastMode = false;
                        PostJsonResponse(reqId, true, $"已跳过版本 v{ver}", snap);
                        break;
                    }
                case "ECOSYSTEM_OPEN_URL":
                case "ECOSYSTEM_OPEN_DOWNLOAD":
                    {
                        string url = payload.ValueKind == JsonValueKind.Object && payload.TryGetProperty("url", out var u)
                            ? (u.GetString() ?? string.Empty)
                            : string.Empty;
                        if (!PluginEcosystemService.OpenOfficialUrl(url, out string err))
                        {
                            PostJsonResponse(reqId, false, err, null);
                            return;
                        }
                        string tip = action.Equals("ECOSYSTEM_OPEN_DOWNLOAD", StringComparison.OrdinalIgnoreCase)
                            ? "已在浏览器打开下载，完成后请先关闭 AutoCAD / Excel 再运行安装程序。"
                            : "已在默认浏览器中打开页面。";
                        PostJsonResponse(reqId, true, tip, null);
                        break;
                    }
                case "ECOSYSTEM_OPEN_DATA_DIR":
                    {
                        ExcelServices.OpenPluginUserDataDirectory();
                        PostJsonResponse(reqId, true, "已打开用户数据目录", null);
                        break;
                    }
                case "CLOSE_WINDOW":
                    {
                        BeginInvoke(new Action(Close));
                        PostJsonResponse(reqId, true, "closed", null);
                        break;
                    }
                default:
                    PostJsonResponse(reqId, false, $"未知指令：{action}", null);
                    break;
            }
        }

        /// <summary>
        /// 主动向前端推送最新生态快照（复用单例窗口唤起时调用）
        /// </summary>
        private async void PushSnapshotToWebAsync(bool forceRemote)
        {
            try
            {
                if (IsDisposed || _webView?.CoreWebView2 == null) return;
                var snap = await ExcelServices.GetEcosystemSnapshotAsync(forceRemote, _startupToastMode);
                PostJsonResponse(string.Empty, true, "push", snap, "ECOSYSTEM_STATE_PUSH");
            }
            catch { }
        }

        /// <summary>
        /// 回发标准化 JSON 响应给前端 Vue3 页面
        /// </summary>
        private void PostJsonResponse(string requestId, bool success, string message, object? data, string? pushAction = null)
        {
            if (IsDisposed || _webView?.CoreWebView2 == null) return;
            var wrapper = new
            {
                requestId,
                pushAction,
                success,
                message,
                data
            };
            string json = JsonSerializer.Serialize(wrapper, JsonOptions);
            if (InvokeRequired)
            {
                BeginInvoke(new Action(() =>
                {
                    if (!IsDisposed && _webView?.CoreWebView2 != null)
                    {
                        _webView.CoreWebView2.PostWebMessageAsJson(json);
                    }
                }));
                return;
            }
            _webView.CoreWebView2.PostWebMessageAsJson(json);
        }
    }
}
