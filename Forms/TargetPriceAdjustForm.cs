using System;
using System.Drawing;
using System.IO;
using System.Text.Json;
using System.Windows.Forms;
using ExcelAddInDemo.Controllers;
using ExcelDna.Integration;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace ExcelAddInDemo.Forms
{
    /// <summary>
    /// 基于 WebView2 + Vue 3 的“按目标表调价”无边框非模态工作台窗口
    /// </summary>
    public class TargetPriceAdjustForm : Form
    {
        // WebView2 主控件
        private readonly WebView2 _webView;

        // 业务 IPC 控制器
        private readonly TargetPriceAdjustController _controller;

        // 通用迷你悬浮条辅助器
        private readonly MiniWindowHelper _miniHelper;

        /// <summary>
        /// 构造函数：初始化无边框窗口、WebView2 宿主与迷你悬浮条
        /// </summary>
        public TargetPriceAdjustForm()
        {
            _controller = new TargetPriceAdjustController();
            _webView = new WebView2();

            InitializeFormProperties();
            InitializeWebViewControl();

            // 挂载通用迷你悬浮条（支持最小化收起拖动）
            _miniHelper = new MiniWindowHelper(this, _webView);
        }

        /// <summary>
        /// 设置窗口尺寸与无边框样式（960 x 720）
        /// </summary>
        private void InitializeFormProperties()
        {
            this.Text = "按目标表调价";
            this.ClientSize = new Size(960, 720);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.None;
            this.MaximizeBox = false;
            this.MinimizeBox = true;
            this.BackColor = Color.White;
            this.DoubleBuffered = true;
        }

        /// <summary>
        /// 挂载 WebView2 并绑定异步初始化
        /// </summary>
        private void InitializeWebViewControl()
        {
            _webView.Dock = DockStyle.Fill;
            this.Controls.Add(_webView);

            this.Load += async (sender, e) =>
            {
                await InitializeWebViewAsync();
            };
        }

        /// <summary>
        /// 异步初始化 CoreWebView2 并加载 target_price_adjust.html
        /// </summary>
        private async System.Threading.Tasks.Task InitializeWebViewAsync()
        {
            try
            {
                string userDataFolder = Tool.GetWebView2UserDataFolder("WebView2_TargetPriceAdjust");
                var env = await CoreWebView2Environment.CreateAsync(null, userDataFolder);
                await _webView.EnsureCoreWebView2Async(env);

                _webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = true;
                _webView.CoreWebView2.Settings.IsStatusBarEnabled = false;
                _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;

                string htmlPath = FindHtmlResourcePath("target_price_adjust.html");
                if (File.Exists(htmlPath))
                {
                    _webView.CoreWebView2.Navigate(new Uri(htmlPath).AbsoluteUri);
                }
                else
                {
                    MessageBox.Show($"未找到按目标表调价界面资源文件: {htmlPath}", "警告", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[TargetPriceAdjustForm] 初始化 WebView2 异常: {ex.Message}");
                MessageBox.Show($"初始化界面失败: {ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 多路径检索 HTML 前端资源文件
        /// </summary>
        private static string FindHtmlResourcePath(string fileName)
        {
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string appDir = Tool.GetAppDirectory();

            string[] candidates =
            {
                Path.Combine(appDir, "Resources", fileName),
                Path.Combine(baseDir, "Resources", fileName),
                Path.Combine(appDir, "publish", "Resources", fileName),
                Path.Combine(appDir, "..", "..", "Resources", fileName),
                Path.Combine(baseDir, "..", "..", "Resources", fileName)
            };

            foreach (var p in candidates)
            {
                if (File.Exists(p)) return p;
            }
            return candidates[0];
        }

        /// <summary>
        /// 安全跨线程调度 UI 委托
        /// </summary>
        private void SafeInvoke(Action action)
        {
            if (this.IsDisposed || this.Disposing) return;
            if (this.InvokeRequired) this.BeginInvoke(action);
            else action();
        }

        /// <summary>
        /// 安全向前端发送 JSON 消息
        /// </summary>
        private void PostWebMessageAsStringSafe(string message)
        {
            SafeInvoke(() =>
            {
                try
                {
                    if (_webView?.CoreWebView2 != null && !this.IsDisposed)
                    {
                        _webView.CoreWebView2.PostWebMessageAsString(message);
                    }
                }
                catch (Exception ex)
                {
                    LogHelper.WriteLog($"[TargetPriceAdjustForm] PostWebMessageAsStringSafe 异常: {ex.Message}");
                }
            });
        }

        /// <summary>
        /// 统一处理前端 Vue 3 postMessage 指令
        /// </summary>
        private void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                string jsonString = string.Empty;
                try { jsonString = e.TryGetWebMessageAsString(); } catch { }
                if (string.IsNullOrEmpty(jsonString))
                {
                    try { jsonString = e.WebMessageAsJson; } catch { }
                }
                if (string.IsNullOrEmpty(jsonString)) return;

                using var doc = JsonDocument.Parse(jsonString);
                if (!doc.RootElement.TryGetProperty("action", out var actionEl)) return;
                string action = actionEl.GetString() ?? string.Empty;

                // 窗口拖拽移动
                if (action == "moveWindow")
                {
                    int dx = doc.RootElement.TryGetProperty("deltaX", out var dxEl) ? dxEl.GetInt32() : 0;
                    int dy = doc.RootElement.TryGetProperty("deltaY", out var dyEl) ? dyEl.GetInt32() : 0;
                    if (dx != 0 || dy != 0)
                    {
                        SafeInvoke(() => this.Location = new Point(this.Left + dx, this.Top + dy));
                    }
                    return;
                }

                // 窗口最小化与关闭
                if (action == "minimize" || action == "minimizeWindow")
                {
                    _miniHelper.EnterMiniMode();
                    return;
                }
                if (action == "close" || action == "closeWindow")
                {
                    SafeInvoke(() => this.Close());
                    return;
                }

                // 所有涉及 Excel COM 的业务操作均投递至主线程宏队列执行
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try
                    {
                        string resp = action switch
                        {
                            "getInitData" => _controller.GetInitData(),
                            "saveConfig" => _controller.SaveConfig(jsonString),
                            "resetConfig" => _controller.ResetConfig(),
                            "preview" => _controller.Preview(jsonString),
                            "execute" => _controller.Execute(jsonString),
                            "locateCell" => _controller.LocateCell(jsonString),
                            _ => string.Empty
                        };

                        if (!string.IsNullOrEmpty(resp))
                        {
                            PostWebMessageAsStringSafe(resp);
                        }
                    }
                    catch (Exception ex)
                    {
                        LogHelper.WriteLog($"[TargetPriceAdjustForm] 宏队列执行 {action} 异常: {ex.Message}");
                    }
                });
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[TargetPriceAdjustForm] OnWebMessageReceived 异常: {ex.Message}");
            }
        }
    }
}
