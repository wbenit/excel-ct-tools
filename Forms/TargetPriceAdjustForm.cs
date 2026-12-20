using System;
using System.Drawing;
using System.Text.Json;
using System.Windows.Forms;
using ExcelAddInDemo.Controllers;
using ExcelDna.Integration;
using Microsoft.Web.WebView2.WinForms;

namespace ExcelAddInDemo.Forms
{
    /// <summary>
    /// 基于 WebView2 + Vue 3 的“按目标表调价”无边框非模态工作台窗口
    /// </summary>
    public class TargetPriceAdjustForm : Form
    {
        // WebView2 主控件、宿主辅助器、业务 IPC 控制器与通用迷你悬浮条
        private readonly WebView2 _webView;
        private readonly WebViewHostHelper _hostHelper;
        private readonly TargetPriceAdjustController _controller;
        private readonly MiniWindowHelper _miniHelper;

        /// <summary>
        /// 构造函数：初始化无边框窗口、WebView2 宿主与迷你悬浮条
        /// </summary>
        public TargetPriceAdjustForm()
        {
            // 实例化业务控制器、WebView2 控件与组合式宿主辅助器
            _controller = new TargetPriceAdjustController();
            _webView = new WebView2 { Dock = DockStyle.Fill };
            _hostHelper = new WebViewHostHelper(this, _webView, nameof(TargetPriceAdjustForm));

            // 配置无边框窗口尺寸与外观（960 x 720）
            this.Text = "按目标表调价";
            this.ClientSize = new Size(960, 720);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.None;
            this.MaximizeBox = false;
            this.MinimizeBox = true;
            this.BackColor = Color.White;
            this.DoubleBuffered = true;

            // 挂载 WebView2 控件与迷你悬浮条，并绑定异步加载
            this.Controls.Add(_webView);
            _miniHelper = new MiniWindowHelper(this, _webView);
            this.Load += async (sender, e) => await _hostHelper.InitializeAsync(
                "WebView2_TargetPriceAdjust",
                "target_price_adjust.html",
                HandleWebMessage,
                core =>
                {
                    // 开启右键菜单并关闭底部状态栏提示
                    core.Settings.AreDefaultContextMenusEnabled = true;
                    core.Settings.IsStatusBarEnabled = false;
                },
                missingFileTip: "未找到按目标表调价界面资源文件: target_price_adjust.html");
        }

        /// <summary>
        /// 统一处理前端 Vue 3 postMessage 指令
        /// </summary>
        private void HandleWebMessage(string jsonString)
        {
            try
            {
                // 解析前端指令 JSON 并读取 action 名称
                using var doc = JsonDocument.Parse(jsonString);
                if (!doc.RootElement.TryGetProperty("action", out var actionEl)) return;
                string action = actionEl.GetString() ?? string.Empty;

                // 优先委托宿主辅助器处理 moveWindow / minimize / close 等通用窗口动作
                if (_hostHelper.TryHandleCommonWindowAction(doc.RootElement, action, _miniHelper)) return;

                // 所有涉及 Excel COM 的业务操作均投递至主线程宏队列执行
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try
                    {
                        // 分发至目标表调价控制器执行对应业务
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

                        // 将非空响应以字符串形式安全回发前端
                        if (!string.IsNullOrEmpty(resp))
                        {
                            _hostHelper.PostJsonSafe(resp, asString: true);
                        }
                    }
                    catch (Exception ex)
                    {
                        // 记录宏队列执行异常
                        LogHelper.WriteLog($"[TargetPriceAdjustForm] 宏队列执行 {action} 异常: {ex.Message}");
                    }
                });
            }
            catch (Exception ex)
            {
                // 记录外层消息解析异常
                LogHelper.WriteLog($"[TargetPriceAdjustForm] HandleWebMessage 异常: {ex.Message}");
            }
        }
    }
}
