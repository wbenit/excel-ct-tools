using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text.Json;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using ExcelAddInDemo.Forms;
using ExcelAddInDemo.Controllers;
using ExcelAddInDemo.Models;
using ExcelDna.Integration;

namespace ExcelAddInDemo
{
    /// <summary>
    /// 基于 WebView2 + Vue 3 的“二次元件组规则管道构建器”无边框宿主窗体
    /// </summary>
    public class ComponentGroupBuilderForm : Form
    {
        // 声明 WebView2 浏览器控件
        private readonly WebView2 _webView;

        // 声明后端控制器
        private readonly ComponentGroupBuilderController _controller;

        // 通用迷你悬浮条辅助器
        private readonly MiniWindowHelper _miniHelper;

        // 导入 Windows 原生 user32.dll 接口用于无边框窗口拖拽
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        // 常量定义: 标题栏拖拽消息标识
        private const int WM_NCLBUTTONDOWN = 0xA1;
        private const int HTCAPTION = 0x2;

        // 通用 JSON 序列化配置结构 (驼峰命名)
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = true
        };

        /// <summary>
        /// 构造函数: 初始化控制器与窗体属性
        /// </summary>
        public ComponentGroupBuilderForm()
        {
            // 实例化后端控制器
            _controller = new ComponentGroupBuilderController();

            // 实例化 WebView2 控件
            _webView = new WebView2();

            // 配置窗体几何外观
            InitializeFormProperties();

            // 配置挂载 WebView2 控件
            InitializeWebViewControl();

            // 绑定通用 160x30px 迷你悬浮条辅助器（隐藏任务栏并支持拖动放置）
            _miniHelper = new MiniWindowHelper(this, _webView);
        }

        /// <summary>
        /// 配置窗体几何外观 (根据当前屏幕工作区自适应计算，防止小屏幕被任务栏遮挡)
        /// </summary>
        private void InitializeFormProperties()
        {
            this.Text = "二次元件组规则管道构建器";
            // 获取主屏幕工作区 (已扣除任务栏高度)
            var workArea = Screen.PrimaryScreen?.WorkingArea ?? new Rectangle(0, 0, 1366, 768);
            // 宽度取 1320 与工作区 92% 的较小值，最小不低于 1000
            int targetWidth = Math.Max(1000, Math.Min(1320, (int)(workArea.Width * 0.92)));
            // 高度取 780 与工作区 88% 的较小值，最小不低于 620
            int targetHeight = Math.Max(620, Math.Min(780, (int)(workArea.Height * 0.88)));
            this.ClientSize = new Size(targetWidth, targetHeight);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.None;
            this.MaximizeBox = true;
            this.MinimizeBox = true;
            this.BackColor = Color.White;
        }

        /// <summary>
        /// 初始化 WebView2 控件并挂载事件
        /// </summary>
        private void InitializeWebViewControl()
        {
            _webView.Dock = DockStyle.Fill;
            this.Controls.Add(_webView);
            this.Load += OnFormLoadAsync;
        }

        /// <summary>
        /// 窗体加载事件: 初始化 WebView2 环境并导航至 HTML 资源
        /// </summary>
        private async void OnFormLoadAsync(object? sender, EventArgs e)
        {
            try
            {
                if (this.IsDisposed || this.Disposing) return;

                // 设置 WebView2 缓存路径
                string userDataFolder = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "XingRen", "XingRenQuote",
                    "WebView2Data"
                );
                Directory.CreateDirectory(userDataFolder);

                // 创建 WebView2 运行时环境
                var webViewEnv = await CoreWebView2Environment.CreateAsync(null, userDataFolder);
                if (this.IsDisposed || this.Disposing) return;

                // 初始化 CoreWebView2 核心对象
                await _webView.EnsureCoreWebView2Async(webViewEnv);

                // 挂载前端交互消息监听
                if (_webView.CoreWebView2 != null)
                {
                    _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;
                }

                // 寻找目标 HTML 资源文件
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                string[] candidatePaths = new string[]
                {
                    Path.Combine(baseDir, "Resources", "component_group_builder.html"),
                    Path.Combine(baseDir, "..", "Resources", "component_group_builder.html"),
                    Path.Combine(baseDir, "publish", "Resources", "component_group_builder.html"),
                    Path.Combine(Directory.GetCurrentDirectory(), "Resources", "component_group_builder.html")
                };

                string htmlPath = string.Empty;
                foreach (string candidate in candidatePaths)
                {
                    if (File.Exists(candidate))
                    {
                        htmlPath = candidate;
                        break;
                    }
                }

                // 导航至 HTML 页面
                if (!string.IsNullOrEmpty(htmlPath) && File.Exists(htmlPath))
                {
                    _webView.Source = new Uri(htmlPath);
                }
                else
                {
                    MessageBox.Show($"未找到二次元件组规则管道界面资源文件: {htmlPath}", "警告", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"初始化 WebView2 控件失败: {ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 响应来自前端 Vue 3 发来的 JSON 交互指令
        /// </summary>
        private void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                // 获取消息文本
                string messageJson = "";
                try { messageJson = e.TryGetWebMessageAsString(); } catch { }
                if (string.IsNullOrEmpty(messageJson)) messageJson = e.WebMessageAsJson;
                if (string.IsNullOrEmpty(messageJson)) return;

                // 解析 JSON
                using var doc = JsonDocument.Parse(messageJson);
                var root = doc.RootElement;
                string action = root.TryGetProperty("action", out var actProp) ? actProp.GetString() ?? "" : "";

                switch (action)
                {
                    // 1. 获取当前最新配置
                    case "getConfig":
                        var currentCfg = _controller.LoadConfig();
                        PostWebMessageSafe(JsonSerializer.Serialize(new
                        {
                            action = "renderConfig",
                            config = currentCfg
                        }, JsonOptions));
                        break;

                    // 2. 保存用户配置
                    case "saveConfig":
                        if (root.TryGetProperty("config", out var cfgProp))
                        {
                            var saveObj = JsonSerializer.Deserialize<ComponentGroupConfig>(cfgProp.GetRawText(), JsonOptions);
                            bool ok = _controller.SaveConfig(saveObj!);
                            PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "saveResult",
                                success = ok,
                                message = ok ? "二次元件组规则管道已成功保存！" : "配置保存失败！"
                            }, JsonOptions));
                        }
                        break;

                    // 3. 恢复出厂默认配置
                    case "resetConfig":
                        var defaultCfg = _controller.ResetToDefault();
                        PostWebMessageSafe(JsonSerializer.Serialize(new
                        {
                            action = "renderConfig",
                            config = defaultCfg,
                            message = "已恢复出厂默认二次元件组规则库！"
                        }, JsonOptions));
                        break;

                    // 4. 从 Excel 中抓取当前选中箱柜的真实元件数据
                    case "loadActiveCabinet":
                        ComponentGroupConfig? activeCfg = null;
                        if (root.TryGetProperty("config", out var actCfgProp))
                        {
                            activeCfg = JsonSerializer.Deserialize<ComponentGroupConfig>(actCfgProp.GetRawText(), JsonOptions);
                        }
                        var cabComponents = _controller.GetActiveCabinetComponents(activeCfg!);
                        PostWebMessageSafe(JsonSerializer.Serialize(new
                        {
                            action = "activeCabinetLoaded",
                            components = cabComponents,
                            count = cabComponents.Count
                        }, JsonOptions));
                        break;

                    // 5. 实时沙盒测试规则管道
                    case "testPipeline":
                        ComponentGroupConfig? testCfg = null;
                        if (root.TryGetProperty("config", out var testCfgProp))
                        {
                            testCfg = JsonSerializer.Deserialize<ComponentGroupConfig>(testCfgProp.GetRawText(), JsonOptions);
                        }
                        List<EleComponentDto>? testComps = null;
                        if (root.TryGetProperty("components", out var testCompsProp))
                        {
                            testComps = JsonSerializer.Deserialize<List<EleComponentDto>>(testCompsProp.GetRawText(), JsonOptions);
                        }
                        var testRes = _controller.RunSandboxTest(testCfg!, testComps ?? new List<EleComponentDto>());
                        PostWebMessageSafe(JsonSerializer.Serialize(new
                        {
                            action = "pipelineTestResult",
                            result = testRes
                        }, JsonOptions));
                        break;

                    // 6. 执行 Excel 批量生成 (采用 Excel-DNA 异步宏调度，彻底释放 WinForms UI 线程)
                    case "executeBatch":
                        ComponentGroupConfig? execCfg = null;
                        // 尝试反序列化规则配置
                        if (root.TryGetProperty("config", out var execCfgProp))
                        {
                            // 解析配置对象
                            execCfg = JsonSerializer.Deserialize<ComponentGroupConfig>(execCfgProp.GetRawText(), JsonOptions);
                        }
                        // 默认仅处理当前活动箱柜
                        var batchScope = ComponentGroupBatchScope.ActiveCabinet;
                        // 优先读取三态作用域字符串 ("activeCabinet" / "currentSheet" / "allCategories")
                        if (root.TryGetProperty("scope", out var scopeStrProp))
                        {
                            string scopeStr = scopeStrProp.GetString() ?? "";
                            // 根据前端传入枚举名映射后端作用域
                            if (string.Equals(scopeStr, "currentSheet", StringComparison.OrdinalIgnoreCase))
                            {
                                batchScope = ComponentGroupBatchScope.CurrentSheet;
                            }
                            else if (string.Equals(scopeStr, "allCategories", StringComparison.OrdinalIgnoreCase))
                            {
                                batchScope = ComponentGroupBatchScope.AllCategories;
                            }
                            else
                            {
                                batchScope = ComponentGroupBatchScope.ActiveCabinet;
                            }
                        }
                        else if (root.TryGetProperty("activeCabinetOnly", out var scopeProp))
                        {
                            // 兼容旧版布尔作用域参数
                            batchScope = scopeProp.GetBoolean()
                                ? ComponentGroupBatchScope.ActiveCabinet
                                : ComponentGroupBatchScope.CurrentSheet;
                        }

                        // 使用 ExcelAsyncUtil.QueueAsMacro 在 Excel 纯净宏上下文中异步调度
                        ExcelAsyncUtil.QueueAsMacro(() =>
                        {
                            try
                            {
                                // 定义进度通知委托，向前端 WebView2 发送进度包
                                Action<int, string> onProgress = (percent, statusText) =>
                                {
                                    // 封装进度通知载荷
                                    var progressPayload = new
                                    {
                                        action = "updateProgress",
                                        percent = percent,
                                        statusText = statusText
                                    };
                                    // 线程安全回发前端
                                    PostWebMessageSafe(JsonSerializer.Serialize(progressPayload, JsonOptions));
                                };

                                // 调用控制器执行批量生成并注入进度委托
                                var batchRes = _controller.ExecuteBatch(execCfg!, batchScope, onProgress);

                                // 线程安全向前端回发最终完成结果
                                PostWebMessageSafe(JsonSerializer.Serialize(new
                                {
                                    action = "batchExecuteResult",
                                    result = batchRes
                                }, JsonOptions));
                            }
                            catch (Exception ex)
                            {
                                // 捕获未处理异常并安全通知前端
                                PostWebMessageSafe(JsonSerializer.Serialize(new
                                {
                                    action = "batchExecuteResult",
                                    result = new BatchGroupResultDto
                                    {
                                        Success = false,
                                        Message = $"异步调度执行发生异常: {ex.Message}"
                                    }
                                }, JsonOptions));
                            }
                        });
                        break;

                    // 8. 窗口平滑位移拖拽 (基于非模态物理增量，彻底杜绝 Win32 模态循环死锁导致 Excel 崩溃)
                    case "moveWindow":
                        int deltaX = root.TryGetProperty("deltaX", out var dxProp) ? dxProp.GetInt32() : 0;
                        int deltaY = root.TryGetProperty("deltaY", out var dyProp) ? dyProp.GetInt32() : 0;
                        if (deltaX != 0 || deltaY != 0)
                        {
                            SafeInvoke(() =>
                            {
                                // 直接更新窗体屏幕坐标，微秒级响应且绝不挂起 STA 消息泵
                                this.Location = new Point(this.Left + deltaX, this.Top + deltaY);
                            });
                        }
                        break;

                    // 8.1 窗体窗口拖拽 (旧版兼容兜底)
                    case "dragWindow":
                        SafeInvoke(() =>
                        {
                            ReleaseCapture();
                            SendMessage(this.Handle, WM_NCLBUTTONDOWN, (IntPtr)HTCAPTION, IntPtr.Zero);
                        });
                        break;

                    // 9. 最小化窗口（切换为可拖动 160x30px 迷你悬浮条）
                    case "minimize":
                        _miniHelper.EnterMiniMode();
                        break;

                    // 10. 最大化 / 还原窗口切换
                    case "toggleMaximize":
                        SafeInvoke(() =>
                        {
                            this.WindowState = this.WindowState == FormWindowState.Maximized
                                ? FormWindowState.Normal
                                : FormWindowState.Maximized;
                        });
                        break;

                    // 11. 关闭窗口
                    case "close":
                        SafeInvoke(() => this.Close());
                        break;
                }
            }
            catch (Exception ex)
            {
                PostWebMessageSafe(JsonSerializer.Serialize(new
                {
                    action = "error",
                    message = $"处理异常: {ex.Message}"
                }, JsonOptions));
            }
        }

        /// <summary>
        /// UI 线程安全执行辅助方法
        /// </summary>
        private void SafeInvoke(Action action)
        {
            if (this.IsDisposed || this.Disposing) return;
            if (this.InvokeRequired)
            {
                this.BeginInvoke(action);
            }
            else
            {
                action();
            }
        }

        /// <summary>
        /// 跨线程安全回发消息给前端 WebView2
        /// </summary>
        private void PostWebMessageSafe(string jsonMessage)
        {
            if (this.IsDisposed || this.Disposing) return;

            if (this.InvokeRequired)
            {
                this.BeginInvoke(new Action(() =>
                {
                    try
                    {
                        if (_webView?.CoreWebView2 != null)
                        {
                            _webView.CoreWebView2.PostWebMessageAsString(jsonMessage);
                        }
                    }
                    catch { }
                }));
            }
            else
            {
                try
                {
                    if (_webView?.CoreWebView2 != null)
                    {
                        _webView.CoreWebView2.PostWebMessageAsString(jsonMessage);
                    }
                }
                catch { }
            }
        }

        /// <summary>
        /// 窗体关闭时显式释放 WebView2 控件资源，杜绝进程残留与 Excel 退出阻塞
        /// </summary>
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            try
            {
                // 解绑 WebMessageReceived 事件防止悬空引用
                if (_webView?.CoreWebView2 != null)
                {
                    _webView.CoreWebView2.WebMessageReceived -= OnWebMessageReceived;
                }
                // 显式销毁 WebView2 控件释放底层 Chromium 句柄
                _webView?.Dispose();
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[ComponentGroupBuilderForm] OnFormClosing 释放异常: {ex.Message}");
            }
            base.OnFormClosing(e);
        }
    }
}
