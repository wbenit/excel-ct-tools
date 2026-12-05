using System;
using System.Drawing;
using System.IO;
using System.Text.Json;
using System.Windows.Forms;
using ExcelAddInDemo.Models;
using ExcelAddInDemo.Services;
using ExcelDna.Integration;
using ExcelWorksheet = Microsoft.Office.Interop.Excel.Worksheet;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace ExcelAddInDemo.Forms
{
    /// <summary>
    /// 基于 WebView2 + Vue 3 的「辅材壳体更新参数确认」紧凑无边框小窗 (420×390)
    /// 共用于「更新当前分类」与「更新所有分类」，确认后持久化参数并展示实时更新进度与报警汇总
    /// </summary>
    public class CabinetAuxQuickUpdateForm : Form
    {
        // WebView2 浏览器主控件
        private readonly WebView2 _webView;

        // 是否为“更新所有分类”模式 (false=更新当前分类，true=更新所有分类)
        private bool _allCategories;

        // 目标分类工作表名称 (更新当前分类模式有效)
        private string _targetSheetName;

        // JSON 序列化选项 (驼峰命名与大小写不敏感)
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true
        };

        /// <summary>
        /// 构造函数：初始化更新范围与无边框窗体属性
        /// </summary>
        /// <param name="allCategories">true=更新所有分类，false=更新当前分类</param>
        /// <param name="targetSheetName">当前目标分类表名称</param>
        public CabinetAuxQuickUpdateForm(bool allCategories, string targetSheetName)
        {
            // 记录更新范围与目标工作表名称
            _allCategories = allCategories;
            _targetSheetName = targetSheetName ?? string.Empty;

            // 实例化 WebView2 控件
            _webView = new WebView2();

            // 配置无边框置顶居中窗体外观
            InitializeFormProperties();

            // 挂载 WebView2 控件并注册加载事件
            InitializeWebViewControl();
        }

        /// <summary>
        /// 在窗口已打开状态下切换更新范围（当前分类 / 所有分类）并刷新前端显示
        /// </summary>
        /// <param name="allCategories">true=更新所有分类，false=更新当前分类</param>
        /// <param name="targetSheetName">目标分类表名称</param>
        public void SwitchScope(bool allCategories, string targetSheetName)
        {
            // 更新内部范围状态
            _allCategories = allCategories;
            _targetSheetName = targetSheetName ?? string.Empty;

            // 线程安全通知前端重置并同步最新范围与默认参数
            SafeInvoke(() =>
            {
                this.Text = _allCategories ? "更新所有分类 - 辅材壳体填写" : "更新当前分类 - 辅材壳体填写";
                PushInitData();
            });
        }

        /// <summary>
        /// 配置 420×390 无边框置顶居中窗体基本属性
        /// </summary>
        private void InitializeFormProperties()
        {
            // 设置窗口标题 --硬编码: 窗口标题--
            this.Text = _allCategories ? "更新所有分类 - 辅材壳体填写" : "更新当前分类 - 辅材壳体填写";

            // 设定紧凑参数确认小窗尺寸 420x460（容纳新增两项全局复选框） --硬编码: 确认小窗尺寸 420x460--
            this.ClientSize = new Size(420, 460);
            this.MinimumSize = new Size(400, 420); // --硬编码: 最小尺寸 400x420--

            // 屏幕中央弹出，依托 Owner 浮于 Excel 之上；不设强制 TopMost，避免遮挡从本窗打开的「二次图绑定」等大工作台窗口
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.None;
            this.TopMost = false;

            // 不在任务栏独立占位并禁用原生最大/最小化按钮
            this.ShowInTaskbar = false;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.BackColor = Color.White;
        }

        /// <summary>
        /// 初始化 WebView2 控件并绑定加载事件
        /// </summary>
        private void InitializeWebViewControl()
        {
            // 控件铺满整个宿主窗体
            _webView.Dock = DockStyle.Fill;
            this.Controls.Add(_webView);

            // 订阅窗体加载异步事件
            this.Load += OnFormLoadAsync;
        }

        /// <summary>
        /// 窗体异步加载事件：初始化 WebView2 并导航至 cabinet_aux_quick_update.html
        /// </summary>
        private async void OnFormLoadAsync(object? sender, EventArgs e)
        {
            try
            {
                // 指定本地 AppData 下的 WebView2 专用缓存目录
                // 获取统一归口的本机 WebView2 缓存目录 (%LOCALAPPDATA%\XingRen\XR成套报价)
                string userDataFolder = Tool.GetWebView2UserDataFolder();

                // 创建 WebView2 运行环境并确保内核就绪
                var webViewEnv = await CoreWebView2Environment.CreateAsync(null, userDataFolder);
                if (this.IsDisposed || this.Disposing) return;
                await _webView.EnsureCoreWebView2Async(webViewEnv);

                // 禁用浏览器默认右键菜单与底部状态栏
                _webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = false;
                _webView.CoreWebView2.Settings.IsStatusBarEnabled = false;

                // 注册前后端 IPC 消息监听
                _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;

                // 检索本地 Resources 物理资源路径
                string htmlPath = ResolveHtmlResourcePath("cabinet_aux_quick_update.html");
                if (!string.IsNullOrEmpty(htmlPath) && File.Exists(htmlPath))
                {
                    // 映射虚拟主机域名确保离线 ./lib 资源安全加载
                    string resDir = Path.GetDirectoryName(htmlPath)!;
                    _webView.CoreWebView2.SetVirtualHostNameToFolderMapping(
                        "appassets.local",
                        resDir,
                        CoreWebView2HostResourceAccessKind.Allow);

                    // 附加时间戳参数避免浏览器缓存旧页面
                    string navUrl = $"https://appassets.local/cabinet_aux_quick_update.html?_t={DateTime.UtcNow.Ticks}";
                    _webView.Source = new Uri(navUrl);
                }
                else
                {
                    // 资源文件缺失时直接弹窗报错提示
                    MessageBox.Show($"未找到参数确认界面资源文件: cabinet_aux_quick_update.html", "警告", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                // 初始化异常记录日志并弹窗提示
                LogHelper.WriteLog($"[CabinetAuxQuickUpdateForm] WebView2 初始化异常: {ex.Message}");
                MessageBox.Show($"初始化确认窗口发生异常: {ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 定位 Resources 目录下的指定 HTML 文件路径
        /// </summary>
        /// <param name="fileName">HTML 文件名</param>
        /// <returns>存在的文件绝对路径或空字符串</returns>
        private static string ResolveHtmlResourcePath(string fileName)
        {
            // 按运行目录与发布目录候选顺序检索
            string appDir = Tool.GetAppDirectory();
            string baseDir = AppDomain.CurrentDomain.BaseDirectory;
            string[] candidates = new[]
            {
                Path.Combine(appDir, "Resources", fileName),
                Path.Combine(baseDir, "Resources", fileName),
                Path.Combine(baseDir, "..", "Resources", fileName),
                Path.Combine(baseDir, "publish", "Resources", fileName),
                Path.Combine(System.Windows.Forms.Application.StartupPath, "Resources", fileName)
            };

            // 返回首个物理存在的资源文件路径
            foreach (string candidate in candidates)
            {
                if (File.Exists(candidate)) return candidate;
            }
            return string.Empty;
        }

        /// <summary>
        /// 向前端推送当前范围与已保存的三项核心参数
        /// </summary>
        private void PushInitData()
        {
            // 读取当前持久化定额规则
            var rules = ExcelServices.LoadQuotationRules();
            string payload = JsonSerializer.Serialize(new
            {
                action = "initData",
                allCategories = _allCategories,
                sheetName = _targetSheetName,
                elementMarkupRatio = rules.General.ElementMarkupRatio,
                copperPricePerKg = rules.General.CopperPricePerKg,
                pz30Priority = rules.Pz30Rules.Pz30Priority,
                // 同步「导线直接到辅材」与「铜排合并」开关初始状态
                wireDirectToAux = rules.General.WireDirectToAux,
                mergeCopperBusbar = rules.General.MergeCopperBusbar
            }, JsonOptions);
            PostWebMessageSafe(payload);
        }

        /// <summary>
        /// 处理前端 Vue 3 发来的 IPC 交互指令
        /// </summary>
        private void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                // 提取消息字符串内容
                string jsonString = string.Empty;
                try { jsonString = e.TryGetWebMessageAsString(); } catch { }
                if (string.IsNullOrEmpty(jsonString))
                {
                    try { jsonString = e.WebMessageAsJson; } catch { }
                }
                if (string.IsNullOrEmpty(jsonString)) return;

                // 解析 JSON 动作名称
                using var doc = JsonDocument.Parse(jsonString);
                var root = doc.RootElement;
                if (!root.TryGetProperty("action", out var actionElem)) return;
                string action = actionElem.GetString() ?? string.Empty;

                // 1. 响应标题栏无边框平滑拖拽
                if (action == "moveWindow")
                {
                    int deltaX = root.TryGetProperty("deltaX", out var dxProp) ? dxProp.GetInt32() : 0;
                    int deltaY = root.TryGetProperty("deltaY", out var dyProp) ? dyProp.GetInt32() : 0;
                    if (deltaX != 0 || deltaY != 0)
                    {
                        SafeInvoke(() => this.Location = new System.Drawing.Point(this.Left + deltaX, this.Top + deltaY));
                    }
                }
                // 2. 响应关闭窗口 (BeginInvoke 异步关闭防 Chromium IPC 死锁)
                else if (action == "close")
                {
                    this.BeginInvoke(new Action(() => this.Close()));
                }
                // 3. 响应前端就绪获取初始参数
                else if (action == "getInitData")
                {
                    PushInitData();
                }
                // 4. 响应异步拉取实时大盘铜价
                else if (action == "getMarketPrice")
                {
                    System.Threading.Tasks.Task.Run(async () =>
                    {
                        try
                        {
                            // 强制拉取上期所主力铜价行情
                            var result = await MarketPriceService.FetchMarketPricesAsync(forceRefresh: true);
                            double copperPricePerKg = Math.Round(result.CopperPrice / 1000.0, 1);
                            PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "marketPriceResponse",
                                success = result.Success,
                                copperPricePerKg = copperPricePerKg,
                                copperPricePerTon = result.CopperPrice,
                                message = $"已刷新大盘铜价: {copperPricePerKg:0.0} 元/KG ({result.CopperPrice:N0} 元/吨)"
                            }, JsonOptions));
                        }
                        catch (Exception exMarket)
                        {
                            // 记录日志并反馈失败原因
                            LogHelper.WriteLog($"[CabinetAuxQuickUpdateForm] 拉取铜价异常: {exMarket.Message}");
                            PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "marketPriceResponse",
                                success = false,
                                message = $"获取大盘铜价失败: {exMarket.Message}"
                            }, JsonOptions));
                        }
                    });
                }
                // 5. 响应打开独立「二次图纸对齐/绑定」工作台
                else if (action == "openSecondaryBinding")
                {
                    // 在 Excel 宏队列打开独立的二次图绑定工作台
                    ExcelAsyncUtil.QueueAsMacro(() => ExcelServices.ShowSecondaryBindingDialog());
                }
                // 6. 响应确认更新：保存三项参数 -> 在小窗内实时展示进度 -> 回传汇总与报警统计
                else if (action == "confirmUpdate")
                {
                    // 提取前端表单提交的更新范围与三项核心参数
                    bool reqAll = root.TryGetProperty("allCategories", out var allProp) ? allProp.GetBoolean() : _allCategories;
                    string reqSheet = root.TryGetProperty("sheetName", out var snProp) ? (snProp.GetString() ?? _targetSheetName) : _targetSheetName;
                    double ratio = root.TryGetProperty("elementMarkupRatio", out var rProp) ? rProp.GetDouble() : 1.0;
                    double copperPrice = root.TryGetProperty("copperPricePerKg", out var cProp) ? cProp.GetDouble() : 76.0;
                    bool pz30 = root.TryGetProperty("pz30Priority", out var pProp) && pProp.GetBoolean();
                    // 提取「导线直接到辅材」与「铜排合并」开关参数
                    bool wireDirectToAux = root.TryGetProperty("wireDirectToAux", out var wProp) && wProp.GetBoolean();
                    bool mergeCopperBusbar = root.TryGetProperty("mergeCopperBusbar", out var mProp) && mProp.GetBoolean();

                    // 先保存更新全部核心参数至磁盘配置 (暂不触发伴随小窗重复重算，待批量更新完毕后统一通知)
                    var rules = ExcelServices.LoadQuotationRules();
                    rules.General.ElementMarkupRatio = ratio;
                    rules.General.CopperPricePerKg = copperPrice;
                    rules.Pz30Rules.Pz30Priority = pz30;
                    // 持久化「导线直接到辅材」与「铜排合并」全局开关
                    rules.General.WireDirectToAux = wireDirectToAux;
                    rules.General.MergeCopperBusbar = mergeCopperBusbar;
                    ExcelServices.SaveQuotationRules(rules, notifyQuickPanel: false);

                    // 调度 Excel 异步宏队列安全执行批量更新并推送实时进度
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try
                        {
                            // 定义进度推送回调
                            Action<int, string> onProgress = (percent, msgText) =>
                            {
                                SafeInvoke(() => PostWebMessageSafe(JsonSerializer.Serialize(new
                                {
                                    action = "updateProgress",
                                    percent = percent,
                                    message = msgText
                                }, JsonOptions)));
                            };

                            CabinetAuxBatchUpdateReport report;
                            if (reqAll)
                            {
                                // 执行全工作簿所有分类表批量更新
                                report = ExcelServices.UpdateAllCategoriesAuxAndShellWithReport(rules, onProgress);
                            }
                            else
                            {
                                // 定位目标分类工作表 (不合规直接返回错误，不做替代兜底)
                                var app = ExcelDnaSafeAccessor.GetApplication();
                                ExcelWorksheet? ws = app?.ActiveWorkbook?.Worksheets[reqSheet] as ExcelWorksheet;
                                if (ws == null)
                                {
                                    report = new CabinetAuxBatchUpdateReport
                                    {
                                        Success = false,
                                        Message = $"未找到目标分类工作表【{reqSheet}】，无法执行更新！"
                                    };
                                }
                                else
                                {
                                    // 执行当前分类表批量更新
                                    report = ExcelServices.UpdateCurrentCategoryAuxAndShellWithReport(ws, rules, onProgress);
                                }
                            }

                            // 回传完成汇总报告给小窗前端渲染
                            SafeInvoke(() => PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "updateCompleted",
                                report = report
                            }, JsonOptions)));

                            // 若 360×700 当前箱柜小窗处于打开状态，通知其同步最新规则并重算刷新
                            if (ExcelServices.IsCabinetAuxQuickPanelVisible)
                            {
                                SafeInvoke(() => ExcelServices.NotifyCabinetAuxRulesChanged());
                            }
                        }
                        catch (Exception exExec)
                        {
                            // 记录日志并向前端反馈异常详情
                            LogHelper.WriteLog($"[CabinetAuxQuickUpdateForm] 批量更新异常: {exExec.Message}");
                            SafeInvoke(() => PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "updateCompleted",
                                report = new CabinetAuxBatchUpdateReport
                                {
                                    Success = false,
                                    Message = $"执行更新时发生异常：{exExec.Message}"
                                }
                            }, JsonOptions)));
                        }
                    });
                }
            }
            catch (Exception ex)
            {
                // 记录消息解析异常
                LogHelper.WriteLog($"[CabinetAuxQuickUpdateForm] 处理前端消息异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 线程安全跨线程调度 UI 动作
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
        /// 线程安全向前端 WebView2 发送 JSON 报文
        /// </summary>
        private void PostWebMessageSafe(string json)
        {
            SafeInvoke(() =>
            {
                try
                {
                    if (_webView?.CoreWebView2 != null)
                    {
                        _webView.CoreWebView2.PostWebMessageAsString(json);
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"[CabinetAuxQuickUpdateForm] PostWebMessageSafe 异常: {ex.Message}");
                }
            });
        }

        /// <summary>
        /// 窗体关闭中：仅解绑 WebMessageReceived，避免同步 Dispose 引起 Chromium 死锁
        /// </summary>
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            try
            {
                // 解绑前端消息事件
                if (_webView?.CoreWebView2 != null)
                {
                    _webView.CoreWebView2.WebMessageReceived -= OnWebMessageReceived;
                }
            }
            catch { }
            base.OnFormClosing(e);
        }

        /// <summary>
        /// 窗体完全关闭后：安全释放 WebView2 控件资源
        /// </summary>
        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            try
            {
                // 窗体脱离屏幕视口后释放 WebView2
                _webView?.Dispose();
            }
            catch { }
            base.OnFormClosed(e);
        }
    }
}
