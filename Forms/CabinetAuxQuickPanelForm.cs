using System;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Windows.Forms;
using ExcelAddInDemo.Controllers;
using ExcelAddInDemo.Models;
using ExcelAddInDemo.Services;
using ExcelDna.Integration;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace ExcelAddInDemo.Forms
{
    /// <summary>
    /// 基于 WebView2 + Vue 3 的「当前箱柜填写」伴随式瀑布流小窗 (360×700)
    /// 始终置顶贴靠右侧，支持鼠标切换选区/切表/改格联动防抖刷新，并展示全量计算结果
    /// </summary>
    public class CabinetAuxQuickPanelForm : Form
    {
        // 引入 Win32 接口用于将键盘输入焦点归还 Excel 主程序窗口
        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        // 窗体与防抖常量定义 --硬编码: 当前箱柜填写小窗尺寸 360x700 及防抖延迟 220ms--
        private const int DefaultWindowWidth = 360;
        private const int DefaultWindowHeight = 700;
        private const int MinWindowWidth = 340;
        private const int MinWindowHeight = 480;
        private const int SelectionDebounceMs = 220;

        // WebView2 主控件与辅材壳体业务控制器
        private readonly WebView2 _webView;
        private readonly CabinetAuxCalcController _controller;

        // 通用迷你悬浮条辅助器 (支持 160x30px 最小化折叠与自由拖放)
        private readonly MiniWindowHelper _miniHelper;

        // Excel 选区与编辑联动防抖定时器
        private readonly System.Windows.Forms.Timer _debounceTimer;

        // 选区去重缓存与自写入互斥标志
        private string _lastSheetName = string.Empty;
        private string _lastDetName = string.Empty;
        private bool _pendingForceRefresh = false;
        private bool _isWritingSelf = false;
        private bool _isClosingOrDisposed = false;

        // 单柜分析结果缓存（供“写入当前箱柜”直接复用，避免重复计算）
        private string _cachedWorkbookName = string.Empty;
        private string _cachedSheetName = string.Empty;
        private string _cachedDetName = string.Empty;
        private CabinetScanData? _cachedScanData = null;
        private CabinetCalcResult? _cachedResult = null;

        // JSON 序列化选项 (驼峰命名与大小写不敏感)
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true
        };

        /// <summary>
        /// 构造函数：初始化控制器、WebView2、迷你折叠器及防抖定时器
        /// </summary>
        public CabinetAuxQuickPanelForm()
        {
            // 实例化业务控制器与 WebView2 控件
            _controller = new CabinetAuxCalcController();
            _webView = new WebView2();

            // 配置 360x700 无边框右侧置顶外观
            InitializeFormProperties();

            // 初始化并挂载 WebView2 控件
            InitializeWebViewControl();

            // 绑定通用 160x30px 迷你悬浮条辅助器
            _miniHelper = new MiniWindowHelper(this, _webView);

            // 初始化选区联动防抖定时器
            _debounceTimer = new System.Windows.Forms.Timer { Interval = SelectionDebounceMs };
            _debounceTimer.Tick += OnDebounceTimerTick;
        }

        /// <summary>
        /// 配置 360×700 伴随式无边框置顶窗体外观与右侧默认停靠坐标
        /// </summary>
        private void InitializeFormProperties()
        {
            // 设置窗体标题 --硬编码: 窗口标题--
            this.Text = "当前箱柜填写";

            // 设定默认尺寸与最小尺寸限制
            this.ClientSize = new Size(DefaultWindowWidth, DefaultWindowHeight);
            this.MinimumSize = new Size(MinWindowWidth, MinWindowHeight);

            // 设为无边框且始终置顶，避免在 Excel 中切换选区时被遮挡
            this.FormBorderStyle = FormBorderStyle.None;
            this.Padding = new Padding(0);
            this.BackColor = Color.White;
            this.TopMost = true;
            this.ShowInTaskbar = false;
            this.MaximizeBox = false;
            this.MinimizeBox = false;

            // 默认贴靠主屏幕最右侧垂直居中停靠
            this.StartPosition = FormStartPosition.Manual;
            var workArea = Screen.PrimaryScreen?.WorkingArea ?? new Rectangle(0, 0, 1920, 1080);
            int posX = Math.Max(0, workArea.Right - DefaultWindowWidth - 10);
            int posY = Math.Max(20, workArea.Top + (workArea.Height - DefaultWindowHeight) / 2);
            this.Location = new Point(posX, posY);
        }

        /// <summary>
        /// 挂载 WebView2 控件并注册加载事件
        /// </summary>
        private void InitializeWebViewControl()
        {
            // 控件充满窗体并监听 Load 事件
            _webView.Dock = DockStyle.Fill;
            this.Controls.Add(_webView);
            this.Load += OnFormLoadAsync;
        }

        /// <summary>
        /// 窗体加载异步事件：初始化 WebView2 环境并导航至 cabinet_aux_quick_panel.html
        /// </summary>
        private async void OnFormLoadAsync(object? sender, EventArgs e)
        {
            try
            {
                // 指定本地 AppData 下的 WebView2 专用缓存目录
                // 获取统一归口的本机 WebView2 缓存目录 (%LOCALAPPDATA%\XingRen\XR成套报价)
                string userDataFolder = Tool.GetWebView2UserDataFolder();

                // 创建 WebView2 运行环境并等待核心初始化完成
                var webViewEnv = await CoreWebView2Environment.CreateAsync(null, userDataFolder);
                if (this.IsDisposed || this.Disposing) return;
                await _webView.EnsureCoreWebView2Async(webViewEnv);

                // 禁用浏览器默认右键菜单与底部状态栏
                _webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = false;
                _webView.CoreWebView2.Settings.IsStatusBarEnabled = false;

                // 注册 Web 消息接收监听
                _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;

                // 定位 HTML 资源物理路径并建立虚拟主机安全映射
                string htmlPath = ResolveHtmlResourcePath("cabinet_aux_quick_panel.html");
                if (!string.IsNullOrEmpty(htmlPath) && File.Exists(htmlPath))
                {
                    string resDir = Path.GetDirectoryName(htmlPath)!;
                    _webView.CoreWebView2.SetVirtualHostNameToFolderMapping(
                        "appassets.local",
                        resDir,
                        CoreWebView2HostResourceAccessKind.Allow);

                    // 附加时间戳规避旧版 HTML 缓存
                    string navUrl = $"https://appassets.local/cabinet_aux_quick_panel.html?_t={DateTime.UtcNow.Ticks}";
                    _webView.Source = new Uri(navUrl);
                }
                else
                {
                    MessageBox.Show("未找到当前箱柜填写界面资源文件: cabinet_aux_quick_panel.html", "警告", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[CabinetAuxQuickPanelForm] 初始化 WebView2 异常: {ex.Message}");
                MessageBox.Show($"初始化当前箱柜填写窗口异常: {ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 定位 Resources 目录下的指定 HTML 文件路径
        /// </summary>
        private static string ResolveHtmlResourcePath(string fileName)
        {
            // 按运行目录与发布目录候选顺序探测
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

            // 返回首个存在的物理文件
            foreach (string candidate in candidates)
            {
                if (File.Exists(candidate)) return candidate;
            }
            return string.Empty;
        }

        /// <summary>
        /// 外部调用：响应 Excel 选区移动（同箱柜内去重不重复重算）
        /// </summary>
        public void OnExcelSelectionChanged(string sheetName, int row)
        {
            // 自身写入或关闭期间跳过
            if (_isClosingOrDisposed || this.IsDisposed || _isWritingSelf) return;
            ScheduleSelectionRefresh(forceRefresh: false);
        }

        /// <summary>
        /// 外部调用：响应 Excel 切换工作表
        /// </summary>
        public void OnExcelSheetActivated(string sheetName)
        {
            // 切换工作表后走防抖识别，跨表时自动重算
            if (_isClosingOrDisposed || this.IsDisposed || _isWritingSelf) return;
            ScheduleSelectionRefresh(forceRefresh: false);
        }

        /// <summary>
        /// 外部调用：响应 Excel 单元格编辑变动（当前表编辑后强制防抖重算）
        /// </summary>
        public void OnExcelSheetCellChanged(string sheetName, int row)
        {
            // 自身执行写入期间屏蔽二次触发；人工修改后立即失效缓存并强制重算
            if (_isClosingOrDisposed || this.IsDisposed || _isWritingSelf) return;
            ClearAnalysisCache();
            ScheduleSelectionRefresh(forceRefresh: true);
        }

        /// <summary>
        /// 外部调用：当「设置」大界面或更新确认小窗保存规则后，热同步参数并强制重算当前箱柜
        /// </summary>
        public void NotifyRulesExternallyUpdated()
        {
            if (_isClosingOrDisposed || this.IsDisposed) return;

            // 先失效旧缓存并把最新快捷参数同步给前端，再触发强制重算
            SafeInvoke(() =>
            {
                ClearAnalysisCache();
                PushQuickParamsSnapshot();
                ScheduleSelectionRefresh(forceRefresh: true);
            });
        }

        /// <summary>
        /// 清空当前单柜分析缓存，确保后续写入不会使用过期结果
        /// </summary>
        private void ClearAnalysisCache()
        {
            // 重置缓存上下文与计算对象引用
            _cachedWorkbookName = string.Empty;
            _cachedSheetName = string.Empty;
            _cachedDetName = string.Empty;
            _cachedScanData = null;
            _cachedResult = null;
        }

        /// <summary>
        /// 合并并重启选区联动防抖定时器
        /// </summary>
        private void ScheduleSelectionRefresh(bool forceRefresh)
        {
            SafeInvoke(() =>
            {
                if (_isClosingOrDisposed || this.IsDisposed) return;
                _pendingForceRefresh |= forceRefresh;
                _debounceTimer.Stop();
                _debounceTimer.Start();
            });
        }

        /// <summary>
        /// 防抖定时器到期回调：派发异步宏队列解析当前选区箱柜并重算
        /// </summary>
        private void OnDebounceTimerTick(object? sender, EventArgs e)
        {
            // 停止定时器并消费本次强制标志
            _debounceTimer.Stop();
            bool force = _pendingForceRefresh;
            _pendingForceRefresh = false;

            if (_isClosingOrDisposed || this.IsDisposed) return;

            // 调度至 Excel 纯净宏线程读取 COM 选区并执行单柜分析
            ExcelAsyncUtil.QueueAsMacro(() => ExecuteResolveAndAnalyze(force));
        }

        /// <summary>
        /// 在 Excel 宏线程中解析当前选中箱柜并执行完整计算推导
        /// </summary>
        /// <param name="force">是否强制重算（即使仍在同一箱柜内）</param>
        private void ExecuteResolveAndAnalyze(bool force)
        {
            if (_isClosingOrDisposed || this.IsDisposed) return;

            try
            {
                // 1. 解析当前 Excel 鼠标位置对应的箱柜上下文（支持汇总行与明细区，空白处不兜底）
                var ctx = ExcelServices.ResolveActiveSelectionCabinetContext();
                if (!ctx.HasActiveCabinet)
                {
                    // 清空缓存并向前端推送友好空状态提示
                    _lastSheetName = string.Empty;
                    _lastDetName = string.Empty;
                    ClearAnalysisCache();
                    PostWebMessageSafe(JsonSerializer.Serialize(new
                    {
                        action = "selectionState",
                        context = ctx,
                        quickParams = BuildQuickParamsObject(ExcelServices.LoadQuotationRules())
                    }, JsonOptions));
                    return;
                }

                // 2. 若未要求强制重算且仍在同一个箱柜内移动选区，则去重跳过重算
                if (!force &&
                    string.Equals(ctx.SheetName, _lastSheetName, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(ctx.DetName, _lastDetName, StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }

                // 3. 更新当前命中箱柜缓存并通知前端进入轻量分析状态
                _lastSheetName = ctx.SheetName;
                _lastDetName = ctx.DetName;
                PostWebMessageSafe(JsonSerializer.Serialize(new
                {
                    action = "analyzing",
                    context = ctx
                }, JsonOptions));

                // 4. 加载最新规则并执行单柜全量计算推导（同时保留扫描数据供写入复用）
                var rules = ExcelServices.LoadQuotationRules();
                var result = _controller.AnalyzeSingleCabinetWithScanData(ctx.SheetName, ctx.DetName, rules, out var scanData);

                // 写入或清空分析缓存（绑定当前工作簿、工作表与 DetName）
                string activeWbName = string.Empty;
                try { activeWbName = ExcelDnaSafeAccessor.GetApplication()?.ActiveWorkbook?.Name ?? string.Empty; } catch { }
                if (result != null && scanData != null)
                {
                    // 缓存本次扫描与推导结果
                    _cachedWorkbookName = activeWbName;
                    _cachedSheetName = ctx.SheetName;
                    _cachedDetName = ctx.DetName;
                    _cachedScanData = scanData;
                    _cachedResult = result;
                }
                else
                {
                    // 分析失败时清空缓存
                    ClearAnalysisCache();
                }

                // 5. 将上下文、全量计算结果与快捷参数一并推送前端瀑布流渲染
                PostWebMessageSafe(JsonSerializer.Serialize(new
                {
                    action = "cabinetAnalysisResult",
                    success = result != null,
                    context = ctx,
                    result = result,
                    quickParams = BuildQuickParamsObject(rules)
                }, JsonOptions));
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[CabinetAuxQuickPanelForm] 解析与分析当前箱柜异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 构造前端快捷参数条所需的精简规则对象
        /// </summary>
        private static object BuildQuickParamsObject(QuotationRules rules)
        {
            return new
            {
                elementMarkupRatio = rules.General.ElementMarkupRatio,
                copperPricePerKg = rules.General.CopperPricePerKg,
                pz30Priority = rules.Pz30Rules.Pz30Priority,
                // 同步「导线直接到辅材」全局开关
                wireDirectToAux = rules.General.WireDirectToAux,
                // 同步「铜排合并」全局开关
                mergeCopperBusbar = rules.General.MergeCopperBusbar
            };
        }

        /// <summary>
        /// 单独向前端推送最新快捷参数快照（供外部规则变更热同步）
        /// </summary>
        private void PushQuickParamsSnapshot()
        {
            var rules = ExcelServices.LoadQuotationRules();
            PostWebMessageSafe(JsonSerializer.Serialize(new
            {
                action = "quickParamsSynced",
                quickParams = BuildQuickParamsObject(rules)
            }, JsonOptions));
        }

        /// <summary>
        /// 处理来自前端 Vue 3 的 IPC 请求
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
                var root = doc.RootElement;
                if (!root.TryGetProperty("action", out var actionElem)) return;
                string action = actionElem.GetString() ?? string.Empty;

                // 1. 标题栏平滑拖拽位移
                if (action == "moveWindow")
                {
                    int deltaX = root.TryGetProperty("deltaX", out var dxProp) ? dxProp.GetInt32() : 0;
                    int deltaY = root.TryGetProperty("deltaY", out var dyProp) ? dyProp.GetInt32() : 0;
                    if (deltaX != 0 || deltaY != 0)
                    {
                        SafeInvoke(() => this.Location = new Point(this.Left + deltaX, this.Top + deltaY));
                    }
                }
                // 2. 最小化为 160x30px 迷你悬浮条
                else if (action == "minimize")
                {
                    _miniHelper.EnterMiniMode();
                }
                // 3. 异步安全关闭窗口
                else if (action == "close")
                {
                    this.BeginInvoke(new Action(() => this.Close()));
                }
                // 4. 前端初始化就绪或手动点击刷新当前箱柜
                else if (action == "ready" || action == "refreshCurrent")
                {
                    PushQuickParamsSnapshot();
                    ExcelAsyncUtil.QueueAsMacro(() => ExecuteResolveAndAnalyze(force: true));
                }
                // 5. 快捷参数条修改后自动保存并重算当前箱柜
                else if (action == "saveQuickParams")
                {
                    double ratio = root.TryGetProperty("elementMarkupRatio", out var rProp) ? rProp.GetDouble() : 1.0;
                    double copperPrice = root.TryGetProperty("copperPricePerKg", out var cProp) ? cProp.GetDouble() : 76.0;
                    bool pz30 = root.TryGetProperty("pz30Priority", out var pProp) && pProp.GetBoolean();
                    // 读取「导线直接到辅材」复选框状态
                    bool wireDirectToAux = root.TryGetProperty("wireDirectToAux", out var wProp) && wProp.GetBoolean();
                    // 读取「铜排合并」复选框状态
                    bool mergeCopperBusbar = root.TryGetProperty("mergeCopperBusbar", out var mProp) && mProp.GetBoolean();

                    // 保存至持久化配置（跳过自我通知避免重入，随后直接强制重算）
                    var rules = ExcelServices.LoadQuotationRules();
                    rules.General.ElementMarkupRatio = ratio;
                    rules.General.CopperPricePerKg = copperPrice;
                    rules.Pz30Rules.Pz30Priority = pz30;
                    // 写入两个全局开关并持久化
                    rules.General.WireDirectToAux = wireDirectToAux;
                    rules.General.MergeCopperBusbar = mergeCopperBusbar;
                    ExcelServices.SaveQuotationRules(rules, notifyQuickPanel: false);
                    // 参数已变更，先失效旧分析缓存
                    ClearAnalysisCache();

                    PostWebMessageSafe(JsonSerializer.Serialize(new
                    {
                        action = "quickParamsSaved",
                        success = true
                    }, JsonOptions));

                    ExcelAsyncUtil.QueueAsMacro(() => ExecuteResolveAndAnalyze(force: true));
                }
                // 6. 拉取当日大盘铜价行情
                else if (action == "getMarketPrice")
                {
                    System.Threading.Tasks.Task.Run(async () =>
                    {
                        try
                        {
                            var result = await MarketPriceService.FetchMarketPricesAsync(forceRefresh: true);
                            double copperPricePerKg = Math.Round(result.CopperPrice / 1000.0, 1);
                            PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "marketPriceResponse",
                                success = result.Success,
                                copperPricePerKg = copperPricePerKg,
                                message = $"已刷新大盘铜价: {copperPricePerKg:0.0} 元/KG"
                            }, JsonOptions));
                        }
                        catch (Exception exMarket)
                        {
                            LogHelper.WriteLog($"[CabinetAuxQuickPanelForm] 拉取铜价异常: {exMarket.Message}");
                            PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "marketPriceResponse",
                                success = false,
                                message = $"获取大盘铜价失败: {exMarket.Message}"
                            }, JsonOptions));
                        }
                    });
                }
                // 7. 一键写入当前箱柜并自动重新分析刷新预览
                else if (action == "writeCurrentCabinet")
                {
                    string sheetName = root.TryGetProperty("sheetName", out var snProp) ? (snProp.GetString() ?? _lastSheetName) : _lastSheetName;
                    string detName = root.TryGetProperty("detName", out var dnProp) ? (dnProp.GetString() ?? _lastDetName) : _lastDetName;

                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        // 标记自写入期间屏蔽 OnSheetChange 引起的冗余重算
                        _isWritingSelf = true;
                        try
                        {
                            // 加载规则并校验当前是否命中可复用的分析缓存
                            var rules = ExcelServices.LoadQuotationRules();
                            string activeWbName = string.Empty;
                            try { activeWbName = ExcelDnaSafeAccessor.GetApplication()?.ActiveWorkbook?.Name ?? string.Empty; } catch { }
                            bool canReuseCache = _cachedScanData != null &&
                                                 _cachedResult != null &&
                                                 string.Equals(_cachedWorkbookName, activeWbName, StringComparison.OrdinalIgnoreCase) &&
                                                 string.Equals(_cachedSheetName, sheetName, StringComparison.OrdinalIgnoreCase) &&
                                                 string.Equals(_cachedDetName, detName, StringComparison.OrdinalIgnoreCase);

                            // 命中缓存时直接复用扫描与计算结果，否则回退正常重算写入
                            var res = canReuseCache
                                ? _controller.WriteSingleCabinet(sheetName, detName, rules, _cachedScanData, _cachedResult)
                                : _controller.WriteSingleCabinet(sheetName, detName, rules);

                            PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "writeResult",
                                success = res.Success,
                                cabinetName = res.CabinetName,
                                message = res.Message
                            }, JsonOptions));

                            // 写入成功后清空行号缓存（防止增删行导致旧行号失效），且不再重复执行全量分析
                            if (res.Success)
                            {
                                ClearAnalysisCache();
                            }
                        }
                        catch (Exception exWrite)
                        {
                            LogHelper.WriteLog($"[CabinetAuxQuickPanelForm] 写入当前箱柜异常: {exWrite.Message}");
                            PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "writeResult",
                                success = false,
                                message = $"写入失败: {exWrite.Message}"
                            }, JsonOptions));
                        }
                        finally
                        {
                            _isWritingSelf = false;
                        }
                    });
                }
                // 8. 点击报警项精准定位 Excel 对应行与列
                else if (action == "locateWarningCell")
                {
                    string sheetName = root.TryGetProperty("sheetName", out var snProp) ? (snProp.GetString() ?? _lastSheetName) : _lastSheetName;
                    string detName = root.TryGetProperty("detName", out var dnProp) ? (dnProp.GetString() ?? _lastDetName) : _lastDetName;
                    int targetRow = root.TryGetProperty("targetRow", out var trProp) ? trProp.GetInt32() : 0;
                    string targetCol = root.TryGetProperty("targetCol", out var tcProp) ? (tcProp.GetString() ?? "W") : "W";

                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        ExcelServices.LocateCabinetDetail(sheetName, detName, targetRow, targetCol);
                        ActivateExcelWindow();
                    });
                }
                // 9. 点击「设置」快捷入口打开原智能辅材与壳体计算大界面
                else if (action == "openSettings")
                {
                    SafeInvoke(() => ExcelServices.ShowCabinetAuxCalcDialog());
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[CabinetAuxQuickPanelForm] 处理前端消息异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 将 Windows 输入焦点交还给 Excel 主程序窗口
        /// </summary>
        private static void ActivateExcelWindow()
        {
            try
            {
                IntPtr excelHwnd = ExcelDnaSafeAccessor.GetWindowHandle();
                if (excelHwnd != IntPtr.Zero)
                {
                    SetForegroundWindow(excelHwnd);
                }
            }
            catch { }
        }

        /// <summary>
        /// 线程安全跨线程调度 UI 操作
        /// </summary>
        private void SafeInvoke(Action action)
        {
            if (_isClosingOrDisposed || this.IsDisposed || this.Disposing) return;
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
        /// 线程安全向前端 WebView2 投递 JSON 报文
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
                    System.Diagnostics.Debug.WriteLine($"[CabinetAuxQuickPanelForm] PostWebMessageSafe 异常: {ex.Message}");
                }
            });
        }

        /// <summary>
        /// 窗体关闭中：停止防抖定时器并解绑 WebMessageReceived，避免同步 Dispose 引发死锁
        /// </summary>
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            _isClosingOrDisposed = true;
            try
            {
                _debounceTimer.Stop();
                if (_webView?.CoreWebView2 != null)
                {
                    _webView.CoreWebView2.WebMessageReceived -= OnWebMessageReceived;
                }
            }
            catch { }
            base.OnFormClosing(e);
        }

        /// <summary>
        /// 窗体完全关闭后：安全释放定时器与 WebView2 资源
        /// </summary>
        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            try
            {
                _debounceTimer.Dispose();
                _webView?.Dispose();
            }
            catch { }
            base.OnFormClosed(e);
        }
    }
}
