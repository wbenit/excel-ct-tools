using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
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
    /// 基于 WebView2 + Vue 3 的“智能辅材与壳体计算”无边框置顶宿主窗口
    /// </summary>
    public class CabinetAuxCalcForm : Form, IKeepAliveModelessForm
    {
        // WebView2 浏览器主控件
        private readonly WebView2 _webView;

        // 辅材壳体计算控制器
        private readonly CabinetAuxCalcController _controller;

        // 二次回路图纸对齐与绑定业务控制器
        private readonly SecondaryCircuitController _secController;

        // 通用迷你悬浮条辅助器
        private readonly MiniWindowHelper _miniHelper;

        // 暂存正常展开模式下的窗体几何坐标与尺寸
        private Rectangle _normalBounds;
        // 是否正处于悬浮胶囊工具条极简模式
        private bool _isMiniBar = false;
        // 是否以独立的【二次图绑定】全屏工作台模式启动
        private readonly bool _standaloneBindingMode;
        // 强制退出销毁标记（仅插件卸载或宿主关闭时置 true）
        private bool _forceClose = false;

        // 引入 Windows API 将键盘输入焦点切换回 Excel 主程序窗口
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        // JSON 序列化选项
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = true
        };

        /// <summary>
        /// 构造函数: 初始化控制器与 WebView2 控件属性
        /// </summary>
        /// <param name="standaloneBindingMode">是否以独立“二次图绑定”工作台模式启动</param>
        public CabinetAuxCalcForm(bool standaloneBindingMode = false)
        {
            // 记录启动模式
            _standaloneBindingMode = standaloneBindingMode;

            // 实例化辅材壳体计算控制器
            _controller = new CabinetAuxCalcController();

            // 实例化二次回路图纸控制器
            _secController = new SecondaryCircuitController();

            // 实例化 WebView2 控件
            _webView = new WebView2();

            // 设置 Form 窗体尺寸与显示几何外观 (840x660 像素)
            InitializeFormProperties();

            // 配置并挂载 WebView2 控件
            InitializeWebViewControl();

            // 记录大窗体初始化正常尺寸与位置
            _normalBounds = this.Bounds;

            // 绑定通用 160x30px 迷你悬浮条辅助器（隐藏任务栏并支持拖动放置）
            _miniHelper = new MiniWindowHelper(this, _webView);
        }

        /// <summary>
        /// 切换为顶部极简悬浮胶囊条模式 (让位 Excel 视口，解除遮挡)
        /// </summary>
        /// <param name="width">胶囊宽度 (默认 580px)</param>
        /// <param name="height">胶囊高度 (默认 52px)</param>
        public void SwitchToMiniBar(int width = 580, int height = 52)
        {
            SafeInvoke(() =>
            {
                // 仅在首次从大窗体缩小时记录原尺寸
                if (!_isMiniBar)
                {
                    _normalBounds = this.Bounds;
                    _isMiniBar = true;
                }

                // 获取主屏幕工作区
                var screen = Screen.FromControl(this);
                var workArea = screen.WorkingArea;

                // 不使用系统级全局 TopMost，依托 Excel Owner 仅浮于 Excel 之上，避免 Excel 失焦后遮挡其他应用
                this.TopMost = false;

                // 设置极小胶囊尺寸
                this.Size = new Size(width, height);

                // 停靠于屏幕顶部居中偏右，彻底释放 Excel 中间与左侧排版区域
                int targetLeft = workArea.Right - width - 30;
                int targetTop = workArea.Top + 16;
                this.Location = new Point(targetLeft, targetTop);
            });
        }

        /// <summary>
        /// 从极简悬浮胶囊恢复为原正常大视口窗体
        /// </summary>
        public void RestoreFromMiniBar()
        {
            SafeInvoke(() =>
            {
                // 取消强制置顶
                this.TopMost = false;
                // 若处于胶囊模式，恢复原有几何尺寸与位置
                if (_isMiniBar)
                {
                    this.Bounds = _normalBounds;
                    _isMiniBar = false;
                }
            });
        }

        /// <summary>
        /// 将 Windows 键盘输入焦点主动归还给 Excel 主程序窗口
        /// </summary>
        public void ActivateExcelWindow()
        {
            try
            {
                // 获取 Excel 主窗口 HWND 句柄
                IntPtr excelHwnd = ExcelDnaSafeAccessor.GetWindowHandle();
                if (excelHwnd != IntPtr.Zero)
                {
                    // 调用 Win32 API 激活 Excel 窗口，使用户能立即打字编辑
                    SetForegroundWindow(excelHwnd);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[ActivateExcelWindow] 激活焦点异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 配置窗体基本外观与尺寸 (840x660 像素，居中无边框)
        /// </summary>
        private void InitializeFormProperties()
        {
            // 根据启动模式设置窗口标题 --硬编码: 窗口标题--
            this.Text = _standaloneBindingMode ? "二次图绑定" : "智能辅材与壳体计算";

            // 获取用户当前主显示器的工作区有效尺寸 (剔除任务栏干扰)
            var workArea = Screen.PrimaryScreen.WorkingArea;
            // 放大界面尺寸：宽度自适应提升至 1440 像素 (不超过屏幕工作区 94% 宽度) --硬编码--
            int targetWidth = Math.Max(1200, Math.Min(1440, (int)(workArea.Width * 0.94)));
            // 高度自适应提升至 880 像素 (不超过屏幕工作区 92% 高度) --硬编码--
            int targetHeight = Math.Max(780, Math.Min(880, (int)(workArea.Height * 0.92)));
            // 应用放大后的工业宽屏视口尺寸，彻底释放中间 CAD 矢量预览与两侧工作台空间
            this.ClientSize = new Size(targetWidth, targetHeight);

            // 设置屏幕中央弹出
            this.StartPosition = FormStartPosition.CenterScreen;

            // 设为无边框样式
            this.FormBorderStyle = FormBorderStyle.None;

            // 禁用原生最大化
            this.MaximizeBox = false;

            // 禁用原生最小化
            this.MinimizeBox = false;

            // 设置窗口背景填充色
            this.BackColor = Color.White;
        }

        /// <summary>
        /// 初始化 WebView2 控件并注册加载回调
        /// </summary>
        private void InitializeWebViewControl()
        {
            // 控件充满窗体
            _webView.Dock = DockStyle.Fill;

            // 挂载至 Controls 控件集
            this.Controls.Add(_webView);

            // 绑定 Form Load 异步加载监听
            this.Load += OnFormLoadAsync;
        }

        /// <summary>
        /// 窗体加载异步事件处理程序，初始化 WebView2 运行环境并导航页面
        /// </summary>
        private async void OnFormLoadAsync(object? sender, EventArgs e)
        {
            try
            {
                // 指定 WebView2 用户专属数据缓存目录，避免因程序目录无写权限抛出拒绝访问异常
                // 获取统一归口的本机 WebView2 缓存目录 (%LOCALAPPDATA%\XingRen\XR成套报价)
                string userDataFolder = Tool.GetWebView2UserDataFolder();

                // 创建缓存文件夹
                Directory.CreateDirectory(userDataFolder);

                // 异步创建 WebView2 核心环境并指定专属用户数据目录
                var webViewEnv = await CoreWebView2Environment.CreateAsync(null, userDataFolder);

                // 判断窗体有效性
                if (this.IsDisposed || this.Disposing) return;

                // 初始化 CoreWebView2 核心对象
                await _webView.EnsureCoreWebView2Async(webViewEnv);

                // 禁用默认右键菜单
                _webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = false;

                // 禁用 DevTools 生产环境安全策略 (可根据需要开启)
                _webView.CoreWebView2.Settings.AreDevToolsEnabled = true;

                // 注册 Web 消息接收处理函数
                _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;

                // 彻底清除 WebView2 磁盘与内存缓存，保证绝对加载磁盘最新 HTML 页面代码
                try
                {
                    // 异步清空所有类型的浏览器缓存数据
                    await _webView.CoreWebView2.Profile.ClearBrowsingDataAsync();
                }
                catch { }

                // 检索 HTML 页面资源路径 (多重备选路径检测)
                string appDir = Tool.GetAppDirectory();
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                string[] candidatePaths = new[]
                {
                    Path.Combine(appDir, "Resources", "cabinet_aux_calc.html"),
                    Path.Combine(baseDir, "Resources", "cabinet_aux_calc.html"),
                    Path.Combine(baseDir, "..", "Resources", "cabinet_aux_calc.html"),
                    Path.Combine(baseDir, "publish", "Resources", "cabinet_aux_calc.html"),
                    Path.Combine(Application.StartupPath, "Resources", "cabinet_aux_calc.html")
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

                // 导航至 HTML 页面 (使用 VirtualHostName 映射为安全域名，确保 WebWorker 与 WebAssembly 零跨域阻断，完美支持 DWG 矢量预览)
                if (!string.IsNullOrEmpty(htmlPath) && File.Exists(htmlPath))
                {
                    // 提取资源文件夹真实物理路径
                    string resDir = Path.GetDirectoryName(htmlPath)!;
                    // 将本地资源目录安全映射为虚拟域名 https://appassets.local
                    _webView.CoreWebView2.SetVirtualHostNameToFolderMapping(
                        "appassets.local",
                        resDir,
                        Microsoft.Web.WebView2.Core.CoreWebView2HostResourceAccessKind.Allow);

                    // 若为独立二次图绑定模式则附加 mode=secondaryBinding 参数，防缓存同时直达工作台
                    string modeParam = _standaloneBindingMode ? "&mode=secondaryBinding" : string.Empty;
                    string navUrl = $"https://appassets.local/cabinet_aux_calc.html?_t={DateTime.UtcNow.Ticks}{modeParam}";
                    // 导航至虚拟主机安全页面
                    _webView.Source = new Uri(navUrl);
                }
                else
                {
                    MessageBox.Show($"未找到辅材壳体计算界面资源文件: {htmlPath}", "警告", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"初始化 WebView2 发生异常: {ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 安全跨线程调度 UI 动作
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
        /// 线程安全地向前端 WebView2 投递 JSON 报文
        /// </summary>
        /// <param name="json">待推送的 JSON 字符串</param>
        private void PostWebMessageSafe(string json)
        {
            // 调度到 UI 线程安全执行
            SafeInvoke(() =>
            {
                try
                {
                    // 校验 WebView2 核心环境有效性
                    if (_webView?.CoreWebView2 != null)
                    {
                        // 向前端发送字符串消息
                        _webView.CoreWebView2.PostWebMessageAsString(json);
                    }
                }
                catch (Exception ex)
                {
                    // 记录投递异常
                    System.Diagnostics.Debug.WriteLine($"[CabinetAuxCalcForm] PostWebMessageSafe 异常: {ex.Message}");
                }
            });
        }

        /// <summary>
        /// 处理来自前端 Vue 3 的 postMessage 请求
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

                if (!root.TryGetProperty("action", out var actionElement)) return;
                string action = actionElement.GetString() ?? string.Empty;

                // 响应窗口平滑位移拖拽 (基于非模态物理增量，彻底杜绝 Win32 模态循环死锁导致 Excel 崩溃)
                if (action == "moveWindow")
                {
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
                }
                // 响应最小化窗口（切换为 Excel 左下角可拖动 160x30px 迷你悬浮条）
                else if (action == "minimize")
                {
                    // 调度迷你悬浮条模式
                    _miniHelper.EnterMiniMode();
                }
                // 响应关闭窗口 (使用 BeginInvoke 异步排队，彻底消除 WebMessageReceived 消息泵内部 Dispose 导致的死锁与超时)
                else if (action == "close")
                {
                    // 异步投递至 Windows 消息队列下一帧调度关闭，使当前的 IPC 消息调用安全返回退出
                    this.BeginInvoke(new Action(() => this.Close()));
                }
                // 响应获取初始上下文数据
                else if (action == "getContext")
                {
                    RefreshContextToWeb();
                }
                // 响应切换工作表获取箱柜列表
                else if (action == "getCabinetsBySheet")
                {
                    // 提取目标工作表名称
                    string sheetName = root.TryGetProperty("sheetName", out var sn) ? sn.GetString() ?? string.Empty : string.Empty;
                    // 读取该工作表所有箱柜
                    var cabList = _controller.GetCabinetsBySheet(sheetName);
                    // 序列化箱柜列表数据
                    string resJson = JsonSerializer.Serialize(new
                    {
                        action = "cabinetsList",
                        data = cabList
                    }, JsonOptions);
                    // 线程安全回送前端
                    PostWebMessageSafe(resJson);
                }
                // 响应收缩为悬浮胶囊工具条模式 (定位让位 Excel 视口，解除模态遮挡)
                else if (action == "shrinkToMiniBar")
                {
                    // 提取目标工作表名称
                    string sheetName = root.TryGetProperty("sheetName", out var sn) ? sn.GetString() ?? string.Empty : string.Empty;
                    // 提取目标箱柜定义名称
                    string detName = root.TryGetProperty("detName", out var dn) ? dn.GetString() ?? string.Empty : string.Empty;
                    // 提取元器件行号与目标列
                    int targetRow = root.TryGetProperty("targetRow", out var tr) ? tr.GetInt32() : 0;
                    string targetCol = root.TryGetProperty("targetCol", out var tc) ? tc.GetString() ?? "W" : "W";

                    // 1. 将 Form 切换为顶部极简悬浮小胶囊
                    SwitchToMiniBar();

                    // 2. 调度 Excel 异步宏队列定位单元格
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        // 滚动并精准高亮选中指定行与列单元格 (如 W1072)
                        ExcelServices.LocateCabinetDetail(sheetName, detName, targetRow, targetCol);
                        // 激活 Excel 窗口将键盘输入焦点交回
                        ActivateExcelWindow();
                    });
                }
                // 响应从悬浮胶囊恢复为大视口窗体
                else if (action == "restoreFromMiniBar")
                {
                    // 恢复正常展开模式
                    RestoreFromMiniBar();
                }
                // 响应自动定位箱柜底部明细区域或指定元器件行动作
                else if (action == "locateCabinetDetail")
                {
                    // 提取目标工作表名称
                    string sheetName = root.TryGetProperty("sheetName", out var sn) ? sn.GetString() ?? string.Empty : string.Empty;
                    // 提取目标箱柜定义名称 (如 Cab_Det_1)
                    string detName = root.TryGetProperty("detName", out var dn) ? dn.GetString() ?? string.Empty : string.Empty;
                    // 提取目标行号与列名
                    int targetRow = root.TryGetProperty("targetRow", out var tr) ? tr.GetInt32() : 0;
                    string targetCol = root.TryGetProperty("targetCol", out var tc) ? tc.GetString() ?? "W" : "W";

                    // 调度 ExcelServices 公共服务在 Excel 中定位并置顶滚动至明细行或指定单元格
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        // 滚动并选中目标单元格
                        ExcelServices.LocateCabinetDetail(sheetName, detName, targetRow, targetCol);
                        // 若处于胶囊模式，激活 Excel 键盘焦点
                        if (_isMiniBar)
                        {
                            ActivateExcelWindow();
                        }
                    });
                }
                // 响应保存规则配置
                else if (action == "saveRules")
                {
                    // 提取规则配置对象
                    if (root.TryGetProperty("rules", out var rulesElem))
                    {
                        // 反序列化规则配置
                        var rules = JsonSerializer.Deserialize<QuotationRules>(rulesElem.GetRawText(), JsonOptions);
                        // 保存操作初始状态
                        bool success = false;
                        if (rules != null)
                        {
                            // 调度控制器保存规则
                            success = _controller.SaveRules(rules);
                        }
                        // 序列化保存结果报文
                        string resJson = JsonSerializer.Serialize(new
                        {
                            action = "saveRulesResult",
                            success = success
                        }, JsonOptions);
                        // 线程安全回送前端
                        PostWebMessageSafe(resJson);
                    }
                }
                // 响应扫描分类表所有箱柜报警汇总 (异步宏调度，杜绝阻塞 UI 消息泵)
                else if (action == "scanAllCabinetWarnings")
                {
                    // 提取目标分类表名称
                    string sheetName = root.TryGetProperty("sheetName", out var sn) ? sn.GetString() ?? string.Empty : string.Empty;
                    QuotationRules? rules = null;
                    // 反序列化规则配置
                    if (root.TryGetProperty("rules", out var rulesElem))
                    {
                        // 解析为强类型规则对象
                        rules = JsonSerializer.Deserialize<QuotationRules>(rulesElem.GetRawText(), JsonOptions);
                    }
                    // 获取生效的规则实例
                    var effectiveRules = rules ?? new QuotationRules();

                    // 调度 Excel 异步宏队列执行，保证 COM 线程安全性
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try
                        {
                            // 调度业务控制器扫描全表箱柜报警报告
                            var report = _controller.ScanAllCabinetWarnings(sheetName, effectiveRules);
                            // 序列化扫描结果报文
                            string resJson = JsonSerializer.Serialize(new
                            {
                                action = "scanAllCabinetWarningsResult",
                                success = report != null,
                                data = report
                            }, JsonOptions);
                            // 线程安全回送前端 WebView2 渲染
                            SafeInvoke(() => PostWebMessageSafe(resJson));
                        }
                        catch (Exception exScan)
                        {
                            // 记录异常日志
                            System.Diagnostics.Debug.WriteLine($"[CabinetAuxCalcForm] scanAllCabinetWarnings 异步异常: {exScan.Message}");
                            // 失败安全反馈
                            SafeInvoke(() => PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "scanAllCabinetWarningsResult",
                                success = false,
                                data = (CabinetWarningReportDto?)null
                            }, JsonOptions)));
                        }
                    });
                }
                // 响应单个箱柜推导分析 (采用 ExcelAsyncUtil.QueueAsMacro 异步宏调度，释放 WinForms UI 消息泵)
                else if (action == "analyzeCabinet")
                {
                    // 提取目标工作表名称
                    string sheetName = root.TryGetProperty("sheetName", out var sn) ? sn.GetString() ?? string.Empty : string.Empty;
                    // 提取目标箱柜 Det 定义名称
                    string detName = root.TryGetProperty("detName", out var dn) ? dn.GetString() ?? string.Empty : string.Empty;
                    // 规则配置可空对象
                    QuotationRules? rules = null;
                    // 反序列化前端传入的规则
                    if (root.TryGetProperty("rules", out var rulesElem))
                    {
                        // 解析为强类型规则对象
                        rules = JsonSerializer.Deserialize<QuotationRules>(rulesElem.GetRawText(), JsonOptions);
                    }
                    // 获取生效的规则实例
                    var effectiveRules = rules ?? new QuotationRules();

                    // 调度 Excel 异步宏队列执行，彻底杜绝在 UI 线程同步裸调 COM 造成界面鼠标拖拽与点击假死
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try
                        {
                            // 调度业务控制器单柜推导分析
                            var result = _controller.AnalyzeSingleCabinet(sheetName, detName, effectiveRules);
                            // 序列化分析结果数据报文
                            string resJson = JsonSerializer.Serialize(new
                            {
                                action = "analyzeResult",
                                success = result != null,
                                data = result
                            }, JsonOptions);
                            // 线程安全回送前端 WebView2 渲染
                            SafeInvoke(() => PostWebMessageSafe(resJson));
                        }
                        catch (Exception exAnalyze)
                        {
                            // 记录分析异常日志
                            System.Diagnostics.Debug.WriteLine($"[CabinetAuxCalcForm] analyzeCabinet 异步异常: {exAnalyze.Message}");
                            // 失败安全反馈
                            SafeInvoke(() => PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "analyzeResult",
                                success = false,
                                data = (CabinetCalcResult?)null
                            }, JsonOptions)));
                        }
                    });
                }
                // 响应写入当前选中的箱柜
                else if (action == "writeCurrentCabinet")
                {
                    // 提取目标工作表名称
                    string sheetName = root.TryGetProperty("sheetName", out var sn) ? sn.GetString() ?? string.Empty : string.Empty;
                    // 提取目标箱柜 Det 定义名称
                    string detName = root.TryGetProperty("detName", out var dn) ? dn.GetString() ?? string.Empty : string.Empty;
                    QuotationRules? rules = null;
                    // 反序列化规则配置
                    if (root.TryGetProperty("rules", out var rulesElem))
                    {
                        rules = JsonSerializer.Deserialize<QuotationRules>(rulesElem.GetRawText(), JsonOptions);
                    }

                    // 调度单台箱柜写入业务
                    var res = _controller.WriteSingleCabinet(sheetName, detName, rules ?? new QuotationRules());
                    // 序列化回执报文
                    string resJson = JsonSerializer.Serialize(new
                    {
                        action = "writeCurrentCabinetResult",
                        success = res.Success,
                        cabinetName = res.CabinetName,
                        message = res.Message
                    }, JsonOptions);
                    // 线程安全回送前端
                    PostWebMessageSafe(resJson);
                }
                // 响应更新当前分类表所有箱柜
                else if (action == "updateCurrentCategory")
                {
                    // 提取目标分类工作表名称
                    string sheetName = root.TryGetProperty("sheetName", out var sn) ? sn.GetString() ?? string.Empty : string.Empty;
                    QuotationRules? rules = null;
                    // 反序列化规则配置
                    if (root.TryGetProperty("rules", out var rulesElem))
                    {
                        rules = JsonSerializer.Deserialize<QuotationRules>(rulesElem.GetRawText(), JsonOptions);
                    }

                    var effectiveRules = rules ?? new QuotationRules();

                    // 调度 Excel 异步宏队列执行，彻底解耦 Chromium IPC 与 Excel STA 线程
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try
                        {
                            // 执行批量更新并实时回传阶段进度
                            var res = _controller.UpdateCurrentCategory(sheetName, effectiveRules, (percent, msgText) =>
                            {
                                // 线程安全向前端 WebView2 推送进度报文
                                SafeInvoke(() =>
                                {
                                    PostWebMessageSafe(JsonSerializer.Serialize(new
                                    {
                                        action = "updateProgress",
                                        percent = percent,
                                        message = msgText
                                    }, JsonOptions));
                                });
                            });

                            // 序列化最终回执报文
                            string resJson = JsonSerializer.Serialize(new
                            {
                                action = "updateCurrentCategoryResult",
                                success = res.Success,
                                count = res.UpdatedCabinets,
                                message = res.Message
                            }, JsonOptions);

                            // 线程安全回送前端
                            SafeInvoke(() => PostWebMessageSafe(resJson));
                        }
                        catch (Exception ex)
                        {
                            // 记录异常日志并回传失败提示
                            LogHelper.WriteLog($"[CabinetAuxCalcForm] updateCurrentCategory 异常: {ex.Message}");
                            SafeInvoke(() => PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "updateCurrentCategoryResult",
                                success = false,
                                count = 0,
                                message = $"更新失败: {ex.Message}"
                            }, JsonOptions)));
                        }
                    });
                }
                // 响应更新全工作簿所有分类表
                else if (action == "updateAllCategories")
                {
                    QuotationRules? rules = null;
                    // 反序列化规则配置
                    if (root.TryGetProperty("rules", out var rulesElem))
                    {
                        rules = JsonSerializer.Deserialize<QuotationRules>(rulesElem.GetRawText(), JsonOptions);
                    }

                    var effectiveRules = rules ?? new QuotationRules();

                    // 调度 Excel 异步宏队列执行，彻底解耦 Chromium IPC
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        try
                        {
                            // 执行全工作簿批量更新并实时回传多表进度
                            var res = _controller.UpdateAllCategories(effectiveRules, (percent, msgText) =>
                            {
                                // 线程安全向前端 WebView2 推送进度报文
                                SafeInvoke(() =>
                                {
                                    PostWebMessageSafe(JsonSerializer.Serialize(new
                                    {
                                        action = "updateProgress",
                                        percent = percent,
                                        message = msgText
                                    }, JsonOptions));
                                });
                            });

                            // 序列化最终回执报文
                            string resJson = JsonSerializer.Serialize(new
                            {
                                action = "updateAllCategoriesResult",
                                success = res.Success,
                                sheetCount = res.UpdatedSheets,
                                cabinetCount = res.UpdatedCabinets,
                                message = res.Message
                            }, JsonOptions);

                            // 线程安全回送前端
                            SafeInvoke(() => PostWebMessageSafe(resJson));
                        }
                        catch (Exception ex)
                        {
                            // 记录异常日志并回传失败提示
                            LogHelper.WriteLog($"[CabinetAuxCalcForm] updateAllCategories 异常: {ex.Message}");
                            SafeInvoke(() => PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "updateAllCategoriesResult",
                                success = false,
                                sheetCount = 0,
                                cabinetCount = 0,
                                message = $"全工作簿更新失败: {ex.Message}"
                            }, JsonOptions)));
                        }
                    });
                }
                // ==================== 二次回路图纸对齐与绑定工作台动作支持 ====================
                // 1. 获取已持久化的 DWG 目录与图纸文件
                else if (action == "getDwgDirs")
                {
                    // 获取二次图纸目录配置
                    var dwgData = _secController.GetDwgDirectoriesAndFiles();
                    // 异步推送至前端 WebView2
                    PostWebMessageSafe(JsonSerializer.Serialize(new
                    {
                        action = "dwgDirsLoaded",
                        data = dwgData
                    }, JsonOptions));
                }
                // 2. 调起文件夹选择器更换 DWG 图纸目录 (独立 STA 线程运行，避免阻塞主线程)
                else if (action == "selectDwgDir")
                {
                    // 提取目标目录类型 (回路图纸默认为 circuit)
                    string target = root.TryGetProperty("target", out var tgProp) ? (tgProp.GetString() ?? "circuit") : "circuit";
                    // 启动独立的 STA 线程
                    var dialogThread = new System.Threading.Thread(() =>
                    {
                        try
                        {
                            // 实例化本地文件夹选择器
                            using var fbd = new FolderBrowserDialog
                            {
                                Description = target == "layout" ? "请选择【二次排布图 DWG 文件】存放目录" : "请选择【同配置回路代号 DWG 原理图】存放目录",
                                ShowNewFolderButton = true
                            };

                            // 读取持久化配置的目录
                            var currentCfg = ConfigManager.Instance.Current?.SecondaryCircuit;
                            string? initialPath = target == "layout" ? currentCfg?.LayoutDwgDirectory : currentCfg?.CircuitDwgDirectory;
                            // 若存在初始路径则默认定位
                            if (!string.IsNullOrWhiteSpace(initialPath) && Directory.Exists(initialPath))
                            {
                                fbd.SelectedPath = initialPath;
                            }

                            // 弹出模态选择框
                            if (fbd.ShowDialog() == DialogResult.OK && !string.IsNullOrWhiteSpace(fbd.SelectedPath))
                            {
                                string chosenPath = fbd.SelectedPath;
                                // 线程安全切回主线程更新业务配置
                                SafeInvoke(() =>
                                {
                                    var setRes = _secController.SetDwgDirectory(target, chosenPath);
                                    PostWebMessageSafe(JsonSerializer.Serialize(new
                                    {
                                        action = "dwgDirSelected",
                                        result = setRes
                                    }, JsonOptions));
                                });
                            }
                        }
                        catch (Exception ex)
                        {
                            // 记录异常日志
                            LogHelper.WriteLog($"[CabinetAuxCalcForm] selectDwgDir 线程异常: {ex.Message}");
                        }
                    });
                    // 设置 STA 单元状态
                    dialogThread.SetApartmentState(System.Threading.ApartmentState.STA);
                    dialogThread.IsBackground = true;
                    dialogThread.Start();
                }
                // 3. 扫描目录层级结构 (包含子文件夹与 DWG 图纸，异步后台线程池调度，杜绝阻塞 UI 线程)
                else if (action == "scanDirectoryHierarchy")
                {
                    // 提取待层级扫描路径
                    string? hierPath = root.TryGetProperty("dirPath", out var hpProp) ? hpProp.GetString() : null;
                    if (!string.IsNullOrWhiteSpace(hierPath))
                    {
                        // 调度后台线程池执行磁盘枚举，释放 WinForms 与 WebView2 主线程
                        System.Threading.Tasks.Task.Run(() =>
                        {
                            // 调度控制器轻量浅层扫描
                            var hierData = _secController.ScanDirectoryHierarchy(hierPath);
                            // 异步线程安全回发扫描结果数据
                            PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "directoryHierarchyScanned",
                                data = hierData
                            }, JsonOptions));
                        });
                    }
                }
                // 4. 全局递归定位指定回路图号或文件名的具体物理路径及其所在父目录 (跨目录穿透反显图纸)
                else if (action == "locateAndHighlightDwg")
                {
                    // 提取检索图号与根目录
                    string? locCode = root.TryGetProperty("code", out var lcProp) ? lcProp.GetString() : null;
                    string? locRoot = root.TryGetProperty("rootDir", out var lrProp) ? lrProp.GetString() : null;
                    if (!string.IsNullOrWhiteSpace(locCode))
                    {
                        // 后台异步穿透嗅探定位
                        System.Threading.Tasks.Task.Run(() =>
                        {
                            var locResult = _secController.LocateDwgFile(locRoot, locCode);
                            PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "dwgLocated",
                                targetCode = locCode,
                                result = locResult
                            }, JsonOptions));
                        });
                    }
                }
                // 5. 提取 DWG 原始二进制 Base64 数据供真实矢量视口 WebGL 渲染
                else if (action == "getDwgBinary")
                {
                    // 提取图纸文件路径
                    string? binPath = root.TryGetProperty("filePath", out var bpProp) ? bpProp.GetString() : null;
                    string? binPref = root.TryGetProperty("preferredType", out var bprefProp) ? bprefProp.GetString() : null;
                    if (!string.IsNullOrWhiteSpace(binPath))
                    {
                        // 读取二进制流并转为 Base64
                        var binData = _secController.GetDwgBinary(binPath, binPref);
                        PostWebMessageSafe(JsonSerializer.Serialize(new
                        {
                            action = "dwgBinaryLoaded",
                            data = binData
                        }, JsonOptions));
                    }
                }
                // 6. 外部调起 AutoCAD 打开 DWG
                else if (action == "openInCad")
                {
                    // 提取目标文件路径
                    string? cadPath = root.TryGetProperty("filePath", out var cpProp) ? cpProp.GetString() : null;
                    string? cadPref = root.TryGetProperty("preferredType", out var cprefProp) ? cprefProp.GetString() : null;
                    if (!string.IsNullOrWhiteSpace(cadPath))
                    {
                        // 启动关联 CAD 软件
                        var cadRes = _secController.OpenInCad(cadPath, cadPref);
                        PostWebMessageSafe(JsonSerializer.Serialize(new
                        {
                            action = "openInCadResult",
                            result = cadRes
                        }, JsonOptions));
                    }
                }
                // 6.5 获取当前工程全部标准分类明细表清单及当前活动分类表名 (用于二次图绑定分类多选)
                else if (action == "getSecondaryBindingSheets")
                {
                    // 交由 Excel 原生主线程调度读取分类表清单
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        var sheetInfo = ExcelServices.GetSecondaryBindingCategorySheets();
                        PostWebMessageSafe(JsonSerializer.Serialize(new
                        {
                            action = "secondaryBindingSheetsLoaded",
                            categorySheets = sheetInfo.CategorySheets,
                            activeCategorySheet = sheetInfo.ActiveCategorySheetName
                        }, JsonOptions));
                    });
                }
                // 7. 扫描指定分类表清单或当前活动工作表中的全部二次元件组 (按型号跨表合并去重输出)
                else if (action == "scanExcelComponentGroups")
                {
                    // 解析前端传入的目标分类表集合 (null 表示兼容单表扫描，空数组表示未选择任何分类)
                    List<string>? targetSheets = null;
                    if (root.TryGetProperty("sheetNames", out var sheetNamesProp) &&
                        sheetNamesProp.ValueKind == JsonValueKind.Array)
                    {
                        targetSheets = JsonSerializer.Deserialize<List<string>>(sheetNamesProp.GetRawText(), JsonOptions);
                    }

                    // 交由 Excel 原生主线程调度执行 COM 业务
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        // 扫描二次元件组清单 (跨表聚合去重)
                        var groupRows = ExcelServices.ScanExcelComponentGroups(targetSheets);
                        PostWebMessageSafe(JsonSerializer.Serialize(new
                        {
                            action = "excelComponentGroupsScanned",
                            groups = groupRows,
                            sheetNames = targetSheets
                        }, JsonOptions));
                    });
                }
                // 8. 批量将二次元件组与回路图号绑定持久化写入 Excel 对应行的第 32 列
                else if (action == "saveExcelComponentGroupBindings")
                {
                    if (root.TryGetProperty("bindings", out var bProp))
                    {
                        // 反序列化待保存的绑定映射数组
                        var bindList = JsonSerializer.Deserialize<List<ExcelServices.ComponentGroupBindingSaveDto>>(bProp.GetRawText(), JsonOptions);
                        // 交由 Excel 纯净主线程调度批量回写
                        ExcelAsyncUtil.QueueAsMacro(() =>
                        {
                            var bindRes = ExcelServices.SaveExcelComponentGroupBindings(bindList);
                            PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "excelComponentGroupBindingsSaved",
                                result = new
                                {
                                    success = bindRes.Success,
                                    count = bindRes.UpdatedCount,
                                    message = bindRes.Message
                                }
                            }, JsonOptions));
                        });
                    }
                }
                // 9. 获取全部二次方案列表 (用于视口联动呈现图2五大定额参数胶囊)
                else if (action == "getSchemes")
                {
                    // 获取二次方案全量列表
                    var schemes = _secController.GetSchemes();
                    PostWebMessageSafe(JsonSerializer.Serialize(new
                    {
                        action = "schemesLoaded",
                        data = schemes
                    }, JsonOptions));
                }
                // 10. 保存或更新二次回路方案与 BOM 至 personal_components.db
                else if (action == "saveSecondaryScheme")
                {
                    // 提取前端传入的方案实体载荷数据
                    string secSchemePayload = "{}";
                    if (root.TryGetProperty("data", out var rootPayload))
                    {
                        secSchemePayload = rootPayload.GetRawText();
                    }
                    // 调度二次回路控制器保存方案入库
                    var saveRes = _secController.SaveScheme(secSchemePayload);
                    // 异步推送保存结果至前端
                    PostWebMessageSafe(JsonSerializer.Serialize(new
                    {
                        action = "saveSecondarySchemeResult",
                        result = saveRes
                    }, JsonOptions));
                }
                // 11. 检索本地物料库元器件供编辑弹窗中的物料选择器使用
                else if (action == "searchMaterialComponents")
                {
                    // 提取物料检索关键字
                    string mKw = root.TryGetProperty("keyword", out var kwProp) ? (kwProp.GetString() ?? string.Empty) : string.Empty;
                    // 从本地 SQLite 数据库物料表中检索候选元件
                    var compList = Services.PersonalComponentDbService.SearchComponents(
                        searchKeyword: mKw,
                        name: null, current: null, pole: null, tripMode: null, brand: null, mustContainRules: null, maxResults: 60);
                    // 异步回发物料检索结果列表
                    PostWebMessageSafe(JsonSerializer.Serialize(new
                    {
                        action = "searchMaterialComponentsResult",
                        data = compList
                    }, JsonOptions));
                }
                // 11.2 全量加载本地物料库元器件 (供编辑二次方案 BOM 行内型号规格智能联想与参数回填)
                else if (action == "loadAllMaterialComponents")
                {
                    // 一次性从本地 SQLite 物料库读取全量候选元件（上限 2000 条）
                    var allMaterials = Services.PersonalComponentDbService.SearchComponents(
                        searchKeyword: null,
                        name: null, current: null, pole: null, tripMode: null, brand: null, mustContainRules: null, maxResults: 2000);
                    // 异步回发全量物料列表至前端缓存
                    PostWebMessageSafe(JsonSerializer.Serialize(new
                    {
                        action = "loadAllMaterialComponentsResult",
                        data = allMaterials
                    }, JsonOptions));
                }
                // 12. 获取全部二次回路方案列表 (供“复制其他方案”选择使用)
                else if (action == "getSecondarySchemesForCopy")
                {
                    // 提取复制方案检索关键字
                    string copyKw = root.TryGetProperty("keyword", out var ckwProp) ? (ckwProp.GetString() ?? string.Empty) : string.Empty;
                    // 读取所有二次回路方案
                    var schemesForCopy = Services.PersonalComponentDbService.GetAllSecondarySchemes(copyKw);
                    // 异步推送方案选择列表
                    PostWebMessageSafe(JsonSerializer.Serialize(new
                    {
                        action = "getSecondarySchemesForCopyResult",
                        data = schemesForCopy
                    }, JsonOptions));
                }
                // 12.5 读取 CAD 与 Excel 共用的开孔组与圆孔元器件配置
                else if (action == "getEboxExportConfig")
                {
                    // 通过云方案控制器统一读取共享配置
                    var sharedCfg = new Controllers.CloudSolutionController().GetSharedEboxExportConfig();
                    // 异步回发共享配置给前端预览器使用
                    PostWebMessageSafe(JsonSerializer.Serialize(new
                    {
                        action = "getEboxExportConfigResult",
                        data = sharedCfg
                    }, JsonOptions));
                }
                // 13. 保存板材材质价格列表与加工预留配置
                else if (action == "saveMaterialPrices")
                {
                    // 检查是否存在板材价格列表
                    if (root.TryGetProperty("prices", out var pricesProp))
                    {
                        // 反序列化板材材质价格集合
                        var pricesList = JsonSerializer.Deserialize<List<MaterialPriceItem>>(pricesProp.GetRawText(), JsonOptions);
                        CabinetAllowanceConfig? allowance = null;
                        // 检查是否存在加工预留放量配置
                        if (root.TryGetProperty("allowance", out var allowProp))
                        {
                            // 反序列化加工放量配置
                            allowance = JsonSerializer.Deserialize<CabinetAllowanceConfig>(allowProp.GetRawText(), JsonOptions);
                        }
                        // 调用服务持久化存储
                        ExcelServices.UpdateMaterialPrices(pricesList ?? new List<MaterialPriceItem>(), allowance);
                        // 异步推送保存成功反馈
                        PostWebMessageSafe(JsonSerializer.Serialize(new
                        {
                            action = "saveMaterialPricesResult",
                            success = true,
                            message = "板材材质单价配置已成功保存！"
                        }, JsonOptions));
                    }
                }
                // 14. 将柜体钣金计算出的规格型号与单价回写至当前箱柜计费区
                else if (action == "applyShellToExcel")
                {
                    // 提取目标工作表名称
                    string targetSheet = root.TryGetProperty("sheetName", out var snProp) ? (snProp.GetString() ?? string.Empty) : string.Empty;
                    // 提取回写载荷实体
                    if (root.TryGetProperty("payload", out var plProp))
                    {
                        // 反序列化壳体回写载荷
                        var writePayload = JsonSerializer.Deserialize<CabinetShellWritePayload>(plProp.GetRawText(), JsonOptions);
                        // 通过宏队列 QueueAsMacro 调度纯净 Excel COM 线程执行
                        ExcelAsyncUtil.QueueAsMacro(() =>
                        {
                            try
                            {
                                // 获取 Excel Application
                                var app = ExcelDnaSafeAccessor.GetApplication();
                                var wb = app?.ActiveWorkbook;
                                // 定位目标分类工作表
                                var ws = wb?.Worksheets[targetSheet] as Microsoft.Office.Interop.Excel.Worksheet;
                                if (ws != null && writePayload != null)
                                {
                                    // 调度服务层执行计费区回写
                                    var writeRes = ExcelServices.WriteCalculatedShellToFeeArea(ws, writePayload);
                                    // 异步通知前端回写结果
                                    PostWebMessageSafe(JsonSerializer.Serialize(new
                                    {
                                        action = "applyShellToExcelResult",
                                        success = writeRes.Success,
                                        message = writeRes.Message
                                    }, JsonOptions));
                                }
                                else
                                {
                                    // 未找到目标工作表提示
                                    PostWebMessageSafe(JsonSerializer.Serialize(new
                                    {
                                        action = "applyShellToExcelResult",
                                        success = false,
                                        message = $"未找到工作表【{targetSheet}】"
                                    }, JsonOptions));
                                }
                            }
                            catch (Exception exWrite)
                            {
                                // 异常处理并返回提示
                                PostWebMessageSafe(JsonSerializer.Serialize(new
                                {
                                    action = "applyShellToExcelResult",
                                    success = false,
                                    message = $"回写执行异常: {exWrite.Message}"
                                }, JsonOptions));
                            }
                        });
                    }
                }
                // 响应获取大盘当日铜价行情 (利用现有 MarketPriceService 异步拉取)
                else if (action == "getMarketPrice")
                {
                    // 调度后台线程异步拉取，避免阻塞 WinForms 消息循环与 Chromium IPC
                    System.Threading.Tasks.Task.Run(async () =>
                    {
                        try
                        {
                            // 强制跳过本地短周期缓存，直接拉取上期所主力期货最新盘面价
                            var result = await MarketPriceService.FetchMarketPricesAsync(forceRefresh: true);
                            // 将元/吨换算为元/KG (除以 1000.0，保留 1 位小数)
                            double copperPricePerKg = Math.Round(result.CopperPrice / 1000.0, 1);
                            // 组装回传前端的数据响应包
                            var response = new
                            {
                                action = "marketPriceResponse",
                                success = result.Success,
                                copperPrice = result.CopperPrice,
                                copperPricePerTon = result.CopperPrice,
                                copperPricePerKg = copperPricePerKg,
                                source = result.Source,
                                updateTime = result.UpdateTime,
                                isFallback = result.IsFallback,
                                message = $"已成功获取当日大盘铜价: {copperPricePerKg:0.0} 元/KG ({result.CopperPrice:N0} 元/吨)"
                            };
                            // 线程安全向前端 WebView2 投递报文
                            PostWebMessageSafe(JsonSerializer.Serialize(response, JsonOptions));
                        }
                        catch (Exception exMarket)
                        {
                            // 异常日志记录
                            LogHelper.WriteLog($"[CabinetAuxCalcForm] getMarketPrice 异常: {exMarket.Message}");
                            // 向前端分发失败提示报文
                            PostWebMessageSafe(JsonSerializer.Serialize(new
                            {
                                action = "marketPriceResponse",
                                success = false,
                                message = $"获取大盘铜价失败: {exMarket.Message}"
                            }, JsonOptions));
                        }
                    });
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"处理前端WebMessage发生异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 向前端推送最新工作簿工作表、箱柜列表与规则上下文（首次加载与隐藏保活复用均调用）
        /// </summary>
        private void RefreshContextToWeb()
        {
            try
            {
                // 重新读取当前活动工作簿上下文并序列化推送
                var context = _controller.GetInitialContext();
                string resJson = JsonSerializer.Serialize(new
                {
                    action = "initContext",
                    data = context
                }, JsonOptions);
                PostWebMessageSafe(resJson);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[CabinetAuxCalcForm] 刷新上下文异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 从隐藏保活态再次打开时触发：还原迷你条/胶囊状态并刷新最新工作表上下文
        /// </summary>
        public void OnReuseShow()
        {
            // 独立二次图绑定模式不走隐藏保活复用
            if (_standaloneBindingMode) return;
            // 若上次停留在迷你条或悬浮胶囊模式，恢复正常展开尺寸
            if (_miniHelper.IsMiniMode) _miniHelper.ExitMiniMode();
            if (_isMiniBar) RestoreFromMiniBar();
            // WebView2 内核已就绪时直接刷新最新上下文，实现 0ms 瞬开
            if (_webView?.CoreWebView2 != null) RefreshContextToWeb();
        }

        /// <summary>
        /// 插件卸载或 Excel 退出时强制彻底关闭并释放底层 WebView2 资源
        /// </summary>
        public void ForceCloseForShutdown()
        {
            // 允许 OnFormClosing 执行真实销毁流程
            _forceClose = true;
            if (this.IsDisposed) return;
            if (this.IsHandleCreated)
                SafeInvoke(() => { if (!this.IsDisposed) this.Close(); });
            else
                this.Dispose();
        }

        /// <summary>
        /// 窗体关闭中事件处理：非独立绑定模式下用户关闭仅隐藏保活；真正销毁时仅解绑事件防止死锁
        /// </summary>
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            // 仅对辅材壳体主窗口（非独立二次图绑定窗口）启用关闭隐藏保活
            if (!_standaloneBindingMode && !_forceClose && e.CloseReason == CloseReason.UserClosing)
            {
                if (_miniHelper.IsMiniMode) _miniHelper.ExitMiniMode();
                if (_isMiniBar) RestoreFromMiniBar();
                e.Cancel = true;
                this.Hide();
                return;
            }

            try
            {
                // 解绑 WebMessageReceived 事件防止悬空引用
                if (_webView?.CoreWebView2 != null)
                {
                    // 移除事件监听
                    _webView.CoreWebView2.WebMessageReceived -= OnWebMessageReceived;
                }
                // 注意：严禁在此处同步调用 _webView.Dispose()，避免底层 Chromium 句柄通信死锁挂起
            }
            catch (Exception ex)
            {
                // 记录关闭中异常
                System.Diagnostics.Debug.WriteLine($"[CabinetAuxCalcForm] OnFormClosing 异常: {ex.Message}");
            }
            // 调度基类关闭事件
            base.OnFormClosing(e);
        }

        /// <summary>
        /// 窗体已完全关闭事件处理：在窗体完全卸载退出后安全释放 WebView2 控件资源
        /// </summary>
        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            try
            {
                // 窗体已完全脱离 Windows 屏幕视口，安全释放 WebView2
                _webView?.Dispose();
            }
            catch (Exception ex)
            {
                // 记录释放异常信息
                System.Diagnostics.Debug.WriteLine($"[CabinetAuxCalcForm] OnFormClosed 释放异常: {ex.Message}");
            }
            // 调度基类关闭完成事件
            base.OnFormClosed(e);
        }
    }
}
