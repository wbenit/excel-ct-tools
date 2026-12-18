using System;
using System.Collections.Generic;
// 引入进程诊断命名空间用于检测 WebView2 子进程存活状态
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Text.Json;
using System.Windows.Forms;
using ExcelAddInDemo;
using ExcelAddInDemo.Models;
using ExcelDna.Integration;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace ExcelAddInDemo.Forms
{
    /// <summary>
    /// 基于 WebView2 + Vue 3 的现代化业务专属右键上下文菜单浮窗
    /// </summary>
    public class CustomContextMenuForm : Form
    {
        // 全局单例句柄，确保内存中保持单个快速响应的菜单实例
        private static CustomContextMenuForm? _instance;

        // WebView2 浏览器控件实例
        private readonly WebView2 _webView;

        // WebView2 是否已完成环境初始化并可接收通信
        private bool _isWebReady = false;

        // 标记 WebView2 是否正在异步初始化中，避免冷启动期间误判超时
        private bool _isInitializing = false;

        // 记录 WebView2 异步初始化开始时间，用于检测初始化卡死
        private DateTime _initStartTime = DateTime.MinValue;

        // 标记 WebView2 进程是否已退出、崩溃、导航失败或初始化异常
        private bool _isWebViewBroken = false;

        // 记录当前关联的 msedgewebview2.exe 浏览器进程 ID
        private uint _browserProcessId = 0;

        // 持有当前 WebView2 运行时环境引用，便于监听及销毁时解绑事件
        private CoreWebView2Environment? _webViewEnv;

        // 缓存的待发送上下文数据包
        private object? _pendingContextData = null;

        // 鼠标移出菜单巡检定时器 (用于光标移回 Excel 单元格且未点击时自动平滑隐藏菜单)
        private readonly System.Windows.Forms.Timer _mouseTrackerTimer;

        // 记录鼠标连续检测处于外部的计数值
        private int _outOfMenuTicks = 0;

        // 记录最近一次右键呼出菜单时所在的工作表与行号
        private static int _lastContextRow = 0;
        private static string _lastContextSheetName = string.Empty;

        // 标记本次菜单弹出后鼠标是否已进入过菜单区域 (防止弹出时光标在外围导致瞬间误隐藏)
        private bool _hasEnteredMenu = false;

        // JSON 序列化选项
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true
        };

        /// <summary>
        /// 私有构造函数：配置无边框置顶菜单窗体与 WebView2
        /// </summary>
        private CustomContextMenuForm()
        {
            // 初始化 WebView2 控件
            _webView = new WebView2();
            // 设置 WebView2 默认背景色为透明，避免加载时闪白并完美贴边消除多余内圈
            _webView.DefaultBackgroundColor = Color.Transparent;

            // 设置无边框模式
            this.FormBorderStyle = FormBorderStyle.None;
            // 不在 Windows 任务栏中显示图标
            this.ShowInTaskbar = false;
            // 窗体始终保持最前端置顶显示
            this.TopMost = true;
            // 设定符合 Office 原生菜单规格的标准尺寸 (宽 250px，高 585px，容纳全部 22 项业务与原生菜单) --硬编码: 菜单初始规格--
            this.Size = new Size(250, 585);
            // 启用手动绝对坐标定位
            this.StartPosition = FormStartPosition.Manual;
            // 设置白色背景
            this.BackColor = Color.White;

            // WebView2 控件完全填充窗体
            _webView.Dock = DockStyle.Fill;
            // 将控件添加至窗体控件集合
            this.Controls.Add(_webView);

            // 初始化移出巡检定时器 (100ms 周期) --硬编码: 巡检定时器周期 100ms--
            _mouseTrackerTimer = new System.Windows.Forms.Timer { Interval = 100 };
            // 订阅定时器巡检事件
            _mouseTrackerTimer.Tick += OnMouseTrackerTick;

            // 订阅窗体加载事件
            this.Load += OnFormLoadAsync;
            // 订阅失去焦点失活事件 (带鼠标区域防误隐藏校验)
            this.Deactivate += OnOverlayDeactivate;
        }

        /// <summary>
        /// 获取当前屏幕或窗体的 DPI 缩放比率 (以标准 96 DPI 为 1.0 基准)
        /// </summary>
        private float GetDpiScale()
        {
            try
            {
                // 获取当前窗体 GDI 句柄以读取横向物理 DPI
                using (Graphics g = this.CreateGraphics())
                {
                    // 96 DPI 对应 100% 缩放
                    float dpi = g.DpiX;
                    // 返回安全计算比率 (最低保底 1.0)
                    return dpi > 0 ? (dpi / 96.0f) : 1.0f;
                }
            }
            catch
            {
                // 异常回退标准比率 1.0
                return 1.0f;
            }
        }

        /// <summary>
        /// 窗体失去焦点时平滑隐藏 (若鼠标在主菜单或二级子菜单内部点击触发失焦则忽略)
        /// </summary>
        private void OnOverlayDeactivate(object? sender, EventArgs e)
        {
            try
            {
                // 获取当前鼠标指针绝对物理屏幕坐标
                Point cur = Cursor.Position;
                // 若鼠标当前停留在主菜单窗体矩形区域内，说明用户正在操作菜单项，不触发隐藏
                if (this.Bounds.Contains(cur))
                {
                    return;
                }
                // 若鼠标当前停留在独立二级子菜单窗体矩形区域内，说明用户正在选择子菜单，不触发隐藏
                if (CustomContextSubmenuForm.Instance.Visible && CustomContextSubmenuForm.Instance.Bounds.Contains(cur))
                {
                    return;
                }
                // 停止鼠标移出巡检定时器
                _mouseTrackerTimer.Stop();
                // 重置计数值
                _outOfMenuTicks = 0;
                // 鼠标在外部区域点击，平滑隐藏主菜单
                this.Hide();
                // 联动隐藏二级子菜单
                if (CustomContextSubmenuForm.Instance.Visible)
                {
                    CustomContextSubmenuForm.Instance.Hide();
                }
            }
            catch { }
        }

        /// <summary>
        /// 巡检鼠标绝对坐标：当光标移出菜单区域到 Excel 表格且未点击时，自动平滑隐藏主菜单与二级子菜单
        /// </summary>
        private void OnMouseTrackerTick(object? sender, EventArgs e)
        {
            try
            {
                // 若主菜单已不处于显示状态，立即停用巡检定时器避免后台无效占用
                if (!this.Visible)
                {
                    _mouseTrackerTimer.Stop();
                    _outOfMenuTicks = 0;
                    _hasEnteredMenu = false;
                    return;
                }

                // 获取鼠标屏幕绝对物理坐标
                Point cur = Cursor.Position;

                // 给予主菜单外围适当的边缘吸附缓冲区 (四周向外扩展 10 像素)
                // --硬编码: 鼠标检测吸附缓冲 10 像素--
                Rectangle mainRectWithMargin = new Rectangle(
                    this.Bounds.X - 10,
                    this.Bounds.Y - 10,
                    this.Bounds.Width + 20,
                    this.Bounds.Height + 20
                );
                // 判断是否在主菜单内部 (含微小容差缓冲区)
                bool inMain = mainRectWithMargin.Contains(cur);
                // 判断是否在二级子菜单内部 (仅当子菜单可见时有效)
                bool inSub = CustomContextSubmenuForm.Instance.Visible && CustomContextSubmenuForm.Instance.Bounds.Contains(cur);

                if (inMain || inSub)
                {
                    // 鼠标一旦进入过菜单区域，点亮首次进入标记
                    _hasEnteredMenu = true;
                    // 鼠标仍在主菜单或二级子菜单内，重置离开计数
                    _outOfMenuTicks = 0;
                }
                else
                {
                    // 若鼠标尚未曾进入过菜单区域，绝不短时间立即误杀，留出充足的人眼与操作反应时间
                    if (!_hasEnteredMenu)
                    {
                        // 离开计数递增，但使用更宽松的初始静止超时 (如 40 次，约 4 秒未移入才关闭)
                        _outOfMenuTicks++;
                        if (_outOfMenuTicks >= 40) // --硬编码: 未移入时的静止安全超时 40 次 (约 4 秒)--
                        {
                            _mouseTrackerTimer.Stop();
                            _outOfMenuTicks = 0;
                            _hasEnteredMenu = false;
                            this.Hide();
                        }
                        return;
                    }

                    // 鼠标已移出菜单区域 (移回 Excel 单元格或其它窗口)
                    _outOfMenuTicks++;
                    // 离开达到阈值 (连续检测 5 次，即 500ms)，触发自动隐藏
                    if (_outOfMenuTicks >= 5) // --硬编码: 离开判定阈值 5 次 (约 500ms)--
                    {
                        _mouseTrackerTimer.Stop();
                        _outOfMenuTicks = 0;
                        _hasEnteredMenu = false;
                        // 平滑隐藏主菜单
                        this.Hide();
                        // 联动隐藏二级子菜单
                        if (CustomContextSubmenuForm.Instance.Visible)
                        {
                            CustomContextSubmenuForm.Instance.Hide();
                        }
                    }
                }
            }
            catch { }
        }

        /// <summary>
        /// 异步加载 WebView2 环境并导航至 custom_context_menu.html
        /// </summary>
        private async void OnFormLoadAsync(object? sender, EventArgs e)
        {
            // 标记开始初始化并记录起始时间戳，重置损坏标志
            _isInitializing = true;
            _initStartTime = DateTime.Now;
            _isWebViewBroken = false;

            try
            {
                // 1. 获取系统本地 LocalApplicationData 专有缓存目录，避免污染用户业务配置或网盘同步
                string userDataDir = Tool.GetWebView2UserDataFolder("WebView2_ContextMenu");
                // 2. 异步创建 WebView2 运行时环境
                var env = await CoreWebView2Environment.CreateAsync(null, userDataDir);
                // 若等待期间窗体或控件已被释放，直接退出避免操作无效句柄
                if (this.IsDisposed || _webView.IsDisposed) return;

                // 保存环境引用并订阅浏览器主进程退出事件
                _webViewEnv = env;
                env.BrowserProcessExited += OnBrowserProcessExited;

                // 3. 确保 WebView2 控件与环境绑定就绪
                await _webView.EnsureCoreWebView2Async(env);
                // 再次校验控件与 CoreWebView2 内核是否有效就绪
                if (this.IsDisposed || _webView.IsDisposed || _webView.CoreWebView2 == null)
                {
                    // 内核未成功挂载，标记损坏以便下次右键重建
                    _isWebViewBroken = true;
                    _isWebReady = false;
                    return;
                }

                // 记录当前底层 WebView2 浏览器进程 ID 用于后续探活
                _browserProcessId = _webView.CoreWebView2.BrowserProcessId;
                // 订阅进程崩溃与页面导航完成事件，实时感知渲染/浏览器异常
                _webView.CoreWebView2.ProcessFailed += OnWebViewProcessFailed;
                _webView.CoreWebView2.NavigationCompleted += OnNavigationCompleted;

                // 禁用浏览器默认右键菜单，防止出现套娃右键
                _webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = false;
                // 禁用底部状态栏
                _webView.CoreWebView2.Settings.IsStatusBarEnabled = false;

                // 注册 Web 消息接收处理委托
                _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;

                // 确定 HTML 文件路径 (优先读取 DLL 运行目录，回退读取 AppDomain 目录)
                string appDir = Tool.GetAppDirectory();
                string htmlPath = Path.Combine(appDir, "Resources", "custom_context_menu.html");
                if (!File.Exists(htmlPath))
                {
                    htmlPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Resources", "custom_context_menu.html");
                }

                // 校验文件存在并导航加载
                if (File.Exists(htmlPath))
                {
                    _webView.CoreWebView2.Navigate(new Uri(htmlPath).AbsoluteUri);
                }
                else
                {
                    // 找不到菜单页面文件时记录明确错误日志并标记损坏
                    LogHelper.WriteLog($"CustomContextMenuForm 找不到右键菜单页面文件: {htmlPath}");
                    _isWebViewBroken = true;
                    _isWebReady = false;
                }
            }
            catch (Exception ex)
            {
                // 记录初始化异常日志并标记 WebView2 状态损坏
                LogHelper.WriteLog($"CustomContextMenuForm 初始化异常: {ex.Message}");
                _isWebViewBroken = true;
                _isWebReady = false;
            }
            finally
            {
                // 无论成功或异常均结束初始化状态标记
                _isInitializing = false;
            }
        }

        /// <summary>
        /// 响应 WebView2 底层浏览器主进程退出事件：标记损坏并隐匿残留空壳窗口
        /// </summary>
        private void OnBrowserProcessExited(object? sender, CoreWebView2BrowserProcessExitedEventArgs e)
        {
            // 记录浏览器进程退出详情与原 PID
            LogHelper.WriteLog($"[CustomContextMenuForm] WebView2 浏览器进程已退出 (Reason={e.BrowserProcessExitKind}, PID={e.BrowserProcessId})");
            // 置位损坏标志并清空就绪状态与进程 ID
            _isWebViewBroken = true;
            _isWebReady = false;
            _browserProcessId = 0;

            // 若当前菜单恰好处于显示状态，安全切换回 UI 线程隐藏空壳窗体
            if (!this.IsDisposed && this.Visible)
            {
                SafeInvoke(() =>
                {
                    // 停用巡检定时器并隐藏窗口与子菜单
                    _mouseTrackerTimer.Stop();
                    _outOfMenuTicks = 0;
                    this.Hide();
                    if (CustomContextSubmenuForm.Instance.Visible) CustomContextSubmenuForm.Instance.Hide();
                });
            }
        }

        /// <summary>
        /// 响应 WebView2 渲染或浏览器进程崩溃事件：标记损坏待下次右键自动重建
        /// </summary>
        private void OnWebViewProcessFailed(object? sender, CoreWebView2ProcessFailedEventArgs e)
        {
            // 记录进程异常类型与退出原因
            LogHelper.WriteLog($"[CustomContextMenuForm] WebView2 进程异常 (Kind={e.ProcessFailedKind}, Reason={e.Reason})");
            // 标记为已损坏并取消就绪状态
            _isWebViewBroken = true;
            _isWebReady = false;

            // 若为主浏览器进程退出，同步清零 PID
            if (e.ProcessFailedKind == CoreWebView2ProcessFailedKind.BrowserProcessExited)
            {
                _browserProcessId = 0;
            }

            // 若当前菜单正处于可见状态，立即安全隐藏避免展示空白窗体
            if (!this.IsDisposed && this.Visible)
            {
                SafeInvoke(() =>
                {
                    // 停用巡检定时器并隐藏菜单
                    _mouseTrackerTimer.Stop();
                    _outOfMenuTicks = 0;
                    this.Hide();
                    if (CustomContextSubmenuForm.Instance.Visible) CustomContextSubmenuForm.Instance.Hide();
                });
            }
        }

        /// <summary>
        /// 响应页面导航完成事件：捕获 HTML 加载失败并标记为损坏状态
        /// </summary>
        private void OnNavigationCompleted(object? sender, CoreWebView2NavigationCompletedEventArgs e)
        {
            // 若导航未成功，记录具体网络/文件错误码并置位损坏标志
            if (!e.IsSuccess)
            {
                LogHelper.WriteLog($"[CustomContextMenuForm] 菜单页面导航失败 (WebErrorStatus={e.WebErrorStatus})");
                _isWebViewBroken = true;
                _isWebReady = false;
            }
        }

        /// <summary>
        /// 实时探测当前 WebView2 控件及其底层浏览器进程是否健康存活
        /// </summary>
        private bool IsWebViewHealthy()
        {
            // 1. 校验窗体、控件句柄与显式损坏标记
            if (this.IsDisposed || _webView == null || _webView.IsDisposed || _isWebViewBroken)
            {
                return false;
            }

            // 2. 若尚在初始化流程中，检查是否已超过卡死超时阈值
            if (_isInitializing)
            {
                // 超时判定 (10秒未完成视为初始化卡死) --硬编码: WebView2 初始化超时阈值 10 秒--
                if ((DateTime.Now - _initStartTime).TotalSeconds > 10)
                {
                    LogHelper.WriteLog("[CustomContextMenuForm] WebView2 初始化超过 10 秒未完成，判定失效并重建");
                    return false;
                }
                // 正常冷启动等待窗口内，允许继续复用
                return true;
            }

            // 3. 校验 CoreWebView2 内核实例是否存在
            if (_webView.CoreWebView2 == null)
            {
                return false;
            }

            // 4. 读取并探测底层浏览器进程是否仍然存活
            uint pid = 0;
            try
            {
                // 获取浏览器宿主进程 ID (内核异常时可能抛出异常)
                pid = _webView.CoreWebView2.BrowserProcessId;
            }
            catch
            {
                // 无法读取浏览器 PID，判定连接已断裂
                return false;
            }

            // PID 为 0 代表浏览器进程尚未绑定或已退出
            if (pid == 0) return false;

            try
            {
                // 按 PID 查询系统进程状态并确认尚未退出
                using var proc = Process.GetProcessById((int)pid);
                if (proc.HasExited) return false;
            }
            catch
            {
                // 进程不存在或无法访问，说明浏览器进程已终止
                return false;
            }

            // 全部探活校验通过
            return true;
        }

        /// <summary>
        /// 安全销毁已损坏的右键菜单单例，释放定时器与窗体句柄以便重建
        /// </summary>
        private static void ResetBrokenInstance()
        {
            // 取出旧实例并立即清空静态引用，防止重入
            var broken = _instance;
            _instance = null;
            if (broken == null) return;

            try
            {
                // 停用巡检定时器并隐藏旧窗口
                broken._mouseTrackerTimer.Stop();
                if (broken.Visible) broken.Hide();
                // 关闭并释放窗体资源
                broken.Close();
                if (!broken.IsDisposed) broken.Dispose();
            }
            catch (Exception ex)
            {
                // 记录清理旧实例时的容错异常
                LogHelper.WriteLog($"[CustomContextMenuForm] 清理失效实例异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 释放窗体资源时同步解绑 WebView2 环境事件与巡检定时器，防止旧实例内存滞留
        /// </summary>
        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try
                {
                    // 停用并释放鼠标巡检定时器
                    _mouseTrackerTimer.Stop();
                    _mouseTrackerTimer.Dispose();
                }
                catch { }

                try
                {
                    // 解除环境级别的浏览器进程退出事件订阅，避免静态/环境对象持有旧窗体引用
                    if (_webViewEnv != null)
                    {
                        _webViewEnv.BrowserProcessExited -= OnBrowserProcessExited;
                        _webViewEnv = null;
                    }
                }
                catch { }
            }
            // 调用基类释放逻辑
            base.Dispose(disposing);
        }

        /// <summary>
        /// 接收来自前端 Vue 3 的消息并路由调度执行对应动作
        /// </summary>
        private void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                // 兼容读取 String 与 Json 两种数据形态
                string rawJson = "";
                try { rawJson = e.TryGetWebMessageAsString(); } catch { }
                if (string.IsNullOrWhiteSpace(rawJson))
                {
                    try { rawJson = e.WebMessageAsJson; } catch { }
                }
                if (string.IsNullOrWhiteSpace(rawJson)) return;

                // 反序列化为 JsonDocument
                using var doc = JsonDocument.Parse(rawJson);
                var root = doc.RootElement;

                // 读取 action 字符串
                string action = root.TryGetProperty("action", out var actionProp) ? (actionProp.GetString() ?? "") : "";

                // 根据前端指令进行路由分支处理
                switch (action)
                {
                    case "menuReady":
                        // 标记前端已准备好
                        _isWebReady = true;
                        // 若有待发送的上下文数据，立即推送
                        if (_pendingContextData != null)
                        {
                            SendContextToWeb(_pendingContextData);
                            _pendingContextData = null;
                        }
                        break;

                    case "closeMenu":
                        // 隐藏当前右键主菜单及独立二级子菜单
                        SafeInvoke(() =>
                        {
                            // 停止鼠标移出巡检定时器
                            _mouseTrackerTimer.Stop();
                            _outOfMenuTicks = 0;
                            this.Hide();
                            // 同步隐藏二级子菜单
                            if (CustomContextSubmenuForm.Instance.Visible)
                            {
                                CustomContextSubmenuForm.Instance.Hide();
                            }
                        });
                        break;

                    case "openSubmenu":
                        // 呼出独立原生二级子菜单窗体，避免主窗体拓宽导致右上方大背景遮挡与最外层矩形阴影
                        SafeInvoke(() =>
                        {
                            try
                            {
                                // 获取菜单项相对于视口顶部的相对距离
                                double itemTop = root.TryGetProperty("top", out var tProp) ? tProp.GetDouble() : 0;
                                float dpiScale = this.GetDpiScale();
                                // 计算屏幕贴合坐标：X 轴为主菜单右边缘内嵌 1 像素消除接缝，Y 轴为主菜单顶边加上项的相对坐标
                                int anchorX = this.Left + this.Width - (int)Math.Ceiling(1 * dpiScale); // --硬编码: 子菜单贴合X偏移--
                                int anchorY = this.Top + (int)Math.Ceiling(itemTop * dpiScale);
                                // 呼出独立轻量子菜单
                                CustomContextSubmenuForm.Instance.ShowSubmenu(this, new Point(anchorX, anchorY));
                            }
                            catch (Exception ex)
                            {
                                LogHelper.WriteLog($"呼出二级子菜单异常: {ex.Message}");
                            }
                        });
                        break;

                    case "openCopyCabinetSubmenu":
                        // 调度展示【复制当前箱柜到...】的二级分类表列表子菜单
                        SafeInvoke(() =>
                        {
                            try
                            {
                                // 获取菜单项相对于视口顶部的相对距离
                                double itemTop = root.TryGetProperty("top", out var tProp) ? tProp.GetDouble() : 0;
                                // 提取窗体 DPI 缩放比例
                                float dpiScale = this.GetDpiScale();
                                // 计算屏幕贴合坐标：X 轴为主菜单右边缘内嵌 1 像素消除接缝，Y 轴为主菜单顶边加上项的相对坐标
                                int anchorX = this.Left + this.Width - (int)Math.Ceiling(1 * dpiScale); // --硬编码: 子菜单贴合X偏移 1px--
                                int anchorY = this.Top + (int)Math.Ceiling(itemTop * dpiScale);

                                // 获取当前活动工作簿与工作表对象
                                var app = ExcelDnaUtil.Application as dynamic;
                                var wb = app?.ActiveWorkbook;
                                // 读取当前工作表名称
                                string currentSheetName = Convert.ToString(app?.ActiveSheet?.Name)?.Trim() ?? "";

                                // 统一调用汇总展示分类明细方法提取目标候选分类表名称列表（自动排除当前表及系统保留/隐藏模板表）
                                var categorySheetNames = new List<string>();
                                var summaryCategories = ExcelServices.GetCategorySheetsWithCabinetCount();
                                foreach (var cat in summaryCategories)
                                {
                                    string sName = cat.SheetName?.Trim() ?? "";
                                    if (!string.IsNullOrEmpty(sName) &&
                                        !string.Equals(sName, currentSheetName, StringComparison.OrdinalIgnoreCase))
                                    {
                                        // 加入可复制的目标分类列表
                                        categorySheetNames.Add(sName);
                                    }
                                }

                                // 呼出动态分类表子菜单
                                CustomContextSubmenuForm.Instance.ShowCabinetCopySubmenu(this, new Point(anchorX, anchorY), categorySheetNames);
                            }
                            catch (Exception ex)
                            {
                                // 记录呼出复制箱柜二级子菜单异常日志
                                LogHelper.WriteLog($"呼出复制箱柜二级子菜单异常: {ex.Message}");
                            }
                        });
                        break;

                    case "closeSubmenu":
                        // 调度二级子菜单延迟隐藏 (支持移入子菜单防抖取消)
                        SafeInvoke(() =>
                        {
                            try
                            {
                                CustomContextSubmenuForm.Instance.ScheduleHide();
                            }
                            catch { }
                        });
                        break;

                    // 核心业务与原生菜单动作集合
                    case "undoAction":
                    case "redoAction":
                    case "cutComponent":
                    case "copyComponent":
                    case "insertCopiedComponent":
                    case "insertEmptyComponent":
                    case "deleteComponent":
                    case "excelCut":
                    case "excelCopy":
                    case "excelPaste":
                    case "excelInsert":
                    case "excelDelete":
                    // Excel 原生隐藏与取消隐藏动作
                    case "excelHide":
                    case "excelUnhide":
                    // Excel 原生系统自动筛选动作
                    case "excelFilterByValueNative":
                    // 成套多选与同柜查件动作
                    case "excelFilterByValue":
                    case "excelClearFilter":
                    case "createCabinet":
                    case "createCabinetNoDetail":
                    case "batchNewCabinet":
                    case "editCabinet":
                    case "cutCabinet":
                    case "copyCabinet":
                    case "insertCopiedCabinet":
                    case "deleteCabinet":
                    case "reorderCabinet":
                    case "openComponentAttachment":
                    case "searchPricePersonal":
                    case "searchPriceCloud":
                    case "disablePriceSearch":
                    case "openMatchSetting":
                    case "openSmartInput":
                    case "openSummaryAdjustPrice":
                    case "openComponentManage":
                    case "openCabinetAuxCalc":
                    // 恢复此前误删的元器件图纸参数匹配侧边窗口调起分支
                    case "openComponentParamMatch":
                    case "openOnlinePriceSearch":
                    case "switchToNativeMenu":
                    // 元件汇总分布表专属操作
                    case "insertDistributionComponent":
                    case "deleteDistributionComponent":
                    case "filterDistributionRows":
                    case "clearDistributionFilter":
                    case "addToPersonalDb":
                    case "splitComponent":
                    case "deleteCategory":
                    case "viewComponentDistribution":
                        // 收到菜单点击指令：先隐藏主菜单与二级子菜单，后通过 ExcelAsyncUtil.QueueAsMacro 异步执行
                        SafeInvoke(() =>
                        {
                            // 停止巡检定时器
                            _mouseTrackerTimer.Stop();
                            _outOfMenuTicks = 0;
                            this.Hide();
                            // 同步关闭二级子菜单
                            if (CustomContextSubmenuForm.Instance.Visible)
                            {
                                CustomContextSubmenuForm.Instance.Hide();
                            }

                            // 若是切换为原生模式，彻底关闭并释放当前菜单浮窗
                            if (action == "switchToNativeMenu")
                            {
                                try
                                {
                                    this.Close();
                                    _instance = null;
                                }
                                catch { }
                            }

                            // 关键保障：使用 QueueAsMacro 脱离 WebView2 WebMessage 回调上下文，交由 Excel 纯净主线程调度
                            ExcelAsyncUtil.QueueAsMacro(() =>
                            {
                                ExecuteMenuAction(action);
                            });
                        });
                        break;
                }
            }
            catch (Exception ex)
            {
                // 记录消息处理异常日志
                LogHelper.WriteLog($"右键菜单接收消息异常: {ex.Message}");
            }
        }

        // 记录最近一次执行动作的名称与时间戳，防止快速重复调用
        private string _lastActionName = string.Empty;
        private DateTime _lastActionTime = DateTime.MinValue;

        /// <summary>
        /// 执行具体的菜单业务指令 (在 Excel 纯净宏上下文中执行)
        /// </summary>
        private void ExecuteMenuAction(string actionName)
        {
            try
            {
                // 获取当前时间戳
                DateTime now = DateTime.Now;
                // 若 500ms 内重复收到相同指令，直接忽略
                if (string.Equals(_lastActionName, actionName, StringComparison.OrdinalIgnoreCase) && (now - _lastActionTime).TotalMilliseconds < 500)
                {
                    return;
                }
                // 更新最近一次执行状态
                _lastActionName = actionName;
                _lastActionTime = now;

                // 核心修复：执行筛选类动作前，强制解除挂起的复制剪切状态 (清除跑马灯虚线框)
                // 彻底避免用户在复制状态下直接筛选导致 Excel 状态机处于等待粘贴挂起模式、卡住无法输入
                if (actionName == "excelFilterByValueNative" || actionName == "excelFilterByValue" || actionName == "filterDistributionRows" || actionName == "excelClearFilter")
                {
                    try
                    {
                        // 获取 Excel Application 实例
                        dynamic? app = ExcelDnaUtil.Application;
                        // 若处于复制或剪切模式
                        if (app != null && app.CutCopyMode != 0)
                        {
                            // 强制清除复制剪切状态
                            app.CutCopyMode = (Microsoft.Office.Interop.Excel.XlCutCopyMode)0;
                        }
                    }
                    catch { }
                }

                switch (actionName)
                {
                    case "undoAction":
                        // 调度执行撤销
                        ExcelServices.Undo();
                        break;

                    case "redoAction":
                        // 调度执行重做/还原
                        ExcelServices.Redo();
                        break;

                    case "cutComponent":
                        // 调度执行成套专属剪切元件
                        ExcelServices.CutComponentRow();
                        break;

                    case "copyComponent":
                        // 调度执行成套专属复制元件 (含完整参数与Handle)
                        ExcelServices.CopyComponentRow();
                        break;

                    case "insertCopiedComponent":
                        // 调度执行成套专属插入复制/剪切的元件 (跨柜自动置空CadHandle)
                        ExcelServices.InsertCopiedOrCutComponentRow();
                        break;

                    case "insertEmptyComponent":
                        // 调度执行成套专属插入空元器件 (自适应公式与格式)
                        ExcelServices.InsertEmptyComponentRow();
                        break;

                    case "deleteComponent":
                        // 调度执行成套专属删除元件 (防#REF!损坏并自动重排序号)
                        ExcelServices.DeleteComponentRow();
                        break;

                    case "excelCut":
                        // 调度执行 Excel 原生剪切指令
                        try
                        {
                            // 获取 Excel 宿主动态句柄
                            dynamic? dynApp = ExcelDnaUtil.Application;
                            // 优先通过 CommandBars 执行标准 Cut MSO 动作
                            dynApp?.CommandBars?.ExecuteMso("Cut");
                        }
                        catch
                        {
                            // 容错回退：直接对当前选区执行 Cut
                            try { ((dynamic?)ExcelDnaUtil.Application)?.Selection?.Cut(); } catch { }
                        }
                        break;

                    case "excelCopy":
                        // 调度执行 Excel 原生复制指令
                        try
                        {
                            // 获取 Excel 宿主动态句柄
                            dynamic? dynApp = ExcelDnaUtil.Application;
                            // 优先通过 CommandBars 执行标准 Copy MSO 动作
                            dynApp?.CommandBars?.ExecuteMso("Copy");
                        }
                        catch
                        {
                            // 容错回退：直接对当前选区执行 Copy
                            try { ((dynamic?)ExcelDnaUtil.Application)?.Selection?.Copy(); } catch { }
                        }
                        break;

                    case "excelPaste":
                        // 调度执行 Excel 原生粘贴指令
                        try
                        {
                            // 获取 Excel 宿主动态句柄
                            dynamic? dynApp = ExcelDnaUtil.Application;
                            // 优先通过 CommandBars 执行标准 Paste MSO 动作
                            dynApp?.CommandBars?.ExecuteMso("Paste");
                        }
                        catch
                        {
                            // 容错回退：对当前活动工作表执行 Paste
                            try { ((dynamic?)ExcelDnaUtil.Application)?.ActiveSheet?.Paste(); } catch { }
                        }
                        break;

                    case "excelInsert":
                        // 调度执行 Excel 原生“插入...”对话框指令
                        try
                        {
                            // 获取 Excel 宿主动态句柄
                            dynamic? dynApp = ExcelDnaUtil.Application;
                            // 优先通过 CommandBars 调起插入单元格对话框
                            dynApp?.CommandBars?.ExecuteMso("CellsInsertDialog");
                        }
                        catch
                        {
                            // 容错回退：通过内置对话框枚举展示插入窗口
                            try { ((dynamic?)ExcelDnaUtil.Application)?.Dialogs[Microsoft.Office.Interop.Excel.XlBuiltInDialog.xlDialogInsert].Show(); } catch { }
                        }
                        break;

                    case "excelDelete":
                        // 调度执行 Excel 原生“删除...”对话框指令
                        try
                        {
                            // 获取 Excel 宿主动态句柄
                            dynamic? dynApp = ExcelDnaUtil.Application;
                            // 优先通过 CommandBars 调起删除单元格对话框
                            dynApp?.CommandBars?.ExecuteMso("CellsDeleteDialog");
                        }
                        catch
                        {
                            // 容错回退：通过内置对话框枚举展示删除窗口
                            try { ((dynamic?)ExcelDnaUtil.Application)?.Dialogs[Microsoft.Office.Interop.Excel.XlBuiltInDialog.xlDialogEditDelete].Show(); } catch { }
                        }
                        break;

                    case "deleteCategory":
                        // 调度执行删除分类业务 (在项目信息表中智能弹出批量删除，在分类表中执行当前删除)
                        ExcelServices.DeleteCurrentCategory();
                        break;

                    case "excelHide":
                        // 调度业务服务层执行 Excel 原生隐藏 (严格遵守规则 3：Excel 操作统一收敛于 ExcelServices)
                        ExcelServices.ExecuteNativeHide();
                        break;

                    case "excelUnhide":
                        // 调度业务服务层执行 Excel 原生取消隐藏 (严格遵守规则 3：Excel 操作统一收敛于 ExcelServices)
                        ExcelServices.ExecuteNativeUnhide();
                        break;

                    case "excelFilterByValueNative":
                        // 调度业务服务层执行 Excel 原生自动筛选 (严格遵守规则 3：Excel 操作统一收敛于 ExcelServices)
                        ExcelServices.ExecuteNativeFilterBySelection();
                        break;

                    case "excelFilterByValue":
                        // 调度业务层执行“成套多选行当前列筛选与同箱柜高亮标记”
                        ExcelServices.FilterComponentsBySelection();
                        break;

                    case "excelClearFilter":
                        // 调度业务层执行“清除筛选并双轨恢复全貌”
                        ExcelServices.ClearComponentFilter();
                        break;

                    case "createCabinet":
                        // 调度业务层执行“新建箱柜”
                        ExcelServices.CreateNewCabinetFromSelection();
                        break;

                    case "createCabinetNoDetail":
                        // 调度业务层执行“新建无明细箱柜”
                        ExcelServices.CreateNewCabinetNoDetailFromSelection();
                        break;

                    case "batchNewCabinet":
                        // 调度业务层弹出“批建箱柜”窗口
                        ExcelServices.ShowBatchNewCabinetDialog();
                        break;

                    case "editCabinet":
                        // 调度业务层弹出“编辑箱柜信息”窗口
                        ExcelServices.ShowEditCabinetDialog();
                        break;

                    case "cutCabinet":
                        // 调度业务层执行“剪切箱柜”
                        ExcelServices.CutCurrentCabinet();
                        break;

                    case "copyCabinet":
                        // 调度业务层执行“复制箱柜”
                        ExcelServices.CopyCurrentCabinet();
                        break;

                    case "insertCopiedCabinet":
                        // 调度业务层执行“插入复制的箱柜”
                        ExcelServices.InsertCopiedCabinet();
                        break;

                    case "deleteCabinet":
                        // 调度业务层执行“删除箱柜”
                        ExcelServices.DeleteCabinetFromSelection();
                        break;

                    case "reorderCabinet":
                        // 调度业务层弹出“箱柜调序”窗口
                        ExcelServices.ShowCabinetReorderDialog();
                        break;

                    case "openComponentAttachment":
                        // 调度业务层打开当前行元器件的选配配套附件浮窗
                        ExcelServices.ShowComponentAttachmentOverlay();
                        break;

                    case "searchPricePersonal":
                        // 调度业务层在当前活动行弹出物料搜索下拉悬浮窗 (指定数据源为本地个人库)
                        ExcelServices.ShowPriceSearchOverlay("personal");
                        break;

                    case "searchPriceCloud":
                        // 调度业务层在当前活动行弹出物料搜索下拉悬浮窗 (指定数据源为云端公共库)
                        ExcelServices.ShowPriceSearchOverlay("cloud");
                        break;

                    case "disablePriceSearch":
                        // 调度业务层快速关闭物料搜索功能并隐藏下拉悬浮窗
                        ExcelServices.DisablePriceSearch();
                        break;

                    case "openMatchSetting":
                        // 打开“元器件物料匹配与品牌规则设置”窗口
                        ExcelServices.ShowComponentMatchDialog();
                        break;

                    case "openSmartInput":
                        // 打开“智能输入配置”窗口
                        ExcelServices.ShowSmartInputDialog();
                        break;

                    case "openSummaryAdjustPrice":
                        // 打开“汇总调价”窗口
                        ExcelServices.ShowSummaryAdjustPriceDialog();
                        break;

                    case "openComponentManage":
                        // 打开“元器件数据管理”窗口
                        ExcelServices.ShowComponentManageDialog();
                        break;

                    case "openCabinetAuxCalc":
                        // 打开“智能辅材与壳体计算”窗口
                        ExcelServices.ShowCabinetAuxCalcDialog();
                        break;

                    case "openComponentParamMatch":
                        // 打开“元器件图纸参数匹配 (200x800)”侧边浮窗
                        ExcelServices.ShowComponentParamMatchDialog();
                        break;

                    case "openOnlinePriceSearch":
                        // 打开“在线查价与静默回写 (电气天下/天工)”窗口
                        ExcelServices.ShowOnlinePriceSearchDialog();
                        break;

                    case "insertDistributionComponent":
                        // 调度业务层执行【元件汇总分布表】插入新元件行
                        ExcelServices.InsertDistributionComponentRow();
                        break;

                    case "deleteDistributionComponent":
                        // 调度业务层执行【元件汇总分布表】删除选中元件行
                        ExcelServices.DeleteDistributionComponentRows();
                        break;

                    case "filterDistributionRows":
                        // 调度业务层执行【元件汇总分布表】选中行聚焦筛选 (自动隐藏全空箱柜)
                        ExcelServices.FocusFilterDistributionRows();
                        break;

                    case "clearDistributionFilter":
                        // 调度业务层执行【元件汇总分布表】清除筛选恢复全貌
                        ExcelServices.ClearDistributionFilter();
                        break;

                    case "addToPersonalDb":
                        // 调度业务层执行“添加到本地个人库”核对与入库
                        ExcelServices.OpenAddToPersonalDbDialog();
                        break;

                    case "splitComponent":
                        // 调度业务层执行“拆分改型元件”工作台
                        ExcelServices.OpenComponentSplitDialog();
                        break;

                    case "viewComponentDistribution":
                        // 调度业务服务层弹出“元器件分布穿透看板”
                        ExcelServices.ShowComponentDistributionDialog(_lastContextRow);
                        break;

                    case "switchToNativeMenu":
                        // 1. 静默切换为 Excel 原生右键菜单模式并清理 CommandBars 残留
                        ExcelEventManager.SetContextMenuModeSilent(false);
                        // 2. 联动刷新顶部 Ribbon“右键菜单模式”按钮为弹起状态
                        RibbonController.InvalidateRibbon();
                        break;
                }
            }
            catch (Exception ex)
            {
                // 记录业务执行异常日志
                LogHelper.WriteLog($"执行菜单动作 [{actionName}] 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 将上下文数据包推送到前端 Vue 3
        /// </summary>
        private void SendContextToWeb(object data)
        {
            SafeInvoke(() =>
            {
                try
                {
                    // 校验 WebView 状态
                    if (_webView != null && !_webView.IsDisposed && _webView.CoreWebView2 != null)
                    {
                        // 序列化上下文数据为 JSON 字符串
                        string json = JsonSerializer.Serialize(data, JsonOptions);
                        // 发送 Web 消息至前端 (使用 PostWebMessageAsString)
                        _webView.CoreWebView2.PostWebMessageAsString(json);
                    }
                    else
                    {
                        // 内核已丢失时记录日志并标记损坏，触发下次弹出自动重建
                        LogHelper.WriteLog("[CustomContextMenuForm] 推送上下文失败：CoreWebView2 为空，已标记实例失效");
                        _isWebViewBroken = true;
                        _isWebReady = false;
                    }
                }
                catch (Exception ex)
                {
                    // 记录数据推送异常并标记损坏，防止空壳菜单残留
                    LogHelper.WriteLog($"推送上下文至右键菜单异常: {ex.Message}");
                    _isWebViewBroken = true;
                    _isWebReady = false;
                }
            });
        }

        /// <summary>
        /// 跨线程安全调度
        /// </summary>
        private void SafeInvoke(Action action)
        {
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
        /// 在屏幕指定坐标处弹出业务专属右键菜单
        /// </summary>
        public static void ShowMenu(Point screenPos, string sheetName, string cellAddress, int row, int column, bool isAboveFirstDet)
        {
            try
            {
                // 校验实例存在、未释放且 WebView2 进程健康存活，否则自动销毁并重建
                if (_instance == null || _instance.IsDisposed || !_instance.IsWebViewHealthy())
                {
                    // 若旧实例存在但健康检查失败，先写日志并彻底销毁旧实例
                    if (_instance != null && !_instance.IsDisposed)
                    {
                        LogHelper.WriteLog("[CustomContextMenuForm] 检测到右键菜单 WebView2 实例已失效，正在自动重建");
                        ResetBrokenInstance();
                    }
                    // 创建全新的右键菜单单例
                    _instance = new CustomContextMenuForm();
                }

                // 记录最近一次右键上下文
                _lastContextRow = row;
                _lastContextSheetName = sheetName ?? string.Empty;

                // 判定当前工作表是否为“元件汇总表”或包含“元件汇总”的报表
                bool isSummarySheet = string.Equals(sheetName?.Trim(), ComponentMatchDefaults.ComponentSummarySheetName, StringComparison.OrdinalIgnoreCase) ||
                                      (sheetName != null && sheetName.Trim().Contains("元件汇总"));

                // 判定当前工作表是否为“元件汇总分布表”
                bool isDistributionSheet = string.Equals(sheetName?.Trim(), ExcelServices.DistributionSheetName, StringComparison.OrdinalIgnoreCase);

                // 准备上下文传输数据
                var contextData = new
                {
                    action = "initContext",
                    sheetName = sheetName,
                    cellAddress = cellAddress,
                    row = row,
                    column = column,
                    isAboveFirstDet = isAboveFirstDet,
                    // 标记当前活动表是否为元件汇总表
                    isSummarySheet = isSummarySheet,
                    // 标记当前活动表是否为元件汇总分布表
                    isDistributionSheet = isDistributionSheet,
                    canUndo = ExcelServices.CanUndo,
                    canRedo = ExcelServices.CanRedo,
                    undoName = ExcelServices.CurrentUndoName ?? "撤销",
                    redoName = ExcelServices.CurrentRedoName ?? "还原"
                };

                // 获取当前屏幕可用工作区域
                Screen currentScreen = Screen.FromPoint(screenPos);
                Rectangle workArea = currentScreen.WorkingArea;

                // 每次显示前重置为标准尺寸：
                // 1. 元件汇总分布表 (专属6项)：165px
                // 2. 元件汇总表 (全局大单表，含查看分布)：245px
                // 3. 分类表顶部箱柜汇总区 (isAboveFirstDet == true)：385px
                // 4. 分类表明细元器件插槽区 (isAboveFirstDet == false)：445px (隐藏禁用的新建箱柜后紧凑自适应)
                int standardHeight = isDistributionSheet ? 175 : (isSummarySheet ? 245 : (isAboveFirstDet ? 412 : 445)); // --硬编码: 右键菜单标准高度 (分布表 175px, 汇总表 245px, 顶部箱柜 412px, 明细表 445px)--
                // 若工作区高度受限 (如低分辨率笔记本屏幕)，自适应贴合可用工作区
                int targetHeight = Math.Min(standardHeight, workArea.Height - 10);
                // 获取当前窗体 DPI 缩放比率并计算标准物理宽度
                float dpiScale = _instance.GetDpiScale();
                int standardWidth = (int)Math.Ceiling(250 * dpiScale); // --硬编码: 初始标准宽度 250px--
                // 设置窗口实际物理尺寸
                _instance.Size = new Size(standardWidth, targetHeight);

                // 初始坐标偏移 2 像素防止挡住鼠标
                int x = screenPos.X + 2;
                int y = screenPos.Y + 2;

                // 防止右侧超出屏幕边缘
                if (x + _instance.Width > workArea.Right)
                {
                    x = Math.Max(workArea.Left, screenPos.X - _instance.Width - 2);
                }

                // 防止底部超出屏幕边缘
                if (y + _instance.Height > workArea.Bottom)
                {
                    y = Math.Max(workArea.Top, screenPos.Y - _instance.Height - 2);
                }

                // 设置窗体绝对物理坐标
                _instance.Location = new Point(x, y);

                // 若前端已就绪，立即推送上下文数据
                if (_instance._isWebReady)
                {
                    _instance.SendContextToWeb(contextData);
                }
                else
                {
                    // 暂存待页面就绪后推送
                    _instance._pendingContextData = contextData;
                }

                // 每次弹出主菜单前确保隐藏历史残留的二级子菜单
                if (CustomContextSubmenuForm.Instance.Visible)
                {
                    CustomContextSubmenuForm.Instance.Hide();
                }

                // 显示窗口并置顶
                if (!_instance.Visible)
                {
                    _instance.Show();
                }
                _instance.BringToFront();
                _instance.Activate();

                // 每次显示前重置移出离开计数并启动巡检定时器 (提供初始 200ms 防误触缓冲期)
                // 每次显示前重置移出离开计数与首次进入标记
                _instance._hasEnteredMenu = false;
                _instance._outOfMenuTicks = 0;
                _instance._mouseTrackerTimer.Start();
            }
            catch (Exception ex)
            {
                // 记录弹窗异常
                LogHelper.WriteLog($"弹出自定义右键菜单异常: {ex.Message}");
            }
        }
    }
}
