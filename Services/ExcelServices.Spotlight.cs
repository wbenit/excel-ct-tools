using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using ExcelAddInDemo.Forms;
using ExcelAddInDemo.Models;
using ExcelDna.Integration;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 核心业务服务分部类：聚光灯 (Spotlight) 工业级高亮引擎
    /// 基于 Win32 GDI Region 穿透半透明浮窗与原生窗口消息钩子，实现 0 侵入、无损撤销栈的十字行列高亮
    /// </summary>
    public static partial class ExcelServices
    {
        #region Win32 API 声明与常量

        // 窗口矩形结构体
        [StructLayout(LayoutKind.Sequential)]
        private struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
            public int Width => Right - Left;
            public int Height => Bottom - Top;
        }

        // 二维坐标点结构体
        [StructLayout(LayoutKind.Sequential)]
        private struct POINT
        {
            public int X;
            public int Y;
        }

        // 子窗口枚举委托
        private delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        // 枚举子窗口 API
        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

        // 获取窗口类名 API
        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        // 获取窗口客户区矩形 API
        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool GetClientRect(IntPtr hWnd, out RECT lpRect);

        // 获取窗口绝对屏幕矩形 API
        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        // 将窗口客户区坐标换算为屏幕绝对物理坐标 API
        [DllImport("user32.dll")]
        private static extern bool ClientToScreen(IntPtr hWnd, ref POINT lpPoint);

        // 判断窗口是否处于可见状态 API
        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        // 获取当前系统前台获得焦点的窗口句柄 API
        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        // 获取窗口所属进程 PID API
        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        // 获取当前宿主进程自身 PID API
        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentProcessId();

        // 设置窗口剪裁区域 (Win32 GDI Region) API
        [DllImport("user32.dll")]
        private static extern int SetWindowRgn(IntPtr hWnd, IntPtr hRgn, bool bRedraw);

        // 控制窗口显隐状态 API
        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        // 创建矩形区域 API
        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateRectRgn(int nLeftRect, int nTopRect, int nRightRect, int nBottomRect);

        // 组合区域 API
        [DllImport("gdi32.dll")]
        private static extern int CombineRgn(IntPtr hrgnDest, IntPtr hrgnSrc1, IntPtr hrgnSrc2, int fnCombineMode);

        // 删除 GDI 区域对象 API
        [DllImport("gdi32.dll")]
        private static extern bool DeleteObject(IntPtr hObject);

        // 区域组合方式常量：并集 (OR)
        private const int RGN_OR = 2;
        // 区域组合方式常量：差集 (DIFF) (用于排除当前单元格)
        private const int RGN_DIFF = 4;
        // 窗口显示隐藏常量：隐藏
        private const int SW_HIDE = 0;

        // 设置窗口属性 64 位 API (用于绑定 Owner 窗口句柄)
        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtr")]
        private static extern IntPtr SetWindowLongPtr64(IntPtr hWnd, int nIndex, IntPtr dwNewLong);

        // 设置窗口属性 32 位 API
        [DllImport("user32.dll", EntryPoint = "SetWindowLong")]
        private static extern int SetWindowLong32(IntPtr hWnd, int nIndex, int dwNewLong);

        // Win32 GWLP_HWNDPARENT 常量：设置所有者窗口 (Owner Window)
        private const int GWLP_HWNDPARENT = -8;

        // 获取顶级根窗口标志常量
        private const uint GA_ROOT = 2;

        // 获取上一兄弟窗口(Z序更高)命令常量
        private const uint GW_HWNDPREV = 3;

        // SetWindowPos 顶部基准句柄与控制标志常量
        private static readonly IntPtr HWND_TOP = IntPtr.Zero;
        private const uint SWP_NOSIZE = 0x0001;
        private const uint SWP_NOMOVE = 0x0002;
        private const uint SWP_NOZORDER = 0x0004;
        private const uint SWP_NOACTIVATE = 0x0010;
        private const uint SWP_SHOWWINDOW = 0x0040;

        // 获取所属顶级窗口句柄 API
        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr hwnd, uint gaFlags);

        // 判断句柄是否为有效操作系统窗口 API
        [DllImport("user32.dll")]
        private static extern bool IsWindow(IntPtr hWnd);

        // 判断窗口是否处于最小化状态 API
        [DllImport("user32.dll")]
        private static extern bool IsIconic(IntPtr hWnd);

        // 按 Z 序遍历相邻窗口句柄 API
        [DllImport("user32.dll")]
        private static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);

        // 原子化调整窗口坐标、尺寸与 Z 序 API
        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);

        #endregion

        #region 静态生命周期字段

        // 聚光灯无边框穿透浮窗实例
        private static SpotlightOverlayForm? _spotlightForm = null;

        // EXCEL7 视口窗口原生消息监听钩子 (仅监听视口自身，严禁挂钩 XLMAIN 顶级主窗口防范死锁)
        private static ExcelWindowHook? _hookExcel7 = null;

        // 当前缓存的 EXCEL7 视口窗口句柄
        private static IntPtr _currentExcel7Hwnd = IntPtr.Zero;

        // 当前浮窗绑定的 XLMAIN 所有者窗口句柄
        private static IntPtr _currentOwnerHwnd = IntPtr.Zero;

        // 当前聚光灯运行激活状态
        private static bool _isSpotlightEnabled = false;

        // 刷新位置防重入标志位，消除死循环瀑布
        private static bool _isUpdatingPosition = false;

        // 是否处于工作簿关闭或失活过渡期 (期间禁止守护定时器调用 COM)
        private static bool _isInTransition = false;

        // 过渡期纯 Win32 冷却截止时间戳 (UTC Ticks)
        private static long _transitionCooldownUntilTick = 0;

        // 是否因选区滚出视口或非网格页而暂时隐藏 (防止每 120ms 空转 COM)
        private static bool _hiddenDueToOffscreen = false;

        // 前台焦点守护检测定时器，检测用户是否切到了微信等其他软件 (120ms 极轻量轮询)
        private static System.Windows.Forms.Timer? _foregroundGuardTimer = null;

        // 工作簿激活恢复单例防抖定时器 (防止快速切换工作簿并发重入)
        private static System.Windows.Forms.Timer? _resumeDebounceTimer = null;

        // 常规守护轮询间隔毫秒数
        private const int NormalGuardIntervalMs = 120; // --硬编码: 前台焦点轮询间隔 120毫秒--

        // 过渡期低频守护轮询间隔毫秒数
        private const int TransitionGuardIntervalMs = 400; // --硬编码: 过渡期纯Win32守望间隔 400毫秒--

        // 过渡期冷却窗口时长毫秒数
        private const int TransitionCooldownMs = 450; // --硬编码: 工作簿过渡期冷却时长 450毫秒--

        // Z 序邻近探测最大步数上限
        private const int ZOrderProbeLimit = 15; // --硬编码: Z序探测步数上限15步--

        // 线程安全互斥锁
        private static readonly object _spotlightSyncRoot = new object();

        // 聚光灯设置面板宿主窗口单例实例
        private static Forms.SpotlightSettingForm? _spotlightSettingForm = null;

        // 临时实时预览配置覆盖对象 (用于设置面板滑动调色时的即时反馈)
        private static SpotlightConfig? _previewConfigOverride = null;

        #endregion

        #region 公开控制属性与方法

        /// <summary>
        /// 查询当前聚光灯是否处于开启状态
        /// </summary>
        public static bool IsSpotlightEnabled => _isSpotlightEnabled;

        /// <summary>
        /// 启动并弹出基于 WebView2 + Vue 3 的聚光灯外观个性化设置窗口 (非模态)
        /// </summary>
        public static void ShowSpotlightSettingDialog()
        {
            try
            {
                // 以标准非模态方式展示聚光灯设置面板，保持 Excel 处于可交互编辑状态
                ShowModelessForm(ref _spotlightSettingForm, () => new Forms.SpotlightSettingForm());
            }
            catch (Exception ex)
            {
                // 捕获异常防止崩溃闪退
                MessageBox.Show($"弹出聚光灯设置窗口失败: {ex.Message}", "系统提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 立即应用聚光灯新配置并刷新 Excel 视图中的高亮形态
        /// </summary>
        /// <param name="config">可选指定的新配置</param>
        public static void ApplySpotlightConfig(SpotlightConfig? config = null)
        {
            // 清除临时预览覆盖状态
            _previewConfigOverride = null;

            // 若提供了配置则更新全局单例
            if (config != null)
            {
                // 全局持久化更新
                SpotlightConfig.UpdateCurrent(config);
            }

            // 若聚光灯当前已激活，立即应用最新样式与几何区域
            if (_isSpotlightEnabled && _spotlightForm != null && !_spotlightForm.IsDisposed)
            {
                // 应用持久化样式与半透明度
                _spotlightForm.ApplyStyleFromConfig();

                // 强制重新计算高亮位置并刷新窗口 GDI Region
                UpdateSpotlightPosition(null);
            }
        }

        /// <summary>
        /// 针对指定配置进行临时实时联动预览 (拖动滑块/切模式/选色时即时触发)
        /// </summary>
        /// <param name="tempConfig">临时预览配置</param>
        public static void ApplyTemporarySpotlightStyle(SpotlightConfig tempConfig)
        {
            // 校验临时配置有效性
            if (tempConfig == null) return;

            // 记录当前临时预览配置引用
            _previewConfigOverride = tempConfig;

            // 若聚光灯处于开启状态，立即在浮窗上呈现临时色彩与半透明度
            if (_isSpotlightEnabled && _spotlightForm != null && !_spotlightForm.IsDisposed)
            {
                // 即时应用临时颜色与透明度
                _spotlightForm.ApplyStyle(tempConfig.ColorHex, tempConfig.Opacity);

                // 强制重新计算几何区域 (以防模式改变或活动格镂空切换)
                UpdateSpotlightPosition(null);
            }
        }

        /// <summary>
        /// 撤销临时预览并还原至当前正式生效的持久化配置
        /// </summary>
        public static void CancelPreviewSpotlight()
        {
            // 清空临时预览配置引用
            _previewConfigOverride = null;

            // 若聚光灯处于开启状态，立即重置为持久化样式
            if (_isSpotlightEnabled && _spotlightForm != null && !_spotlightForm.IsDisposed)
            {
                // 还原持久化样式
                _spotlightForm.ApplyStyleFromConfig();

                // 刷新高亮几何区域
                UpdateSpotlightPosition(null);
            }
        }

        /// <summary>
        /// 快捷切换聚光灯高亮模式 (十字 / 仅行 / 仅列)
        /// </summary>
        /// <param name="mode">目标高亮模式</param>
        public static void SetSpotlightMode(SpotlightMode mode)
        {
            // 获取当前有效配置
            var cfg = SpotlightConfig.Current;

            // 修改模式
            cfg.Mode = mode;

            // 写入本地持久化
            cfg.SaveToDisk();

            // 若未开启聚光灯，顺便自动开启
            if (!_isSpotlightEnabled)
            {
                // 开启聚光灯
                EnableSpotlight();
            }
            else
            {
                // 刷新生效
                ApplySpotlightConfig(cfg);
            }
        }

        /// <summary>
        /// 切换聚光灯开启/关闭状态 (提供给 Ribbon 按钮与快捷键调用)
        /// </summary>
        public static void ToggleSpotlight()
        {
            // 依据当前激活状态取反流转
            if (_isSpotlightEnabled)
            {
                // 若当前已开启则执行关闭
                DisableSpotlight();
            }
            else
            {
                // 若当前为关闭则执行开启
                EnableSpotlight();
            }
        }

        /// <summary>
        /// 开启聚光灯功能，初始化穿透浮窗与视口消息钩子
        /// </summary>
        public static void EnableSpotlight()
        {
            lock (_spotlightSyncRoot)
            {
                try
                {
                    // 标记当前聚光灯激活状态为 true
                    _isSpotlightEnabled = true;
                    // 重置过渡与离屏状态标志
                    _isInTransition = false;
                    _hiddenDueToOffscreen = false;
                    // 同步并持久化配置对象到磁盘
                    SpotlightConfig.Current.IsEnabled = true;
                    SpotlightConfig.Current.SaveToDisk();

                    // 通知 Ribbon 刷新按钮选中状态
                    RibbonController.InvalidateRibbon();

                    // 检查 Excel 宿主与工作簿是否已就绪 (空启动或调试初始化阶段工作簿为0)
                    dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                    // 校验 Application 对象非空
                    if (app == null) return;

                    // 检测当前是否有任何已打开的工作簿
                    bool isReady = false;
                    try
                    {
                        // 读取 Workbooks 集合总数及活动窗口
                        isReady = (app.Workbooks != null && app.Workbooks.Count > 0 && app.ActiveWindow != null);
                    }
                    catch
                    {
                        // 启动初期 COM 消息泵未就绪时可能抛异常，静默拦截
                        isReady = false;
                    }

                    // 启动前台焦点守护定时器，时刻检测切出切回状态
                    StartForegroundGuard(NormalGuardIntervalMs);

                    // 若当前暂无打开的工作簿 (如纯空启动调试)，保持激活状态退出，后续打开表格时自愈
                    if (!isReady)
                    {
                        // 记录未就绪等待自愈日志
                        LogHelper.WriteLog("[Spotlight] 暂无活动工作簿，保持激活状态待表格打开后自愈");
                        return;
                    }

                    // 1. 初始化穿透浮窗并确保句柄建立
                    EnsureSpotlightFormCreated();

                    // 2. 绑定当前活动 EXCEL7 视口并挂载原生消息监听
                    AttachExcelHooks();

                    // 3. 立即触发一次坐标与区域高亮刷新
                    UpdateSpotlightPosition(null);

                    // 记录开启成功日志
                    LogHelper.WriteLog("[Spotlight] 聚光灯功能已开启");
                }
                catch (Exception ex)
                {
                    // 即使首次刷新产生临时状态波动，保持开启状态以允许在后续单元格切换中自愈
                    LogHelper.WriteLog($"[Spotlight] 开启聚光灯过程异常 (非致命): {ex.Message}");
                    // 通知 Ribbon 依然展示最新状态
                    RibbonController.InvalidateRibbon();
                }
            }
        }

        /// <summary>
        /// 关闭聚光灯功能，安全隐匿浮窗并释放消息钩子
        /// </summary>
        public static void DisableSpotlight()
        {
            lock (_spotlightSyncRoot)
            {
                try
                {
                    // 标记关闭状态
                    _isSpotlightEnabled = false;
                    // 同步并持久化配置对象为禁用
                    SpotlightConfig.Current.IsEnabled = false;
                    SpotlightConfig.Current.SaveToDisk();

                    // 停止前台焦点守护定时器
                    StopForegroundGuard();
                    // 停止并销毁激活恢复防抖定时器
                    StopResumeDebounceTimer();

                    // 1. 解除原生消息钩子
                    DetachExcelHooks();

                    // 2. 隐匿并安全销毁穿透浮窗
                    HideSpotlightOverlay();
                    if (_spotlightForm != null)
                    {
                        // 销毁窗体资源
                        _spotlightForm.Dispose();
                        _spotlightForm = null;
                    }

                    // 重置缓存视口与所有者句柄及状态标志
                    _currentExcel7Hwnd = IntPtr.Zero;
                    _currentOwnerHwnd = IntPtr.Zero;
                    _isInTransition = false;
                    _hiddenDueToOffscreen = false;

                    // 通知 Ribbon 刷新按钮复选状态
                    RibbonController.InvalidateRibbon();

                    // 记录停用日志
                    LogHelper.WriteLog("[Spotlight] 聚光灯功能已关闭");
                }
                catch (Exception ex)
                {
                    // 记录关闭过程异常
                    LogHelper.WriteLog($"[Spotlight] 关闭聚光灯异常: {ex.Message}");
                }
            }
        }

        /// <summary>
        /// 在工作簿关闭或跨窗口销毁临界期间，临时隐匿聚光灯浮窗并安全解绑视口钩子，杜绝 COM 重入死锁与界面卡顿
        /// </summary>
        public static void TemporarilyHideSpotlightForTransition()
        {
            try
            {
                // 若未开启聚光灯功能直接安全返回
                if (!_isSpotlightEnabled) return;

                // 停止可能排队中的激活恢复防抖定时器
                StopResumeDebounceTimer();

                // 安全解绑当前挂载的视口钩子，防止对即将销毁的 HWND 进行消息拦截
                DetachExcelHooks();
                // 清空缓存的视口句柄，待恢复后重新探测
                _currentExcel7Hwnd = IntPtr.Zero;

                // 统一隐匿浮窗并同步托管 Visible 状态
                HideSpotlightOverlay();

                // 主动解除与即将关闭工作簿 XLMAIN 的 Owner 绑定，防止操作系统连带销毁浮窗句柄
                if (_spotlightForm != null && !_spotlightForm.IsDisposed && _spotlightForm.IsHandleCreated)
                {
                    // 清空原生 Owner 句柄归零
                    SetWindowOwner(_spotlightForm.Handle, IntPtr.Zero);
                }
                // 清空缓存的所有者句柄记录
                _currentOwnerHwnd = IntPtr.Zero;

                // 标记进入纯 Win32 过渡期并设定冷却截止时间，杜绝 COM 竞争等待转圈
                _isInTransition = true;
                _hiddenDueToOffscreen = false;
                _transitionCooldownUntilTick = DateTime.UtcNow.Ticks + TimeSpan.FromMilliseconds(TransitionCooldownMs).Ticks;

                // 切换为低频纯 Win32 守望模式 (不调用任何 COM)，确保取消关闭对话框后可自愈恢复
                StartForegroundGuard(TransitionGuardIntervalMs);
            }
            catch { }
        }

        /// <summary>
        /// 使用单例防抖定时器延迟调度工作簿切回后的聚光灯恢复，避免快速连切引发竞争
        /// </summary>
        /// <param name="delayMs">防抖延迟毫秒数</param>
        public static void ScheduleSpotlightResumeAfterTransition(int delayMs = 150) // --硬编码: 工作簿激活恢复默认延迟 150毫秒--
        {
            try
            {
                // 若未开启聚光灯功能直接退出
                if (!_isSpotlightEnabled) return;

                // 懒初始化单例防抖定时器
                if (_resumeDebounceTimer == null)
                {
                    _resumeDebounceTimer = new System.Windows.Forms.Timer();
                    // 绑定单次到期恢复回调
                    _resumeDebounceTimer.Tick += ResumeDebounceTimer_Tick;
                }

                // 重置计时间隔并重新启动防抖计时
                _resumeDebounceTimer.Stop();
                _resumeDebounceTimer.Interval = Math.Max(30, delayMs); // --硬编码: 最小防抖下限 30毫秒--
                _resumeDebounceTimer.Start();
            }
            catch { }
        }

        /// <summary>
        /// 激活恢复防抖定时器到期回调
        /// </summary>
        private static void ResumeDebounceTimer_Tick(object? sender, EventArgs e)
        {
            // 停止单次防抖定时器
            _resumeDebounceTimer?.Stop();
            // 触发安全平滑恢复流程
            ResumeSpotlightAfterTransition();
        }

        /// <summary>
        /// 跨工作簿切换或窗口关闭完成并稳定后，安全平滑恢复聚光灯服务
        /// </summary>
        public static void ResumeSpotlightAfterTransition()
        {
            try
            {
                // 若未开启聚光灯功能直接安全返回
                if (!_isSpotlightEnabled) return;

                // 停止尚未触发的恢复防抖定时器
                _resumeDebounceTimer?.Stop();

                // 退出过渡期并重置离屏标记
                _isInTransition = false;
                _hiddenDueToOffscreen = false;

                // 恢复常规 120ms 前台焦点守护定时器
                StartForegroundGuard(NormalGuardIntervalMs);

                // 触发一次平滑位置计算与高亮渲染
                UpdateSpotlightPosition(null);
            }
            catch { }
        }

        /// <summary>
        /// 响应活动单元格改变或视口变动，重新计算并刷新聚光灯高亮十字区域
        /// </summary>
        /// <param name="target">发生改变的单元格区域 (为 null 时自动提取 ActiveCell)</param>
        public static void UpdateSpotlightPosition(dynamic? target = null)
        {
            // 若未开启则直接退出
            if (!_isSpotlightEnabled) return;

            // 若当前系统前台获得焦点的窗口不属于当前 Excel 进程，保持隐匿并退出
            if (!IsExcelForeground())
            {
                // 统一隐匿已显示的浮窗
                _hiddenDueToOffscreen = false;
                HideSpotlightOverlay();
                return;
            }

            // 防重入互斥防护：若当前正在执行刷新，忽略并发调用避免死锁风暴
            if (_isUpdatingPosition) return;
            _isUpdatingPosition = true;

            try
            {
                // 若此前处于过渡期，现已主动触发刷新 (如直接切表/点格)，立即退出过渡期并恢复常规守护频率
                if (_isInTransition)
                {
                    _isInTransition = false;
                    StartForegroundGuard(NormalGuardIntervalMs);
                }

                // 获取 Excel COM Application 实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return;

                // 校验是否存在已打开的工作簿与活动窗口
                dynamic? activeWin = null;
                try
                {
                    // 检查 Workbooks 集合有效且数量大于 0
                    if (app.Workbooks == null || app.Workbooks.Count == 0)
                    {
                        HideSpotlightOverlay();
                        return;
                    }
                    // 读取活动窗口实例
                    activeWin = app.ActiveWindow;
                }
                catch
                {
                    // 捕获 COM 未就绪异常并安全退出
                    return;
                }
                // 校验活动窗口实例非空
                if (activeWin == null)
                {
                    HideSpotlightOverlay();
                    return;
                }

                // 确保浮窗已就绪并完成有效 HWND 句柄分配
                EnsureSpotlightFormCreated();
                if (_spotlightForm == null || !_spotlightForm.IsHandleCreated) return;

                // 检查并寻找当前活动可见 EXCEL7 视口句柄
                IntPtr excel7Hwnd = FindExcel7Hwnd();
                if (excel7Hwnd == IntPtr.Zero)
                {
                    // 若当前无法获取有效视口 (如处于图表页)，记录状态并统一隐匿浮窗
                    _hiddenDueToOffscreen = true;
                    HideSpotlightOverlay();
                    return;
                }

                // 根据当前活动视口向上反查其所属顶级 XLMAIN 窗口句柄 (适配 SDI 多工作簿独立窗口)
                IntPtr targetOwnerHwnd = GetAncestor(excel7Hwnd, GA_ROOT);
                if (targetOwnerHwnd == IntPtr.Zero || IsIconic(targetOwnerHwnd))
                {
                    // 若目标顶级窗口无效或处于最小化状态，统一隐匿浮窗
                    HideSpotlightOverlay();
                    return;
                }

                // 若视口句柄发生改变 (例如用户切换了活动工作簿)，重新挂载消息钩子
                if (_currentExcel7Hwnd != excel7Hwnd)
                {
                    AttachExcelHooks();
                }

                // 获取 EXCEL7 视口客户区物理大小
                if (!GetClientRect(excel7Hwnd, out RECT clientRect) || clientRect.Width <= 10 || clientRect.Height <= 10)
                {
                    // 视口过小或处于最小化时统一隐匿浮窗
                    HideSpotlightOverlay();
                    return;
                }

                // 获取 EXCEL7 在屏幕上的绝对物理像素原点
                POINT screenOrigin = new POINT { X = 0, Y = 0 };
                ClientToScreen(excel7Hwnd, ref screenOrigin);

                // 提取目标活动选区 (优先取传入 target，若为空则从当前 app.Selection 提取多选选区，最后回退至 ActiveCell)
                dynamic? targetRange = target;
                if (targetRange == null)
                {
                    try
                    {
                        // 从当前应用程序提取用户最新的选择对象
                        dynamic sel = app.Selection;
                        // 校验 sel 是否为具备 Areas 属性的有效 Range 选区
                        if (sel != null && sel.Areas != null && sel.Areas.Count > 0)
                        {
                            targetRange = sel;
                        }
                    }
                    catch { }
                }

                // 兜底回退至 ActiveCell (单格)
                if (targetRange == null)
                {
                    try
                    {
                        targetRange = app.ActiveCell;
                    }
                    catch { }
                }

                // 若无法获取任何有效单元格或选区则标记并统一隐匿浮窗
                if (targetRange == null)
                {
                    _hiddenDueToOffscreen = true;
                    HideSpotlightOverlay();
                    return;
                }

                // 获取聚光灯全局配置 (优先采用临时预览配置以支持设置面板滑块拖拽实时联动，若无则使用正式持久化配置)
                var cfg = _previewConfigOverride ?? SpotlightConfig.Current;
                // 创建初始空的 Windows GDI 组合区域
                IntPtr hCombined = CreateRectRgn(0, 0, 0, 0);
                // 标记当前视口内是否生成了任何有效的高亮区域
                bool hasValidRegion = false;

                // 尝试获取选区中的 Areas 集合 (兼容多区域 Ctrl 组合选区与连续多行多列)
                dynamic? areas = null;
                int areaCount = 1;
                try
                {
                    // 读取 Areas 集合
                    areas = targetRange.Areas;
                    // 读取区域个数
                    areaCount = Convert.ToInt32(areas.Count);
                }
                catch
                {
                    // 若不支持 Areas 则视为单区域
                    areaCount = 1;
                }

                // 限制单次最大遍历区域数，防止超大数量多选引发遍历性能卡顿
                int safeAreaLimit = Math.Min(areaCount, 20); // --硬编码: 多选区遍历安全上限20个--

                // 遍历多选区中的每一个子区域
                for (int i = 1; i <= safeAreaLimit; i++)
                {
                    dynamic? currentArea = null;
                    try
                    {
                        // 提取第 i 个子选区
                        currentArea = (areas != null && areaCount > 1) ? areas.Item(i) : targetRange;
                    }
                    catch
                    {
                        currentArea = targetRange;
                    }

                    if (currentArea == null) continue;

                    // 计算该区域的绝对屏幕物理矩形 (双轨容错)
                    Rectangle cellScreenRect = CalculateCellScreenRect(activeWin, currentArea);
                    if (cellScreenRect.Width <= 0 || cellScreenRect.Height <= 0) continue;

                    // 转换为相对于 EXCEL7 视口 (即浮窗自身客户区) 的局部像素坐标
                    int relLeft = cellScreenRect.Left - screenOrigin.X;
                    int relTop = cellScreenRect.Top - screenOrigin.Y;
                    int relRight = cellScreenRect.Right - screenOrigin.X;
                    int relBottom = cellScreenRect.Bottom - screenOrigin.Y;

                    // 边界安全裁剪，防止滚出屏幕产生负数或超出视口宽高
                    int safeLeft = Math.Max(0, Math.Min(clientRect.Width, relLeft));
                    int safeRight = Math.Max(0, Math.Min(clientRect.Width, relRight));
                    int safeTop = Math.Max(0, Math.Min(clientRect.Height, relTop));
                    int safeBottom = Math.Max(0, Math.Min(clientRect.Height, relBottom));

                    // 依据用户选定模式构造当前 Area 的 GDI 区域
                    switch (cfg.Mode)
                    {
                        // 仅行高亮模式
                        case SpotlightMode.RowOnly:
                            if (safeBottom > safeTop)
                            {
                                // 构造横贯整个视口宽度的行高亮带
                                IntPtr hRow = CreateRectRgn(0, safeTop, clientRect.Width, safeBottom);
                                // 并入总高亮区域
                                CombineRgn(hCombined, hCombined, hRow, RGN_OR);
                                // 释放临时行矩形
                                DeleteObject(hRow);
                                hasValidRegion = true;
                            }
                            break;

                        // 仅列高亮模式
                        case SpotlightMode.ColumnOnly:
                            if (safeRight > safeLeft)
                            {
                                // 构造纵贯整个视口高度的列高亮带
                                IntPtr hCol = CreateRectRgn(safeLeft, 0, safeRight, clientRect.Height);
                                // 并入总高亮区域
                                CombineRgn(hCombined, hCombined, hCol, RGN_OR);
                                // 释放临时列矩形
                                DeleteObject(hCol);
                                hasValidRegion = true;
                            }
                            break;

                        // 十字交叉高亮模式 (默认)
                        case SpotlightMode.Crosshair:
                        default:
                            if (safeBottom > safeTop)
                            {
                                // 构造整行区域
                                IntPtr hRow = CreateRectRgn(0, safeTop, clientRect.Width, safeBottom);
                                CombineRgn(hCombined, hCombined, hRow, RGN_OR);
                                DeleteObject(hRow);
                                hasValidRegion = true;
                            }
                            if (safeRight > safeLeft)
                            {
                                // 构造整列区域
                                IntPtr hCol = CreateRectRgn(safeLeft, 0, safeRight, clientRect.Height);
                                CombineRgn(hCombined, hCombined, hCol, RGN_OR);
                                DeleteObject(hCol);
                                hasValidRegion = true;
                            }
                            break;
                    }

                    // 若配置了排除当前活动单元格 (镂空活动选区中心避免遮挡输入光标)
                    if (cfg.ExcludeActiveCell && safeRight > safeLeft && safeBottom > safeTop)
                    {
                        // 创建该选区自身所占矩形区域
                        IntPtr hCell = CreateRectRgn(safeLeft, safeTop, safeRight, safeBottom);
                        // 从组合高亮区域中扣除单元格矩形 (RGN_DIFF)
                        CombineRgn(hCombined, hCombined, hCell, RGN_DIFF);
                        // 释放临时单元格矩形
                        DeleteObject(hCell);
                    }
                }

                // 若选区在当前视口内完全不可见，隐匿浮窗并释放 GDI 对象
                if (!hasValidRegion)
                {
                    // 释放组合 GDI 区域防止句柄泄漏
                    DeleteObject(hCombined);
                    // 标记本次因离屏隐藏，防止守护定时器空转
                    _hiddenDueToOffscreen = true;
                    // 同步托管与原生隐藏状态
                    HideSpotlightOverlay();
                    return;
                }

                // 确认已有有效高亮区域，清除离屏标记
                _hiddenDueToOffscreen = false;

                // 1. 先同步精确绑定当前 XLMAIN Owner 并贴合视口物理边界 (不提前显窗防闪屏)
                EnsureSpotlightOwnerAndZOrder(targetOwnerHwnd, screenOrigin.X, screenOrigin.Y, clientRect.Width, clientRect.Height, showAndRaise: false);

                // 2. 设置裁剪几何区域给无边框浮窗 (Windows 操作系统接管 hCombined 生命周期)
                SetWindowRgn(_spotlightForm.Handle, hCombined, true);

                // 3. 确保浮窗处于托管可见态并强制同步分层 Alpha 属性 (防止隐匿重显后变透明)
                if (!_spotlightForm.Visible)
                {
                    _spotlightForm.Visible = true;
                }
                _spotlightForm.SyncLayeredAttributes();

                // 4. 精准抬升 Z 序至当前 XLMAIN 正上方并无焦点激活显示
                EnsureSpotlightOwnerAndZOrder(targetOwnerHwnd, screenOrigin.X, screenOrigin.Y, clientRect.Width, clientRect.Height, showAndRaise: true);

                // 5. 强制分层窗体刷新重绘，消除桌面合成器残留
                _spotlightForm.Invalidate();
                _spotlightForm.Update();
            }
            catch (COMException comEx) when (comEx.HResult == unchecked((int)0x80010001) || comEx.HResult == unchecked((int)0x800AC472))
            {
                // 编辑单元格等场景下的瞬时 COM 忙异常静默跳过，等待下次操作或守护自愈
            }
            catch (Exception ex)
            {
                // 记录高亮渲染中的非预期异常
                LogHelper.WriteLog($"[Spotlight] 刷新高亮位置异常: {ex.Message}");
            }
            finally
            {
                // 恢复防重入标志位
                _isUpdatingPosition = false;
            }
        }

        /// <summary>
        /// 采用双轨方案高精度换算单元格或选区在屏幕上的绝对物理矩形
        /// </summary>
        /// <param name="activeWin">Excel 活动窗口</param>
        /// <param name="cell">活动单元格或多选选区对象</param>
        /// <returns>单元格屏幕物理矩形</returns>
        private static Rectangle CalculateCellScreenRect(dynamic activeWin, dynamic cell)
        {
            try
            {
                // 读取单元格或选区几何尺寸 (Point 磅为单位)
                double cellLeftPt = Convert.ToDouble(cell.Left);
                double cellTopPt = Convert.ToDouble(cell.Top);
                // 对超大跨度选区进行安全上限截断，防范整行整列导致 PointsToScreenPixels 整数溢出
                double cellWidthPt = Math.Min(Convert.ToDouble(cell.Width), 8000); // --硬编码: 磅值安全上限8000磅--
                double cellHeightPt = Math.Min(Convert.ToDouble(cell.Height), 8000); // --硬编码: 磅值安全上限8000磅--

                // 轨 1: 优先定位包含目标选区的有效 Pane (兼容冻结窗格多 Pane 场景)
                try
                {
                    dynamic? targetPane = null;
                    try
                    {
                        // 检查窗口是否拆分或冻结了多个窗格
                        dynamic panes = activeWin.Panes;
                        int paneCount = panes != null ? Convert.ToInt32(panes.Count) : 0;
                        if (paneCount > 1)
                        {
                            // 提取目标选区首末行列边界
                            int selFirstRow = Convert.ToInt32(cell.Row);
                            int selLastRow = selFirstRow + Convert.ToInt32(cell.Rows.Count) - 1;
                            int selFirstCol = Convert.ToInt32(cell.Column);
                            int selLastCol = selFirstCol + Convert.ToInt32(cell.Columns.Count) - 1;

                            // 遍历各窗格寻找可视区域与选区有交集的 Pane
                            for (int pIdx = 1; pIdx <= paneCount; pIdx++)
                            {
                                dynamic p = panes.Item(pIdx);
                                dynamic vr = p?.VisibleRange;
                                if (vr == null) continue;
                                // 读取该窗格当前可视行列范围
                                int vrTop = Convert.ToInt32(vr.Row);
                                int vrBottom = vrTop + Convert.ToInt32(vr.Rows.Count) - 1;
                                int vrLeft = Convert.ToInt32(vr.Column);
                                int vrRight = vrLeft + Convert.ToInt32(vr.Columns.Count) - 1;
                                // 判断行与列区间是否存在交集
                                if (selLastRow >= vrTop && selFirstRow <= vrBottom && selLastCol >= vrLeft && selFirstCol <= vrRight)
                                {
                                    targetPane = p;
                                    break;
                                }
                            }
                        }
                    }
                    catch { }

                    // 未命中多窗格交集时回退采用 ActivePane
                    dynamic pane = targetPane ?? activeWin.ActivePane;
                    if (pane != null)
                    {
                        // 使用四舍五入取整提升高缩放比下的像素贴合精度
                        int pLeft = pane.PointsToScreenPixelsX((int)Math.Round(cellLeftPt));
                        int pTop = pane.PointsToScreenPixelsY((int)Math.Round(cellTopPt));
                        int pRight = pane.PointsToScreenPixelsX((int)Math.Round(cellLeftPt + cellWidthPt));
                        int pBottom = pane.PointsToScreenPixelsY((int)Math.Round(cellTopPt + cellHeightPt));

                        if (pRight > pLeft && pBottom > pTop)
                        {
                            return new Rectangle(pLeft, pTop, pRight - pLeft, pBottom - pTop);
                        }
                    }
                }
                catch { }

                // 轨 2: 回退基于 Window.PointsToScreenPixels 换算
                try
                {
                    int wLeft = activeWin.PointsToScreenPixelsX((int)Math.Round(cellLeftPt));
                    int wTop = activeWin.PointsToScreenPixelsY((int)Math.Round(cellTopPt));
                    int wRight = activeWin.PointsToScreenPixelsX((int)Math.Round(cellLeftPt + cellWidthPt));
                    int wBottom = activeWin.PointsToScreenPixelsY((int)Math.Round(cellTopPt + cellHeightPt));

                    if (wRight > wLeft && wBottom > wTop)
                    {
                        return new Rectangle(wLeft, wTop, wRight - wLeft, wBottom - wTop);
                    }
                }
                catch { }

                // 轨 3: 极端异常兜底
                return Rectangle.Empty;
            }
            catch
            {
                return Rectangle.Empty;
            }
        }

        #endregion

        #region 内部辅助逻辑与钩子挂载

        /// <summary>
        /// 确保穿透浮窗已实例化并完成有效 HWND 原生句柄创建 (句柄意外销毁时自动重建)
        /// </summary>
        private static void EnsureSpotlightFormCreated()
        {
            // 检查浮窗实例是否未创建、已释放或底层 HWND 已失效
            if (_spotlightForm == null || _spotlightForm.IsDisposed || !_spotlightForm.IsHandleCreated || !IsWindow(_spotlightForm.Handle))
            {
                // 若旧实例仍存在但原生句柄已损坏，先安全释放旧资源
                if (_spotlightForm != null && !_spotlightForm.IsDisposed)
                {
                    try { _spotlightForm.Dispose(); } catch { }
                }
                // 重置缓存 Owner 句柄记录
                _currentOwnerHwnd = IntPtr.Zero;

                // 实例化全新无边框半透明穿透浮窗
                _spotlightForm = new SpotlightOverlayForm();

                // 获取 Excel 宿主主窗口句柄作为初始 Owner
                IntPtr mainHwnd = ExcelDnaSafeAccessor.GetWindowHandle();
                if (mainHwnd != IntPtr.Zero && IsWindow(mainHwnd))
                {
                    // 设置 Owner 依附关系，确保浮窗只从属于 Excel，切出时跟随 Excel 沉入后台
                    SetWindowOwner(_spotlightForm.Handle, mainHwnd);
                    // 记录当前缓存的 Owner 句柄
                    _currentOwnerHwnd = mainHwnd;
                }

                // 显式调用 Show 确保窗体 Visible = true 并加入系统分层渲染
                // 因 SpotlightOverlayForm 已重写 ShowWithoutActivation => true，绝不抢占焦点
                _spotlightForm.Show();
            }
        }

        /// <summary>
        /// 统一隐藏聚光灯浮窗，保证托管 Visible 与 Win32 原生显隐状态严格同步
        /// </summary>
        private static void HideSpotlightOverlay()
        {
            // 校验浮窗对象存在且未释放
            if (_spotlightForm == null || _spotlightForm.IsDisposed) return;

            try
            {
                // 同步托管层可见标志为 false
                if (_spotlightForm.Visible)
                {
                    _spotlightForm.Visible = false;
                }
                // 若句柄有效则调用 Win32 API 彻底隐藏窗口
                if (_spotlightForm.IsHandleCreated)
                {
                    ShowWindow(_spotlightForm.Handle, SW_HIDE);
                }
            }
            catch { }
        }

        /// <summary>
        /// 同步聚光灯浮窗的 Owner 所有者、物理边界与精准 Z 序 (紧贴指定 XLMAIN 上方且不抢焦点)
        /// </summary>
        private static void EnsureSpotlightOwnerAndZOrder(IntPtr targetOwnerHwnd, int x, int y, int width, int height, bool showAndRaise)
        {
            // 校验浮窗与句柄有效性
            if (_spotlightForm == null || _spotlightForm.IsDisposed || !_spotlightForm.IsHandleCreated) return;
            IntPtr overlayHwnd = _spotlightForm.Handle;

            // 1. 若目标工作簿 XLMAIN 与当前缓存 Owner 不一致，动态重绑 Owner (适配 SDI 多工作簿)
            if (targetOwnerHwnd != IntPtr.Zero && _currentOwnerHwnd != targetOwnerHwnd)
            {
                SetWindowOwner(overlayHwnd, targetOwnerHwnd);
                _currentOwnerHwnd = targetOwnerHwnd;
            }

            // 2. 非抬升阶段仅原子对齐物理坐标与尺寸，不修改 Z 序和显隐以防闪烁
            if (!showAndRaise)
            {
                SetWindowPos(overlayHwnd, IntPtr.Zero, x, y, width, height, SWP_NOZORDER | SWP_NOACTIVATE);
                return;
            }

            // 3. 抬升与无激活展示：将浮窗插在目标 XLMAIN 上方紧邻的上一窗口之后 (处于 XLMAIN 之上、本插件弹窗之下)
            uint flags = SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_SHOWWINDOW;
            IntPtr insertAfter = IntPtr.Zero;

            if (targetOwnerHwnd != IntPtr.Zero)
            {
                // 获取当前 Z 序中紧邻在 targetOwnerHwnd 上方的窗口
                IntPtr aboveOwner = GetWindow(targetOwnerHwnd, GW_HWNDPREV);
                if (aboveOwner == overlayHwnd)
                {
                    // 浮窗已经恰好紧邻于 XLMAIN 正上方，保持 Z 序仅确保展示
                    flags |= SWP_NOZORDER;
                }
                else
                {
                    // 若目标 XLMAIN 已是顶层则置顶，否则插入至其紧邻上方窗口之后
                    insertAfter = (aboveOwner == IntPtr.Zero) ? HWND_TOP : aboveOwner;
                }
            }
            else
            {
                insertAfter = HWND_TOP;
            }

            // 执行原子级窗口 Z 序与展示同步
            SetWindowPos(overlayHwnd, insertAfter, 0, 0, 0, 0, flags);
        }

        /// <summary>
        /// 全方位查找当前活动 Excel 工作表网格对应的 EXCEL7 视口窗口句柄 (兼容 SDI 与多工作簿模式)
        /// </summary>
        /// <returns>EXCEL7 原生 HWND 句柄，未找到返回 IntPtr.Zero</returns>
        private static IntPtr FindExcel7Hwnd()
        {
            try
            {
                // 获取 Excel COM Application 宿主实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return IntPtr.Zero;

                // 优先从活动工作簿窗口中提取 HWND
                IntPtr activeWinHwnd = IntPtr.Zero;
                try
                {
                    // 安全读取 ActiveWindow.Hwnd 并转换为 long 整数
                    object rawHwnd = app.ActiveWindow.Hwnd;
                    long lVal = Convert.ToInt64(rawHwnd);
                    // 构造 64位/32位通用原生窗口句柄
                    activeWinHwnd = new IntPtr(lVal);
                }
                catch (Exception ex)
                {
                    // 记录提取活动窗口句柄时的诊断信息
                    LogHelper.WriteLog($"[Spotlight] 获取活动窗口 Hwnd 异常: {ex.Message}");
                }

                IntPtr candidateHwnd = IntPtr.Zero;
                int maxArea = 0;

                // 1. 若活动窗口有效，优先枚举其子窗口
                if (activeWinHwnd != IntPtr.Zero)
                {
                    // 检查活动窗口自身是否直接为 EXCEL7
                    StringBuilder sbSelf = new StringBuilder(256);
                    GetClassName(activeWinHwnd, sbSelf, sbSelf.Capacity);
                    if (sbSelf.ToString().Equals("EXCEL7", StringComparison.OrdinalIgnoreCase) && IsWindowVisible(activeWinHwnd))
                    {
                        return activeWinHwnd;
                    }

                    // 枚举活动窗口的所有可见子层级
                    EnumChildWindows(activeWinHwnd, (childHwnd, lParam) =>
                    {
                        // 过滤不可见的隐藏窗口
                        if (!IsWindowVisible(childHwnd)) return true;

                        StringBuilder sb = new StringBuilder(256);
                        GetClassName(childHwnd, sb, sb.Capacity);
                        if (sb.ToString().Equals("EXCEL7", StringComparison.OrdinalIgnoreCase))
                        {
                            // 计算面积选取最大的可见视口
                            if (GetClientRect(childHwnd, out RECT rc) && rc.Width * rc.Height > maxArea)
                            {
                                maxArea = rc.Width * rc.Height;
                                candidateHwnd = childHwnd;
                            }
                        }
                        return true;
                    }, IntPtr.Zero);

                    if (candidateHwnd != IntPtr.Zero) return candidateHwnd;
                }

                // 2. 兜底方案：从 Excel 顶级宿主主窗口 (XLMAIN) 深度枚举查找面积最大的可见 EXCEL7
                IntPtr mainHwnd = ExcelDnaSafeAccessor.GetWindowHandle();
                if (mainHwnd != IntPtr.Zero)
                {
                    EnumChildWindows(mainHwnd, (childHwnd, lParam) =>
                    {
                        if (!IsWindowVisible(childHwnd)) return true;

                        StringBuilder sb = new StringBuilder(256);
                        GetClassName(childHwnd, sb, sb.Capacity);
                        if (sb.ToString().Equals("EXCEL7", StringComparison.OrdinalIgnoreCase))
                        {
                            if (GetClientRect(childHwnd, out RECT rc) && rc.Width * rc.Height > maxArea)
                            {
                                maxArea = rc.Width * rc.Height;
                                candidateHwnd = childHwnd;
                            }
                        }
                        return true;
                    }, IntPtr.Zero);
                }

                return candidateHwnd;
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[Spotlight] 探测 EXCEL7 视口异常: {ex.Message}");
                return IntPtr.Zero;
            }
        }

        /// <summary>
        /// 挂载 EXCEL7 视口原生窗口消息监听钩子 (仅对视口监听，绝不触碰 XLMAIN 顶级窗口)
        /// </summary>
        private static void AttachExcelHooks()
        {
            try
            {
                // 先安全解绑旧的监听钩子
                DetachExcelHooks();

                // 寻找最新的活动 EXCEL7 视口句柄
                _currentExcel7Hwnd = FindExcel7Hwnd();
                if (_currentExcel7Hwnd != IntPtr.Zero)
                {
                    // 建立针对当前 EXCEL7 的原生消息监听
                    _hookExcel7 = new ExcelWindowHook(_currentExcel7Hwnd);
                    // 挂载尺寸或位置变动回调 (由 Hook 内部防抖定时器异步调用)
                    _hookExcel7.OnBoundsChanged = () => UpdateSpotlightPosition(null);
                    // 挂载平滑滚屏防抖重绘回调 (由 Hook 内部防抖定时器异步调用)
                    _hookExcel7.OnScrolled = () => UpdateSpotlightPosition(null);
                    // 挂载激活/失去焦点回调：当视口失焦且当前前台不是 Excel 时立即隐匿
                    _hookExcel7.OnActivationChanged = (isActive) =>
                    {
                        // 校验若失焦且当前前台非 Excel
                        if (!isActive && !IsExcelForeground())
                        {
                            // 统一隐匿浮窗并同步状态
                            _hiddenDueToOffscreen = false;
                            HideSpotlightOverlay();
                        }
                    };
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[Spotlight] 挂载窗口消息钩子异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 解除并释放挂载的视口窗口消息钩子
        /// </summary>
        private static void DetachExcelHooks()
        {
            // 释放 EXCEL7 钩子实例
            if (_hookExcel7 != null)
            {
                // 销毁钩子对象
                _hookExcel7.Dispose();
                _hookExcel7 = null;
            }
        }

        /// <summary>
        /// 将浮窗设置为特定宿主窗口的所属窗口 (Owner)，确保 Z 序永远依附于宿主，绝不遮挡其他软件
        /// </summary>
        /// <param name="childHwnd">浮窗原生句柄</param>
        /// <param name="ownerHwnd">Excel 主窗口原生句柄</param>
        private static void SetWindowOwner(IntPtr childHwnd, IntPtr ownerHwnd)
        {
            try
            {
                // 校验传入句柄有效性
                if (childHwnd == IntPtr.Zero || ownerHwnd == IntPtr.Zero) return;
                // 依据系统位数分流设置 GWLP_HWNDPARENT
                if (IntPtr.Size == 8)
                {
                    // 64位系统调用 SetWindowLongPtr64
                    SetWindowLongPtr64(childHwnd, GWLP_HWNDPARENT, ownerHwnd);
                }
                else
                {
                    // 32位系统调用 SetWindowLong32
                    SetWindowLong32(childHwnd, GWLP_HWNDPARENT, ownerHwnd.ToInt32());
                }
            }
            catch { }
        }

        /// <summary>
        /// 极速判断当前系统前台获得焦点的窗口是否属于 Excel 宿主进程
        /// </summary>
        /// <returns>若前台窗口属于当前 Excel 进程返回 true，否则返回 false</returns>
        private static bool IsExcelForeground()
        {
            try
            {
                // 读取当前系统前台激活的窗口 HWND 并校验是否归属本进程
                IntPtr fgHwnd = GetForegroundWindow();
                return IsHwndInCurrentProcess(fgHwnd);
            }
            catch
            {
                // 异常时默认放行
                return true;
            }
        }

        /// <summary>
        /// 纯 Win32 判断指定窗口句柄是否归属当前 Excel 进程
        /// </summary>
        private static bool IsHwndInCurrentProcess(IntPtr hwnd)
        {
            // 空句柄直接返回 false
            if (hwnd == IntPtr.Zero) return false;
            try
            {
                // 提取窗口归属进程 PID 并与自身 PID 对比
                GetWindowThreadProcessId(hwnd, out uint pid);
                return pid == GetCurrentProcessId();
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 纯 Win32 判断指定窗口句柄的类名是否匹配预期类名
        /// </summary>
        private static bool IsWindowClassName(IntPtr hwnd, string expectedClass)
        {
            // 校验句柄有效性与预期类名非空
            if (hwnd == IntPtr.Zero || string.IsNullOrEmpty(expectedClass)) return false;
            try
            {
                // 获取原生窗口类名并做忽略大小写比对
                StringBuilder sb = new StringBuilder(64);
                int len = GetClassName(hwnd, sb, sb.Capacity);
                return len > 0 && sb.ToString().Equals(expectedClass, StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 纯 Win32 检测指定顶级窗口下是否存在可见的有效 EXCEL7 网格视口子窗口 (0 COM 开销)
        /// </summary>
        private static bool HasVisibleExcel7Child(IntPtr parentHwnd)
        {
            // 父句柄无效时直接返回 false
            if (parentHwnd == IntPtr.Zero || !IsWindow(parentHwnd)) return false;
            bool found = false;
            try
            {
                // 枚举子窗口寻找面积合格的可见 EXCEL7 视口
                EnumChildWindows(parentHwnd, (childHwnd, lParam) =>
                {
                    if (!IsWindowVisible(childHwnd)) return true;
                    if (IsWindowClassName(childHwnd, "EXCEL7") &&
                        GetClientRect(childHwnd, out RECT rc) && rc.Width > 10 && rc.Height > 10)
                    {
                        found = true;
                        // 命中后立即中止枚举
                        return false;
                    }
                    return true;
                }, IntPtr.Zero);
            }
            catch { }
            return found;
        }

        /// <summary>
        /// 纯 Win32 检测浮窗在 Z 序上是否处于指定 XLMAIN 主窗口的上方
        /// </summary>
        private static bool IsOverlayAboveOwner(IntPtr overlayHwnd, IntPtr ownerHwnd)
        {
            // 句柄无效时默认判定不需抬升
            if (overlayHwnd == IntPtr.Zero || ownerHwnd == IntPtr.Zero) return true;
            try
            {
                // 从 ownerHwnd 向上沿 GW_HWNDPREV 探测不超过上限步数
                IntPtr cursor = ownerHwnd;
                for (int i = 0; i < ZOrderProbeLimit; i++)
                {
                    cursor = GetWindow(cursor, GW_HWNDPREV);
                    if (cursor == IntPtr.Zero) break;
                    // 若在 owner 上方探测到浮窗句柄，说明浮窗处于正确上方 Z 序
                    if (cursor == overlayHwnd) return true;
                }
                return false;
            }
            catch
            {
                return true;
            }
        }

        /// <summary>
        /// 启动或更新前台焦点守护检测定时器
        /// </summary>
        /// <param name="intervalMs">轮询间隔毫秒数</param>
        private static void StartForegroundGuard(int intervalMs = NormalGuardIntervalMs)
        {
            // 若定时器尚未初始化则创建实例
            if (_foregroundGuardTimer == null)
            {
                // 实例化 WinForms 定时器
                _foregroundGuardTimer = new System.Windows.Forms.Timer
                {
                    Interval = intervalMs
                };
                // 绑定 Tick 事件委托
                _foregroundGuardTimer.Tick += ForegroundGuardTimer_Tick;
            }
            else if (_foregroundGuardTimer.Interval != intervalMs)
            {
                // 间隔发生变化时先停再改，确保新间隔立刻生效
                _foregroundGuardTimer.Stop();
                _foregroundGuardTimer.Interval = intervalMs;
            }
            // 确保启动定时器
            if (!_foregroundGuardTimer.Enabled)
            {
                _foregroundGuardTimer.Start();
            }
        }

        /// <summary>
        /// 停止并清理激活恢复防抖定时器
        /// </summary>
        private static void StopResumeDebounceTimer()
        {
            if (_resumeDebounceTimer != null)
            {
                // 停止、解绑并释放防抖定时器资源
                _resumeDebounceTimer.Stop();
                _resumeDebounceTimer.Tick -= ResumeDebounceTimer_Tick;
                _resumeDebounceTimer.Dispose();
                _resumeDebounceTimer = null;
            }
        }

        /// <summary>
        /// 停止并清理前台焦点守护定时器
        /// </summary>
        private static void StopForegroundGuard()
        {
            // 若定时器实例存在
            if (_foregroundGuardTimer != null)
            {
                // 停止定时器运行
                _foregroundGuardTimer.Stop();
                // 解绑 Tick 事件委托
                _foregroundGuardTimer.Tick -= ForegroundGuardTimer_Tick;
                // 销毁定时器资源
                _foregroundGuardTimer.Dispose();
                _foregroundGuardTimer = null;
            }
        }

        /// <summary>
        /// 前台焦点守护定时器回调：全程基于纯 Win32 检测，正常稳态下 0 次 COM 调用，并覆盖空启动/取消关闭/切表/拖动/Z序沉底全场景自愈
        /// </summary>
        private static void ForegroundGuardTimer_Tick(object? sender, EventArgs e)
        {
            // 若聚光灯未开启或正在刷新位置中，直接退出
            if (!_isSpotlightEnabled || _isUpdatingPosition) return;

            // 读取当前系统前台窗口句柄并判定是否属于本 Excel 进程
            IntPtr fgHwnd = GetForegroundWindow();
            bool isExcelActive = IsHwndInCurrentProcess(fgHwnd);

            // 1. 用户切到了其他外部软件 (如微信、浏览器)，立即隐匿浮窗
            if (!isExcelActive)
            {
                _hiddenDueToOffscreen = false;
                HideSpotlightOverlay();
                return;
            }

            // 2. 若处于工作簿关闭/失活过渡期：绝对禁止 COM 调用，仅在冷却过后用纯 Win32 检测是否已回到有效 XLMAIN (如取消关闭弹窗)
            if (_isInTransition)
            {
                if (DateTime.UtcNow.Ticks < _transitionCooldownUntilTick) return;
                if (IsWindowClassName(fgHwnd, "XLMAIN") && !IsIconic(fgHwnd) && HasVisibleExcel7Child(fgHwnd))
                {
                    // 用户取消关闭或已回到稳定工作簿窗口，安全恢复聚光灯
                    ResumeSpotlightAfterTransition();
                }
                return;
            }

            // 3. 判断当前前台是否为主工作簿窗口 XLMAIN 及浮窗状态
            bool isFgXlMain = IsWindowClassName(fgHwnd, "XLMAIN");
            bool formMissing = _spotlightForm == null || _spotlightForm.IsDisposed || !_spotlightForm.IsHandleCreated || !IsWindow(_spotlightForm.Handle);

            // 4. 若浮窗尚未创建或句柄失效 (如空启动开启后打开了表格)，仅在存在可见 EXCEL7 时触发自愈创建与点亮
            if (formMissing)
            {
                IntPtr probeMain = isFgXlMain ? fgHwnd : ExcelDnaSafeAccessor.GetWindowHandle();
                if ((!isFgXlMain || !IsIconic(fgHwnd)) && HasVisibleExcel7Child(probeMain))
                {
                    UpdateSpotlightPosition(null);
                }
                return;
            }

            // 5. 若当前前台 XLMAIN 被最小化，立即隐匿浮窗
            if (isFgXlMain && IsIconic(fgHwnd))
            {
                HideSpotlightOverlay();
                return;
            }

            // 6. 纯 Win32 巡检四类异常状态：显隐撕裂、Owner 失配、视口句柄失效、边界漂移与 Z 序沉底
            bool overlayHidden = !_spotlightForm!.Visible || !IsWindowVisible(_spotlightForm.Handle);
            bool ownerMismatch = isFgXlMain && _currentOwnerHwnd != fgHwnd;
            bool excel7Invalid = _currentExcel7Hwnd == IntPtr.Zero || !IsWindow(_currentExcel7Hwnd) || !IsWindowVisible(_currentExcel7Hwnd);

            bool boundsDrifted = false;
            if (!excel7Invalid && !overlayHidden)
            {
                // 对比 EXCEL7 客户区屏幕坐标与浮窗实际屏幕矩形，捕获 XLMAIN 拖动或缩放引起的漂移
                if (GetClientRect(_currentExcel7Hwnd, out RECT rc) && rc.Width > 10 && rc.Height > 10)
                {
                    POINT pt = new POINT { X = 0, Y = 0 };
                    ClientToScreen(_currentExcel7Hwnd, ref pt);
                    if (GetWindowRect(_spotlightForm.Handle, out RECT ovRc))
                    {
                        boundsDrifted = ovRc.Left != pt.X || ovRc.Top != pt.Y || ovRc.Width != rc.Width || ovRc.Height != rc.Height;
                    }
                }
            }

            // 检测浮窗是否意外沉到了当前 XLMAIN 下方
            bool zOrderSunk = !overlayHidden && isFgXlMain && !IsOverlayAboveOwner(_spotlightForm.Handle, fgHwnd);

            // 7. 触发自愈重绘 (存在非网格页/无 EXCEL7 时不强行调用 COM)
            if (ownerMismatch || excel7Invalid || boundsDrifted || zOrderSunk)
            {
                if (!isFgXlMain || HasVisibleExcel7Child(fgHwnd))
                {
                    _hiddenDueToOffscreen = false;
                    UpdateSpotlightPosition(null);
                }
            }
            else if (overlayHidden && !_hiddenDueToOffscreen)
            {
                if (!isFgXlMain || HasVisibleExcel7Child(fgHwnd))
                {
                    UpdateSpotlightPosition(null);
                }
            }
        }

        #endregion

        #region Excel-DNA 快捷键宏命令注册

        /// <summary>
        /// Excel-DNA 快捷键宏命令，绑定 Ctrl + Alt + L 快速切换聚光灯
        /// </summary>
        [ExcelCommand(ShortCut = "^%L")]
        public static void ToggleSpotlightCommand()
        {
            // 调度聚光灯切换逻辑
            ToggleSpotlight();
        }

        #endregion
    }
}
