using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using static ExcelAddInDemo.Tool;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 核心业务服务分部类：基础与通用功能
    /// </summary>
    public static partial class ExcelServices
    {
        // 记录用户是否开启了自动高亮格式的全局变量
        private static bool _isAutoHighlightEnabled = true;

        // 缓存编辑框中用户输入的自定义字符串
        private static string _customMessageText = "来自鑫壬成套服务的示例消息";

        // 保存用户认证通过后的 Token 授权密钥串
        private static string _currentToken = string.Empty;

        // 保存当前登录用户的显示名称
        private static string _currentUserDisplayName = "未登录";

        /// <summary>
        /// 获取或设置授权 Token 密钥串
        /// </summary>
        public static string CurrentToken
        {
            // 读取最新的 Token 凭据
            get => _currentToken;
            // 更新并保存 Token 凭据
            set => _currentToken = value ?? string.Empty;
        }

        /// <summary>
        /// 获取或设置当前登录用户显示的名称
        /// </summary>
        public static string CurrentUserDisplayName
        {
            // 读取用户显示的名称
            get => _currentUserDisplayName;
            // 更新用户显示名称
            set => _currentUserDisplayName = value ?? string.Empty;
        }

        // 保存当前会话模式（未登录 / 个人模式 / 企业工作组模式）
        private static Models.UserSessionMode _currentSessionMode = Models.UserSessionMode.None;

        // 保存当前用户绑定的租户工作组 ID（个人模式下为 null，绝不使用 0）
        private static int? _currentGroupId = null;

        // 保存当前用户绑定的租户工作组企业名称
        private static string _currentGroupName = string.Empty;

        // 保存当前登录用户的 UserId 唯一标识
        private static string _currentUserId = string.Empty;

        /// <summary>
        /// 获取或设置当前会话模式
        /// </summary>
        public static Models.UserSessionMode CurrentSessionMode
        {
            get => _currentSessionMode;
            set => _currentSessionMode = value;
        }

        /// <summary>
        /// 当前是否处于个人使用模式（已登录但未加入企业工作组）
        /// </summary>
        public static bool IsPersonalMode =>
            !string.IsNullOrWhiteSpace(_currentToken) && _currentSessionMode == Models.UserSessionMode.Personal;

        /// <summary>
        /// 当前是否已接入有效的企业工作组（云端项目绑定与箱柜同步前置条件）
        /// </summary>
        public static bool HasEnterpriseGroup =>
            !string.IsNullOrWhiteSpace(_currentToken)
            && _currentSessionMode == Models.UserSessionMode.Enterprise
            && _currentGroupId.HasValue
            && _currentGroupId.Value > 0;

        /// <summary>
        /// 获取或设置当前用户绑定的工作组 ID（个人模式或未登录时为 null）
        /// </summary>
        public static int? CurrentGroupId
        {
            // 读取当前工作组 ID
            get => _currentGroupId;
            // 更新工作组 ID
            set => _currentGroupId = value;
        }

        /// <summary>
        /// 获取或设置当前用户绑定的工作组名称
        /// </summary>
        public static string CurrentGroupName
        {
            // 读取当前工作组名称
            get => _currentGroupName;
            // 更新工作组名称
            set => _currentGroupName = value ?? string.Empty;
        }

        /// <summary>
        /// 获取或设置当前登录用户的唯一标识 UserId
        /// </summary>
        public static string CurrentUserId
        {
            // 读取用户 UserId
            get => _currentUserId;
            // 更新用户 UserId
            set => _currentUserId = value ?? string.Empty;
        }

        /// <summary>
        /// 启动时从本地磁盘 (%AppData%\CTtools\user_session.json) 静默恢复用户会话
        /// </summary>
        public static void RestoreUserSession()
        {
            try
            {
                // 从磁盘加载持久化会话凭证
                var session = Services.DrawCodeApiClient.LoadSession();
                // 若凭证有效，自动赋值全局运行时状态
                if (session != null && !string.IsNullOrWhiteSpace(session.Token))
                {
                    _currentToken = session.Token;
                    _currentSessionMode = session.SessionMode;
                    _currentGroupId = session.SessionMode == Models.UserSessionMode.Enterprise ? session.GroupId : null;
                    _currentGroupName = session.GroupName;
                    _currentUserId = session.UserId;
                    _currentUserDisplayName = session.DisplayName;
                    LogHelper.WriteLog($"[ExcelServices] 已成功静默恢复用户登录状态: {session.DisplayName}, 模式: {session.SessionMode}, 租户组: {session.GroupName} (Id={_currentGroupId?.ToString() ?? "null"})");
                }
            }
            catch (Exception ex)
            {
                // 记录恢复会话异常
                LogHelper.WriteLog($"[ExcelServices] RestoreUserSession 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// Excel 主窗口 Win32 句柄包装类
        /// </summary>
        public class ExcelWin32Window : System.Windows.Forms.IWin32Window
        {
            // 存储 Win32 句柄
            public IntPtr Handle { get; }

            // 构造函数初始化句柄
            public ExcelWin32Window(IntPtr handle) => Handle = handle;
        }

        // 登录配置窗口静态单例引用 (可空)
        private static LoginForm? _loginForm;

        // 企业设置窗口静态单例引用 (可空)
        private static EnterpriseSettingsForm? _enterpriseSettingsForm;

        // 系统设置窗口静态单例引用 (可空)
        private static Forms.AppSettingsForm? _appSettingsForm;

        // 智能辅材与壳体计算窗口静态单例引用 (可空)
        private static Forms.CabinetAuxCalcForm? _cabinetAuxCalcForm;

        // 辅材壳体更新参数确认小窗静态单例引用 (可空)
        private static Forms.CabinetAuxQuickUpdateForm? _cabinetAuxQuickUpdateForm;

        // 当前箱柜填写 360x700 伴随式瀑布流小窗静态单例引用 (可空)
        private static Forms.CabinetAuxQuickPanelForm? _cabinetAuxQuickPanelForm;

        /// <summary>
        /// 指示「当前箱柜填写」360×700 伴随小窗当前是否处于打开且可见状态 (供事件钩子快速短路)
        /// </summary>
        public static bool IsCabinetAuxQuickPanelVisible =>
            _cabinetAuxQuickPanelForm != null && !_cabinetAuxQuickPanelForm.IsDisposed && _cabinetAuxQuickPanelForm.Visible;

        /// <summary>
        /// 判断非模态单例窗体是否真实存活（拦截 Excel SDI 关闭旧工作簿销毁原生 Owner 后残留的僵尸窗体）
        /// </summary>
        private static bool IsModelessFormAlive(System.Windows.Forms.Form? form)
        {
            // 严禁在未检查 IsHandleCreated 前直接访问 Handle（会隐式重建句柄掩盖僵尸状态）
            return form != null
                && !form.IsDisposed
                && form.IsHandleCreated
                && Services.Win32Interop.IsWindow(form.Handle);
        }

        /// <summary>
        /// 安全展示非模态窗体，保证弹出时 Excel 依然处于可编辑交互状态
        /// </summary>
        /// <typeparam name="T">窗体类型</typeparam>
        /// <param name="formInstance">静态窗体引用</param>
        /// <param name="factory">窗体实例化工厂</param>
        public static void ShowModelessForm<T>(ref T? formInstance, Func<T> factory) where T : System.Windows.Forms.Form
        {
            // 启用 Windows 窗体视觉样式效果
            System.Windows.Forms.Application.EnableVisualStyles();

            // 探测并回收原生宿主（XLMAIN）销毁后残留的僵尸单例，防止 IsDisposed=false 且 Visible=true 导致弹窗失灵
            if (formInstance != null && !IsModelessFormAlive(formInstance))
            {
                if (!formInstance.IsDisposed)
                {
                    // 记录僵尸窗体回收诊断日志，便于后续排查 SDI 切换问题
                    LogHelper.WriteLog($"[ShowModelessForm] 检测到原生宿主句柄已失效的僵尸窗体 {typeof(T).Name}，执行回收重建");
                    try
                    {
                        // 保活窗体走强制关闭协议释放资源，普通窗体直接 Dispose 回收 WebView2
                        if (formInstance is IKeepAliveModelessForm zombieKeepAlive)
                            zombieKeepAlive.ForceCloseForShutdown();
                        else
                            formInstance.Dispose();
                    }
                    catch { }
                }
                // 置空引用以触发下方全新创建分支
                formInstance = null;
            }

            // 获取当前活动 Excel 主窗口 HWND 句柄并校验其 Win32 有效性
            IntPtr excelHwnd = ExcelDnaSafeAccessor.GetWindowHandle();
            bool hasValidExcelHwnd = excelHwnd != IntPtr.Zero && Services.Win32Interop.IsWindow(excelHwnd);

            // 若窗体尚未实例化，则创建新实例并挂载当前活动 Excel 窗口
            if (formInstance == null)
            {
                // 创建窗体实例
                formInstance = factory();

                // 判断句柄有效性并以非模态方式展示，保持 Excel 可直接编辑
                if (hasValidExcelHwnd)
                {
                    // 设置 Owner 为 Excel 主窗口，防止沉入后台，且不阻塞 Excel 操作
                    formInstance.Show(new ExcelWin32Window(excelHwnd));
                }
                else
                {
                    // 无有效主句柄时独立非模态弹出
                    formInstance.Show();
                }
            }
            else
            {
                // 若窗体处于隐藏状态（如保活隐藏态），重新绑定当前活动 Excel 窗口为 Owner 后再显示
                if (!formInstance.Visible)
                {
                    if (hasValidExcelHwnd)
                    {
                        // 重新绑定最新 Excel Owner，确保前台浮于 Excel 之上且失焦后不置顶覆盖其他应用
                        formInstance.Show(new ExcelWin32Window(excelHwnd));
                    }
                    else
                    {
                        // 无有效主句柄时直接显示窗体
                        formInstance.Show();
                    }
                }
                // 窗体可见但用户已切换至另一 Excel SDI 窗口时，迁移 Owner 避免被遮挡或随旧工作簿关闭被误销毁
                else if (hasValidExcelHwnd)
                {
                    // 读取当前顶级窗口 Owner 句柄
                    IntPtr currentOwner = Services.Win32Interop.GetWindowLongPtr(formInstance.Handle, Services.Win32Interop.GWLP_HWNDPARENT);
                    if (currentOwner != excelHwnd)
                    {
                        // 动态将 Owner 迁移至当前活动 Excel 窗口
                        Services.Win32Interop.SetWindowLongPtr(formInstance.Handle, Services.Win32Interop.GWLP_HWNDPARENT, excelHwnd);
                    }
                }

                // 若窗体已处于最小化状态则恢复正常大小
                if (formInstance.WindowState == System.Windows.Forms.FormWindowState.Minimized)
                {
                    // 还原窗体
                    formInstance.WindowState = System.Windows.Forms.FormWindowState.Normal;
                }

                // 若窗体支持隐藏保活复用，二次打开时同步刷新前端最新数据与窗口态
                if (formInstance is IKeepAliveModelessForm keepAliveForm)
                {
                    try { keepAliveForm.OnReuseShow(); } catch { }
                }
            }

            // 无论新创建还是已存在实例，统一将窗体推至最前展示
            formInstance.BringToFront();

            // 激活窗体获得焦点
            formInstance.Activate();
        }

        /// <summary>
        /// 在插件卸载或 Excel 退出时强制关闭并释放所有隐藏保活的高频 WebView2 窗体
        /// </summary>
        public static void DisposeKeepAliveForms()
        {
            // 逐个安全释放保活单例并置空引用，防止阻塞 Excel 进程退出
            static void CloseAndClear<T>(ref T? formRef) where T : System.Windows.Forms.Form
            {
                if (formRef == null) return;
                try
                {
                    // 优先走保活窗体的强制关闭协议，否则直接 Close
                    if (!formRef.IsDisposed)
                    {
                        if (formRef is IKeepAliveModelessForm keepAlive)
                            keepAlive.ForceCloseForShutdown();
                        else
                            formRef.Close();
                    }
                }
                catch { }
                formRef = null;
            }

            CloseAndClear(ref _formulaAdjustFeeForm);
            CloseAndClear(ref _matchSettingForm);
            CloseAndClear(ref _cabinetAuxCalcForm);
        }

        /// <summary>
        /// 启动并弹出基于 WebView2 + Vue 3 的登录配置窗口 (非模态，可编辑 Excel)
        /// </summary>
        public static void ShowLoginDialog()
        {
            try
            {
                // 以非模态方式展示登录配置窗口，保持 Excel 处于可交互编辑状态
                ShowModelessForm(ref _loginForm, () => new LoginForm());
            }
            catch (Exception ex)
            {
                // 捕获弹窗异常防止 Excel 崩溃闪退
                System.Windows.Forms.MessageBox.Show($"弹出登录配置窗口发生异常: {ex.Message}", "系统提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 获取或设置自动高亮状态
        /// </summary>
        public static bool IsAutoHighlightEnabled
        {
            // 读取当前高亮开关状态
            get => _isAutoHighlightEnabled;
            // 写入并更新高亮开关状态
            set => _isAutoHighlightEnabled = value;
        }

        /// <summary>
        /// 获取或设置自定义消息文本
        /// </summary>
        public static string CustomMessageText
        {
            // 读取当前设置的文本内容
            get => _customMessageText;
            // 写入文本内容，防止为空
            set => _customMessageText = value ?? string.Empty;
        }

        /// <summary>
        /// 在 Excel 活动单元格写入时间戳和示例文本
        /// </summary>
        public static void InsertTimestampAndData()
        {
            // 获取 Excel 的 COM Application 对象 (安全调用)
            dynamic? app = ExcelDnaSafeAccessor.GetApplication();
            if (app == null) return;
            // 获取当前选中的活动单元格
            dynamic activeCell = app.ActiveCell;

            // 校验单元格是否有效
            if (activeCell == null) return;

            // 写入包含当前系统精确时间的测试数据
            activeCell.Value2 = $"[测试数据] {DateTime.Now:yyyy-MM-dd HH:mm:ss}";

            // 判断是否启用了自动高亮选项
            if (_isAutoHighlightEnabled)
            {
                // 将单元格背景颜色设置为淡黄色
                activeCell.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(255, 255, 204));
                // 将单元格文字字体加粗显示
                activeCell.Font.Bold = true;
            }
        }

        /// <summary>
        /// 清除选定区域的所有内容与格式
        /// </summary>
        public static void ClearActiveRange()
        {
            // 获取 Excel Application COM 引用 (安全调用)
            dynamic? app = ExcelDnaSafeAccessor.GetApplication();
            if (app == null) return;
            // 获取当前用户框选的单元格区域
            dynamic selection = app.Selection;

            // 校验选中区域是否存在
            if (selection == null) return;

            // 调用 Excel 原生 API 清空数据与格式
            selection.Clear();
        }

        /// <summary>
        /// 将 EditBox 输入框的文本批量赋值给选中区域
        /// </summary>
        public static void ApplyCustomTextToSelection()
        {
            // 获取全局 Excel Application 实例 (安全调用)
            dynamic? app = ExcelDnaSafeAccessor.GetApplication();
            if (app == null) return;
            // 获取选中的 Range 单元格集合
            dynamic selection = app.Selection;

            // 判断选中对象有效性
            if (selection == null) return;

            // 将用户输入的值批量赋值到选中的每个单元格
            selection.Value2 = _customMessageText;

            // 依据复选框状态决定是否应用突出格式
            if (_isAutoHighlightEnabled)
            {
                // 设置单元格填充背景为天蓝色
                selection.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(204, 229, 255));
                // 设置字体颜色为深蓝色以增强视效
                selection.Font.Color = ColorTranslator.ToOle(Color.FromArgb(0, 51, 102));
            }
        }

        /// <summary>
        /// 启动并弹出基于 WebView2 + Vue 3 的“智能辅材与壳体计算”窗口 (非模态，可编辑 Excel)
        /// </summary>
        public static void ShowCabinetAuxCalcDialog()
        {
            try
            {
                // 以非模态方式展示辅材壳体计算窗口，保持 Excel 处于可交互编辑状态
                ShowModelessForm(ref _cabinetAuxCalcForm, () => new Forms.CabinetAuxCalcForm());
            }
            catch (Exception ex)
            {
                // 捕获异常防止程序闪退
                System.Windows.Forms.MessageBox.Show($"弹出智能辅材与壳体计算窗口失败: {ex.Message}", "系统提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 弹出「更新当前分类 / 更新所有分类」参数确认小窗 (前置严格合规校验，不符合直接弹窗阻断)
        /// </summary>
        /// <param name="allCategories">true=更新所有分类，false=更新当前分类</param>
        public static void ShowCabinetAuxQuickUpdateDialog(bool allCategories)
        {
            try
            {
                // 1. 执行前置合规校验，不合法直接弹窗阻断而不打开确认小窗
                var check = ValidateAuxBatchUpdateTarget(allCategories);
                if (!check.Valid)
                {
                    System.Windows.Forms.MessageBox.Show(check.ErrorMessage, "合规校验提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                // 1.5 前置核验辅材壳体填写模块授权与当日剩余试用额度（不扣次）
                if (!Auth.AuxBoxQuotaGuard.TryPrepareQuota(out _, out _))
                {
                    return;
                }

                // 2. 若窗体真实存活，先切换更新范围，再走统一复用逻辑完成 Owner 迁移、还原与激活
                if (IsModelessFormAlive(_cabinetAuxQuickUpdateForm))
                {
                    // 更新已有确认小窗的范围与目标工作表
                    _cabinetAuxQuickUpdateForm!.SwitchScope(allCategories, check.TargetSheetName);
                    // 统一复用 ShowModelessForm 处理 Owner 迁移、最小化还原与置前激活
                    ShowModelessForm(ref _cabinetAuxQuickUpdateForm, () => new Forms.CabinetAuxQuickUpdateForm(allCategories, check.TargetSheetName));
                    return;
                }

                // 3. 创建并展示非模态确认小窗
                ShowModelessForm(ref _cabinetAuxQuickUpdateForm, () => new Forms.CabinetAuxQuickUpdateForm(allCategories, check.TargetSheetName));
            }
            catch (Exception ex)
            {
                // 全局捕获异常防止闪退
                System.Windows.Forms.MessageBox.Show($"弹出辅材壳体更新确认小窗失败: {ex.Message}", "系统提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 弹出「当前箱柜填写」360×700px 瀑布流伴随联动小窗 (非模态置顶，随 Excel 选区自动刷新)
        /// </summary>
        public static void ShowCabinetAuxQuickPanelDialog()
        {
            try
            {
                // 以非模态方式展示 360x700 伴随小窗，保持 Excel 处于自由选区交互状态
                ShowModelessForm(ref _cabinetAuxQuickPanelForm, () => new Forms.CabinetAuxQuickPanelForm());
            }
            catch (Exception ex)
            {
                // 捕获异常防止程序闪退
                System.Windows.Forms.MessageBox.Show($"弹出当前箱柜填写小窗失败: {ex.Message}", "系统提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 通知 360×700 当前箱柜小窗：Excel 选区发生变动
        /// </summary>
        public static void NotifyCabinetAuxQuickPanelSelectionChanged(string sheetName, int row)
        {
            // 仅当小窗处于打开可见状态时转发防抖刷新请求
            if (!IsCabinetAuxQuickPanelVisible) return;
            _cabinetAuxQuickPanelForm!.OnExcelSelectionChanged(sheetName, row);
        }

        /// <summary>
        /// 通知 360×700 当前箱柜小窗：Excel 活动工作表切换
        /// </summary>
        public static void NotifyCabinetAuxQuickPanelSheetActivated(string sheetName)
        {
            // 仅当小窗处于打开可见状态时转发刷新请求
            if (!IsCabinetAuxQuickPanelVisible) return;
            _cabinetAuxQuickPanelForm!.OnExcelSheetActivated(sheetName);
        }

        /// <summary>
        /// 通知 360×700 当前箱柜小窗：Excel 单元格内容编辑变动
        /// </summary>
        public static void NotifyCabinetAuxQuickPanelSheetChanged(string sheetName, int row)
        {
            // 仅当小窗处于打开可见状态时转发强制重算请求
            if (!IsCabinetAuxQuickPanelVisible) return;
            _cabinetAuxQuickPanelForm!.OnExcelSheetCellChanged(sheetName, row);
        }

        /// <summary>
        /// 通知 360×700 当前箱柜小窗：定额规则已被外部（原大界面或批量更新小窗）修改并保存
        /// </summary>
        public static void NotifyCabinetAuxRulesChanged()
        {
            // 若 360×700 小窗未销毁且可见，立即同步最新规则并重算当前箱柜
            if (_cabinetAuxQuickPanelForm != null && !_cabinetAuxQuickPanelForm.IsDisposed)
            {
                _cabinetAuxQuickPanelForm.NotifyRulesExternallyUpdated();
            }
        }

        /// <summary>
        /// 启动并弹出基于 WebView2 + Vue 3 的“我的企业设置”窗口 (非模态，可编辑 Excel)
        /// </summary>
        public static void ShowEnterpriseSettingsDialog()
        {
            try
            {
                // 以非模态方式展示企业设置窗口，保持 Excel 处于可交互编辑状态
                ShowModelessForm(ref _enterpriseSettingsForm, () => new EnterpriseSettingsForm());
            }
            catch (Exception ex)
            {
                // 全局捕获异常防止程序闪退
                System.Windows.Forms.MessageBox.Show($"弹出企业设置窗口失败: {ex.Message}", "系统提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 启动并弹出基于 WebView2 + Vue 3 的“系统设置”窗口 (非模态，可编辑 Excel)
        /// </summary>
        public static void ShowAppSettingsDialog()
        {
            try
            {
                // 以非模态方式展示系统设置窗口，保持 Excel 处于可交互编辑状态
                ShowModelessForm(ref _appSettingsForm, () => new Forms.AppSettingsForm());
            }
            catch (Exception ex)
            {
                // 全局捕获异常防止程序闪退
                System.Windows.Forms.MessageBox.Show($"弹出系统设置窗口失败: {ex.Message}", "系统提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 激活并强力置顶新创建的工作簿视口
        /// </summary>
        public static void ActivateCreatedWorkbook(string targetPath)
        {
            try
            {
                // 获取 Excel Application COM 接口 (安全调用)
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null || string.IsNullOrEmpty(targetPath)) return;

                // 遍历已打开的工作簿
                foreach (dynamic wb in app.Workbooks)
                {
                    if (string.Equals(wb.FullName, targetPath, StringComparison.OrdinalIgnoreCase))
                    {
                        // 激活目标工作簿
                        wb.Activate();
                        // 最大化当前窗口视口
                        app.ActiveWindow.WindowState = -4137; // xlMaximized
                        break;
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录激活异常日志
                LogHelper.WriteLog($"激活工作簿异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 执行一步撤销操作 (Undo)
        /// </summary>
        /// <returns>是否成功执行撤销</returns>
        public static bool Undo()
        {
            // 调度撤销重做中心单例执行撤销操作
            return Services.UndoRedoManager.Instance.Undo();
        }

        /// <summary>
        /// 执行一步重做/还原操作 (Redo)
        /// </summary>
        /// <returns>是否成功执行重做</returns>
        public static bool Redo()
        {
            // 调度撤销重做中心单例执行重做操作
            return Services.UndoRedoManager.Instance.Redo();
        }

        /// <summary>
        /// 清空所有撤销与还原历史记录
        /// </summary>
        public static void ClearUndoHistory()
        {
            // 调度撤销重做中心清空历史栈
            Services.UndoRedoManager.Instance.Clear();
        }

        /// <summary>
        /// 当前是否有可撤销的操作
        /// </summary>
        public static bool CanUndo => Services.UndoRedoManager.Instance.CanUndo;

        /// <summary>
        /// 当前是否有可还原重做的操作
        /// </summary>
        public static bool CanRedo => Services.UndoRedoManager.Instance.CanRedo;

        /// <summary>
        /// 下一个可撤销操作的显示名称
        /// </summary>
        public static string? CurrentUndoName => Services.UndoRedoManager.Instance.CurrentUndoName;

        /// <summary>
        /// 下一个可还原操作的显示名称
        /// </summary>
        public static string? CurrentRedoName => Services.UndoRedoManager.Instance.CurrentRedoName;

        /// <summary>
        /// 执行 Excel 系统原生隐藏操作：依据当前选区智能隐藏整行或整列
        /// </summary>
        public static void ExecuteNativeHide()
        {
            try
            {
                // 获取 Excel 宿主 COM Application 动态句柄
                dynamic? app = ExcelDnaUtil.Application;
                // 校验宿主实例有效性
                if (app == null) return;

                // 获取当前活动工作表对象
                dynamic? activeSheet = app.ActiveSheet;
                // 获取当前工作簿选区 Range 对象
                dynamic? selection = app.Selection;
                // 校验工作表与选区是否有效
                if (activeSheet == null || selection == null) return;

                // 读取当前工作表实际总物理行数
                int totalRows = activeSheet.Rows.Count;
                // 读取当前工作表实际总物理列数
                int totalCols = activeSheet.Columns.Count;

                // 全选整个工作表校验：禁止全表隐藏以防 Excel 抛出 COM 异常
                if (selection.Rows.Count >= totalRows && selection.Columns.Count >= totalCols)
                {
                    return;
                }

                // 遍历选区包含的每一个独立 Area 区域（兼容 Ctrl 离散多选）
                foreach (dynamic area in selection.Areas)
                {
                    // 判断当前区域是否为完整整列选区
                    bool isEntireColumn = (area.Rows.Count >= totalRows);
                    // 判断当前区域是否为完整整行选区
                    bool isEntireRow = (area.Columns.Count >= totalCols);

                    // 场景 1: 用户明确框选了整列 (且未全选整行)
                    if (isEntireColumn && !isEntireRow)
                    {
                        // 执行原生整列隐藏
                        area.EntireColumn.Hidden = true;
                    }
                    // 场景 2: 用户框选了整行或处于普通单元格内部
                    else
                    {
                        // 统一对涉及的物理行执行整行隐藏
                        area.EntireRow.Hidden = true;
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录原生隐藏执行异常日志
                LogHelper.WriteLog($"执行 Excel 原生隐藏异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 执行 Excel 系统原生取消隐藏操作：恢复当前选区范围内被隐藏的整行或整列
        /// </summary>
        public static void ExecuteNativeUnhide()
        {
            try
            {
                // 获取 Excel 宿主 COM Application 动态句柄
                dynamic? app = ExcelDnaUtil.Application;
                // 校验宿主实例有效性
                if (app == null) return;

                // 获取当前活动工作表对象
                dynamic? activeSheet = app.ActiveSheet;
                // 获取当前工作簿选区 Range 对象
                dynamic? selection = app.Selection;
                // 校验工作表与选区是否有效
                if (activeSheet == null || selection == null) return;

                // 读取当前工作表实际总物理行数
                int totalRows = activeSheet.Rows.Count;
                // 读取当前工作表实际总物理列数
                int totalCols = activeSheet.Columns.Count;

                // 遍历选区包含的每一个独立 Area 区域（兼容 Ctrl 离散多选）
                foreach (dynamic area in selection.Areas)
                {
                    // 判断当前区域是否为完整整列选区
                    bool isEntireColumn = (area.Rows.Count >= totalRows);
                    // 判断当前区域是否为完整整行选区
                    bool isEntireRow = (area.Columns.Count >= totalCols);

                    // 场景 1: 若当前区域为整列选区 (且未全选整行)
                    if (isEntireColumn && !isEntireRow)
                    {
                        // 仅恢复当前选区范围内的隐藏列
                        area.EntireColumn.Hidden = false;
                    }
                    // 场景 2: 若当前区域为整行选区 (且未全选整列)
                    else if (isEntireRow && !isEntireColumn)
                    {
                        // 仅恢复当前选区范围内的隐藏行
                        area.EntireRow.Hidden = false;
                    }
                    // 场景 3: 常规单元格选区或全选整个工作表
                    else
                    {
                        // 尝试恢复选区所跨行的隐藏状态
                        try { area.EntireRow.Hidden = false; } catch { }
                        // 尝试恢复选区所跨列的隐藏状态
                        try { area.EntireColumn.Hidden = false; } catch { }
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录原生取消隐藏执行异常日志
                LogHelper.WriteLog($"执行 Excel 原生取消隐藏异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 针对单张分类工作表执行规则 6、7、8 自愈、元器件行公式刷新与单表死链清理
        /// </summary>
        /// <param name="sheet">目标分类工作表 COM 实例</param>
        /// <param name="activeWb">所属工作簿 COM 实例</param>
        /// <param name="forceRebuild">是否强制全量重建定义名称</param>
        /// <returns>校准箱柜数与修复元器件行数的二元组</returns>
        public static (int fixedCabinets, int fixedComponentRows) RepairSingleCategorySheetInternal(dynamic sheet, dynamic activeWb, bool forceRebuild = true)
        {
            // 初始化返回计数
            int fixedCabinets = 0;
            int fixedComponentRows = 0;

            if (sheet == null || activeWb == null) return (0, 0);

            try
            {
                // 1. 强制执行全量箱柜定义名称、双向超链接及小计公式重建自愈 (规则 6、7、8)
                fixedCabinets = Tool.FixAndFillCabinetNamesForSheet(sheet, forceRebuild: forceRebuild);

                // 2. 提取当前分类表中所有有效的箱柜锚点字典 (规则 6 架构)
                var cabinets = Tool.GetSheetValidCabinets((object)sheet, (object)activeWb);
                if (cabinets != null && cabinets.Count > 0)
                {
                    // 逐台箱柜遍历修复底部明细区域元器件行公式及汇总行联动公式
                    foreach (var kvp in cabinets)
                    {
                        // 提取箱柜锚点数据
                        var cab = kvp.Value;
                        // 提取物理行号
                        int sumRow = cab.Sum != null ? Convert.ToInt32(cab.Sum.Row) : 0;
                        int detRow = cab.Det != null ? Convert.ToInt32(cab.Det.Row) : 0;
                        int subsumRow = cab.Subsum != null ? Convert.ToInt32(cab.Subsum.Row) : 0;
                        int tolsumRow = cab.Tolsum != null ? Convert.ToInt32(cab.Tolsum.Row) : 0;

                        // 校验明细块各行号合法性 (规则 6 架构)
                        if (detRow > 0 && subsumRow > detRow && tolsumRow >= subsumRow)
                        {
                            // 元器件起始行号 (规则 6: detRow + 2)
                            int compStartRow = detRow + 2;
                            // 规则 7: 内存 2D 数组批量自愈底部明细元器件行 A/G/H/J/K 列公式及小计求和公式
                            int fixedRows = RefreshCabinetFeeAreaFormulas(sheet, detRow, compStartRow, subsumRow, tolsumRow);
                            fixedComponentRows += fixedRows;

                            // 若存在顶部汇总行，确保汇总行公式与明细总计行联动完好
                            if (sumRow > 0)
                            {
                                try
                                {
                                    // G 列单价公式绑定明细总计行 G 列
                                    sheet.Cells[sumRow, 7].Formula = $"=G{tolsumRow}"; // --硬编码: 汇总单价公式--
                                    // H 列总价公式 = 数量(F列) * 单价(G列)
                                    sheet.Cells[sumRow, 8].Formula = $"=F{sumRow}*G{sumRow}"; // --硬编码: 汇总总价公式--
                                    // J 列成本总价公式绑定明细总计行成本总价 K 列
                                    sheet.Cells[sumRow, 10].Formula = $"=K{tolsumRow}"; // --硬编码: 汇总成本公式--
                                    // K 列毛利公式 = 销售总价(H列) - 成本总价(J列)
                                    sheet.Cells[sumRow, 11].Formula = $"=H{sumRow}-J{sumRow}"; // --硬编码: 汇总毛利公式--
                                    // L 列毛利率公式 (防除以 0 保护)
                                    sheet.Cells[sumRow, 12].Formula = $"=IF(H{sumRow}=0,0,K{sumRow}/H{sumRow})"; // --硬编码: 汇总毛利率公式--
                                }
                                catch { }
                            }
                        }
                    }
                }

                // 3. 清理单工作表内的失效死链 (#REF!) 幽灵名称
                try
                {
                    foreach (dynamic sName in sheet.Names)
                    {
                        string sRef = Convert.ToString(sName.RefersTo) ?? "";
                        if (sRef.Contains("#REF!"))
                        {
                            sName.Delete();
                        }
                    }
                }
                catch { }
            }
            catch (Exception exSheet)
            {
                // 记录单表自愈异常日志
                LogHelper.WriteLog($"单表自愈异常: {exSheet.Message}");
            }

            return (fixedCabinets, fixedComponentRows);
        }

        /// <summary>
        /// 仅检查并修复当前活动工作表分类 (主按钮功能)
        /// 严格遵循规则 9：若当前活动表不是分类明细表直接弹窗拦截，绝不盲目兜底
        /// 修复时自动对齐【项目信息】主表与当前分类表
        /// </summary>
        public static void RepairCurrentCategory()
        {
            try
            {
                // 获取 Excel 宿主 COM 应用程序实例 (安全调用)
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return;

                // 获取当前活动工作簿
                dynamic? activeWb = app.ActiveWorkbook;
                if (activeWb == null)
                {
                    // 弹出未打开工作簿提示窗 --硬编码: 系统提示文本--
                    System.Windows.Forms.MessageBox.Show("当前未检测到打开的 Excel 工作簿，无法执行修复。", "系统提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
                    return;
                }

                // 核心准入检查：工作簿必须是包含【项目信息】的标准成套工程工作簿
                if (!Tool.IsProjectWorkbook(activeWb))
                {
                    // 规则 9：非成套工程工作簿直接报错提示拦截 --硬编码: 系统提示文本--
                    System.Windows.Forms.MessageBox.Show("当前工作簿不是标准成套工程工作簿（缺少【项目信息】主表中枢），无法执行分类修复。", "系统提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                // 获取当前活动工作表
                dynamic? activeSheet = app.ActiveSheet;
                if (activeSheet == null) return;

                string sheetName = Convert.ToString(activeSheet.Name)?.Trim() ?? "";

                // 规则 9 守门：检查是否为系统保留表或报表
                if (string.IsNullOrWhiteSpace(sheetName) || Tool.IsReservedOrReportSheet(sheetName))
                {
                    // 规则 9：直接前端弹窗报错提醒，严禁自以为是兜底 --硬编码: 警告提示文本--
                    System.Windows.Forms.MessageBox.Show($"当前活动工作表【{sheetName}】是系统保留表或汇总报表，不是分类明细表，无法执行单表分类修复。\n\n如需修复特定分类，请先在下方标签栏点击切换至对应的分类工作表；或点击下拉菜单选择【修复全部】。", "操作提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                // 暂存原有屏幕刷新与警告事件状态
                bool prevUpdating = app.ScreenUpdating;
                bool prevAlerts = app.DisplayAlerts;
                bool prevEvents = app.EnableEvents;

                // 压栈开启静默模式防止界面闪烁卡顿
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;

                int fixedCabs = 0;
                int fixedRows = 0;

                try
                {
                    // 1. 核心对齐：先将当前分类工作表与【项目信息】主表进行双向对齐与注册，并治愈项目信息表 A 列历史错乱样式
                    AlignProjectInfoCategory(activeWb, sheetName, healColumnAStyles: true);

                    // 2. 调度单表自愈引擎，重建四元组、自愈元器件公式与小计总计联动
                    (int fixedCabinets, int fixedComponentRows) result = RepairSingleCategorySheetInternal(activeSheet, activeWb, forceRebuild: true);
                    // 读取物理元组字段 Item1/Item2，彻底避免 DLR 动态反射查找抛出 fixedCabinets 未定义异常
                    fixedCabs = result.Item1;
                    fixedRows = result.Item2;
                }
                finally
                {
                    // 严格成对恢复 Excel 原有运行状态
                    app.ScreenUpdating = prevUpdating;
                    app.DisplayAlerts = prevAlerts;
                    app.EnableEvents = prevEvents;
                }

                // 3. 构建单表修复完成报告 --硬编码: 报告文本--
                string successMsg = $"✅ 分类表【{sheetName}】修复完成！\n\n" +
                                     $"• 校准成套箱柜定义名称：{fixedCabs} 台套\n" +
                                     $"• 修复底部明细元器件行公式：{fixedRows} 行\n" +
                                     $"• 已深度对齐【项目信息】主表汇总行、联动公式与双向超链接。\n\n" +
                                     $"已按规则 6 校准所有箱柜的 Cab_Sum / Cab_Det / Cab_Subsum / Cab_Tolsum 拓扑，重挂双向超链接，并已恢复元器件行序号与计算公式。";

                // 弹出修复报告弹窗 --硬编码: 弹窗标题--
                System.Windows.Forms.MessageBox.Show(successMsg, "分类表修复报告", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                // 记录异常日志到日志系统
                LogHelper.WriteLog($"执行当前分类表修复异常: {ex.Message}");
                // 弹出异常告警提示 --硬编码: 弹窗标题--
                System.Windows.Forms.MessageBox.Show($"修复分类表时发生异常：{ex.Message}", "修复失败", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 一键检查并修复当前工作簿中所有定义名称、小计公式、双向超链接、死链清理及项目信息表对齐
        /// (下拉菜单【修复全部】入口)
        /// </summary>
        public static void RepairAllCategoriesAndAlign()
        {
            // 记录已扫描并修复的分类表数量
            int processedSheets = 0;
            // 记录成功校准并自愈的箱柜累计总数
            int totalFixedCabinets = 0;
            // 记录修复的元器件行公式累计总数
            int totalFixedComponentRows = 0;
            // 记录清理的断链与死链幽灵名称总数
            int cleanedDeadNames = 0;
            // 记录与项目信息主表成功对齐的分类表数
            int alignedCategoryCount = 0;

            try
            {
                // 获取 Excel 宿主 COM 应用程序实例 (安全调用)
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return;

                // 获取当前活动工作簿
                dynamic? activeWb = app.ActiveWorkbook;
                if (activeWb == null)
                {
                    // 弹出未打开工作簿提示窗 --硬编码: 系统提示文本--
                    System.Windows.Forms.MessageBox.Show("当前未检测到打开的 Excel 工作簿，无法执行定义名称修复。", "系统提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
                    return;
                }

                // 暂存原有屏幕刷新与警告事件状态
                bool prevUpdating = app.ScreenUpdating;
                bool prevAlerts = app.DisplayAlerts;
                bool prevEvents = app.EnableEvents;

                // 压栈开启静默模式防止界面闪烁卡顿
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;

                try
                {
                    // 1. 全局清理工作簿级失效死链 (#REF!) 幽灵名称
                    try
                    {
                        foreach (dynamic nameObj in activeWb.Names)
                        {
                            string refersTo = Convert.ToString(nameObj.RefersTo) ?? "";
                            if (refersTo.Contains("#REF!"))
                            {
                                nameObj.Delete();
                                cleanedDeadNames++;
                            }
                        }
                    }
                    catch { }

                    // 2. 清理各工作表级失效死链 (#REF!) 幽灵名称
                    foreach (dynamic sheet in activeWb.Worksheets)
                    {
                        try
                        {
                            foreach (dynamic sName in sheet.Names)
                            {
                                string sRef = Convert.ToString(sName.RefersTo) ?? "";
                                if (sRef.Contains("#REF!"))
                                {
                                    sName.Delete();
                                    cleanedDeadNames++;
                                }
                            }
                        }
                        catch { }
                    }

                    // 3. 核心关键步骤：全量深度双向对齐【项目信息】主表与各个分类表（修复模式启用 A 列样式自愈）
                    alignedCategoryCount = AlignProjectInfoAllCategories(activeWb, healColumnAStyles: true);

                    // 4. 遍历所有工作表执行箱柜定义名称全量自愈与明细公式修复 (规则 6、7、8)
                    foreach (dynamic sheet in activeWb.Worksheets)
                    {
                        // 判定是否为当前工程中的标准分类明细表
                        if (Tool.IsProjectCategorySheet(sheet, activeWb))
                        {
                            // 执行单表自愈引擎并显式强转元组，规避动态反射绑定
                            (int fixedCabinets, int fixedComponentRows) result = RepairSingleCategorySheetInternal(sheet, activeWb, forceRebuild: true);
                            // 累加修复的箱柜定义名称与元器件行公式数量
                            totalFixedCabinets += result.Item1;
                            totalFixedComponentRows += result.Item2;
                            processedSheets++;
                        }
                    }
                }
                finally
                {
                    // 严格成对恢复 Excel 原有运行状态
                    app.ScreenUpdating = prevUpdating;
                    app.DisplayAlerts = prevAlerts;
                    app.EnableEvents = prevEvents;
                }

                // 5. 构建修复完成结果报告
                string successMsg;
                if (processedSheets > 0)
                {
                    // 包含分类表时的标准报告 --硬编码: 报告文本--
                    successMsg = $"✅ 项目工具全量修复完成！\n\n" +
                                 $"• 扫描并修复分类工作表：{processedSheets} 个\n" +
                                 $"• 深度对齐【项目信息】主表分类：{alignedCategoryCount} 个\n" +
                                 $"• 校准成套箱柜定义名称：{totalFixedCabinets} 台套\n" +
                                 $"• 修复底部明细元器件行公式：{totalFixedComponentRows} 行\n" +
                                 $"• 清理断链失效幽灵名称：{cleanedDeadNames} 个\n\n" +
                                 $"已按规则 6 校准所有箱柜的 Cab_Sum / Cab_Det / Cab_Subsum / Cab_Tolsum 拓扑，重挂双向超链接，全面恢复底部明细中元器件行序号、单价、总价、成本及小计求和公式，并确保【项目信息】主表与分类表双向完全对齐。";
                }
                else
                {
                    // 未检测到受纳管分类表时的说明 --硬编码: 报告文本--
                    successMsg = $"✅ 扫描完成！\n\n" +
                                 $"• 清理断链失效幽灵名称：{cleanedDeadNames} 个\n" +
                                 $"• 当前工作簿中未检测到在【项目信息】中登记的标准分类明细表，未执行箱柜四元组名称注入与公式修复。";
                }

                // 弹出修复报告弹窗 --硬编码: 弹窗标题--
                System.Windows.Forms.MessageBox.Show(successMsg, "项目工具修复报告", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                // 记录异常日志到日志系统
                LogHelper.WriteLog($"执行一键全量修复异常: {ex.Message}");
                // 弹出异常告警提示 --硬编码: 弹窗标题--
                System.Windows.Forms.MessageBox.Show($"全量修复时发生异常：{ex.Message}", "修复失败", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 兼容保留旧命名接口，内部全量委托 RepairAllCategoriesAndAlign
        /// </summary>
        public static void RepairAllDefinedNames()
        {
            RepairAllCategoriesAndAlign();
        }

        /// <summary>
        /// 判定指定工作表是否应当使用成套专属右键菜单 (仅分类明细表与元件汇总表)
        /// 规则：
        /// 1. 外部非工程工作簿 -> false (使用系统原生菜单)
        /// 2. 【项目信息】表自身 -> false (使用系统原生菜单)
        /// 3. 【元件分布表】(含“分布”) -> false (按用户要求使用系统原生菜单)
        /// 4. 【元件汇总表】(含“元件汇总”) -> true (使用业务专属菜单)
        /// 5. 已登记在【项目信息】中的有效分类明细表 -> true (使用业务专属菜单)
        /// 6. 兜底：表中包含有效箱柜定义名称 (Cab_Det) -> true (使用业务专属菜单)
        /// 7. 其他无关表 (封面/目录/技术表/空白表等) -> false (使用系统原生菜单)
        /// </summary>
        /// <param name="activeSheet">当前右击的目标工作表 COM 对象</param>
        /// <returns>若需要弹出业务专属右键菜单返回 true，若使用 Excel 系统原生菜单返回 false</returns>
        public static bool ShouldUseCustomContextMenu(Microsoft.Office.Interop.Excel.Worksheet? activeSheet)
        {
            // 校验工作表有效性
            if (activeSheet == null) return false;

            try
            {
                // 1. 提取当前工作簿对象
                var wb = activeSheet.Parent as Microsoft.Office.Interop.Excel.Workbook;
                // 若非有效成套工程工作簿 (不含【项目信息】表)，直接使用系统原生菜单
                if (wb == null || !Tool.IsProjectWorkbook(wb))
                {
                    // 外部普通表格放行系统原生菜单
                    return false;
                }

                // 2. 提取当前工作表名称
                string sheetName = Convert.ToString(activeSheet.Name)?.Trim() ?? string.Empty;
                // 若表名为空则安全回退系统原生菜单
                if (string.IsNullOrEmpty(sheetName)) return false;

                // 3. 【项目信息】表自身：明确使用系统原生右键菜单
                if (string.Equals(sheetName, "项目信息", StringComparison.OrdinalIgnoreCase))
                {
                    // 项目信息主表中枢放行系统原生菜单
                    return false;
                }

                // 4. 【元件分布表】：依据用户明确需求，元件分布表自动使用系统原生右键菜单
                if (string.Equals(sheetName, DistributionSheetName, StringComparison.OrdinalIgnoreCase) ||
                    sheetName.Contains("分布"))
                {
                    // 元件汇总分布表放行系统原生右键菜单
                    return false;
                }

                // 5. 【元件汇总表】：包含“元件汇总”的标准全单大表，使用业务专属菜单
                if (string.Equals(sheetName, Models.ComponentMatchDefaults.ComponentSummarySheetName, StringComparison.OrdinalIgnoreCase) ||
                    sheetName.Contains("元件汇总"))
                {
                    // 元件汇总大表激活业务专属右键菜单
                    return true;
                }

                // 6. 白名单判定：从【项目信息】读取分类明细表登记集合 (60秒纯内存高速缓存直出)
                var categorySheets = Tool.GetProjectCategorySheetNames(wb);
                // 若当前表名属于受管分类明细表，激活业务专属右键菜单
                if (categorySheets != null && categorySheets.Contains(sheetName))
                {
                    // 受管分类明细表激活业务菜单
                    return true;
                }

                // 7. 特征兜底扫描：若未登记在白名单，但该表内包含有效的 Cab_Det_* 箱柜定义名称
                string detPrefix = Models.CabinetPrefixConfig.Current.DetPrefix;
                // 检查工作表级别定义名称中是否存在有效箱柜明细行标记
                if (activeSheet.Names != null)
                {
                    // 遍历工作表私有定义名称
                    foreach (Microsoft.Office.Interop.Excel.Name n in activeSheet.Names)
                    {
                        try
                        {
                            // 清理定义名称前缀与特殊字符
                            string nName = Convert.ToString(n.Name) ?? "";
                            if (nName.Contains("!")) nName = nName.Substring(nName.IndexOf("!") + 1);
                            nName = nName.Trim('\'', '=', ' ', '"');
                            // 匹配到有效箱柜明细前缀
                            if (nName.StartsWith(detPrefix, StringComparison.OrdinalIgnoreCase))
                            {
                                // 表内包含箱柜定义，判定为分类业务表
                                return true;
                            }
                        }
                        catch { }
                    }
                }

                // 检查工作簿级别定义名称中属于当前表的箱柜明细项
                if (wb.Names != null)
                {
                    // 遍历工作簿全局定义名称集合
                    foreach (Microsoft.Office.Interop.Excel.Name n in wb.Names)
                    {
                        try
                        {
                            // 清理全局定义名称
                            string nName = Convert.ToString(n.Name) ?? "";
                            if (nName.Contains("!")) nName = nName.Substring(nName.IndexOf("!") + 1);
                            nName = nName.Trim('\'', '=', ' ', '"');
                            // 匹配箱柜明细特征
                            if (nName.StartsWith(detPrefix, StringComparison.OrdinalIgnoreCase))
                            {
                                // 获取指向的引用单元格
                                var r = n.RefersToRange;
                                // 校验所属工作表名称与当前工作表一致
                                if (r != null && r.Worksheet != null &&
                                    string.Equals(Convert.ToString(r.Worksheet.Name), sheetName, StringComparison.OrdinalIgnoreCase))
                                {
                                    // 确认为属于当前表的有效箱柜定义，判定为分类业务表
                                    return true;
                                }
                            }
                        }
                        catch { }
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录判定异常日志并安全放行系统菜单
                LogHelper.WriteLog($"[ShouldUseCustomContextMenu] 判定表类型异常: {ex.Message}");
            }

            // 无任何业务表特征 (如封面、技术表、空白表等)，安全放行系统原生菜单
            return false;
        }

        /// <summary>
        /// 在 Windows 资源管理器中打开当前活动工作簿所在的本地目录并选中该文件
        /// </summary>
        public static void OpenCurrentWorkbookDirectory()
        {
            try
            {
                // 获取当前 Excel 应用程序实例及活动工作簿
                dynamic app = ExcelDnaUtil.Application;
                dynamic wb = app?.ActiveWorkbook;
                if (wb == null)
                {
                    // 当前无活动工作簿时直接弹窗提示
                    System.Windows.Forms.MessageBox.Show("当前没有打开的工作簿！", "打开目录", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                // 读取工作簿完整路径与所在目录路径
                string fullName = Convert.ToString(wb.FullName) ?? string.Empty;
                string dirPath = Convert.ToString(wb.Path) ?? string.Empty;
                if (string.IsNullOrWhiteSpace(dirPath) || !System.IO.File.Exists(fullName))
                {
                    // 未保存到本地磁盘的工作簿直接阻断并提示用户先保存
                    System.Windows.Forms.MessageBox.Show("当前文件尚未保存到本地磁盘，无法打开所在目录！\n请先保存文件后再试。", "打开目录", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                // 调用资源管理器打开目录并自动高亮选中当前工作簿文件
                System.Diagnostics.Process.Start("explorer.exe", $"/select,\"{fullName}\"");
            }
            catch (Exception ex)
            {
                // 记录异常日志并直接向前端报错提示
                LogHelper.WriteLog($"[OpenCurrentWorkbookDirectory] 打开目录异常: {ex.Message}");
                System.Windows.Forms.MessageBox.Show($"打开目录失败：{ex.Message}", "错误", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 先保存当前活动工作簿，再将文件本身复制到系统剪贴板
        /// </summary>
        public static void SaveAndCopyCurrentWorkbookToClipboard()
        {
            try
            {
                // 获取当前 Excel 应用程序实例及活动工作簿
                dynamic app = ExcelDnaUtil.Application;
                dynamic wb = app?.ActiveWorkbook;
                if (wb == null)
                {
                    // 当前无活动工作簿时直接弹窗提示
                    System.Windows.Forms.MessageBox.Show("当前没有打开的工作簿！", "复制文件", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                // 读取工作簿完整路径与所在目录路径
                string fullName = Convert.ToString(wb.FullName) ?? string.Empty;
                string dirPath = Convert.ToString(wb.Path) ?? string.Empty;
                if (string.IsNullOrWhiteSpace(dirPath) || !System.IO.File.Exists(fullName))
                {
                    // 未保存到本地磁盘的工作簿直接阻断并提示用户先保存
                    System.Windows.Forms.MessageBox.Show("当前文件尚未保存到本地磁盘，请先保存后再执行复制！", "复制文件", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                // 先执行保存，确保最新修改已写入磁盘文件
                wb.Save();

                // 构造文件列表集合并写入系统剪贴板
                var fileList = new System.Collections.Specialized.StringCollection();
                fileList.Add(fullName);
                System.Windows.Forms.Clipboard.SetFileDropList(fileList);

                // 无焦点悬浮 Toast 与状态栏反馈保存并复制成功
                ToastHelper.ShowSuccess($"已保存并复制文件到剪贴板：{System.IO.Path.GetFileName(fullName)}", app);
            }
            catch (Exception ex)
            {
                // 记录异常日志并直接向前端报错提示
                LogHelper.WriteLog($"[SaveAndCopyCurrentWorkbookToClipboard] 保存复制文件异常: {ex.Message}");
                System.Windows.Forms.MessageBox.Show($"保存并复制文件失败：{ex.Message}", "错误", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }
    }

    /// <summary>
    /// 支持关闭时隐藏保活、再次打开时瞬时复用的非模态窗体契约
    /// </summary>
    public interface IKeepAliveModelessForm
    {
        // 窗体从隐藏态重新显示时触发：还原迷你条并向前端刷新最新数据
        void OnReuseShow();
        // 宿主插件卸载或 Excel 退出时强制彻底关闭并释放底层资源
        void ForceCloseForShutdown();
    }

    /// <summary>
    /// Excel 批量操作性能作用域：统一挂起屏幕刷新、事件响应、弹窗警告与自动计算，并在退出时逆序安全恢复
    /// </summary>
    public sealed class ExcelBatchScope : IDisposable
    {
        // Excel COM 计算模式常量定义
        private const int XlCalculationManual = -4135; // --硬编码: Excel COM xlCalculationManual--
        private const int XlCalculationAutomatic = -4105; // --硬编码: Excel COM xlCalculationAutomatic--

        // 宿主 Application 对象引用与状态备份字段
        private readonly dynamic? _app;
        private readonly bool _oldScreenUpdating = true;
        private readonly bool _oldEnableEvents = true;
        // 弹窗状态备份与变更标记
        private readonly bool _oldDisplayAlerts = true;
        private readonly bool _changedDisplayAlerts;
        private readonly object? _oldCalculation;
        // 计算模式变更标记、退出重算开关与释放标记
        private readonly bool _changedCalculation;
        private readonly bool _calculateOnExit;
        private bool _disposed;

        /// <summary>
        /// 进入 Excel 批量操作作用域并挂起指定宿主状态
        /// </summary>
        public ExcelBatchScope(
            object? excelApp,
            bool disableAlerts = false,
            bool manualCalculation = true,
            bool calculateOnExit = false)
        {
            // 保存弱类型 COM 引用与退出重算标志
            _app = excelApp;
            _calculateOnExit = calculateOnExit;
            if (_app == null) return;

            // 1. 备份屏幕刷新与事件监听原值
            try { _oldScreenUpdating = Convert.ToBoolean(_app.ScreenUpdating); } catch { }
            try { _oldEnableEvents = Convert.ToBoolean(_app.EnableEvents); } catch { }

            // 2. 按需备份并关闭系统弹窗警告
            if (disableAlerts)
            {
                try
                {
                    _oldDisplayAlerts = Convert.ToBoolean(_app.DisplayAlerts);
                    _app.DisplayAlerts = false;
                    _changedDisplayAlerts = true;
                }
                catch { }
            }

            // 3. 按需备份并切换为手动计算模式以阻止逐行公式重算
            if (manualCalculation)
            {
                try
                {
                    _oldCalculation = _app.Calculation;
                    _app.Calculation = XlCalculationManual;
                    _changedCalculation = true;
                }
                catch { }
            }

            // 4. 关闭事件与屏幕刷新，降低批量写入期间 COM 往返开销
            try { _app.EnableEvents = false; } catch { }
            try { _app.ScreenUpdating = false; } catch { }
        }

        /// <summary>
        /// 逆序安全恢复 Excel 宿主状态，并按需触发一次全局计算
        /// </summary>
        public void Dispose()
        {
            // 防重复释放与空宿主防护
            if (_disposed || _app == null) return;
            _disposed = true;
            dynamic app = _app;

            // 1. 优先恢复计算模式，未取到原值时回退自动计算
            if (_changedCalculation)
            {
                try { app.Calculation = _oldCalculation ?? XlCalculationAutomatic; } catch { }
            }

            // 2. 按需在恢复计算模式后集中执行一次全工作簿重算
            if (_calculateOnExit)
            {
                try { app.Calculate(); } catch { }
            }

            // 3. 按需恢复系统弹窗警告状态
            if (_changedDisplayAlerts)
            {
                try { app.DisplayAlerts = _oldDisplayAlerts; } catch { }
            }

            // 4. 最后恢复事件监听与屏幕刷新
            try { app.EnableEvents = _oldEnableEvents; } catch { }
            try { app.ScreenUpdating = _oldScreenUpdating; } catch { }
        }
    }
}

