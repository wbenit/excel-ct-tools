using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel COM 事件与上下文菜单生命周期统一管理器
    /// 集中管理 SheetChange、SheetFollowHyperlink、SheetBeforeRightClick 以及右键菜单 CommandBars 控制
    /// </summary>
    public static class ExcelEventManager
    {
        // 保持对 Excel Application 实例的静态强引用，防止 GC 回收 COM 事件下沉节点
        private static Microsoft.Office.Interop.Excel.Application? _excelApp = null;

        // 保存对右键菜单按钮的强引用集合，防止 COM 事件下沉委托被 GC 提前回收导致点击无响应
        private static readonly List<dynamic> _contextMenuButtons = new List<dynamic>();

        // 记录上一次激活的工作簿唯一标识，避免相同工作簿重复激活产生冗余开销
        private static string _lastActivatedWorkbookKey = string.Empty;

        // 选区切换防抖延迟毫秒数与防抖定时器（抑制连续方向键移动时的频繁 COM 与弹窗开销）
        private const int SelectionDebounceMs = 90; // --硬编码: 选区切换防抖延迟毫秒数--
        private static System.Windows.Forms.Timer? _selectionDebounceTimer = null;
        private static long _selectionEventVersion = 0;

        // 暂存最新待执行选区上下文的强类型静态快照字段
        private static Microsoft.Office.Interop.Excel.Worksheet? _pendingSelectionSheet = null;
        private static Microsoft.Office.Interop.Excel.Range? _pendingSelectionTarget = null;
        private static string _pendingSelectionSheetName = string.Empty;
        private static bool _pendingIsSummaryWorksheet = false;
        private static bool _pendingNeedCadSync = false;
        private static bool _pendingNeedOverlay = false;
        private static int _pendingStartRow = 0;
        private static int _pendingEndRow = 0;
        private static int _pendingStartCol = 0;
        // 缓存待执行防抖选区的结束列索引，用于判定顶部汇总行是否包含 B 列
        private static int _pendingEndCol = 0;

        /// <summary>
        /// 注册 Excel 全局事件（SheetChange, SheetFollowHyperlink, SheetBeforeRightClick）
        /// </summary>
        public static void RegisterEvents()
        {
            try
            {
                // 获取并保持 Excel Application 静态引用，避免被 GC 回收 (安全调用)
                _excelApp = (Microsoft.Office.Interop.Excel.Application)ExcelDnaSafeAccessor.GetApplication();

                // 校验 _excelApp 对象有效性
                if (_excelApp == null) return;

                // 强行开启 Excel 系统级 EnableEvents 选项
                _excelApp.EnableEvents = true;

                // 先解除已有委托绑定，避免叠加；再重新绑定 SheetChange 事件处理函数
                _excelApp.SheetChange -= OnSheetChange;
                _excelApp.SheetChange += OnSheetChange;

                // 解除已有的 SheetFollowHyperlink 事件处理委托绑定
                _excelApp.SheetFollowHyperlink -= OnSheetFollowHyperlink;
                // 重新绑定 SheetFollowHyperlink 事件处理委托，实现跳转后的 ScrollRow 偏移定位
                _excelApp.SheetFollowHyperlink += OnSheetFollowHyperlink;

                // 解除已有的 SheetBeforeRightClick 事件处理委托绑定，避免重复挂载
                _excelApp.SheetBeforeRightClick -= OnSheetBeforeRightClick;
                // 重新绑定 SheetBeforeRightClick 事件处理委托，实现在第一个 Cab_Det 上方右击添加“新建箱柜”按钮
                _excelApp.SheetBeforeRightClick += OnSheetBeforeRightClick;

                // 解除已有的 SheetSelectionChange 事件处理委托绑定，避免重复挂载
                _excelApp.SheetSelectionChange -= OnSheetSelectionChange;
                // 重新绑定 SheetSelectionChange 事件处理委托，实现进入 C 列智能输入或 D 列物料联想下拉
                _excelApp.SheetSelectionChange += OnSheetSelectionChange;

                // 解除已有的 SheetBeforeDoubleClick 事件绑定
                _excelApp.SheetBeforeDoubleClick -= OnSheetBeforeDoubleClick;
                // 重新绑定 SheetBeforeDoubleClick 事件，双击 D 列单元格可快速触发物料智能联想
                _excelApp.SheetBeforeDoubleClick += OnSheetBeforeDoubleClick;

                // 解除已有的 SheetActivate 事件绑定，避免重复挂载
                _excelApp.SheetActivate -= OnSheetActivate;
                // 重新绑定 SheetActivate 事件，新建表格或切换工作表时即时唤醒聚光灯
                _excelApp.SheetActivate += OnSheetActivate;

                // 解除已有的 WorkbookActivate 事件绑定
                _excelApp.WorkbookActivate -= OnWorkbookActivate;
                // 重新绑定 WorkbookActivate 事件，激活或新建工作簿时自动挂载视口
                _excelApp.WorkbookActivate += OnWorkbookActivate;

                // 解除已有的 WorkbookDeactivate 事件绑定，避免重复挂载
                _excelApp.WorkbookDeactivate -= OnWorkbookDeactivate;
                // 重新绑定 WorkbookDeactivate 事件，监控工作簿失去焦点时的定义名称现场
                _excelApp.WorkbookDeactivate += OnWorkbookDeactivate;

                // 解除已有的 WorkbookBeforeClose 事件绑定，避免重复挂载
                _excelApp.WorkbookBeforeClose -= OnWorkbookBeforeClose;
                // 重新绑定 WorkbookBeforeClose 事件，在工作簿关闭前执行聚光灯安全避让
                _excelApp.WorkbookBeforeClose += OnWorkbookBeforeClose;

                // 解除已有的 WorkbookAfterSave 事件绑定
                _excelApp.WorkbookAfterSave -= OnWorkbookAfterSave;
                // 重新绑定 WorkbookAfterSave 事件，文件保存后即时刷新 Ribbon 本机项目收录状态
                _excelApp.WorkbookAfterSave += OnWorkbookAfterSave;

                // 贯彻核心指令：这里的撤回不使用快捷键，彻底归还 Ctrl+Z 与 Ctrl+Y 原生控制权
                try
                {
                    // 显式解绑 Ctrl+Z，确保 100% 保持 Excel 原生撤销行为
                    _excelApp.OnKey("^z");
                    // 显式解绑 Ctrl+Y，确保 100% 保持 Excel 原生还原行为
                    _excelApp.OnKey("^y");

                    // 挂接成套元器件专属全局快捷键 (Ctrl+Shift+C 复制, Ctrl+Shift+V 插入, Ctrl+Shift+D 删除, Ctrl+Shift+X 剪切)
                    _excelApp.OnKey("^+c", "MacroCopyComponentAction");
                    _excelApp.OnKey("^+v", "MacroInsertCopiedComponentAction");
                    _excelApp.OnKey("^+d", "MacroDeleteComponentAction");
                    _excelApp.OnKey("^+x", "MacroCutComponentAction");
                }
                catch { }

                // 启动后台空闲静默预热：提前加载 WebView2 内核与物料下拉界面，彻底消除用户首次点击冷启动延迟
                // 同时启动外部插入软件（如电小二）焦点切换守卫
                ExcelServices.StartExternalInsertFocusGuard();
                try
                {
                    ExcelDna.Integration.ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        ExcelServices.PreloadComponentMatchOverlay();
                    });
                }
                catch { }
            }
            catch (Exception ex)
            {
                // 弹出注册异常提示帮助诊断 (--硬编码: 弹窗标题与提示文本--)
                System.Windows.Forms.MessageBox.Show($"注册 Excel 事件失败: {ex.Message}", "系统提示");
            }
        }

        /// <summary>
        /// 注销所有已注册的 Excel 全局事件，并清理自定义右键菜单项
        /// </summary>
        public static void UnregisterEvents()
        {
            try
            {
                if (_excelApp != null)
                {
                    // 解除 SheetChange 事件绑定
                    _excelApp.SheetChange -= OnSheetChange;
                    // 解除 SheetFollowHyperlink 事件绑定
                    _excelApp.SheetFollowHyperlink -= OnSheetFollowHyperlink;
                    // 解除 SheetBeforeRightClick 事件绑定
                    _excelApp.SheetBeforeRightClick -= OnSheetBeforeRightClick;
                    // 解除 SheetSelectionChange 事件绑定
                    _excelApp.SheetSelectionChange -= OnSheetSelectionChange;
                    // 解除 SheetBeforeDoubleClick 事件绑定
                    _excelApp.SheetBeforeDoubleClick -= OnSheetBeforeDoubleClick;
                    // 解除 SheetActivate 事件绑定
                    _excelApp.SheetActivate -= OnSheetActivate;
                    // 解除 WorkbookActivate 事件绑定
                    _excelApp.WorkbookActivate -= OnWorkbookActivate;
                    // 解除 WorkbookDeactivate 事件绑定
                    _excelApp.WorkbookDeactivate -= OnWorkbookDeactivate;
                    // 解除 WorkbookBeforeClose 事件绑定
                    _excelApp.WorkbookBeforeClose -= OnWorkbookBeforeClose;
                    // 解除 WorkbookAfterSave 事件绑定
                    _excelApp.WorkbookAfterSave -= OnWorkbookAfterSave;

                    // 释放快捷键挂钩，恢复 Excel 原生按键映射
                    try
                    {
                        _excelApp.OnKey("^z");
                        _excelApp.OnKey("^y");

                        // 释放成套元器件专属快捷键
                        _excelApp.OnKey("^+c");
                        _excelApp.OnKey("^+v");
                        _excelApp.OnKey("^+d");
                        _excelApp.OnKey("^+x");
                    }
                    catch { }
                }

                // 释放选区防抖定时器并清理残留 COM 引用
                DisposeSelectionDebounceTimer();

                // 隐藏覆盖输入框与物料联想下拉浮窗
                ExcelServices.HideSmartInputOverlay();
                ExcelServices.HideComponentMatchOverlay();

                // 释放聚光灯浮窗与视口消息钩子
                ExcelServices.DisableSpotlight();

                // 停止外部插入软件焦点切换守卫
                ExcelServices.StopExternalInsertFocusGuard();

                // 彻底清理注册的右键菜单控件
                RemoveContextMenuControls();

                // 清空箱柜行号快速索引缓存，彻底释放持有的 COM 探针引用
                InvalidateCabinetRowLookupCache();
            }
            catch { }
        }

        /// <summary>
        /// 取消当前待执行的选区防抖任务并立即释放强类型 COM 引用
        /// </summary>
        private static void CancelSelectionDebounce()
        {
            // 递增版本号使所有排队中的旧异步回调自动失效
            _selectionEventVersion++;
            try { _selectionDebounceTimer?.Stop(); } catch { }
            // 及时释放暂存的工作表与单元格 COM 对象引用
            _pendingSelectionSheet = null;
            _pendingSelectionTarget = null;
            _pendingNeedCadSync = false;
            _pendingNeedOverlay = false;
        }

        /// <summary>
        /// 停止并销毁选区防抖定时器（插件卸载或注销事件时调用）
        /// </summary>
        private static void DisposeSelectionDebounceTimer()
        {
            // 先取消挂起任务并递增版本号
            CancelSelectionDebounce();
            if (_selectionDebounceTimer != null)
            {
                try
                {
                    // 解绑回调并释放 WinForms 定时器资源
                    _selectionDebounceTimer.Tick -= OnSelectionDebounceTick;
                    _selectionDebounceTimer.Dispose();
                }
                catch { }
                _selectionDebounceTimer = null;
            }
        }

        /// <summary>
        /// 选区防抖定时器到期回调：派发至 Excel 空闲宏队列安全执行 COM 读写与浮窗展示
        /// </summary>
        private static void OnSelectionDebounceTick(object? sender, EventArgs e)
        {
            // 单次触发后立即停止定时器，捕获当前防抖版本号
            try { _selectionDebounceTimer?.Stop(); } catch { }
            long expectedVersion = _selectionEventVersion;
            try
            {
                // 切入 Excel-DNA 宏安全上下文，自动避让单元格编辑态 COM 拒绝异常
                ExcelAsyncUtil.QueueAsMacro(() => ExecuteDebouncedSelectionWork(expectedVersion));
            }
            catch { }
        }

        /// <summary>
        /// 防抖到期后实际执行选区 CAD 联动推送与智能浮窗激活
        /// </summary>
        private static void ExecuteDebouncedSelectionWork(long expectedVersion)
        {
            // 若已有更新的选区事件到达或宿主已释放，直接丢弃过期任务
            if (expectedVersion != _selectionEventVersion || _excelApp == null) return;

            // 取出上下文快照后立即清空静态 COM 引用，防止长期滞留 Excel 对象
            Microsoft.Office.Interop.Excel.Worksheet? ws = _pendingSelectionSheet;
            Microsoft.Office.Interop.Excel.Range? target = _pendingSelectionTarget;
            string sheetTitle = _pendingSelectionSheetName;
            bool isSummaryWorksheet = _pendingIsSummaryWorksheet;
            bool needCadSync = _pendingNeedCadSync;
            bool needOverlay = _pendingNeedOverlay;
            int startRow = _pendingStartRow;
            int endRow = _pendingEndRow;
            int startCol = _pendingStartCol;
            // 读取选区结束列索引
            int endCol = _pendingEndCol;
            _pendingSelectionSheet = null;
            _pendingSelectionTarget = null;

            try
            {
                // 1. 执行防抖后的 CAD 联动句柄批量读取与推送
                if (needCadSync && ws != null && startRow > 0 && endRow >= startRow)
                {
                    try
                    {
                        // 分类明细表：优先检查首行是否命中顶部汇总行 (Cab_Sum_*)
                        if (!isSummaryWorksheet && ExcelServices.TryGetSummaryRowCabinetLink(ws, startRow, out int sumDetRow, out string sumCabName, out string sumSourceDwg))
                        {
                            // 顶部汇总行仅在选区包含 B 列 (第 2 列) 时触发联动 CAD --硬编码: B列索引2--
                            if (startCol <= 2 && endCol >= 2)
                            {
                                var sumHandleList = new List<string>();
                                var sumHandleSet = new HashSet<string>(StringComparer.Ordinal);
                                // 从对应的 Cab_Det 行 AD 列读取 2 个定位点句柄，为空时回退 AA 列
                                string rawDetHandles = Convert.ToString(ws.Range[$"AD{sumDetRow}"].Value2)?.Trim() ?? string.Empty;
                                if (string.IsNullOrEmpty(rawDetHandles))
                                {
                                    rawDetHandles = Convert.ToString(ws.Range[$"AA{sumDetRow}"].Value2)?.Trim() ?? string.Empty;
                                }
                                if (!string.IsNullOrEmpty(rawDetHandles))
                                {
                                    // 兼容两级分隔符拆分并去重收集有效句柄
                                    string[] detParts = rawDetHandles.Split(new[] { ',', ';', '-', ' ' }, StringSplitOptions.RemoveEmptyEntries);
                                    foreach (var p in detParts)
                                    {
                                        string cleanP = p.Trim();
                                        if (!string.IsNullOrEmpty(cleanP) && sumHandleSet.Add(cleanP))
                                        {
                                            sumHandleList.Add(cleanP);
                                        }
                                    }
                                }
                                // 推送对应箱柜的 Det 句柄、柜名与源 DWG 路径至 CAD（多行框选仅取首行箱柜）
                                Services.CadSyncClient.SendHandlesDebounced(sumHandleList, true, cabinetName: sumCabName, model: sumCabName, sourceDwgPath: sumSourceDwg);
                            }
                        }
                        else
                        {
                        var handleList = new List<string>();
                        // 使用 HashSet 实现 O(1) 句柄去重且保持原顺序
                        var handleSet = new HashSet<string>(StringComparer.Ordinal);
                        // 仅用 1 次 COM 批量读取 AA:AD 四列数据到内存 (col 1=AA, col 4=AD)
                        object? rawBlock = ws.Range[$"AA{startRow}:AD{endRow}"].Value2;
                        if (rawBlock is object[,] blockArr)
                        {
                            // 按行遍历内存二维数组提取句柄
                            int rowLen = blockArr.GetLength(0);
                            for (int rIdx = 1; rIdx <= rowLen; rIdx++)
                            {
                                // 优先取 AD 列 (第 4 列)，为空时回退 AA 列 (第 1 列)
                                string rawHandles = Convert.ToString(blockArr[rIdx, 4])?.Trim() ?? string.Empty;
                                if (string.IsNullOrEmpty(rawHandles))
                                {
                                    rawHandles = Convert.ToString(blockArr[rIdx, 1])?.Trim() ?? string.Empty;
                                }
                                if (!string.IsNullOrEmpty(rawHandles))
                                {
                                    // 兼容两级分隔符（逗号“,”与连字符“-”）进行拆分提取
                                    string[] parts = rawHandles.Split(new[] { ',', ';', '-', ' ' }, StringSplitOptions.RemoveEmptyEntries);
                                    foreach (var p in parts)
                                    {
                                        // 去重并保持原顺序收集有效句柄
                                        string cleanP = p.Trim();
                                        if (!string.IsNullOrEmpty(cleanP) && handleSet.Add(cleanP))
                                        {
                                            handleList.Add(cleanP);
                                        }
                                    }
                                }
                            }
                        }

                        // 智能解析提取当前选区行所属箱柜名称与源 DWG 图纸路径
                        string activeCabinetName = ExcelServices.GetActiveCabinetName(ws, startRow);
                        string activeSourceDwg = ExcelServices.GetActiveCabinetSourceDwg(ws, startRow);

                        // 提取当前选中行的规格型号 (支持普通分类表 C 列与元件汇总表 D/C/R 列)
                        string selectedModel = string.Empty;
                        if (isSummaryWorksheet)
                        {
                            // 元件汇总表：优先 D 列，回退 C 列再回退 R 列
                            selectedModel = Convert.ToString(ws.Range[$"D{startRow}"].Value2)?.Trim() ?? string.Empty;
                            if (string.IsNullOrEmpty(selectedModel))
                            {
                                selectedModel = Convert.ToString(ws.Range[$"C{startRow}"].Value2)?.Trim() ?? string.Empty;
                            }
                            if (string.IsNullOrEmpty(selectedModel))
                            {
                                selectedModel = Convert.ToString(ws.Range[$"R{startRow}"].Value2)?.Trim() ?? string.Empty;
                            }
                        }
                        else
                        {
                            // 分类明细表：提取 C 列型号规格
                            selectedModel = Convert.ToString(ws.Range[$"C{startRow}"].Value2)?.Trim() ?? string.Empty;
                        }

                        // 推送至 CAD 联动客户端
                        Services.CadSyncClient.SendHandlesDebounced(handleList, true, cabinetName: activeCabinetName, model: selectedModel, sourceDwgPath: activeSourceDwg);
                        }
                    }
                    catch { }
                }

                // 2. 执行防抖后的单单元格智能浮窗激活逻辑
                if (needOverlay && ws != null && target != null)
                {
                    if (startCol == 3 && !isSummaryWorksheet)
                    {
                        // 分类明细表 C 列：校验是否落在有效元器件行或计费行区间
                        if (ExcelServices.IsCategoryComponentOrFeeRow(ws, startRow))
                        {
                            // 读取物料匹配“搜索”开关，优先弹出物料联想下拉框
                            var matchCfg = ExcelServices.LoadComponentMatchFilterConfig();
                            if (matchCfg != null && matchCfg.EnableSearchOverlay)
                            {
                                ExcelServices.HideSmartInputOverlay();
                                ExcelServices.ShowComponentMatchOverlay(target, isCategoryRowValidated: true);
                            }
                            else
                            {
                                // 未开启物料搜索时回退判断智能输入覆盖框开关
                                var smartCtrl = new Controllers.SmartInputController();
                                var smartCfg = smartCtrl.GetConfig();
                                if (smartCfg != null && smartCfg.AutoPopupFloatWindow)
                                {
                                    ExcelServices.HideComponentMatchOverlay();
                                    ExcelServices.ShuRu(target, isCategoryRowValidated: true);
                                }
                                else
                                {
                                    ExcelServices.HideSmartInputOverlay();
                                    ExcelServices.HideComponentMatchOverlay();
                                }
                            }
                        }
                        else
                        {
                            // 落在非元器件/计费行时静默隐藏全部浮窗
                            ExcelServices.HideSmartInputOverlay();
                            ExcelServices.HideComponentMatchOverlay();
                        }
                    }
                    else if (startCol == 4 && isSummaryWorksheet)
                    {
                        // 元件汇总表 D 列：隐藏智能输入并在“点击查询”或空白时弹出物料联想下拉
                        ExcelServices.HideSmartInputOverlay();
                        string cellVal = Convert.ToString(target.Value2)?.Trim() ?? string.Empty;
                        if (cellVal.Contains(ComponentMatchDefaults.MultipleCandidatesText) || string.IsNullOrEmpty(cellVal))
                        {
                            ExcelServices.ShowComponentMatchOverlay(target);
                        }
                        else
                        {
                            ExcelServices.HideComponentMatchOverlay();
                        }
                    }
                }
            }
            catch
            {
                // 切表或旧选区失效等异常时静默兜底隐藏浮窗
                ExcelServices.HideSmartInputOverlay();
                ExcelServices.HideComponentMatchOverlay();
            }
        }

        /// <summary>
        /// 响应工作表单元格焦点切换事件，实现轻量即时守门与 90ms 防抖调度 CAD 联动/智能浮窗
        /// </summary>
        private static void OnSheetSelectionChange(object shObj, Microsoft.Office.Interop.Excel.Range target)
        {
            try
            {
                // 校验目标单元格与全局 Application
                if (target == null || _excelApp == null) return;

                // 0. 若开启了聚光灯高亮功能，即时计算并更新当前选中单元格的行列十字高亮区域
                if (ExcelServices.IsSpotlightEnabled)
                {
                    ExcelServices.UpdateSpotlightPosition(target);
                }

                // 提取所属工作表与工作簿 COM 对象
                var ws = (shObj as Microsoft.Office.Interop.Excel.Worksheet) ?? target.Worksheet;
                var wb = ws?.Parent as Microsoft.Office.Interop.Excel.Workbook;

                // 核心安全守门一：非成套工程工作簿 0ms 放行退出，并取消挂起的选区防抖
                if (!Tool.IsProjectWorkbook(wb))
                {
                    CancelSelectionDebounce();
                    ExcelServices.HideSmartInputOverlay();
                    ExcelServices.HideComponentMatchOverlay();
                    if (ExcelServices.IsCabinetAuxQuickPanelVisible)
                    {
                        ExcelServices.NotifyCabinetAuxQuickPanelSelectionChanged(string.Empty, 0);
                    }
                    return;
                }

                // 提取选区起止行列与工作表名称
                int startRow = target.Row;
                int rowCount = target.Rows.Count;
                int startCol = target.Column;
                int colCount = target.Columns.Count;
                int endCol = startCol + colCount - 1;
                string sheetTitle = Convert.ToString(ws?.Name)?.Trim() ?? string.Empty;

                // 0.5 若「当前箱柜填写」360×700 伴随小窗可见，派发轻量选区通知（其内部自带 220ms 防抖）
                if (ExcelServices.IsCabinetAuxQuickPanelVisible)
                {
                    ExcelServices.NotifyCabinetAuxQuickPanelSelectionChanged(sheetTitle, startRow);
                }

                // 判断表类型及是否触及 CAD 联动列与智能浮窗触发列
                bool isSummaryWorksheet = string.Equals(sheetTitle, Models.ComponentMatchDefaults.ComponentSummarySheetName, StringComparison.OrdinalIgnoreCase);
                bool isComponentRowArea = isSummaryWorksheet
                    ? (startCol <= 26 && endCol >= 1)
                    : ((startCol <= 7 && endCol >= 1) || (3 >= startCol && 3 <= endCol));
                bool needCadSync = isComponentRowArea && Services.CadSyncClient.SyncToCadEnabled && ws != null;
                bool isSingleCell = (rowCount == 1 && colCount == 1);
                bool mayShowOverlay = isSingleCell && ((startCol == 3 && !isSummaryWorksheet) || (startCol == 4 && isSummaryWorksheet));

                // 离开触发列或选中多格时立即同步隐藏旧浮窗，消除拖尾残留
                if (!mayShowOverlay)
                {
                    ExcelServices.HideSmartInputOverlay();
                    ExcelServices.HideComponentMatchOverlay();
                }

                // 若既无需 CAD 联动也无需触发浮窗，取消防抖并直接返回
                if (!needCadSync && !mayShowOverlay)
                {
                    CancelSelectionDebounce();
                    return;
                }

                // 更新待执行选区快照（单次联动最多覆盖 50 行），并递增防抖版本号
                int endRow = rowCount > 50 ? (startRow + 49) : (startRow + rowCount - 1);
                _pendingSelectionSheet = ws;
                _pendingSelectionTarget = target;
                _pendingSelectionSheetName = sheetTitle;
                _pendingIsSummaryWorksheet = isSummaryWorksheet;
                _pendingNeedCadSync = needCadSync;
                _pendingNeedOverlay = mayShowOverlay;
                _pendingStartRow = startRow;
                _pendingEndRow = endRow;
                _pendingStartCol = startCol;
                // 记录选区结束列索引供防抖回调判断 B 列命中
                _pendingEndCol = endCol;
                _selectionEventVersion++;

                // 懒初始化并重启 90ms 防抖定时器，合并连续移动产生的冗余事件
                if (_selectionDebounceTimer == null)
                {
                    _selectionDebounceTimer = new System.Windows.Forms.Timer { Interval = SelectionDebounceMs };
                    _selectionDebounceTimer.Tick += OnSelectionDebounceTick;
                }
                _selectionDebounceTimer.Stop();
                _selectionDebounceTimer.Start();
            }
            catch
            {
                // 异常时取消防抖并安全兜底隐藏浮窗
                CancelSelectionDebounce();
                ExcelServices.HideSmartInputOverlay();
                ExcelServices.HideComponentMatchOverlay();
            }
        }

        /// <summary>
        /// 响应工作表激活事件，当新建表格或切换工作表时自动同步聚光灯
        /// </summary>
        /// <param name="sh">激活的工作表对象</param>
        private static void OnSheetActivate(object sh)
        {
            try
            {
                // 切表时取消上一张表未到期的选区防抖任务，防止误触
                CancelSelectionDebounce();
                // 若聚光灯功能处于激活状态，刷新聚光灯高亮位置
                if (ExcelServices.IsSpotlightEnabled)
                {
                    // 调用聚光灯公共服务更新浮窗高亮区域
                    ExcelServices.UpdateSpotlightPosition(null);
                }

                // 若「当前箱柜填写」360×700 伴随小窗打开可见，同步通知工作表切换事件
                if (ExcelServices.IsCabinetAuxQuickPanelVisible)
                {
                    string actSheetName = (sh as Microsoft.Office.Interop.Excel.Worksheet)?.Name ?? string.Empty;
                    ExcelServices.NotifyCabinetAuxQuickPanelSheetActivated(actSheetName);
                }
            }
            catch { }
        }

        /// <summary>
        /// 响应工作簿激活事件，当新建或打开工作簿时自愈点亮聚光灯
        /// </summary>
        /// <param name="wb">激活的工作簿对象</param>
        private static void OnWorkbookActivate(Microsoft.Office.Interop.Excel.Workbook wb)
        {
            try
            {
                // 提取当前激活工作簿的唯一路径或名称标识
                string currentKey = string.Empty;
                try { currentKey = wb?.FullName ?? wb?.Name ?? string.Empty; } catch { }

                // 检查是否为同一个工作簿重复触发激活事件
                bool isSameWorkbook = !string.IsNullOrEmpty(currentKey) &&
                    string.Equals(currentKey, _lastActivatedWorkbookKey, StringComparison.OrdinalIgnoreCase);

                // 记录当前最新激活的工作簿标识
                _lastActivatedWorkbookKey = currentKey;

                // 若聚光灯功能处于激活状态，安全异步恢复聚光灯服务（避开工作簿切换临界期的 COM 重入阻塞）
                if (ExcelServices.IsSpotlightEnabled)
                {
                    // 通过单例防抖定时器延迟异步调度聚光灯恢复，彻底避开 SDI 窗口注销与连切竞争
                    ExcelServices.ScheduleSpotlightResumeAfterTransition(150); // --硬编码: 工作簿激活恢复防抖延迟 150毫秒--
                }

                // 仅当切换至不同工作簿时，才触发功能区按压状态重绘
                if (!isSameWorkbook)
                {
                    // 刷新 Ribbon 控件状态，依靠短效纯内存缓存实现平滑响应
                    RibbonController.InvalidateRibbon();
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"[EVENT] OnWorkbookActivate 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 响应工作簿失活事件，监控焦点离开工作簿瞬间的安全避让
        /// </summary>
        /// <param name="wb">失活的工作簿对象</param>
        private static void OnWorkbookDeactivate(Microsoft.Office.Interop.Excel.Workbook wb)
        {
            try
            {
                // 工作簿失活时取消挂起的选区防抖任务，防止跨窗口误触
                CancelSelectionDebounce();
                // 核心防护：工作簿失活切出期间临时隐匿聚光灯避让，防止跨窗口销毁时死锁
                if (ExcelServices.IsSpotlightEnabled)
                {
                    // 临时隐匿浮窗并安全断开视口钩子
                    ExcelServices.TemporarilyHideSpotlightForTransition();
                }
            }
            catch (Exception ex)
            {
                // 记录失活事件异常
                LogHelper.WriteLog($"[EVENT] OnWorkbookDeactivate 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 响应工作簿关闭前事件，保护工作簿安全关闭与聚光灯避让
        /// </summary>
        /// <param name="wb">即将关闭的工作簿对象</param>
        /// <param name="cancel">是否取消关闭</param>
        private static void OnWorkbookBeforeClose(Microsoft.Office.Interop.Excel.Workbook wb, ref bool cancel)
        {
            try
            {
                // 工作簿关闭前立即取消选区防抖并释放挂起的 COM 引用
                CancelSelectionDebounce();
                // 清理即将关闭工作簿对应的箱柜行号索引缓存，释放 COM 探针引用
                try
                {
                    string closingWbKey = Convert.ToString(wb?.FullName) ?? Convert.ToString(wb?.Name) ?? string.Empty;
                    InvalidateCabinetRowLookupCacheByWorkbook(closingWbKey);
                }
                catch { }
                // 核心防护：若开启了聚光灯，在工作簿关闭临界期立即执行安全隐匿避让，消除 COM 竞争与鼠标转圈卡顿
                if (ExcelServices.IsSpotlightEnabled)
                {
                    // 临时隐匿浮窗并安全断开视口钩子
                    ExcelServices.TemporarilyHideSpotlightForTransition();
                }
            }
            catch (Exception ex)
            {
                // 记录关闭前事件异常
                LogHelper.WriteLog($"[EVENT] OnWorkbookBeforeClose 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 响应工作簿保存成功事件，刷新 Ribbon 本机项目勾选按压状态
        /// </summary>
        /// <param name="wb">已保存的工作簿对象</param>
        /// <param name="success">是否保存成功</param>
        private static void OnWorkbookAfterSave(Microsoft.Office.Interop.Excel.Workbook wb, bool success)
        {
            try
            {
                // 若保存成功，使本地项目缓存失效并刷新 Ribbon 状态
                if (success)
                {
                    // 清除路径比对短效缓存
                    ExcelServices.InvalidateLocalProjectCache();
                    // 即时重绘功能区控件按压高亮状态
                    RibbonController.InvalidateRibbon();
                }
            }
            catch { }
        }

        /// <summary>
        /// 响应工作表单元格双击事件，在“元件汇总表”且开启搜索时双击 D 列单元格弹出物料联想下拉
        /// </summary>
        private static void OnSheetBeforeDoubleClick(object shObj, Microsoft.Office.Interop.Excel.Range target, ref bool cancel)
        {
            try
            {
                // 校验有效性
                if (target == null || _excelApp == null) return;

                // 获取当前双击所在的工作表名称
                string sheetName = (shObj as Microsoft.Office.Interop.Excel.Worksheet)?.Name ?? target.Worksheet?.Name ?? string.Empty;

                // 条件 1: “元件汇总表”中双击 D 列 (规格型号)
                bool isSummaryColD = sheetName == ComponentMatchDefaults.ComponentSummarySheetName &&
                    target.Rows.Count == 1 && target.Columns.Count == 1 && target.Column == 4;

                // 条件 2: 常规分类明细表中双击 C 列 (规格型号)
                bool isCategoryColC = sheetName != ComponentMatchDefaults.ComponentSummarySheetName &&
                    target.Rows.Count == 1 && target.Columns.Count == 1 && target.Column == 3;

                if (isSummaryColD || isCategoryColC)
                {
                    // 方案 A: 双击完全归还 Excel 原生文本就地编辑
                    // 先平滑隐藏可能已弹出的物料联想悬浮框与原生覆盖输入框，避免遮挡单元格视线
                    ExcelServices.HideComponentMatchOverlay();
                    // 隐藏原生覆盖输入框
                    ExcelServices.HideSmartInputOverlay();

                    // 保持 cancel = false，100% 允许 Excel 正常双击进入单元格进行文本光标编辑
                    cancel = false;
                    return;
                }
            }
            catch { }
        }

        /// <summary>
        /// 响应点击超链接事件，实现跳转后视图 ScrollRow 偏移定位
        /// </summary>
        private static void OnSheetFollowHyperlink(object shObj, Microsoft.Office.Interop.Excel.Hyperlink target)
        {
            try
            {
                // 校验全局 _excelApp 句柄有效性
                if (_excelApp == null) return;

                // 获取当前活动窗口强类型对象
                Microsoft.Office.Interop.Excel.Window win = (Microsoft.Office.Interop.Excel.Window)_excelApp.ActiveWindow;
                // 校验窗口句柄有效性
                if (win == null) return;

                // 获取跳转后选中的焦点单元格 Range 强类型对象
                Microsoft.Office.Interop.Excel.Range activeCell = (Microsoft.Office.Interop.Excel.Range)_excelApp.ActiveCell;
                // 校验焦点单元格句柄有效性
                if (activeCell == null) return;

                // 获取目标单元格的物理行号
                int targetRow = activeCell.Row;
                // 从 ConfigManager 全局配置中读取 ScrollRowOffset 偏移行数修正值 (默认 -3)
                int scrollOffset = ConfigManager.Instance.Current.Excel.ScrollRowOffset;

                // 使用 config 中的 ScrollRowOffset 修正计算视图首行行号 (兜底保障行号不小于 1)
                int targetScrollRow = Math.Max(1, targetRow + scrollOffset);

                // 将计算后的修正行号赋予窗口可视起始行 ScrollRow
                win.ScrollRow = targetScrollRow;
            }
            catch { }
        }

        /// <summary>
        /// 响应单元格修改事件，实现箱柜关键行之间的双向数据同步与规格型号智能联动回填
        /// </summary>
        private static void OnSheetChange(object shObj, Microsoft.Office.Interop.Excel.Range target)
        {
            try
            {
                // 校验 app 与 target 句柄有效性
                if (_excelApp == null || target == null) return;

                // 转换目标 Sheet 工作表对象
                Microsoft.Office.Interop.Excel.Worksheet? sh = shObj as Microsoft.Office.Interop.Excel.Worksheet;
                // 校验 sh 对象有效性
                if (sh == null) return;

                // 安全获取改动单元格所在工作簿对象
                Microsoft.Office.Interop.Excel.Workbook? wb = sh.Parent as Microsoft.Office.Interop.Excel.Workbook;
                // 校验 wb 句柄有效性
                if (wb == null) return;

                // 核心安全守门：若当前工作簿不是成套工程工作簿 (不含【项目信息】表)，直接退出，杜绝常规表格受任何联动干扰
                if (!Tool.IsProjectWorkbook(wb)) return;

                // 精准结构变动感知：仅在整行插删或多行区域变更时按需失效缓存，普通单格编辑不清空缓存
                try
                {
                    int changedRows = target.Rows.Count;
                    int changedCols = target.Columns.Count;
                    int totalSheetCols = sh.Columns.Count;
                    if (changedCols >= totalSheetCols)
                    {
                        // 整行插入或删除会改变定义名称与元器件区间行号，联动失效两层缓存
                        Tool.InvalidateSheetCabinetsCache(sh.Name);
                    }
                    else if (changedRows > 1)
                    {
                        // 多行区域粘贴或清空仅失效派生行区间缓存
                        ExcelServices.InvalidateCategoryRowCache(sh.Name);
                    }
                }
                catch
                {
                    // 读取选区尺寸异常时安全兜底全清该表缓存
                    Tool.InvalidateSheetCabinetsCache(sh.Name);
                }

                // 若「当前箱柜填写」360×700 伴随小窗处于打开可见状态，通知当前箱柜单元格发生编辑 (防抖重算)
                if (ExcelServices.IsCabinetAuxQuickPanelVisible)
                {
                    ExcelServices.NotifyCabinetAuxQuickPanelSheetChanged(sh.Name, target.Row);
                }

                // 1. 优先尝试处理箱柜关键行（Sum 汇总行、Det 明细行、Tolsum 总计行）之间的 8 组双向数据绑定联动
                if (TryHandleCabinetBiDirectionalSync(wb, sh, target))
                {
                    // 若命中双向绑定同步，直接退出避免重复触发
                    return;
                }

                // 2. 处理第 3 列 (C列 - 元器件规格型号) 修改时的智能属性联动回填
                if (target.Column == 3 && target.Cells.Count == 1)
                {
                    // 手动完成编辑后，平滑隐藏物料联想下拉框
                    ExcelServices.HideComponentMatchOverlay();
                    // 手动完成编辑后，同步平滑隐藏原生覆盖输入框
                    ExcelServices.HideSmartInputOverlay();

                    // 读取 C 列最新输入的规格型号字符串
                    string newModel = Convert.ToString(target.Value)?.Trim() ?? "";
                    if (!string.IsNullOrWhiteSpace(newModel))
                    {
                        // 异步安全触发或同步读取智能输入控制器配置
                        var ctrl = new ExcelAddInDemo.Controllers.SmartInputController();
                        var config = ctrl.GetConfig();

                        // 若未勾选任何回填字段则不进行联动
                        if (config != null && (config.FillName || config.FillManufacturer || config.FillUnit || config.FillUnitPrice))
                        {
                            // 读取元器件缓存数据
                            var storage = ctrl.GetStoredComponents();
                            if (storage != null && storage.Sheets != null)
                            {
                                // 筛选已选工作表中的元器件
                                var selectedSheets = config.SelectedSheets != null && config.SelectedSheets.Count > 0
                                    ? config.SelectedSheets
                                    : storage.Sheets.Select(s => s.SheetName).ToList();

                                // 查找匹配的规格型号
                                ExcelAddInDemo.Models.SmartComponentItem? matchedItem = null;
                                foreach (var sData in storage.Sheets.Where(s => selectedSheets.Contains(s.SheetName)))
                                {
                                    matchedItem = sData.Components?.FirstOrDefault(c => string.Equals(c.Model, newModel, StringComparison.OrdinalIgnoreCase));
                                    if (matchedItem != null) break;
                                }

                                // 若找到了对应的物料属性
                                if (matchedItem != null)
                                {
                                    // 暂停事件触发避免循环调用
                                    _excelApp.EnableEvents = false;
                                    try
                                    {
                                        int r = target.Row;
                                        dynamic dynSh = sh;
                                        // 联动 B列 (元件名称)
                                        if (config.FillName && !string.IsNullOrEmpty(matchedItem.Name))
                                        {
                                            dynSh.Cells[r, 2].Value = matchedItem.Name;
                                        }
                                        // 联动 D列 (生产厂家)
                                        if (config.FillManufacturer && !string.IsNullOrEmpty(matchedItem.Manufacturer))
                                        {
                                            dynSh.Cells[r, 4].Value = matchedItem.Manufacturer;
                                        }
                                        // 联动 E列 (计量单位)
                                        if (config.FillUnit && !string.IsNullOrEmpty(matchedItem.Unit))
                                        {
                                            dynSh.Cells[r, 5].Value = matchedItem.Unit;
                                        }
                                        // 联动 G列 (销售单价)
                                        if (config.FillUnitPrice && matchedItem.UnitPrice > 0)
                                        {
                                            dynSh.Cells[r, 7].Value = matchedItem.UnitPrice;
                                        }
                                    }
                                    catch { }
                                    finally
                                    {
                                        // 恢复事件触发机制
                                        _excelApp.EnableEvents = true;
                                    }
                                }
                            }
                        }
                    }
                    // 尝试学习当前行元器件数据 (若为新物料或属性更全则增量沉淀至候选库)
                    ExcelServices.CheckAndLearnComponentFromRow(sh, target.Row);
                    return;
                }

                // 3. 处理元件汇总表 D 列手动输入或就地编辑完成时的收尾联动
                if (target.Column == 4 && target.Cells.Count == 1)
                {
                    // 手动完成编辑后，平滑隐藏物料联想下拉框
                    ExcelServices.HideComponentMatchOverlay();
                    return;
                }

                // 4. 处理分类明细表元器件同行属性列 (B 列:名称, D 列:厂家, E 列:单位, G 列:单价) 修改时的自动学习自愈
                int modCol = target.Column;
                // 校验改动列是否属于元器件核心属性列且为单单元格
                if ((modCol == 2 || modCol == 4 || modCol == 5 || modCol == 7) && target.Cells.Count == 1)
                {
                    // 尝试对变动行进行元器件质量门控检测与增量学习
                    ExcelServices.CheckAndLearnComponentFromRow(sh, target.Row);
                }
            }
            catch { }
        }

        // 顶部汇总行 (Sum) 同步至底部明细信息行 (Det) 的固定列号映射 (--硬编码: 模板固定列号映射--)
        private static readonly Dictionary<int, int> _sumToDetColumnMap = new Dictionary<int, int>
        {
            { 2, 2 },   // 柜号: Sum B(2) -> Det B(2)
            { 3, 7 },   // 箱柜名称: Sum C(3) -> Det G(7)
            { 4, 4 },   // 箱柜型号: Sum D(4) -> Det D(4)
            { 9, 9 },   // 备注: Sum I(9) -> Det I(9)
            { 13, 11 }, // 箱柜尺寸: Sum M(13) -> Det K(11)
            { 14, 13 }, // 类别: Sum N(14) -> Det M(13)
            { 17, 15 }  // 图号: Sum Q(17) -> Det O(15)
        };

        // 底部明细信息行 (Det) 反向同步至顶部汇总行 (Sum) 的固定列号映射 (--硬编码: 模板固定列号映射--)
        private static readonly Dictionary<int, int> _detToSumColumnMap = new Dictionary<int, int>
        {
            { 2, 2 },   // 柜号: Det B(2) -> Sum B(2)
            { 4, 4 },   // 箱柜型号: Det D(4) -> Sum D(4)
            { 5, 4 },   // 箱柜型号合并区: Det E(5) -> Sum D(4)
            { 7, 3 },   // 箱柜名称: Det G(7) -> Sum C(3)
            { 8, 3 },   // 箱柜名称合并区: Det H(8) -> Sum C(3)
            { 9, 9 },   // 备注: Det I(9) -> Sum I(9)
            { 11, 13 }, // 箱柜尺寸: Det K(11) -> Sum M(13)
            { 13, 14 }, // 类别: Det M(13) -> Sum N(14)
            { 15, 17 }  // 图号: Det O(15) -> Sum Q(17)
        };

        // 数量固定列号 F 列(6) 与双向同步最大列号 Q 列(17) (--硬编码: 模板固定列号--)
        private const int CabinetQtyColIndex = 6;
        private const int CabinetSyncMaxColIndex = 17;

        /// <summary>
        /// 单台箱柜关键物理行号快照 (Sum 汇总行 / Det 明细信息行 / Tolsum 总计行)
        /// </summary>
        private readonly struct CabinetRowAnchor
        {
            // 箱柜唯一序号 K
            public readonly int CabinetK;
            // 顶部汇总行物理行号
            public readonly int SumRow;
            // 底部明细信息行物理行号
            public readonly int DetRow;
            // 底部总计行物理行号
            public readonly int TolsumRow;

            /// <summary>
            /// 初始化单台箱柜行号锚点快照
            /// </summary>
            public CabinetRowAnchor(int cabinetK, int sumRow, int detRow, int tolsumRow)
            {
                // 赋值箱柜序号与三大关键物理行号
                CabinetK = cabinetK;
                SumRow = sumRow;
                DetRow = detRow;
                TolsumRow = tolsumRow;
            }
        }

        /// <summary>
        /// 单张工作表箱柜行号 O(1) 快速索引容器
        /// </summary>
        private sealed class SheetCabinetRowLookup
        {
            // 按 Sum 行号索引箱柜锚点
            public readonly Dictionary<int, CabinetRowAnchor> SumMap = new Dictionary<int, CabinetRowAnchor>();
            // 按 Det 行号索引箱柜锚点
            public readonly Dictionary<int, CabinetRowAnchor> DetMap = new Dictionary<int, CabinetRowAnchor>();
            // 按 Tolsum 行号索引箱柜锚点
            public readonly Dictionary<int, CabinetRowAnchor> TolsumMap = new Dictionary<int, CabinetRowAnchor>();
            // 按箱柜序号 K 索引箱柜锚点 (供超链接兜底查询使用)
            public readonly Dictionary<int, CabinetRowAnchor> ByIndex = new Dictionary<int, CabinetRowAnchor>();
            // 按箱柜序号 K 保留原始锚点模型 (仅在命中关键行准备写回时做单柜 O(1) 防漂移核验)
            public readonly Dictionary<int, CabinetAnchorModel> AnchorModels = new Dictionary<int, CabinetAnchorModel>();
            // 当前工作表涉及箱柜锚点的最大物理行号 (用于整列选中时裁剪扫描边界)
            public int MaxRow;
            // 当前工作表首个底部明细信息行号 (用于判定超链接兜底是否位于顶部汇总区)
            public int MinDetRow = int.MaxValue;
            // 标识本次索引是否来自缓存快照 (用于命中关键行时触发单柜实时复核)
            public bool FromCache;
        }

        /// <summary>
        /// 工作表箱柜行号索引缓存条目 (结合源引用比对与首尾金丝雀探针，以最多 2 次 COM 替代全表 3×N 次扫表)
        /// </summary>
        private sealed class CabinetLookupCacheEntry
        {
            // 缓存生成时间戳 (UTC)
            public DateTime CacheTime;
            // 构建时依赖的 Tool.GetSheetValidCabinets 列表引用 (用于 O(1) 感知外部刷新)
            public List<KeyValuePair<int, CabinetAnchorModel>>? SourceCabinets;
            // 构建时的源箱柜数量 (辅助防御列表内容变更)
            public int SourceCount;
            // 已构建完成的 O(1) 内存行号索引表
            public SheetCabinetRowLookup Lookup = null!;
            // 首部金丝雀探针 COM Range 与期望行号 (最小行号锚点)
            public dynamic? FirstProbeRange;
            public int FirstProbeRow;
            // 尾部金丝雀探针 COM Range 与期望行号 (最大行号锚点，可即时捕获表内任意局部插删行平移)
            public dynamic? LastProbeRange;
            public int LastProbeRow;
        }

        // 工作表箱柜行号快速索引长效内存缓存 (按工作簿隔离复合键存储，消除大表编辑时的 3×N 扫表卡顿)
        private static readonly Dictionary<string, CabinetLookupCacheEntry> _cabinetRowLookupCache =
            new Dictionary<string, CabinetLookupCacheEntry>(StringComparer.OrdinalIgnoreCase);

        // 箱柜行号索引缓存有效期 (与 Tool._sheetValidCabinetsCacheExpiry 保持 5 分钟一致) --硬编码: 缓存过期时间 5 分钟--
        private static readonly TimeSpan CabinetRowLookupCacheExpiry = TimeSpan.FromMinutes(5);

        /// <summary>
        /// 主动失效箱柜行号快速索引缓存 (由 Tool.InvalidateSheetCabinetsCache 联动触发，保持多层缓存绝对一致)
        /// </summary>
        /// <param name="sheetName">指定工作表名称，为空则清空全簿缓存</param>
        public static void InvalidateCabinetRowLookupCache(string? sheetName = null)
        {
            // 若未指定表名则清空全部工作表缓存
            if (string.IsNullOrEmpty(sheetName))
            {
                _cabinetRowLookupCache.Clear();
                return;
            }

            // 收集并移除匹配的纯表名键与工作簿隔离复合键
            var keysToRemove = new List<string>();
            foreach (var k in _cabinetRowLookupCache.Keys)
            {
                // 精准匹配纯表名或 "::表名" 后缀
                if (string.Equals(k, sheetName, StringComparison.OrdinalIgnoreCase) ||
                    k.EndsWith($"::{sheetName}", StringComparison.OrdinalIgnoreCase))
                {
                    keysToRemove.Add(k);
                }
            }

            // 执行缓存键移除
            foreach (var k in keysToRemove)
            {
                _cabinetRowLookupCache.Remove(k);
            }
        }

        /// <summary>
        /// 按工作簿标识精准清理箱柜行号快速索引缓存 (供工作簿关闭时及时释放 COM 探针引用)
        /// </summary>
        private static void InvalidateCabinetRowLookupCacheByWorkbook(string? wbKey)
        {
            // 校验工作簿标识非空
            if (string.IsNullOrEmpty(wbKey)) return;

            // 收集以 "wbKey::" 开头的所有工作表缓存键
            string prefix = $"{wbKey}::";
            var keysToRemove = new List<string>();
            foreach (var k in _cabinetRowLookupCache.Keys)
            {
                if (k.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                {
                    keysToRemove.Add(k);
                }
            }

            // 逐一移除关闭工作簿对应的缓存条目
            foreach (var k in keysToRemove)
            {
                _cabinetRowLookupCache.Remove(k);
            }
        }

        /// <summary>
        /// 尝试处理箱柜关键行（Sum 汇总行、Det 明细信息行、Tolsum 总计行）之间的 8 组双向数据同步
        /// 支持单格编辑、多行/多列拖动填充、区域复制粘贴、批量清空及 Ctrl 多选区同步
        /// 包含:
        /// 1. Sum B (2) <-> Det B (2) [柜号]
        /// 2. Sum C (3) <-> Det G (7) [箱柜名称，Det G:H合并]
        /// 3. Sum D (4) <-> Det D (4) [箱柜型号，Det D:E合并]
        /// 4. Sum F (6) <-> Tolsum F (6) [数量/台数]
        /// 5. Sum I (9) <-> Det I (9) [备注]
        /// 6. Sum M (13) <-> Det K (11) [箱柜尺寸]
        /// 7. Sum N (14) <-> Det M (13) [类别]
        /// 8. Sum Q (17) <-> Det O (15) [图号]
        /// </summary>
        /// <param name="wb">当前工作簿对象</param>
        /// <param name="sh">当前工作表对象</param>
        /// <param name="target">被修改的目标单元格或区域 Range</param>
        /// <returns>若成功命中箱柜双向同步列返回 true，否则返回 false</returns>
        private static bool TryHandleCabinetBiDirectionalSync(
            Microsoft.Office.Interop.Excel.Workbook wb,
            Microsoft.Office.Interop.Excel.Worksheet sh,
            Microsoft.Office.Interop.Excel.Range target)
        {
            try
            {
                // 校验关键 COM 句柄有效性
                if (wb == null || sh == null || target == null || _excelApp == null) return false;

                // 提取工作表名称并拦截系统保留表与汇总报表
                string sheetName = Convert.ToString(sh.Name) ?? string.Empty;
                if (Tool.IsReservedOrReportSheet(sheetName)) return false;

                // 1. 快速预检所有选区 Areas 的列交集，未涉及同步列时 0ms 直接退出
                var areaInfos = new List<(Microsoft.Office.Interop.Excel.Range Area, int StartRow, int EndRow, int StartCol, int EndCol)>();
                bool hasSyncableColumn = false;
                foreach (Microsoft.Office.Interop.Excel.Range area in target.Areas)
                {
                    // 提取当前子区域起止行列边界
                    int sRow = area.Row;
                    int eRow = sRow + area.Rows.Count - 1;
                    int sCol = area.Column;
                    int eCol = sCol + area.Columns.Count - 1;
                    areaInfos.Add((area, sRow, eRow, sCol, eCol));

                    // 若尚未命中同步列，则判断当前区域列范围是否覆盖任意监听列
                    if (!hasSyncableColumn)
                    {
                        int cFrom = Math.Max(2, sCol);
                        int cTo = Math.Min(CabinetSyncMaxColIndex, eCol);
                        for (int c = cFrom; c <= cTo; c++)
                        {
                            // 只要命中任意同步列即标记通过
                            if (IsCabinetSyncColumn(c))
                            {
                                hasSyncableColumn = true;
                                break;
                            }
                        }
                    }
                }
                if (!hasSyncableColumn) return false;

                // 2. 从高速内存缓存获取 (或按需重建) 当前工作表箱柜行号 O(1) 映射表，杜绝每次编辑全表 3×N 次扫 COM
                var lookup = BuildSheetCabinetRowLookup(wb, sh);
                if (lookup == null || lookup.MaxRow <= 0) return false;

                // 3. 批量解析各区域内存数组并收集去重后的待同步写入队列 (支持极端隐蔽漂移时自动重试 1 次)
                var (sumPrefix, detPrefix, subsumPrefix, tolsumPrefix) = CabinetPrefixConfig.Current;
                var pendingWrites = new Dictionary<(int Row, int Col), object?>();
                bool hitCabinetSyncCell = false;

                for (int attempt = 0; attempt < 2; attempt++)
                {
                    // 清空本轮待写入队列与命中状态
                    pendingWrites.Clear();
                    hitCabinetSyncCell = false;
                    var hyperlinkFallbackCache = new Dictionary<int, CabinetRowAnchor?>();
                    var verifiedCabinetIds = new HashSet<int>();
                    bool detectedMidRowDrift = false;

                    foreach (var info in areaInfos)
                    {
                        // 裁剪行列至当前工作表箱柜有效边界，防止整行/整列操作读取海量空单元格
                        int effStartRow = Math.Max(1, info.StartRow);
                        int effEndRow = Math.Min(lookup.MaxRow, info.EndRow);
                        int effStartCol = Math.Max(2, info.StartCol);
                        int effEndCol = Math.Min(CabinetSyncMaxColIndex, info.EndCol);
                        if (effStartRow > effEndRow || effStartCol > effEndCol) continue;

                        // 纯内存行命中快筛：底部明细区普通元器件行 0ms 直接跳过，连 ReadAreaValueBlock COM 调用一并省去
                        if (!HasAnyPotentialCabinetRowInRange(lookup, effStartRow, effEndRow))
                        {
                            continue;
                        }

                        // 一次性批量读取当前有效矩形区域的 Value 到内存 (单格为标量，多格为 1-based 二维数组)
                        object? rawBlock = ReadAreaValueBlock(
                            sh, info.Area, info.StartRow, info.EndRow, info.StartCol, info.EndCol,
                            effStartRow, effEndRow, effStartCol, effEndCol);

                        // 逐行匹配 Sum / Det / Tolsum 锚点并收集待写入映射
                        for (int r = effStartRow; r <= effEndRow; r++)
                        {
                            int rowOffset = r - effStartRow;

                            // 优先命中顶部汇总行 (Sum -> Det / Tolsum)
                            if (lookup.SumMap.TryGetValue(r, out var sumAnchor) ||
                                (r < lookup.MinDetRow && TryResolveSumAnchorByHyperlink(
                                    sh, r, lookup, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix,
                                    hyperlinkFallbackCache, out sumAnchor)))
                            {
                                // 缓存快照命中关键行时，仅对该台箱柜做 1 次实时行号复核，杜绝极端隐蔽偏移写错行
                                if (lookup.FromCache && !VerifySingleCabinetAnchorLive(lookup, sumAnchor, verifiedCabinetIds))
                                {
                                    detectedMidRowDrift = true;
                                    break;
                                }

                                // 收集当前汇总行修改列对应的底部同步写入项
                                if (CollectSumRowWrites(sumAnchor, effStartCol, effEndCol, rawBlock, rowOffset, pendingWrites))
                                {
                                    hitCabinetSyncCell = true;
                                }
                                continue;
                            }

                            // 次选命中底部明细信息行 (Det -> Sum)
                            if (lookup.DetMap.TryGetValue(r, out var detAnchor))
                            {
                                // 缓存快照命中关键行时，仅对该台箱柜做 1 次实时行号复核
                                if (lookup.FromCache && !VerifySingleCabinetAnchorLive(lookup, detAnchor, verifiedCabinetIds))
                                {
                                    detectedMidRowDrift = true;
                                    break;
                                }

                                // 收集当前明细行修改列对应的顶部同步写入项
                                if (CollectDetRowWrites(sh, r, detAnchor, effStartCol, effEndCol, rawBlock, rowOffset, pendingWrites))
                                {
                                    hitCabinetSyncCell = true;
                                }
                                continue;
                            }

                            // 最后命中底部总计行 F 列 (Tolsum F -> Sum F)
                            if (lookup.TolsumMap.TryGetValue(r, out var tolsumAnchor))
                            {
                                // 检查数量 F 列是否落在修改列区间内
                                if (CabinetQtyColIndex >= effStartCol && CabinetQtyColIndex <= effEndCol)
                                {
                                    // 缓存快照命中关键行时，仅对该台箱柜做 1 次实时行号复核
                                    if (lookup.FromCache && !VerifySingleCabinetAnchorLive(lookup, tolsumAnchor, verifiedCabinetIds))
                                    {
                                        detectedMidRowDrift = true;
                                        break;
                                    }

                                    hitCabinetSyncCell = true;
                                    if (tolsumAnchor.SumRow > 0)
                                    {
                                        // 提取 F 列修改值并加入写入队列
                                        object? qtyVal = ExtractBlockCellValue(rawBlock, rowOffset, CabinetQtyColIndex - effStartCol);
                                        pendingWrites[(tolsumAnchor.SumRow, CabinetQtyColIndex)] = qtyVal;
                                    }
                                }
                            }
                        }

                        // 若本区域检测到隐藏漂移，跳出外层区域循环并立即失效重建
                        if (detectedMidRowDrift) break;
                    }

                    // 未发生漂移或已重试完毕，正常退出循环
                    if (!detectedMidRowDrift || attempt == 1) break;

                    // 失效两层缓存并强制实时重建索引后重算本轮同步
                    Tool.InvalidateSheetCabinetsCache(sheetName);
                    lookup = BuildSheetCabinetRowLookup(wb, sh, forceRefresh: true);
                    if (lookup == null || lookup.MaxRow <= 0) return false;
                }

                // 4. 在外层统一关闭事件与屏幕刷新后，一次性批量写回所有目标单元格
                if (pendingWrites.Count > 0)
                {
                    BatchSyncCellValues(sh, pendingWrites);
                }

                return hitCabinetSyncCell;
            }
            catch { }
            return false;
        }

        /// <summary>
        /// 判断列号是否属于箱柜双向同步监听列
        /// </summary>
        private static bool IsCabinetSyncColumn(int col)
        {
            // 命中数量 F 列(6)、Sum 同步列或 Det 同步列之一即返回 true
            return col == CabinetQtyColIndex ||
                   _sumToDetColumnMap.ContainsKey(col) ||
                   _detToSumColumnMap.ContainsKey(col);
        }

        /// <summary>
        /// 解析箱柜锚点 Range 的实时物理行号，免疫手动插删行引起的缓存偏移
        /// </summary>
        private static int ResolveAnchorLiveRow(dynamic? anchorRange, int cachedRow)
        {
            // 存在 COM Range 对象时直接读取其随表格自动平移后的实时 Row
            if (anchorRange != null)
            {
                try
                {
                    // 返回最新物理行号
                    return Convert.ToInt32(anchorRange.Row);
                }
                catch
                {
                    // Range 若因整行被删失效 (#REF!) 则返回 0
                    return 0;
                }
            }

            // 无 Range 对象时回退使用静态行号
            return cachedRow;
        }

        /// <summary>
        /// 纯内存快速预判指定行区间是否可能包含任意箱柜同步关键行 (顶部汇总区、Det 明细行或 Tolsum 总计行)
        /// </summary>
        private static bool HasAnyPotentialCabinetRowInRange(SheetCabinetRowLookup lookup, int effStartRow, int effEndRow)
        {
            // 若区间触及顶部汇总区 (< MinDetRow)，可能命中 SumMap 或 A 列超链接兜底，直接放行
            if (effStartRow < lookup.MinDetRow) return true;

            // 单行编辑走 O(1) 哈希瞬查，覆盖 99% 普通元器件单元格编辑场景
            if (effStartRow == effEndRow)
            {
                return lookup.DetMap.ContainsKey(effStartRow) ||
                       lookup.TolsumMap.ContainsKey(effStartRow) ||
                       lookup.SumMap.ContainsKey(effStartRow);
            }

            // 多行区域仅扫描区间行集合与箱柜关键行字典的较小一方
            for (int r = effStartRow; r <= effEndRow; r++)
            {
                if (lookup.DetMap.ContainsKey(r) || lookup.TolsumMap.ContainsKey(r) || lookup.SumMap.ContainsKey(r))
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>
        /// 仅对单台命中的箱柜核验其实时 COM 行号是否仍与缓存快照一致 (最多 3 次 COM，杜绝极端隐蔽漂移写错行)
        /// </summary>
        private static bool VerifySingleCabinetAnchorLive(
            SheetCabinetRowLookup lookup,
            CabinetRowAnchor anchor,
            HashSet<int> verifiedCabinetIds)
        {
            // 同批次已核验过的箱柜直接放行
            if (!verifiedCabinetIds.Add(anchor.CabinetK)) return true;

            // 查找对应的原始锚点模型 (纯整数缓存无 COM Range 时无需额外校验)
            if (!lookup.AnchorModels.TryGetValue(anchor.CabinetK, out var model) || model == null) return true;

            // 分别比对 Sum / Det / Tolsum 的实时行号是否发生偏移或失效
            if (model.Sum != null && ResolveAnchorLiveRow(model.Sum, anchor.SumRow) != anchor.SumRow) return false;
            if (model.Det != null && ResolveAnchorLiveRow(model.Det, anchor.DetRow) != anchor.DetRow) return false;
            if (model.Tolsum != null && ResolveAnchorLiveRow(model.Tolsum, anchor.TolsumRow) != anchor.TolsumRow) return false;

            return true;
        }

        /// <summary>
        /// 校验缓存条目的首尾金丝雀探针是否依然有效且未发生行号平移 (最多 2 次 COM 调用)
        /// </summary>
        private static bool IsCacheEntryProbesHealthy(CabinetLookupCacheEntry entry)
        {
            // 校验首部探针 (最小行号锚点)
            if (entry.FirstProbeRange != null)
            {
                int liveFirstRow = ResolveAnchorLiveRow(entry.FirstProbeRange, -1);
                if (liveFirstRow != entry.FirstProbeRow) return false;
            }

            // 校验尾部探针 (最大行号锚点，可即时捕获表内任意局部插删行平移)
            if (entry.LastProbeRange != null)
            {
                int liveLastRow = ResolveAnchorLiveRow(entry.LastProbeRange, -1);
                if (liveLastRow != entry.LastProbeRow) return false;
            }

            return true;
        }

        /// <summary>
        /// 一次性构建 (或从高速内存缓存复用) 当前工作表箱柜关键物理行号的 O(1) 内存索引表
        /// 缓存命中时仅做 O(1) 源引用比对与最多 2 次首尾探针核验，彻底消除大表 3×N 次 COM 扫表开销
        /// </summary>
        private static SheetCabinetRowLookup? BuildSheetCabinetRowLookup(
            Microsoft.Office.Interop.Excel.Workbook wb,
            Microsoft.Office.Interop.Excel.Worksheet sh,
            bool forceRefresh = false)
        {
            // 校验工作表名并跳过系统保留表与报表
            string sheetName = Convert.ToString(sh.Name) ?? string.Empty;
            if (Tool.IsReservedOrReportSheet(sheetName)) return null;

            // 构造工作簿隔离缓存键，杜绝多工作簿同名表串读
            string wbKey = string.Empty;
            try { wbKey = Convert.ToString(wb.FullName) ?? Convert.ToString(wb.Name) ?? string.Empty; } catch { }
            string cacheKey = string.IsNullOrEmpty(wbKey) ? sheetName : $"{wbKey}::{sheetName}";

            // 优先使用已纳管分类表缓存高速获取箱柜锚点 (已缓存时 0 COM)
            var validCabinets = Tool.GetSheetValidCabinets((object)sh, (object)wb);
            bool usedFallbackNames = false;
            var now = DateTime.UtcNow;

            // 快速路径：优先校验并复用内存行号索引缓存 (0~2 次 COM 替代原先 3×N 次扫表)
            if (!forceRefresh && _cabinetRowLookupCache.TryGetValue(cacheKey, out var cachedEntry) &&
                (now - cachedEntry.CacheTime) < CabinetRowLookupCacheExpiry &&
                cachedEntry.Lookup != null)
            {
                // 判定源箱柜集合引用与数量是否保持一致 (兜底未纳管表允许双方均为非受管空列表)
                bool sourceMatches = validCabinets != null && validCabinets.Count > 0
                    ? (ReferenceEquals(cachedEntry.SourceCabinets, validCabinets) && cachedEntry.SourceCount == validCabinets.Count)
                    : (cachedEntry.SourceCabinets == null);

                // 源集合一致且首尾金丝雀探针无漂移时，直接返回缓存索引表
                if (sourceMatches)
                {
                    if (IsCacheEntryProbesHealthy(cachedEntry))
                    {
                        cachedEntry.Lookup.FromCache = true;
                        return cachedEntry.Lookup;
                    }

                    // 检测到首尾探针漂移：立即失效两层缓存并重新拉取最新定义名称
                    Tool.InvalidateSheetCabinetsCache(sheetName);
                    validCabinets = Tool.GetSheetValidCabinets((object)sh, (object)wb);
                }
            }

            // 若尚未在【项目信息】登记但表内仍带有定义名称，则按单表兜底解析
            if (validCabinets == null || validCabinets.Count == 0)
            {
                bool hasAnyNames = false;
                try
                {
                    // 快速判断工作表或工作簿是否存在定义名称
                    hasAnyNames = (sh.Names != null && sh.Names.Count > 0) || (wb.Names != null && wb.Names.Count > 0);
                }
                catch { }
                if (!hasAnyNames) return null;

                // 收集并构建当前表箱柜映射
                usedFallbackNames = true;
                var (sumPrefix, detPrefix, subsumPrefix, tolsumPrefix) = CabinetPrefixConfig.Current;
                var rawNames = Tool.CollectAllDefinedNames(wb, sh, autoRebuildIfEmpty: false);
                validCabinets = Tool.BuildCabinetMap(rawNames, sheetName, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);
            }

            // 无有效箱柜时直接返回 null
            if (validCabinets == null || validCabinets.Count == 0) return null;

            var lookup = new SheetCabinetRowLookup { FromCache = false };
            bool cacheDrifted = false;

            // 记录用于首尾金丝雀探针的最小/最大行号 COM Range 锚点
            dynamic? firstProbeRange = null;
            int firstProbeRow = int.MaxValue;
            dynamic? lastProbeRange = null;
            int lastProbeRow = 0;

            // 局部辅助函数：更新首尾金丝雀探针候选锚点
            void TrackProbe(dynamic? rangeObj, int liveRow)
            {
                if (rangeObj == null || liveRow <= 0) return;
                // 捕获最小行号锚点作为首部探针
                if (liveRow < firstProbeRow)
                {
                    firstProbeRow = liveRow;
                    firstProbeRange = rangeObj;
                }
                // 捕获最大行号锚点作为尾部探针
                if (liveRow > lastProbeRow)
                {
                    lastProbeRow = liveRow;
                    lastProbeRange = rangeObj;
                }
            }

            foreach (var kvp in validCabinets)
            {
                // 读取实时物理行号并检测缓存是否因手动插删行产生偏移
                var cab = kvp.Value;
                int sumR = ResolveAnchorLiveRow(cab.Sum, cab.SumRow);
                int detR = ResolveAnchorLiveRow(cab.Det, cab.DetRow);
                int tolsumR = ResolveAnchorLiveRow(cab.Tolsum, cab.TolsumRow);

                // 追踪首尾 COM 锚点作为后续 O(1) 金丝雀探针
                TrackProbe(cab.Sum, sumR);
                TrackProbe(cab.Det, detR);
                TrackProbe(cab.Tolsum, tolsumR);

                // 任意行号偏移即标记需要刷新缓存
                if ((cab.SumRow > 0 && sumR > 0 && sumR != cab.SumRow) ||
                    (cab.DetRow > 0 && detR > 0 && detR != cab.DetRow) ||
                    (cab.TolsumRow > 0 && tolsumR > 0 && tolsumR != cab.TolsumRow))
                {
                    cacheDrifted = true;
                }

                // 生成只读快照并写入序号索引与原始模型索引
                var rowAnchor = new CabinetRowAnchor(kvp.Key, sumR, detR, tolsumR);
                lookup.ByIndex[kvp.Key] = rowAnchor;
                lookup.AnchorModels[kvp.Key] = cab;

                // 注册顶部汇总行映射
                if (sumR > 0)
                {
                    lookup.SumMap[sumR] = rowAnchor;
                    if (sumR > lookup.MaxRow) lookup.MaxRow = sumR;
                }

                // 注册底部明细行映射
                if (detR > 0)
                {
                    lookup.DetMap[detR] = rowAnchor;
                    if (detR > lookup.MaxRow) lookup.MaxRow = detR;
                    if (detR < lookup.MinDetRow) lookup.MinDetRow = detR;
                }

                // 注册底部总计行映射
                if (tolsumR > 0)
                {
                    lookup.TolsumMap[tolsumR] = rowAnchor;
                    if (tolsumR > lookup.MaxRow) lookup.MaxRow = tolsumR;
                }
            }

            // 若检测到缓存行号漂移则立即失效旧缓存；仅在锚点健康时写入内存复用缓存
            if (cacheDrifted)
            {
                Tool.InvalidateSheetCabinetsCache(sheetName);
            }
            else
            {
                // 避免首尾探针指向同一对象导致重复校验
                if (ReferenceEquals(firstProbeRange, lastProbeRange))
                {
                    lastProbeRange = null;
                    lastProbeRow = 0;
                }

                // 写入工作簿隔离的 O(1) 行号索引缓存
                _cabinetRowLookupCache[cacheKey] = new CabinetLookupCacheEntry
                {
                    CacheTime = now,
                    SourceCabinets = usedFallbackNames ? null : validCabinets,
                    SourceCount = validCabinets.Count,
                    Lookup = lookup,
                    FirstProbeRange = firstProbeRange,
                    FirstProbeRow = firstProbeRange != null ? firstProbeRow : 0,
                    LastProbeRange = lastProbeRange,
                    LastProbeRow = lastProbeRange != null ? lastProbeRow : 0
                };
            }

            return lookup;
        }

        /// <summary>
        /// 兜底方案：当顶部汇总行缺失 Cab_Sum 定义名称时，依据 A 列超链接反查内存箱柜锚点
        /// </summary>
        private static bool TryResolveSumAnchorByHyperlink(
            Microsoft.Office.Interop.Excel.Worksheet sh,
            int row,
            SheetCabinetRowLookup lookup,
            string sumPrefix,
            string detPrefix,
            string subsumPrefix,
            string tolsumPrefix,
            Dictionary<int, CabinetRowAnchor?> rowCache,
            out CabinetRowAnchor anchor)
        {
            // 优先命中同行内存缓存，防止多列循环重复读取 A 列超链接
            if (rowCache.TryGetValue(row, out var cachedAnchor))
            {
                anchor = cachedAnchor ?? default;
                return cachedAnchor.HasValue;
            }

            // 预置空哨兵缓存，避免非超链接行重复查询
            rowCache[row] = null;
            anchor = default;

            try
            {
                // 提取 A 列超链接 SubAddress
                var aCell = (Microsoft.Office.Interop.Excel.Range)sh.Cells[row, 1];
                if (aCell.Hyperlinks == null || aCell.Hyperlinks.Count == 0) return false;
                string subAddr = aCell.Hyperlinks[1].SubAddress ?? string.Empty;

                // 仅处理指向明细前缀的超链接并解析箱柜序号 K
                if (string.IsNullOrEmpty(subAddr) || !subAddr.Contains(detPrefix)) return false;
                string detTag = ExtractTag(subAddr, detPrefix);
                int k = Tool.ExtractIndexFromName(detTag, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);
                if (k <= 0)
                {
                    // 兜底从完整子地址提取序号 K
                    k = Tool.ExtractIndexFromName(subAddr, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);
                }

                // 在序号字典中 O(1) 定位对应箱柜锚点
                if (k > 0 && lookup.ByIndex.TryGetValue(k, out var matched))
                {
                    rowCache[row] = matched;
                    anchor = matched;
                    return true;
                }
            }
            catch { }

            return false;
        }

        /// <summary>
        /// 一次性批量读取有效边界范围内的单元格 Value 到内存
        /// </summary>
        private static object? ReadAreaValueBlock(
            Microsoft.Office.Interop.Excel.Worksheet sh,
            Microsoft.Office.Interop.Excel.Range area,
            int startRow, int endRow, int startCol, int endCol,
            int effStartRow, int effEndRow, int effStartCol, int effEndCol)
        {
            // 边界未被裁剪时直接读取 area.Value，避免额外创建 Range COM 代理
            if (effStartRow == startRow && effEndRow == endRow && effStartCol == startCol && effEndCol == endCol)
            {
                return area.Value;
            }

            // 按裁剪后的矩形边界构建子区域并一次性读入内存
            var subRange = (Microsoft.Office.Interop.Excel.Range)sh.Range[
                sh.Cells[effStartRow, effStartCol],
                sh.Cells[effEndRow, effEndCol]
            ];
            return subRange.Value;
        }

        /// <summary>
        /// 从单格标量或 Excel 1-based 二维数组中安全读取指定偏移位置的单元格值
        /// </summary>
        private static object? ExtractBlockCellValue(object? rawBlock, int rowOffset, int colOffset)
        {
            // 多格区域为二维数组，结合真实数组下界安全寻址
            if (rawBlock is object[,] matrix)
            {
                int rIdx = matrix.GetLowerBound(0) + rowOffset;
                int cIdx = matrix.GetLowerBound(1) + colOffset;
                if (rIdx <= matrix.GetUpperBound(0) && cIdx <= matrix.GetUpperBound(1))
                {
                    return matrix[rIdx, cIdx];
                }
                return null;
            }

            // 单格区域直接返回标量值
            return (rowOffset == 0 && colOffset == 0) ? rawBlock : null;
        }

        /// <summary>
        /// 收集顶部汇总行 (Sum) 在修改列区间内需要同步至底部明细/总计行的写操作
        /// </summary>
        private static bool CollectSumRowWrites(
            CabinetRowAnchor anchor,
            int effStartCol,
            int effEndCol,
            object? rawBlock,
            int rowOffset,
            Dictionary<(int Row, int Col), object?> pendingWrites)
        {
            bool hit = false;

            // 遍历当前行在修改选区内的每一列
            for (int c = effStartCol; c <= effEndCol; c++)
            {
                int colOffset = c - effStartCol;

                // 1. 若修改的是 F 列(6: 数量)，同步至对应 Tolsum 行 F 列
                if (c == CabinetQtyColIndex)
                {
                    hit = true;
                    if (anchor.TolsumRow > 0)
                    {
                        // 直接按数值/文本覆盖写回，无公式依赖
                        pendingWrites[(anchor.TolsumRow, CabinetQtyColIndex)] = ExtractBlockCellValue(rawBlock, rowOffset, colOffset);
                    }
                    continue;
                }

                // 2. 若命中 Sum -> Det 映射表，同步至对应 Det 行指定列
                if (_sumToDetColumnMap.TryGetValue(c, out int targetDetCol))
                {
                    hit = true;
                    if (anchor.DetRow > 0)
                    {
                        // 写入待同步字典 (相同目标单元格自动去重)
                        pendingWrites[(anchor.DetRow, targetDetCol)] = ExtractBlockCellValue(rawBlock, rowOffset, colOffset);
                    }
                }
            }

            return hit;
        }

        /// <summary>
        /// 收集底部明细信息行 (Det) 在修改列区间内需要反向同步至顶部汇总行的写操作
        /// </summary>
        private static bool CollectDetRowWrites(
            Microsoft.Office.Interop.Excel.Worksheet sh,
            int row,
            CabinetRowAnchor anchor,
            int effStartCol,
            int effEndCol,
            object? rawBlock,
            int rowOffset,
            Dictionary<(int Row, int Col), object?> pendingWrites)
        {
            bool hit = false;

            // 按从左到右顺序遍历修改列，确保合并主列 (D/G) 优先于从属列 (E/H)
            for (int c = effStartCol; c <= effEndCol; c++)
            {
                if (!_detToSumColumnMap.TryGetValue(c, out int targetSumCol)) continue;
                hit = true;
                if (anchor.SumRow <= 0) continue;

                var destKey = (anchor.SumRow, targetSumCol);
                // 若主列 (D/G) 已在同批生成同步项，跳过合并从属列 (E/H) 防止空值覆写主值
                if ((c == 5 || c == 8) && pendingWrites.ContainsKey(destKey)) continue;

                // 若单改合并从属列且值为空，检查是否为合并单元格从属格
                object? val = ExtractBlockCellValue(rawBlock, rowOffset, c - effStartCol);
                if ((c == 5 || c == 8) && val == null && IsCellMerged(sh, row, c)) continue;

                pendingWrites[destKey] = val;
            }

            return hit;
        }

        /// <summary>
        /// 安全判断指定单元格是否属于合并单元格区域
        /// </summary>
        private static bool IsCellMerged(Microsoft.Office.Interop.Excel.Worksheet sh, int row, int col)
        {
            try
            {
                // 读取 COM MergeCells 布尔标识
                object? merged = ((Microsoft.Office.Interop.Excel.Range)sh.Cells[row, col]).MergeCells;
                return merged is bool isMerged && isMerged;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 在挂起 Excel 全局事件 (并在多格写入时挂起屏幕刷新) 的前提下批量写回同步值
        /// </summary>
        private static void BatchSyncCellValues(
            Microsoft.Office.Interop.Excel.Worksheet sh,
            Dictionary<(int Row, int Col), object?> pendingWrites)
        {
            if (_excelApp == null || pendingWrites.Count == 0) return;

            // 保存原有事件与屏幕刷新状态
            bool prevEvents = _excelApp.EnableEvents;
            bool prevUpdating = _excelApp.ScreenUpdating;

            // 关闭全局事件避免递归触发；批量写入大于 1 格时关闭屏幕刷新防止界面闪烁
            _excelApp.EnableEvents = false;
            if (pendingWrites.Count > 1)
            {
                _excelApp.ScreenUpdating = false;
            }

            try
            {
                foreach (var kvp in pendingWrites)
                {
                    try
                    {
                        // 安全写回目标单元格新值
                        ((Microsoft.Office.Interop.Excel.Range)sh.Cells[kvp.Key.Row, kvp.Key.Col]).Value = kvp.Value;
                    }
                    catch { }
                }
            }
            finally
            {
                // 严格成对恢复 Excel 事件与屏幕刷新状态
                _excelApp.EnableEvents = prevEvents;
                _excelApp.ScreenUpdating = prevUpdating;
            }
        }

        /// <summary>
        /// 响应工作表右键点击事件：实现【WebView2 业务专属菜单】与【Excel 原生右键菜单】的彻底二选一隔离切换
        /// </summary>
        private static void OnSheetBeforeRightClick(object shObj, Microsoft.Office.Interop.Excel.Range target, ref bool cancel)
        {
            try
            {
                // 校验全局 _excelApp 与 target 句柄有效性
                if (_excelApp == null || target == null) return;

                // 优先读取当前右键菜单配置项：是否启用自定义业务右键菜单
                bool useCustomMenu = ConfigManager.Instance.Current.Excel.UseCustomContextMenu;

                // 若当前使用的是系统菜单 (Excel 原生右键菜单模式)：
                // 彻底放行原生右键菜单，移除同步 CutCopyMode = 0 清除，不做任何拦截与选区修改，保证 0 延迟、0 干扰、100% 原生流畅
                if (!useCustomMenu)
                {
                    // 彻底放行原生右键菜单弹窗
                    cancel = false;
                    // 直接返回，绝不干扰 Excel 原生剪贴板跑马灯状态机与上下文菜单管道
                    return;
                }

                // 转换当前触发右击的工作表强类型对象
                Microsoft.Office.Interop.Excel.Worksheet? activeSheet = shObj as Microsoft.Office.Interop.Excel.Worksheet;
                if (activeSheet == null) return;

                // 核心业务表智能路由：判定当前工作表是否应弹出业务专属右键菜单
                // 规则：外部文件、项目信息表、元件分布表、封面、目录等无关表，自动放行系统原生右键菜单
                if (!ExcelServices.ShouldUseCustomContextMenu(activeSheet))
                {
                    // 彻底放行原生系统右键菜单弹窗
                    cancel = false;
                    // 直接返回，绝不干扰 Excel 原生剪贴板跑马灯状态机与上下文菜单管道
                    return;
                }

                // 获取所属工作簿对象
                Microsoft.Office.Interop.Excel.Workbook? wb = null;
                try { wb = activeSheet.Parent as Microsoft.Office.Interop.Excel.Workbook; } catch { }

                // ------------------ 【以下为 WebView 2 业务专属菜单模式】 ------------------
                // 确保右键点击的目标单元格处于活动选中状态，对齐 Excel 原生行为
                try
                {
                    // 获取当前活动工作簿选区
                    Microsoft.Office.Interop.Excel.Range? sel = _excelApp.Selection as Microsoft.Office.Interop.Excel.Range;
                    // 若当前无有效选区，或右击的目标单元格不在现有选区交集范围内
                    if (sel == null || _excelApp.Intersect(sel, target) == null)
                    {
                        // 显式激活选中目标单元格，保证后续剪切/复制/插入/删除等原生指令精确生效
                        target.Select();
                    }
                }
                catch { }

                // 1. 完全拦截 Excel 原生右键菜单弹窗
                cancel = true;

                // 3. 计算箱柜特征：箱柜明细前缀
                string detPrefix = CabinetPrefixConfig.Current.DetPrefix;
                // 记录当前工作表中第一个（行号最小的）Cab_Det 物理行号
                int minDetRow = int.MaxValue;
                string currentSheetName = Convert.ToString(activeSheet.Name) ?? "";

                // 4. 扫描工作簿级别定义名称，寻找属于当前 Sheet 且匹配 detPrefix 的最小行号
                if (wb != null && wb.Names != null)
                {
                    try
                    {
                        foreach (Microsoft.Office.Interop.Excel.Name n in wb.Names)
                        {
                            try
                            {
                                string nName = Convert.ToString(n.Name) ?? "";
                                if (nName.Contains("!")) nName = nName.Substring(nName.IndexOf("!") + 1);
                                nName = nName.Trim('\'', '=', ' ', '"');
                                if (nName.StartsWith(detPrefix, StringComparison.OrdinalIgnoreCase))
                                {
                                    Microsoft.Office.Interop.Excel.Range? r = null;
                                    try { r = n.RefersToRange; } catch { }
                                    if (r != null && r.Worksheet != null && string.Equals(Convert.ToString(r.Worksheet.Name), currentSheetName, StringComparison.OrdinalIgnoreCase))
                                    {
                                        if (r.Row < minDetRow) minDetRow = r.Row;
                                    }
                                }
                            }
                            catch { }
                        }
                    }
                    catch { }
                }

                // 5. 扫描工作表级别定义名称，寻找匹配 detPrefix 的最小行号
                if (activeSheet.Names != null)
                {
                    try
                    {
                        foreach (Microsoft.Office.Interop.Excel.Name n in activeSheet.Names)
                        {
                            try
                            {
                                string nName = Convert.ToString(n.Name) ?? "";
                                if (nName.Contains("!")) nName = nName.Substring(nName.IndexOf("!") + 1);
                                nName = nName.Trim('\'', '=', ' ', '"');
                                if (nName.StartsWith(detPrefix, StringComparison.OrdinalIgnoreCase))
                                {
                                    Microsoft.Office.Interop.Excel.Range? r = null;
                                    try { r = n.RefersToRange; } catch { }
                                    if (r != null)
                                    {
                                        if (r.Row < minDetRow) minDetRow = r.Row;
                                    }
                                }
                            }
                            catch { }
                        }
                    }
                    catch { }
                }

                // 获取用户当前右击的物理行号与列号
                int rightClickRow = target.Row;
                int rightClickCol = target.Column;
                // 获取当前单元格的绝对地址 (如 $C$15)
                string cellAddress = "";
                try { cellAddress = Convert.ToString(target.get_Address(Type.Missing, Type.Missing, Microsoft.Office.Interop.Excel.XlReferenceStyle.xlA1, Type.Missing, Type.Missing)) ?? ""; } catch { }

                // 判断是否在第一个 Cab_Det 行上方：
                // 若未识别到任何 Cab_Det 行（如新表），或者右击行号小于最小明细行号，则判定为在上方
                bool isAboveFirstDet = (minDetRow == int.MaxValue) || (rightClickRow < minDetRow);

                // 获取当前屏幕物理鼠标坐标
                System.Drawing.Point screenPos = System.Windows.Forms.Cursor.Position;

                // 在鼠标所在屏幕位置调起基于 WebView2 + Vue 3 的业务专属右键菜单
                ExcelAddInDemo.Forms.CustomContextMenuForm.ShowMenu(
                    screenPos,
                    currentSheetName,
                    cellAddress,
                    rightClickRow,
                    rightClickCol,
                    isAboveFirstDet
                );
            }
            catch (Exception ex)
            {
                // 记录右键菜单处理异常日志
                LogHelper.WriteLog($"右键菜单调度异常: {ex.Message}");
            }
        }

        /// <summary>
        /// Excel-DNA 宏入口：打开“元器件物料匹配与品牌规则设置”现代化 Vue 3 浮窗
        /// </summary>
        [ExcelCommand]
        public static void MacroOpenComponentMatchDialog()
        {
            try
            {
                // 打开或激活物料匹配设置弹窗
                ExcelServices.ShowComponentMatchDialog();
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"打开物料匹配设置弹窗异常: {ex.Message}");
            }
        }

        /// <summary>
        /// Excel-DNA 宏入口：响应 Excel 原生右键菜单中“添加到本地个人库”指令
        /// </summary>
        [ExcelCommand]
        public static void MacroAddToPersonalDb()
        {
            try
            {
                // 调度业务服务层打开添加到个人库核对确认窗体
                ExcelServices.OpenAddToPersonalDbDialog();
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"右键添加到本地个人库宏执行异常: {ex.Message}");
            }
        }

        /// <summary>
        /// Excel-DNA 宏入口：响应 Excel 右键菜单中“拆分改型元件”指令
        /// </summary>
        [ExcelCommand]
        public static void MacroSplitComponent()
        {
            try
            {
                // 调度业务服务层打开拆分改型微型核对窗体
                ExcelServices.OpenComponentSplitDialog();
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"右键拆分改型元件宏执行异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 动态更新或添加 Excel 单元格右键上下文菜单（CommandBars["Cell"]）中的“新建箱柜”按钮
        /// </summary>
        private static void UpdateNewCabinetContextMenu(bool isAboveFirstDet, string menuCaption, string menuTag)
        {
            try
            {
                // 校验 Excel 全局应用实例
                if (_excelApp == null) return;

                // 将 Excel Application 转换为 dynamic 动态对象，避开对 office.dll PIA 的静态类型编译依赖
                dynamic dynApp = (dynamic)_excelApp;
                dynamic commandBars = dynApp.CommandBars;
                if (commandBars == null) return;

                // 遍历 Excel CommandBars 中所有名称为 "Cell" 的上下文右键菜单 (兼容普通视图与分页预览视图)
                foreach (dynamic bar in commandBars)
                {
                    if (bar.Name == "Cell")
                    {
                        // 尝试根据 Tag 查找是否已经存在该右键按钮控件 (Type 1 为 msoControlButton)
                        dynamic? existingCtrl = null;
                        try
                        {
                            existingCtrl = bar.FindControl(1, Type.Missing, menuTag);
                        }
                        catch { }

                        // 若处于第一个 Cab_Det 上方，添加或显示按钮
                        if (isAboveFirstDet)
                        {
                            if (existingCtrl != null)
                            {
                                // 控件已存在，确保标题正确并设置为可见与启用
                                existingCtrl.Caption = menuCaption;
                                existingCtrl.Visible = true;
                                existingCtrl.Enabled = true;
                            }
                            else
                            {
                                // 控件不存在，在右键菜单顶部位置添加临时按钮 (Type 1 为 msoControlButton)
                                dynamic btn = bar.Controls.Add(
                                    1, // msoControlButton
                                    Type.Missing,
                                    Type.Missing,
                                    1, // 放置在右键菜单最顶部首项
                                    true // Temporary: true (关闭 Excel 自动清理)
                                );
                                // 设置按钮显示文本
                                btn.Caption = menuCaption;
                                // 设置按钮唯一 Tag 标识
                                btn.Tag = menuTag;
                                // 开启分组分割线
                                btn.BeginGroup = true;
                                // 设置点击时调用的 Excel-DNA 宏名称，确保点击响应 100% 可靠稳定
                                btn.OnAction = "MacroCreateNewCabinet";
                                // 显示按钮
                                btn.Visible = true;
                            }
                        }
                        else
                        {
                            // 若不在第一个 Cab_Det 上方，将该按钮隐藏
                            if (existingCtrl != null)
                            {
                                existingCtrl.Visible = false;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录更新菜单控件异常日志
                LogHelper.WriteLog($"更新右键菜单按钮异常: {ex.Message}");
            }
        }

        /// <summary>
        /// Excel-DNA 宏入口：响应右键菜单中“新建箱柜”按钮指令
        /// </summary>
        [ExcelCommand]
        public static void MacroCreateNewCabinet()
        {
            try
            {
                // 调度至主线程执行“新建箱柜”业务逻辑
                ExcelServices.CreateNewCabinetFromSelection();
            }
            catch (Exception ex)
            {
                // 记录右键新建箱柜执行异常日志
                LogHelper.WriteLog($"右键新建箱柜执行异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 静默设置右键菜单模式并持久化，不弹出提示且不写状态栏
        /// </summary>
        /// <param name="useCustom">true 为启用业务专属右键菜单，false 为 Excel 原生右键菜单</param>
        public static void SetContextMenuModeSilent(bool useCustom)
        {
            try
            {
                // 更新并持久化右键菜单模式配置
                ConfigManager.Instance.SetCustomContextMenuMode(useCustom);
                // 彻底清理 CommandBars 残留，保证原生环境干净
                RemoveContextMenuControls();
            }
            catch (Exception ex)
            {
                // 记录切换异常日志
                LogHelper.WriteLog($"切换右键菜单模式异常: {ex.Message}");
            }
        }

        /// <summary>
        /// Excel-DNA 宏入口：静默切换【业务专属右键菜单】与【Excel 原生右键菜单】模式
        /// </summary>
        [ExcelCommand]
        public static void MacroToggleContextMenuMode()
        {
            try
            {
                // 执行切换并持久化最新模式布尔值
                ConfigManager.Instance.ToggleCustomContextMenuMode();

                // 彻底清理 CommandBars 遗留，保证原生环境无污染
                RemoveContextMenuControls();

                // 同步刷新 Ribbon 上的右键菜单模式按钮按压状态
                RibbonController.InvalidateRibbon();
            }
            catch (Exception ex)
            {
                // 记录切换异常日志
                LogHelper.WriteLog($"切换右键菜单模式异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 安全清理插件注册的所有右键菜单控件，保持 Excel 原始环境干净整洁
        /// </summary>
        public static void RemoveContextMenuControls()
        {
            try
            {
                // 校验 Excel 全局应用实例是否有效
                if (_excelApp == null) return;
                // 读取配置中定义的唯一 Tag 标识 (新建箱柜按钮标识)
                string menuTag = ConfigManager.Instance.Current.Excel.NewCabinetMenuTag ?? "CT_BTN_NEW_CABINET";
                // 读取配置中定义的唯一 Tag 标识 (物料匹配按钮标识)
                string matchTag = ConfigManager.Instance.Current.Excel.ParseMatchComponentsMenuTag ?? "CT_BTN_PARSE_MATCH_COMPONENTS";
                // 预设匹配规则设置按钮唯一 Tag 标识
                const string settingTag = "CT_BTN_OPEN_MATCH_SETTING";

                // 将 Excel Application 转换为 dynamic 动态对象
                dynamic dynApp = (dynamic)_excelApp;
                // 获取 Excel 顶层 CommandBars 集合句柄
                dynamic commandBars = dynApp.CommandBars;
                // 校验 CommandBars 对象是否就绪
                if (commandBars == null) return;

                // 直接按名称获取 "Cell" CommandBar 进行精准清理，避免遍历 200+ CommandBars 引发 COM 卡顿与死锁
                string[] cellBarNames = new string[] { "Cell" };
                // 遍历预设的右键上下文菜单名称数组
                foreach (string barName in cellBarNames)
                {
                    try
                    {
                        // 直接通过键名安全检索 CommandBar 菜单
                        dynamic bar = commandBars[barName];
                        // 确认右键菜单对象有效
                        if (bar != null)
                        {
                            try
                            {
                                // 查找并删除已挂载的“新建箱柜”按钮控件
                                dynamic? ctrl = bar.FindControl(1, Type.Missing, menuTag);
                                // 若存在则执行删除
                                if (ctrl != null) ctrl.Delete(true);
                            }
                            catch { }

                            try
                            {
                                // 查找并删除已挂载的“识别参数并匹配物料”按钮控件
                                dynamic? matchCtrl = bar.FindControl(1, Type.Missing, matchTag);
                                // 若存在则执行删除
                                if (matchCtrl != null) matchCtrl.Delete(true);
                            }
                            catch { }

                            try
                            {
                                // 查找并删除已挂载的“物料匹配规则与品牌设置”按钮控件
                                dynamic? settingCtrl = bar.FindControl(1, Type.Missing, settingTag);
                                // 若存在则执行删除
                                if (settingCtrl != null) settingCtrl.Delete(true);
                            }
                            catch { }
                        }
                    }
                    catch { }
                }

                // 清空内存缓存中的按钮动态引用集合
                _contextMenuButtons.Clear();
            }
            catch { }
        }


        /// <summary>
        /// 从超链接子地址中截取精准的定义名称标签字符串
        /// </summary>
        private static string ExtractTag(string subAddr, string prefix)
        {
            try
            {
                // 定位前缀关键字位置
                int idx = subAddr.IndexOf(prefix, StringComparison.OrdinalIgnoreCase);
                if (idx >= 0)
                {
                    // 截取前缀及其之后的所有字符串
                    string tag = subAddr.Substring(idx);
                    // 清理单引号分隔符
                    int endIdx = tag.IndexOf('\'');
                    if (endIdx > 0) tag = tag.Substring(0, endIdx);
                    // 返回修剪后的纯净标签名
                    return tag.Trim();
                }
            }
            catch { }
            return "";
        }

        /// <summary>
        /// Excel-DNA 宏入口：撤销上一步操作 (仅供宏过程调用，不占用快捷键)
        /// </summary>
        [ExcelCommand]
        public static void MacroUndoAction()
        {
            try
            {
                // 若插件撤销管理器中存在可撤销记录，优先执行插件撤销
                if (ExcelServices.CanUndo)
                {
                    // 调度插件撤销
                    ExcelServices.Undo();
                }
                else
                {
                    // 若插件撤销栈为空，安全放行给 Excel 原生撤销能力
                    dynamic? app = ExcelDnaUtil.Application;
                    if (app != null)
                    {
                        try
                        {
                            // 执行原生撤销
                            app.Undo();
                        }
                        catch { }
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录宏执行异常
                LogHelper.WriteLog($"MacroUndoAction 执行异常: {ex.Message}");
            }
        }

        /// <summary>
        /// Excel-DNA 宏入口：重做/还原上一步操作 (仅供宏过程调用，不占用快捷键)
        /// </summary>
        [ExcelCommand]
        public static void MacroRedoAction()
        {
            try
            {
                // 若插件重做栈中存在可还原记录，优先执行插件重做
                if (ExcelServices.CanRedo)
                {
                    // 调度插件重做
                    ExcelServices.Redo();
                }
                else
                {
                    // 若插件重做栈为空，安全放行给 Excel 原生重复/重做
                    dynamic? app = ExcelDnaUtil.Application;
                    if (app != null)
                    {
                        try
                        {
                            // 执行原生 Repeat
                            app.Repeat();
                        }
                        catch { }
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录宏执行异常
                LogHelper.WriteLog($"MacroRedoAction 执行异常: {ex.Message}");
            }
        }

        /// <summary>
        /// Excel-DNA 宏入口：复制元件 (响应快捷键 Ctrl+Shift+C)
        /// </summary>
        [ExcelCommand]
        public static void MacroCopyComponentAction()
        {
            try
            {
                // 调度执行成套元件复制
                ExcelServices.CopyComponentRow();
            }
            catch (Exception ex)
            {
                // 记录宏执行异常
                LogHelper.WriteLog($"MacroCopyComponentAction 执行异常: {ex.Message}");
            }
        }

        /// <summary>
        /// Excel-DNA 宏入口：插入复制/剪切的元件 (响应快捷键 Ctrl+Shift+V)
        /// </summary>
        [ExcelCommand]
        public static void MacroInsertCopiedComponentAction()
        {
            try
            {
                // 调度执行成套元件插入
                ExcelServices.InsertCopiedOrCutComponentRow();
            }
            catch (Exception ex)
            {
                // 记录宏执行异常
                LogHelper.WriteLog($"MacroInsertCopiedComponentAction 执行异常: {ex.Message}");
            }
        }

        /// <summary>
        /// Excel-DNA 宏入口：插入空元器件
        /// </summary>
        [ExcelCommand]
        public static void MacroInsertEmptyComponentAction()
        {
            try
            {
                // 调度执行成套插入空元器件操作
                ExcelServices.InsertEmptyComponentRow();
            }
            catch (Exception ex)
            {
                // 记录插入空元器件宏执行异常日志
                LogHelper.WriteLog($"MacroInsertEmptyComponentAction 执行异常: {ex.Message}");
            }
        }

        /// <summary>
        /// Excel-DNA 宏入口：删除元件 (响应快捷键 Ctrl+Shift+D)
        /// </summary>
        [ExcelCommand]
        public static void MacroDeleteComponentAction()
        {
            try
            {
                // 调度执行成套元件删除
                ExcelServices.DeleteComponentRow();
            }
            catch (Exception ex)
            {
                // 记录宏执行异常
                LogHelper.WriteLog($"MacroDeleteComponentAction 执行异常: {ex.Message}");
            }
        }

        /// <summary>
        /// Excel-DNA 宏入口：剪切元件 (响应快捷键 Ctrl+Shift+X)
        /// </summary>
        [ExcelCommand]
        public static void MacroCutComponentAction()
        {
            try
            {
                // 调度执行成套元件剪切
                ExcelServices.CutComponentRow();
            }
            catch (Exception ex)
            {
                // 记录宏执行异常
                LogHelper.WriteLog($"MacroCutComponentAction 执行异常: {ex.Message}");
            }
        }
    }
}
