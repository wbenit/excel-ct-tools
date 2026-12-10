using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Windows.Forms;
using ExcelAddInDemo.Controllers;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo
{
    /// <summary>
    /// ExcelServices 公共服务分部类: 二次元件组规则管道匹配与 Excel 批量插行生成
    /// </summary>
    public static partial class ExcelServices
    {
        // 缓存当前已打开的二次元件组规则管道配置窗体单例引用
        private static ComponentGroupBuilderForm? _componentGroupBuilderForm = null;

        /// <summary>
        /// 弹出基于 WebView2 + Vue 3 的“二次元件组规则管道构建器”窗口 (非模态，可编辑 Excel)
        /// </summary>
        public static void ShowComponentGroupBuilderDialog()
        {
            try
            {
                // 若窗体已存在且未被销毁，则直接还原并推至最前
                if (_componentGroupBuilderForm != null && !_componentGroupBuilderForm.IsDisposed)
                {
                    // 还原最小化状态
                    if (_componentGroupBuilderForm.WindowState == System.Windows.Forms.FormWindowState.Minimized)
                    {
                        _componentGroupBuilderForm.WindowState = System.Windows.Forms.FormWindowState.Normal;
                    }
                    _componentGroupBuilderForm.BringToFront();
                    _componentGroupBuilderForm.Activate();
                    return;
                }

                // 实例化全新窗体
                _componentGroupBuilderForm = new ComponentGroupBuilderForm();
                // 绑定销毁事件清空单例引用
                _componentGroupBuilderForm.FormClosed += (s, e) => _componentGroupBuilderForm = null;

                // 获取 Excel 主窗口 HWND 句柄以非模态方式依附弹出
                IntPtr excelHwnd = ExcelDnaSafeAccessor.GetWindowHandle();
                if (excelHwnd != IntPtr.Zero)
                {
                    _componentGroupBuilderForm.Show(new ExcelWin32Window(excelHwnd));
                }
                else
                {
                    _componentGroupBuilderForm.Show();
                }
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show($"打开二次元件组规则管道窗口失败: {ex.Message}", "错误提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 从当前 Excel 活动工作表及光标选中的箱柜中读取一次元件数据 (供前端沙盒测试)
        /// </summary>
        /// <param name="config">列映射及全局配置对象</param>
        /// <returns>元件 DTO 列表</returns>
        public static List<EleComponentDto> GetActiveCabinetComponentsFromExcel(ComponentGroupConfig config)
        {
            var resultList = new List<EleComponentDto>();
            try
            {
                // 获取当前活动 Excel 环境上下文
                var context = Tool.GetActiveExcelContext();
                if (context == null || context.App == null || context.Sheet == null)
                {
                    // 记录未检测到 Excel 上下文的日志
                    LogHelper.WriteLog("[抓取元件] 未检测到有效的活动 Excel 上下文 (ActiveSheet 为空)。");
                    return resultList;
                }

                dynamic sheet = context.Sheet;
                dynamic wb = context.Wb;
                dynamic app = context.App;
                string sheetName = sheet.Name?.ToString() ?? "未知工作表";

                // 规则 8: 在操作/读取 Excel 表格前，先调用 FixAndFillCabinetNamesForSheet 确保规则 6 正确性
                Tool.FixAndFillCabinetNamesForSheet(sheet);

                // 获取当前工作表中所有有效箱柜
                var validCabinets = Tool.GetSheetValidCabinets(sheet, wb);
                LogHelper.WriteLog($"[抓取元件] 当前工作表 [{sheetName}] 扫描到的有效箱柜数量: {validCabinets?.Count ?? 0}");

                if (validCabinets == null || validCabinets.Count == 0)
                {
                    // 记录未找到有效箱柜的诊断日志
                    LogHelper.WriteLog($"[抓取元件] 工作表 [{sheetName}] 未找到任何箱柜定义名称 (如 Cab_Det_1/Cab_Subsum_1)，抓取终止。");
                    return resultList;
                }

                // 智能获取光标命中的活动箱柜实体 (显式强类型声明与阻断 DLR 动态调用传播)
                KeyValuePair<int, Models.CabinetAnchorModel>? activeCab = Tool.GetActiveCabinet((object)app, validCabinets, fallbackSingle: true);
                if (!activeCab.HasValue)
                {
                    // 记录未能定位箱柜实体的日志
                    LogHelper.WriteLog("[抓取元件] 未能定位到任何有效箱柜实体，抓取终止。");
                    return resultList;
                }

                int k = activeCab.Value.Key;
                // 阻断 DLR 动态传播，强类型解构获取该箱柜的标准行索引
                var (sumRow, detRow, subsumRow, tolsumRow) = Tool.FindStandardCategoryRowIndexes((object)sheet, k);

                // 输出箱柜行号探测日志
                LogHelper.WriteLog($"[抓取元件] 命中箱柜序号 K={k}, Det行={detRow}, Subsum小计行={subsumRow}, Tolsum总计行={tolsumRow}");

                // 元件有效行区域: detRow + 2 至 subsumRow - 1
                int compStartRow = detRow + 2;
                int compEndRow = subsumRow - 1;
                LogHelper.WriteLog($"[抓取元件] 计算得出元器件扫描区域: 行 {compStartRow} 至 行 {compEndRow} (共计 {compEndRow - compStartRow + 1} 行)");

                if (compStartRow > compEndRow)
                {
                    // 记录元器件行区间异常日志
                    LogHelper.WriteLog($"[抓取元件] 元器件起始行 {compStartRow} > 终止行 {compEndRow}，该箱柜元器件区域为空。");
                    return resultList;
                }

                // 提取列映射配置 (B=2, C=3, F=6, W=23, X=24, Y=25, Z=26)
                var map = config?.ColumnMapping ?? new ComponentGroupColumnMapping();

                // 使用二维数组一次性读取 B 列到 Z 列 (从 Col 2 到至少 Col 26)
                int colStart = 2; // B 列
                // 动态计算最大所需列，确保至少完整覆盖到 Z 列 (Col 26)
                int colEnd = Math.Max(26, Math.Max(map.CurrentCol, Math.Max(map.PolesCol, Math.Max(map.TrippingCol, map.AppendixCol))));
                // 计算行总数
                int totalRows = compEndRow - compStartRow + 1;
                // 计算列总数
                int totalCols = colEnd - colStart + 1;

                dynamic range = sheet.Range[sheet.Cells[compStartRow, colStart], sheet.Cells[compEndRow, colEnd]];
                object[,] data = ConvertTo2DArray(range.Value2, totalRows, totalCols);

                // 遍历解析每一行元件
                for (int r = 1; r <= totalRows; r++)
                {
                    int realRow = compStartRow + r - 1;

                    // 计算在 2D 数组内的相对列偏移 (基准从 B列=1 开始)
                    int nameRelCol = map.NameCol - colStart + 1;       // B 列相对索引 = 1
                    int normsRelCol = map.NormsCol - colStart + 1;     // C 列相对索引 = 2
                    int qtyRelCol = map.QuantityCol - colStart + 1;    // F 列相对索引 = 5
                    int curRelCol = map.CurrentCol - colStart + 1;     // W 列相对索引 = 22
                    int poleRelCol = map.PolesCol - colStart + 1;      // X 列相对索引 = 23
                    int tripRelCol = map.TrippingCol - colStart + 1;   // Y 列相对索引 = 24
                    int appRelCol = map.AppendixCol - colStart + 1;    // Z 列相对索引 = 25

                    string eleName = data[r, nameRelCol]?.ToString()?.Trim() ?? "";
                    string eleNorms = data[r, normsRelCol]?.ToString()?.Trim() ?? "";
                    string rawQty = data[r, qtyRelCol]?.ToString()?.Trim() ?? "0";
                    string eleCurrent = data[r, curRelCol]?.ToString()?.Trim() ?? "";
                    string elePoles = data[r, poleRelCol]?.ToString()?.Trim() ?? "";
                    string eleTripping = data[r, tripRelCol]?.ToString()?.Trim() ?? "";
                    string eleAppendix = data[r, appRelCol]?.ToString()?.Trim() ?? "";

                    // 跳过空白行
                    if (string.IsNullOrEmpty(eleName) && string.IsNullOrEmpty(eleNorms))
                    {
                        continue;
                    }

                    // 跳过已生成的二次元件组行，避免混入沙盒一次元件列表
                    if (config != null && !string.IsNullOrWhiteSpace(config.DefaultCategoryText) &&
                        string.Equals(eleName, config.DefaultCategoryText, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    int.TryParse(rawQty, out int eleNums);
                    if (eleNums <= 0) eleNums = 1;

                    resultList.Add(new EleComponentDto
                    {
                        RowIndex = realRow,
                        EleName = eleName,
                        EleNorms = eleNorms,
                        EleNums = eleNums,
                        EleCurrent = eleCurrent,
                        ElePoles = elePoles,
                        EleTripping = eleTripping,
                        EleAppendix = eleAppendix
                    });
                }

                // 记录成功抓取的元件数量
                LogHelper.WriteLog($"[抓取元件] 成功抓取箱柜 [{k}] 的有效元件数据共 {resultList.Count} 条。");
            }
            catch (Exception ex)
            {
                // 记录读取活动箱柜元件数据异常日志
                LogHelper.WriteLog($"读取活动箱柜元件数据发生异常: {ex.Message}");
            }

            return resultList;
        }

        /// <summary>
        /// 执行沙盒规则管道测试 (支持箱柜元件动态资源池扣减机制)
        /// </summary>
        public static PipelineTestResultDto RunSandboxPipelineTest(ComponentGroupConfig config, List<EleComponentDto> components)
        {
            var testResult = new PipelineTestResultDto
            {
                TotalComponents = components?.Count ?? 0
            };

            if (config == null || config.Rules == null || components == null || components.Count == 0)
            {
                // 输入参数为空时的友好提示
                testResult.Logs.Add("未输入有效的测试元件列表或规则库为空。");
                return testResult;
            }

            // 按优先级排序筛选所有已启用的规则管道
            var activeRules = config.Rules
                .Where(r => r.Enabled)
                .OrderBy(r => r.Priority)
                .ToList();

            // 执行带多智能匹配组试探与动态资源池扣减的完整规则流评估
            var matchedResults = PipelineEvaluator.EvaluateRulesWithResourcePool(
                activeRules,
                components,
                out var poolLogs,
                out var remainingComps,
                config.SmartMatchGroups);

            testResult.MatchedRules = matchedResults;
            testResult.Logs = poolLogs;
            testResult.RemainingComponents = remainingComps;
            testResult.Logs.Add($"沙盒评估完成: 成功命中 {testResult.MatchedRules.Count} 项二次元件组生成规则。");

            return testResult;
        }

        /// <summary>
        /// 从 Ribbon 直接触发二次元件批量生成 (不弹出规则管道设置窗，实时更新 Excel 状态栏进度并在完成后弹窗汇报)
        /// </summary>
        /// <param name="scope">生成作用域: 仅当前箱柜 / 当前分类全部 / 全部项目分类</param>
        public static void RunDirectComponentGroupGeneration(ComponentGroupBatchScope scope)
        {
            // 若目标作用域为全项目所有分类，执行前先弹出确认框防止误触
            if (scope == ComponentGroupBatchScope.AllCategories)
            {
                // 弹出二次确认框 --硬编码: 确认提示文本--
                var confirmRes = MessageBox.Show(
                    "即将按本地已保存的二次元件规则，遍历当前工程中的【全部项目分类表】批量生成二次元件组。\n\n确定要继续执行吗？",
                    "生成全部项目分类",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question);
                // 用户取消时直接中止
                if (confirmRes != DialogResult.Yes) return;
            }

            // 从本地配置加载已保存的二次元件组规则管道
            var controller = new ComponentGroupBuilderController();
            ComponentGroupConfig config = controller.LoadConfig();

            // 获取宿主 Excel Application 对象用于更新底部状态栏进度
            dynamic? app = ExcelDnaSafeAccessor.GetApplication();
            // 构造 Excel 左下角状态栏进度回调
            Action<int, string> statusBarProgress = (percent, statusText) =>
            {
                try
                {
                    // 仅当宿主句柄有效时刷新状态栏文本
                    if (app != null) app.StatusBar = $"[生成二次元件 {percent}%] {statusText}";
                }
                catch { }
            };

            BatchGroupResultDto batchResult;
            try
            {
                // 调度核心批量生成服务并传入状态栏进度回调
                batchResult = ExecuteBatchComponentGroup(config, scope, statusBarProgress);
            }
            finally
            {
                // 无论成功或失败，务必赋值 false 恢复 Excel 默认状态栏
                try { if (app != null) app.StatusBar = false; } catch { }
            }

            // 根据执行结果分别弹出摘要提示框或警告提示框 --硬编码: 弹窗标题--
            if (batchResult.Success)
            {
                MessageBox.Show(batchResult.Message, "生成二次元件", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show(batchResult.Message, "操作提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        /// <summary>
        /// 执行 Excel 批量规则管道匹配并安全插行回填 (兼容旧版 bool 参数重载)
        /// </summary>
        /// <param name="config">规则与列映射配置</param>
        /// <param name="activeCabinetOnly">是否仅处理当前选中的单个箱柜 (false 表示处理当前工作表全部箱柜)</param>
        /// <param name="progressCallback">执行进度与状态提示回调委托 (百分比 0~100, 状态说明)</param>
        public static BatchGroupResultDto ExecuteBatchComponentGroup(
            ComponentGroupConfig config,
            bool activeCabinetOnly = true,
            Action<int, string>? progressCallback = null)
        {
            // 映射布尔作用域至标准枚举并转发执行
            var scope = activeCabinetOnly ? ComponentGroupBatchScope.ActiveCabinet : ComponentGroupBatchScope.CurrentSheet;
            return ExecuteBatchComponentGroup(config, scope, progressCallback);
        }

        /// <summary>
        /// 执行 Excel 批量规则管道匹配并安全插行回填 (支持仅当前箱柜 / 当前分类全表 / 全部项目分类)
        /// </summary>
        /// <param name="config">规则与列映射配置</param>
        /// <param name="scope">批量生成作用域枚举</param>
        /// <param name="progressCallback">执行进度与状态提示回调委托 (百分比 0~100, 状态说明)</param>
        public static BatchGroupResultDto ExecuteBatchComponentGroup(
            ComponentGroupConfig config,
            ComponentGroupBatchScope scope,
            Action<int, string>? progressCallback = null)
        {
            // 初始化返回结果 DTO
            var result = new BatchGroupResultDto();
            // 启动高精度耗时统计计时器
            var sw = Stopwatch.StartNew();

            // 规则库非空校验
            if (config == null || config.Rules == null || config.Rules.Count == 0)
            {
                // 标记失败并给出错误提示
                result.Success = false;
                result.Message = "规则管道库为空，请先点击【生成设置】添加并配置规则！";
                return result;
            }

            // 筛选已启用的规则管道列表并按优先级排序
            var activeRules = config.Rules
                .Where(r => r.Enabled)
                .OrderBy(r => r.Priority)
                .ToList();

            // 若没有启用任何规则，直接返回提示（不做兜底）
            if (activeRules.Count == 0)
            {
                result.Success = false;
                result.Message = "当前规则库中没有已启用的二次元件规则，请先在【生成设置】中启用至少一条规则！";
                return result;
            }

            // 声明 Excel 宿主对象及待恢复状态变量
            dynamic? app = null;
            dynamic? originalCalc = null;
            bool originalScreenUpdating = true;
            bool originalEnableEvents = true;
            // 提升待处理工作表列表作用域，供 finally 仅对受影响工作表执行局部重算
            var targetSheets = new List<(dynamic Sheet, string SheetName)>();

            try
            {
                // 推送初始化进度
                progressCallback?.Invoke(3, "正在校验 Excel 工作簿与工程分类环境...");

                // 直接获取宿主 Excel Application 实例，确保非分类页签也能稳定校验
                app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null)
                {
                    result.Success = false;
                    result.Message = "未检测到活动的 Excel 应用程序实例，无法执行生成！";
                    return result;
                }

                // 获取当前活动工作簿
                dynamic? wb = null;
                try { wb = app.ActiveWorkbook; } catch { }
                if (wb == null)
                {
                    result.Success = false;
                    result.Message = "未检测到打开的 Excel 工作簿，请先打开工程报价表！";
                    return result;
                }

                // 规则 9 前置校验: 必须为包含【项目信息】主表的标准成套工程工作簿
                if (!Tool.IsProjectWorkbook(wb))
                {
                    result.Success = false;
                    result.Message = "当前工作簿不是标准成套工程工作簿（缺少【项目信息】主表），无法执行二次元件生成！";
                    return result;
                }

                // 收集本次待处理的分类工作表列表（复用外层集合）
                if (scope == ComponentGroupBatchScope.AllCategories)
                {
                    // 全项目分类模式: 遍历工作簿内全部标准分类明细表
                    foreach (dynamic ws in wb.Worksheets)
                    {
                        if (Tool.IsProjectCategorySheet(ws, wb))
                        {
                            string wsName = Convert.ToString(ws.Name)?.Trim() ?? "";
                            targetSheets.Add((ws, wsName));
                        }
                    }

                    // 若工作簿中不存在任何有效分类表则直接报错拦截
                    if (targetSheets.Count == 0)
                    {
                        result.Success = false;
                        result.Message = "当前工程工作簿中未检测到任何标准分类明细表，无法生成二次元件！";
                        return result;
                    }
                }
                else
                {
                    // 单表模式（当前箱柜或当前分类表）: 必须校验当前活动表为有效分类表
                    dynamic? activeSheet = null;
                    try { activeSheet = app.ActiveSheet; } catch { }
                    string sheetName = activeSheet != null ? (Convert.ToString(activeSheet.Name)?.Trim() ?? "") : "";

                    // 规则 9: 若活动表为空、系统保留表或非工程分类表，直接报错拒绝兜底
                    if (activeSheet == null || string.IsNullOrWhiteSpace(sheetName) ||
                        Tool.IsReservedOrReportSheet(sheetName) || !Tool.IsProjectCategorySheet(activeSheet, wb))
                    {
                        result.Success = false;
                        result.Message = $"当前活动工作表【{sheetName}】不是分类明细表，无法直接生成二次元件！\n\n请先切换到对应的分类表后再点击生成，或在下拉菜单中选择【生成全部项目分类】。";
                        return result;
                    }

                    targetSheets.Add((activeSheet, sheetName));
                }

                // 1. 彻底冻结 Excel 重绘、公式重算与全局事件（核心性能护城河）
                originalScreenUpdating = app.ScreenUpdating;
                originalCalc = app.Calculation;
                try { originalEnableEvents = app.EnableEvents; } catch { }

                app.ScreenUpdating = false;
                // 暂停自动重算设为手动模式 (-4135: xlCalculationManual)
                app.Calculation = -4135; // --硬编码: Excel xlCalculationManual 枚举值--
                // 彻底关闭事件触发，阻断 OnSheetChange 与智能学习级联风暴
                app.EnableEvents = false;

                // 2. 按目标分类表依次调度单表核心生成引擎
                int totalSheets = targetSheets.Count;
                for (int sIdx = 0; sIdx < totalSheets; sIdx++)
                {
                    var (targetSheet, targetSheetName) = targetSheets[sIdx];
                    // 计算当前工作表分摊的进度起始值与跨度 (整体落在 8% ~ 96% 区间)
                    int progressStart = 8 + (int)(sIdx * 88.0 / totalSheets);
                    int progressSpan = Math.Max(1, (int)(88.0 / totalSheets));

                    bool singleOk = ProcessSingleSheetComponentGroup(
                        app,
                        wb,
                        targetSheet,
                        targetSheetName,
                        config,
                        activeRules,
                        // 传入当前活动箱柜模式与多表空跳过标识 (避免在动态调用后使用命名参数)
                        scope == ComponentGroupBatchScope.ActiveCabinet,
                        scope == ComponentGroupBatchScope.AllCategories,
                        result,
                        progressCallback,
                        progressStart,
                        progressSpan);

                    // 单表模式下若校验或定位失败，直接中断并向上返回明确错误提示
                    if (!singleOk)
                    {
                        sw.Stop();
                        result.ElapsedMilliseconds = sw.ElapsedMilliseconds;
                        return result;
                    }
                }

                // 全部项目分类模式下，若所有分类表均为空（0 台箱柜被处理），明确提示用户
                if (scope == ComponentGroupBatchScope.AllCategories && result.ProcessedCabinets == 0)
                {
                    sw.Stop();
                    result.ElapsedMilliseconds = sw.ElapsedMilliseconds;
                    result.Success = false;
                    result.Message = "已扫描当前工程全部项目分类表，但未发现任何可处理的有效箱柜！";
                    return result;
                }

                // 标记处理完成 100% 进度
                progressCallback?.Invoke(100, "二次元件组批量生成完毕！");

                // 停止计时器并组织成功摘要文案
                sw.Stop();
                result.ElapsedMilliseconds = sw.ElapsedMilliseconds;
                result.Success = true;
                if (scope == ComponentGroupBatchScope.AllCategories)
                {
                    // 全项目分类汇总文案 --硬编码: 结果提示文本--
                    result.Message = $"批量生成成功! 共处理 {result.ProcessedSheets} 个分类表、{result.ProcessedCabinets} 台箱柜，生成二次元件组 {result.InsertedGroupsCount} 行，跳过重复项 {result.SkippedDuplicateCount} 项，耗时 {result.ElapsedMilliseconds} ms。";
                }
                else
                {
                    // 单表或单箱柜汇总文案 --硬编码: 结果提示文本--
                    string activeSheetName = targetSheets[0].SheetName;
                    result.Message = $"批量生成成功! 分类表【{activeSheetName}】共处理 {result.ProcessedCabinets} 台箱柜，生成二次元件组 {result.InsertedGroupsCount} 行，跳过重复项 {result.SkippedDuplicateCount} 项，耗时 {result.ElapsedMilliseconds} ms。";
                }
            }
            catch (Exception ex)
            {
                // 异常停止计时并返回错误描述
                sw.Stop();
                result.ElapsedMilliseconds = sw.ElapsedMilliseconds;
                result.Success = false;
                result.Message = $"执行批量生成二次元件组时发生异常: {ex.Message}";
                result.Details.Add($"异常堆栈: {ex.StackTrace}");
            }
            finally
            {
                // 恢复 Excel 运行状态环境
                if (app != null)
                {
                    try
                    {
                        // 仅对本次实际处理的目标工作表执行局部重算，避免拖慢无关工作表
                        foreach (var ts in targetSheets)
                        {
                            try { ts.Sheet?.Calculate(); } catch { }
                        }
                        if (originalCalc != null) app.Calculation = originalCalc;
                        app.ScreenUpdating = originalScreenUpdating;
                        app.EnableEvents = originalEnableEvents;
                    }
                    catch { }
                }
            }

            return result;
        }

        /// <summary>
        /// 处理单个分类工作表的二次元件组识别、匹配与批量插行写入
        /// </summary>
        private static bool ProcessSingleSheetComponentGroup(
            dynamic app,
            dynamic wb,
            dynamic sheet,
            string sheetName,
            ComponentGroupConfig config,
            List<ComponentGroupRule> activeRules,
            bool activeCabinetOnly,
            bool allowEmptySheetSkip,
            BatchGroupResultDto result,
            Action<int, string>? progressCallback,
            int progressStart,
            int progressSpan)
        {
            // 推送工作表自愈校验进度
            progressCallback?.Invoke(progressStart, $"[{sheetName}] 正在校验箱柜定义名称架构 (规则 8)...");

            // 规则 8: 在操作/插行修改 Excel 表格前，先调用 FixAndFillCabinetNamesForSheet 确保规则 6 正确性
            Tool.FixAndFillCabinetNamesForSheet(sheet);

            // 获取当前工作表中所有有效箱柜锚点集合
            var validCabinets = Tool.GetSheetValidCabinets(sheet, wb);
            if (validCabinets == null || validCabinets.Count == 0)
            {
                // 全项目模式下跳过空分类表，单表模式下直接报错拦截
                if (allowEmptySheetSkip)
                {
                    result.Details.Add($"分类表 [{sheetName}] 未识别到有效箱柜，已跳过。");
                    return true;
                }
                result.Success = false;
                result.Message = $"分类表【{sheetName}】中未识别到符合规范的箱柜定义名称 (Cab_Det/Cab_Subsum)！";
                return false;
            }

            // 确定待处理的箱柜清单
            var targetCabinets = new List<KeyValuePair<int, Models.CabinetAnchorModel>>();
            if (activeCabinetOnly)
            {
                // 智能获取光标命中的活动箱柜实体 (显式强类型声明与阻断 DLR 动态调用传播)
                KeyValuePair<int, Models.CabinetAnchorModel>? activeCab = Tool.GetActiveCabinet((object)app, validCabinets, fallbackSingle: true);
                if (activeCab.HasValue)
                {
                    targetCabinets.Add(activeCab.Value);
                }
            }
            else
            {
                // 全表模式: 将该分类表所有已识别箱柜加入待处理队列
                targetCabinets.AddRange(validCabinets);
            }

            // 校验目标箱柜列表是否非空
            if (targetCabinets.Count == 0)
            {
                if (allowEmptySheetSkip) return true;
                result.Success = false;
                result.Message = "未能定位到当前光标所在的箱柜，请将光标置于目标箱柜区域后再试！";
                return false;
            }

            // 提取列映射配置
            var map = config.ColumnMapping ?? new ComponentGroupColumnMapping();
            // B 列为数据起始列 (列索引 2)
            int colStart = 2; // --硬编码: B 列起始索引--
            // 动态计算最大所需列，确保至少完整覆盖到 Z 列 (Col 26) 及 CAD 句柄列 AE (Col 31)
            int colEnd = Math.Max(31, Math.Max(map.CurrentCol, Math.Max(map.PolesCol, map.AppendixCol)));
            int totalCols = colEnd - colStart + 1;

            // 记录本分类表是否发生过物理删行或插行
            bool hasRowStructureChanged = false;
            int totalCabinetsToProcess = targetCabinets.Count;

            // 倒序遍历箱柜 (自底向上处理箱柜，下方箱柜插行绝对不影响上方箱柜的物理行号)
            for (int cabIdx = totalCabinetsToProcess - 1; cabIdx >= 0; cabIdx--)
            {
                int k = targetCabinets[cabIdx].Key;
                var anchor = targetCabinets[cabIdx].Value;

                // 计算平滑进度百分比并实时通知
                int processedIndex = totalCabinetsToProcess - cabIdx;
                int percent = Math.Min(98, progressStart + (int)(processedIndex * (double)progressSpan / Math.Max(1, totalCabinetsToProcess)));
                progressCallback?.Invoke(percent, $"[{sheetName}] 正在处理箱柜 [{k}] ({processedIndex}/{totalCabinetsToProcess})...");

                // 直接复用已有锚点对象的行号，避免循环内 O(N^2) 全簿定义名称重复扫描
                int detRow = anchor.Det != null ? Convert.ToInt32(anchor.Det.Row) : 0;
                int subsumRow = anchor.Subsum != null ? Convert.ToInt32(anchor.Subsum.Row) : 0;
                if (detRow <= 0 || subsumRow <= 0) continue;

                // 计算元器件起始行与终止行
                int compStartRow = detRow + 2;
                int compEndRow = subsumRow - 1;
                if (compStartRow > compEndRow) continue;

                // 规则 7: 一次性批量读取元器件区域数据矩阵
                int totalRows = compEndRow - compStartRow + 1;
                dynamic range = sheet.Range[sheet.Cells[compStartRow, colStart], sheet.Cells[compEndRow, colEnd]];
                object[,] data = ConvertTo2DArray(range.Value2, totalRows, totalCols);

                // 1. 内存中提取该箱柜的一次元件列表，并分离出已有二次元件组行号
                var components = new List<EleComponentDto>();
                var existingGroupRowIndices = new List<int>();
                int lastPrimaryRowIndex = 0;

                // 计算各属性列在二维数组中的相对索引
                int nameRel = map.NameCol - colStart + 1;
                int normsRel = map.NormsCol - colStart + 1;
                int qtyRel = map.QuantityCol - colStart + 1;
                int curRel = map.CurrentCol - colStart + 1;
                int poleRel = map.PolesCol - colStart + 1;
                int tripRel = map.TrippingCol - colStart + 1;
                int appRel = map.AppendixCol - colStart + 1;

                // 遍历解析每行一次元件
                for (int r = 1; r <= totalRows; r++)
                {
                    string eleName = data[r, nameRel]?.ToString()?.Trim() ?? "";
                    string eleNorms = data[r, normsRel]?.ToString()?.Trim() ?? "";
                    string rawQty = data[r, qtyRel]?.ToString()?.Trim() ?? "0";
                    string eleCurrent = data[r, curRel]?.ToString()?.Trim() ?? "";
                    string elePoles = data[r, poleRel]?.ToString()?.Trim() ?? "";
                    string eleTripping = data[r, tripRel]?.ToString()?.Trim() ?? "";
                    string eleAppendix = data[r, appRel]?.ToString()?.Trim() ?? "";

                    // 跳过空白行
                    if (string.IsNullOrEmpty(eleName) && string.IsNullOrEmpty(eleNorms)) continue;

                    // 识别已有二次元件组行（B列等于默认类别标识“元件组”）
                    if (!string.IsNullOrWhiteSpace(config.DefaultCategoryText) &&
                        string.Equals(eleName, config.DefaultCategoryText, StringComparison.OrdinalIgnoreCase))
                    {
                        // 记录该旧二次元件组行的物理行号，不将其混入一次元件列表
                        existingGroupRowIndices.Add(compStartRow + r - 1);
                        // 若未开启去重覆盖，旧行不会被删除，需保留其行尾占位避免后续写入覆盖
                        if (!config.EnableDeduplication)
                        {
                            lastPrimaryRowIndex = compStartRow + r - 1;
                        }
                        continue;
                    }

                    // 更新最后一个一次元件的物理行号
                    lastPrimaryRowIndex = compStartRow + r - 1;
                    int.TryParse(rawQty, out int eleNums);
                    if (eleNums <= 0) eleNums = 1;

                    components.Add(new EleComponentDto
                    {
                        RowIndex = compStartRow + r - 1,
                        EleName = eleName,
                        EleNorms = eleNorms,
                        EleNums = eleNums,
                        EleCurrent = eleCurrent,
                        ElePoles = elePoles,
                        EleTripping = eleTripping,
                        EleAppendix = eleAppendix
                    });
                }

                // 2. 评估规则管道：开启去重更新模式时，先清理旧二次元件组再写入最新结果，确保错误数量或旧组可被正确替换
                var matchedList = PipelineEvaluator.EvaluateRulesWithResourcePool(
                    activeRules,
                    components,
                    out _,
                    out _,
                    config.SmartMatchGroups);

                // 开启去重更新模式且箱柜内存在旧二次元件组行时，先自底向上删除旧行
                if (config.EnableDeduplication && existingGroupRowIndices.Count > 0)
                {
                    // 倒序整行删除旧二次元件组，防止上方行号偏移影响下方待删行
                    for (int gIdx = existingGroupRowIndices.Count - 1; gIdx >= 0; gIdx--)
                    {
                        int delRow = existingGroupRowIndices[gIdx];
                        // 执行上移删行 (-4162: xlUp)
                        sheet.Rows[delRow].Delete(-4162); // --硬编码: xlUp--
                        // 同步更新小计行与终止行边界
                        subsumRow--;
                        compEndRow--;
                        // 若被删旧行位于最后一个一次元件上方，同步下调一次元件末尾行号
                        if (lastPrimaryRowIndex > delRow)
                        {
                            lastPrimaryRowIndex--;
                        }
                    }
                    // 标记本工作表行结构已变更，需刷新定义名称与缓存
                    hasRowStructureChanged = true;
                    result.Details.Add($"[{sheetName}] 箱柜 [{k}] 已清理 {existingGroupRowIndices.Count} 条旧二次元件组记录，准备写入最新匹配结果。");
                }

                // 若未命中任何新规则则计入已处理箱柜并继续下一台
                if (matchedList.Count == 0)
                {
                    result.Details.Add($"[{sheetName}] 箱柜 [{k}] 未匹配到任何二次元件组规则。");
                    result.ProcessedCabinets++;
                    continue;
                }

                // 3. 规则 6: 元件组放在元器件最下方，优先复用现有空行，仅空行不足时按差额插行
                int lastUsedRow = lastPrimaryRowIndex > 0 ? lastPrimaryRowIndex : (compStartRow - 1);
                int availableEmptyRows = Math.Max(0, compEndRow - lastUsedRow);
                int reqCount = matchedList.Count;

                if (reqCount > availableEmptyRows)
                {
                    int rowsToInsert = reqCount - availableEmptyRows;
                    dynamic insertRange = sheet.Range[$"A{subsumRow}:A{subsumRow + rowsToInsert - 1}"];
                    // 执行下移插行 (-4121: xlShiftDown)
                    insertRange.EntireRow.Insert(-4121); // --硬编码: xlShiftDown--
                    subsumRow += rowsToInsert;
                    compEndRow = subsumRow - 1;
                    // 标记本工作表行结构已变更
                    hasRowStructureChanged = true;
                }

                // 4. 规则 7: 二维数组矩阵一次性批量写入二次元件组
                int currentWriteRow = lastUsedRow + 1;
                string handleA = "";
                string handleB = "";
                try { handleA = sheet.Cells[detRow, 30].Value?.ToString() ?? ""; } catch { }
                try { handleB = sheet.Cells[detRow, 31].Value?.ToString() ?? ""; } catch { }

                int batchWriteCols = colEnd - colStart + 1;
                object[,] batchValues = new object[reqCount, batchWriteCols];
                object[,] formulaA = new object[reqCount, 1];

                // 在内存中组装序号公式向量与数值二维矩阵
                for (int mIdx = 0; mIdx < reqCount; mIdx++)
                {
                    var match = matchedList[mIdx];
                    formulaA[mIdx, 0] = $"=ROW()-ROW(A${detRow + 1})"; // --硬编码: 动态序号公式表达式--
                    batchValues[mIdx, map.CategoryCol - colStart] = config.DefaultCategoryText;
                    batchValues[mIdx, map.NormsCol - colStart] = match.TargetGroup;
                    batchValues[mIdx, map.UnitCol - colStart] = config.DefaultUnitText;
                    batchValues[mIdx, map.QuantityCol - colStart] = match.Quantity;
                    if (!string.IsNullOrEmpty(handleA)) batchValues[mIdx, 30 - colStart] = handleA;
                    if (!string.IsNullOrEmpty(handleB)) batchValues[mIdx, 31 - colStart] = handleB;

                    result.InsertedGroupsCount++;
                    result.Details.Add($"[{sheetName}] 箱柜 [{k}] 成功在行 {currentWriteRow + mIdx} 写入二次元件组: [{match.TargetGroup}]，套数: {match.Quantity} 套");
                }

                // 一次性写入 A 列序号公式与 B~AE 列数据矩阵
                dynamic aRange = sheet.Range[sheet.Cells[currentWriteRow, 1], sheet.Cells[currentWriteRow + reqCount - 1, 1]];
                aRange.Formula = formulaA;
                dynamic dataRange = sheet.Range[sheet.Cells[currentWriteRow, colStart], sheet.Cells[currentWriteRow + reqCount - 1, colEnd]];
                dataRange.Value2 = batchValues;

                // 仅针对本次新写入的二次元件行补充 G/H/J/K/L/N 标准联动公式（不再重刷整柜与小计公式）
                int endWriteRow = currentWriteRow + reqCount - 1;
                object[,] formulaGH = new object[reqCount, 2];
                // 成本单价、成本总价与报出系数公式矩阵
                object[,] formulaJKL = new object[reqCount, 3];
                object[,] formulaN = new object[reqCount, 1];
                for (int mIdx = 0; mIdx < reqCount; mIdx++)
                {
                    // 当前新增行的实际物理行号
                    int curRow = currentWriteRow + mIdx;
                    formulaGH[mIdx, 0] = $"=IF(AND(B{curRow}=\"\",C{curRow}=\"\"),\"\",ROUND(M{curRow}*L{curRow}*N{curRow},2))";
                    formulaGH[mIdx, 1] = $"=IF(AND(B{curRow}=\"\",C{curRow}=\"\"),\"\",ROUND(F{curRow}*G{curRow},2))";
                    // 成本单价、成本总价及默认报出系数 1
                    formulaJKL[mIdx, 0] = $"=IF(AND(B{curRow}=\"\",C{curRow}=\"\"),\"\",ROUND(M{curRow}*N{curRow},2))";
                    formulaJKL[mIdx, 1] = $"=IF(AND(B{curRow}=\"\",C{curRow}=\"\"),\"\",ROUND(J{curRow}*F{curRow},2))";
                    formulaJKL[mIdx, 2] = $"=IF(AND(B{curRow}=\"\",C{curRow}=\"\"),\"\",1)";
                    // 默认采购折扣系数 1
                    formulaN[mIdx, 0] = $"=IF(AND(B{curRow}=\"\",C{curRow}=\"\"),\"\",1)";
                }
                // 批量写回新增行的价格与系数联动公式
                sheet.Range[$"G{currentWriteRow}:H{endWriteRow}"].Formula = formulaGH;
                sheet.Range[$"J{currentWriteRow}:L{endWriteRow}"].Formula = formulaJKL;
                sheet.Range[$"N{currentWriteRow}:N{endWriteRow}"].Formula = formulaN;

                result.ProcessedCabinets++;
            }

            // 5. 仅当本表实际产生过物理删行或插行时，刷新本表定义名称并失效缓存
            if (hasRowStructureChanged)
            {
                progressCallback?.Invoke(Math.Min(98, progressStart + progressSpan), $"[{sheetName}] 正在校准定义名称与公式自愈...");
                Tool.FixAndFillCabinetNamesForSheet(sheet);
                Tool.InvalidateSheetCabinetsCache(sheetName);
            }

            // 记录已成功处理的分类工作表计数
            result.ProcessedSheets++;
            return true;
        }

        /// <summary>
        /// 将 COM 读取的二维数组对象转换为标准 object[,]
        /// </summary>
        private static object[,] ConvertTo2DArray(object? value, int expectedRows, int expectedCols)
        {
            if (value is object[,] arr2D)
            {
                return arr2D;
            }

            object[,] result = new object[expectedRows + 1, expectedCols + 1];
            if (value != null && expectedRows >= 1 && expectedCols >= 1)
            {
                result[1, 1] = value;
            }
            return result;
        }
    }
}
