using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 业务服务分部类：成套设备装配【人工清单】自动导出与分类表选择
    /// </summary>
    public static partial class ExcelServices
    {
        // 声明人工清单分类选择向导窗口静态单例引用
        private static Forms.LaborListForm? _laborListForm;

        /// <summary>
        /// 扫描当前活动工作簿，获取所有有效分类明细表及箱柜统计，同时检测是否已存在人工清单工作表
        /// 供前端向导界面多选框展示、或单表极简一键直达使用
        /// </summary>
        /// <returns>人工清单初始化数据模型</returns>
        public static LaborListInitDataDto GetLaborListInitData()
        {
            // 初始化返回的初始化数据 DTO
            var initData = new LaborListInitDataDto();

            try
            {
                // 获取 Excel 宿主应用程序实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return initData;

                // 获取活动算价工作簿
                dynamic? activeWb = app.ActiveWorkbook;
                if (activeWb == null) return initData;

                // 提取工程项目名称 (默认取工作簿文件名)
                string projectName = Path.GetFileNameWithoutExtension(Convert.ToString(activeWb.Name) ?? "");

                // 遍历检测【人工清单】及读取【项目信息】工程名称
                foreach (dynamic sheet in activeWb.Worksheets)
                {
                    // 获取工作表名称并清洗两端空白
                    string sName = Convert.ToString(sheet.Name)?.Trim() ?? string.Empty;

                    // 检查是否已包含【人工清单】工作表 --硬编码: 系统工作表名称--
                    if (string.Equals(sName, "人工清单", StringComparison.OrdinalIgnoreCase))
                    {
                        initData.HasExistingLaborList = true;
                        continue;
                    }

                    // 尝试从【项目信息】工作表 B5 单元格提取工程项目名称 --硬编码: B5 项目名称单元格--
                    if (string.Equals(sName, "项目信息", StringComparison.OrdinalIgnoreCase))
                    {
                        try
                        {
                            string pName = Convert.ToString(sheet.Range["B5"].Value2)?.Trim() ?? "";
                            if (!string.IsNullOrWhiteSpace(pName)) projectName = pName;
                        }
                        catch { }
                    }
                }

                // 统一调用汇总展示分类明细方法，仅纳入包含有效箱柜的分类表
                var summaryCategories = GetCategorySheetsWithCabinetCount();
                foreach (var cat in summaryCategories)
                {
                    if (cat.CabinetCount <= 0) continue;

                    // 添加至人工清单可选分类列表中
                    initData.Categories.Add(new LaborListCategoryDto
                    {
                        SheetName = cat.SheetName,
                        CabinetCount = cat.CabinetCount,
                        IsSelected = cat.IsSelected
                    });
                }

                // 回填提取到的项目名称
                initData.ProjectName = projectName;
            }
            catch (Exception ex)
            {
                // 异常日志捕获记录
                LogHelper.WriteLog($"[人工清单] 初始化数据获取异常: {ex.Message}");
            }

            return initData;
        }

        /// <summary>
        /// 功能区 Ribbon 入口：根据分类表数量智能分流处理
        /// 若仅有 1 个分类表，则一键极简直达；若有多个分类表，则弹出选择向导
        /// </summary>
        public static void ShowLaborListDialogOrExport()
        {
            try
            {
                // 获取当前工作簿的分类表初始化数据
                var initData = GetLaborListInitData();

                // 校验是否存在有效分类表
                if (initData.Categories.Count == 0)
                {
                    MessageBox.Show("当前工作簿未检测到任何包含箱柜的有效分类工作表！\n请先新建分类并添加箱柜后再导出人工清单。",
                        "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                // 场景 1: 若当前仅有 1 个分类表
                if (initData.Categories.Count == 1)
                {
                    // 若已存在人工清单，采用弹窗防误触提醒确认
                    if (initData.HasExistingLaborList)
                    {
                        var confirmResult = MessageBox.Show(
                            "当前工作簿已存在【人工清单】工作表！\n重新生成将覆盖并重置该表，是否继续执行？",
                            "覆盖确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

                        if (confirmResult != DialogResult.Yes) return;
                    }

                    // 单表场景下，直接取该分类表名称一键秒级导出
                    var selectedSheets = new List<string> { initData.Categories[0].SheetName };
                    var exportResult = ExportLaborListToCurrentWorkbook(selectedSheets);

                    if (exportResult.Success)
                    {
                        MessageBox.Show($"成套设备【人工清单】导出成功！\n共计生成 {exportResult.CabinetCount} 台箱柜，工费合计 {exportResult.TotalAmount:N0} 元。",
                            "导出成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show($"导出人工清单失败: {exportResult.Message}",
                            "导出失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                    return;
                }

                // 场景 2: 若包含多个分类表，弹出优雅的 WebView2 + Vue 3 选择向导窗口
                ShowModelessForm(ref _laborListForm, () => new Forms.LaborListForm());
            }
            catch (Exception ex)
            {
                // 顶层异常捕获与提示
                MessageBox.Show($"弹出人工清单功能失败: {ex.Message}", "错误提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 核心导出服务：基于选中的一个或多个分类表，生成全新的【人工清单】标准工作表
        /// 纯静默执行，零 Win32 阻塞弹窗，避免 WebView2 IPC 假死
        /// </summary>
        /// <param name="selectedCategorySheets">选中的分类工作表名称列表</param>
        /// <returns>导出执行结果模型</returns>
        public static LaborListExportResult ExportLaborListToCurrentWorkbook(List<string> selectedCategorySheets)
        {
            // 初始化返回的执行结果模型
            var result = new LaborListExportResult();

            // 前置入参安全防御校验
            if (selectedCategorySheets == null || selectedCategorySheets.Count == 0)
            {
                result.Message = "未选择任何需要导出人工清单的分类工作表！";
                return result;
            }

            try
            {
                // 1. 获取 Excel 宿主应用程序实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null)
                {
                    result.Message = "无法获取当前 Excel 宿主应用程序实例！";
                    return result;
                }

                // 2. 获取当前活动算价工作簿
                dynamic? activeWb = app.ActiveWorkbook;
                if (activeWb == null)
                {
                    result.Message = "当前未打开任何活动的 Excel 算价工作簿！";
                    return result;
                }

                // 3. 提取项目名称与公司名称 (优先从【项目信息】表提取)
                string projectName = Path.GetFileNameWithoutExtension(Convert.ToString(activeWb.Name) ?? "");
                // 声明公司名称变量 --硬编码: 默认公司名称为空--
                string companyName = string.Empty;
                foreach (dynamic ws in activeWb.Worksheets)
                {
                    // 比对工作表名称是否为【项目信息】
                    if (string.Equals(Convert.ToString(ws.Name)?.Trim(), "项目信息", StringComparison.OrdinalIgnoreCase))
                    {
                        try
                        {
                            // 规则 7: 一次性读取 A1:C30 区域至内存二维数组
                            dynamic infoRange = ws.Range["A1:C30"];
                            object[,] infoMatrix = (object[,])infoRange.Value2;

                            // 提取项目名称 (优先 Cell B5)
                            string pName = Convert.ToString(infoMatrix[5, 2])?.Trim() ?? "";
                            if (!string.IsNullOrWhiteSpace(pName)) projectName = pName;

                            // 提取公司名称 (优先 Cell B22 供货单位，次选 Cell B1 公司名称)
                            string comp = Convert.ToString(infoMatrix[22, 2])?.Trim() ?? "";
                            if (string.IsNullOrWhiteSpace(comp)) comp = Convert.ToString(infoMatrix[1, 2])?.Trim() ?? "";
                            companyName = comp;
                        }
                        catch (Exception exInfo)
                        {
                            // 记录提取项目信息微小异常但继续流程
                            LogHelper.WriteLog($"[人工清单] 读取项目信息容错: {exInfo.Message}");
                        }
                        break;
                    }
                }

                // 4. 遍历选中的分类表，提取所有箱柜及计费区人工费信息
                var laborItems = new List<LaborListItem>();
                int globalIndex = 0;

                foreach (string sheetName in selectedCategorySheets)
                {
                    // 定位分类工作表实例
                    dynamic? sheet = null;
                    foreach (dynamic ws in activeWb.Worksheets)
                    {
                        if (string.Equals(Convert.ToString(ws.Name)?.Trim(), sheetName, StringComparison.OrdinalIgnoreCase))
                        {
                            sheet = ws;
                            break;
                        }
                    }

                    if (sheet == null) continue;

                    // 规则 8: 操作前保证拓扑健康
                    Tool.FixAndFillCabinetNamesForSheet(sheet);

                    // 提取该分类表下全部有效箱柜锚点 (规则 6)
                    var validCabinets = Tool.GetSheetValidCabinets(sheet, activeWb);
                    if (validCabinets == null || validCabinets.Count == 0) continue;

                    // 遍历各箱柜锚点
                    foreach (var kvp in validCabinets)
                    {
                        var anchor = kvp.Value;
                        if (anchor == null) continue;
                        globalIndex++;

                        // 安全提取箱柜 4 个关键定义名称锚点的物理行号
                        int sumRow = anchor.Sum != null ? Convert.ToInt32(anchor.Sum.Row) : 0;
                        int detRow = anchor.Det != null ? Convert.ToInt32(anchor.Det.Row) : 0;
                        int subsumRow = anchor.Subsum != null ? Convert.ToInt32(anchor.Subsum.Row) : 0;
                        int tolsumRow = anchor.Tolsum != null ? Convert.ToInt32(anchor.Tolsum.Row) : 0;

                        // 准备箱柜项属性
                        string cabName = "配电箱"; // 默认箱柜名称 --硬编码: 默认箱柜名称--
                        string cabModel = string.Empty; // 柜号/型号
                        decimal cabQty = 1; // 箱柜数量
                        bool skipLaborCab = false;

                        // 优先从汇总行 (Cab_Sum_k) 提取基础信息
                        if (sumRow > 0)
                        {
                            try
                            {
                                // 一次性读取汇总行 A:F 列
                                dynamic sumRange = sheet.Range[$"A{sumRow}:F{sumRow}"];
                                object[,] sumMatrix = (object[,])sumRange.Value2;

                                // B 列为柜号
                                string bVal = Convert.ToString(sumMatrix[1, 2])?.Trim() ?? "";
                                // C 列为箱柜名称
                                string cVal = Convert.ToString(sumMatrix[1, 3])?.Trim() ?? "";
                                // D 列为箱柜型号
                                string dVal = Convert.ToString(sumMatrix[1, 4])?.Trim() ?? "";
                                // F 列为数量
                                object fObj = sumMatrix[1, 6];

                                if (!string.IsNullOrWhiteSpace(cVal)) cabName = cVal;

                                // 柜号与型号拼接，优先保证柜号完整
                                if (!string.IsNullOrWhiteSpace(bVal) && !string.IsNullOrWhiteSpace(dVal))
                                {
                                    cabModel = $"{bVal} {dVal}".Trim();
                                }
                                else if (!string.IsNullOrWhiteSpace(bVal))
                                {
                                    cabModel = bVal;
                                }
                                else if (!string.IsNullOrWhiteSpace(dVal))
                                {
                                    cabModel = dVal;
                                }

                                // 解析汇总行箱柜数量 (核心修复：未填、null、空白或<=0均标记跳过)
                                if (fObj != null && decimal.TryParse(fObj.ToString()?.Trim(), out decimal parsedQty) && parsedQty > 0)
                                {
                                    // 赋值有效箱柜台数
                                    cabQty = parsedQty;
                                }
                                else
                                {
                                    // 数量为空、null或<=0均跳过不纳入人工清单
                                    skipLaborCab = true;
                                }
                            }
                            catch (Exception exSum)
                            {
                                LogHelper.WriteLog($"[人工清单] 提取箱柜 {kvp.Key} 汇总行容错: {exSum.Message}");
                            }
                        }

                        // 若该箱柜数量明确为 0 则直接跳过不生成人工工费项
                        if (skipLaborCab) continue;

                        // 若汇总行未能提取到完整信息，从明细表信息行 (Cab_Det_k) 补充
                        if (detRow > 0 && string.IsNullOrWhiteSpace(cabModel))
                        {
                            try
                            {
                                // 读取明细表信息行 A:G 列
                                dynamic detRange = sheet.Range[$"A{detRow}:G{detRow}"];
                                object[,] detMatrix = (object[,])detRange.Value2;

                                string bVal = Convert.ToString(detMatrix[1, 2])?.Trim() ?? "";
                                if (!string.IsNullOrWhiteSpace(bVal)) cabModel = bVal;
                            }
                            catch { }
                        }

                        // 5. 从明细表底部的计费区域提取【人工费】金额
                        // 计费区域范围: subsumRow + 1 到 tolsumRow - 1 (规则 6)
                        decimal totalLaborAmount = 0;
                        int feeStartRow = subsumRow + 1;
                        int feeEndRow = tolsumRow - 1;

                        if (feeEndRow >= feeStartRow && feeStartRow > 0)
                        {
                            try
                            {
                                // 一次性读取计费区域 B 列至 K 列 (规则 7 批量读入内存)
                                dynamic feeRange = sheet.Range[$"B{feeStartRow}:K{feeEndRow}"];
                                object[,] feeMatrix = (object[,])feeRange.Value2;
                                int feeRowCount = feeMatrix.GetLength(0);

                                for (int r = 1; r <= feeRowCount; r++)
                                {
                                    // 第 1 列对应 B 列 (费用项名称)
                                    string feeItemName = Convert.ToString(feeMatrix[r, 1])?.Trim() ?? "";

                                    // 模糊匹配包含“人工”两个字的行 (例如: 人工费、配线人工、成套制作人工)
                                    if (feeItemName.Contains("人工"))
                                    {
                                        // 依次探测 H 列(第 7 列), G 列(第 6 列), K 列(第 10 列)
                                        decimal foundVal = 0;
                                        int[] candidateCols = new int[] { 7, 6, 10 }; // 对应 H, G, K 列 --硬编码: 费用候选金额列--

                                        foreach (int colIdx in candidateCols)
                                        {
                                            object valObj = feeMatrix[r, colIdx];
                                            if (valObj != null && decimal.TryParse(valObj.ToString(), out decimal parsedVal) && parsedVal > 0)
                                            {
                                                foundVal = parsedVal;
                                                break;
                                            }
                                        }

                                        // 若找到有效人工费数值，记录并跳出
                                        if (foundVal > 0)
                                        {
                                            totalLaborAmount = foundVal;
                                            break;
                                        }
                                    }
                                }
                            }
                            catch (Exception exFee)
                            {
                                LogHelper.WriteLog($"[人工清单] 提取箱柜 {kvp.Key} 计费区人工费容错: {exFee.Message}");
                            }
                        }

                        // 6. 计算单台人工单价 (核心修复：成套分类明细计费区本身就是单台人工费，不除以箱柜数量)
                        decimal unitLaborPrice = 0;
                        // 若提取到有效人工费，直接取原值 (四舍五入对齐整元)
                        if (totalLaborAmount > 0)
                        {
                            // 严格保留单台单价原值，不除以 cabQty 数量
                            unitLaborPrice = Math.Round(totalLaborAmount, 0);
                        }

                        // 组装箱柜人工清单项
                        laborItems.Add(new LaborListItem
                        {
                            Index = globalIndex,
                            Name = cabName,
                            Model = cabModel,
                            Quantity = cabQty,
                            Unit = "台",
                            UnitPrice = unitLaborPrice,
                            TotalPrice = unitLaborPrice * cabQty,
                            SheetName = sheetName,
                            DetailStartRow = detRow > 0 ? detRow : (sumRow > 0 ? sumRow : 1),
                            DetailEndRow = tolsumRow > 0 ? tolsumRow : (subsumRow > 0 ? subsumRow : (detRow > 0 ? detRow : 1))
                        });
                    }
                }

                // 校验提取结果有效性
                if (laborItems.Count == 0)
                {
                    result.Message = "选中的分类表中未提取到任何有效的箱柜数据！";
                    return result;
                }

                // 7. 挂起屏幕刷新、事件与系统提示，杜绝事件交叉死锁
                app.ScreenUpdating = false;
                app.EnableEvents = false;
                app.DisplayAlerts = false;

                try
                {
                    // 8. 查找已有人工清单并安全删除旧表 (纯净克隆重置机制)
                    dynamic? laborSheet = null;
                    foreach (dynamic ws in activeWb.Worksheets)
                    {
                        if (string.Equals(Convert.ToString(ws.Name)?.Trim(), "人工清单", StringComparison.OrdinalIgnoreCase))
                        {
                            laborSheet = ws;
                            break;
                        }
                    }

                    if (laborSheet != null)
                    {
                        try
                        {
                            laborSheet.Delete();
                            laborSheet = null;
                        }
                        catch (Exception exDel)
                        {
                            LogHelper.WriteLog($"[人工清单] 移除旧人工清单工作表容错: {exDel.Message}");
                        }
                    }

                    // 9. 打开标准母版克隆纯净的标准【人工清单】工作表
                    string templatePath = Controllers.ProjectController.EnsureCabinetTemplate(app);
                    if (!File.Exists(templatePath))
                    {
                        result.Message = $"未找到标准母版文件: {templatePath}";
                        return result;
                    }

                    dynamic templateWb = app.Workbooks.Open(templatePath, ReadOnly: true);
                    try
                    {
                        dynamic? tplSheet = null;
                        foreach (dynamic sh in templateWb.Worksheets)
                        {
                            if (string.Equals(Convert.ToString(sh.Name)?.Trim(), "人工清单", StringComparison.OrdinalIgnoreCase))
                            {
                                tplSheet = sh;
                                break;
                            }
                        }

                        if (tplSheet == null)
                        {
                            result.Message = "母版 CabinetTemplate.xlsx 中未包含【人工清单】标准工作表！";
                            return result;
                        }

                        // 复制模板工作表至当前算价工作簿最末尾
                        tplSheet.Copy(After: activeWb.Sheets[activeWb.Sheets.Count]);
                        laborSheet = activeWb.Sheets[activeWb.Sheets.Count];
                        try { laborSheet.Name = "人工清单"; } catch { }
                    }
                    finally
                    {
                        // 启发式规则 12: 复制完成后立即关闭模板工作簿句柄
                        try { templateWb.Close(false); } catch { }
                    }

                    // 10. 自适应解析模板结构：自动识别数据模板行、有效列宽与底部合计行 (去硬编码)
                    int startRow = 7; // 兜底数据模板起始行
                    int maxCol = 8; // 兜底有效最大列宽
                    int defaultTemplateRows = 6; // 兜底预留行数
                    bool hasTotalRow = false;

                    try
                    {
                        int scanRows = 40;
                        int scanCols = 26;
                        try
                        {
                            dynamic used = laborSheet.UsedRange;
                            int usedLastRow = Convert.ToInt32(used.Row) + Convert.ToInt32(used.Rows.Count) - 1;
                            int usedLastCol = Convert.ToInt32(used.Column) + Convert.ToInt32(used.Columns.Count) - 1;
                            if (usedLastRow > scanRows) scanRows = Math.Min(usedLastRow, 80);
                            if (usedLastCol > scanCols) scanCols = Math.Min(usedLastCol, 40);
                        }
                        catch { }

                        object[,] scanMatrix = (object[,])laborSheet.Range[laborSheet.Cells[1, 1], laborSheet.Cells[scanRows, scanCols]].Formula;

                        // 10.1 定位数据模板行 (首个包含已知行级 [] 占位符的行)
                        for (int r = 1; r <= scanRows; r++)
                        {
                            bool rowMatched = false;
                            for (int c = 1; c <= scanCols; c++)
                            {
                                string cellText = Convert.ToString(scanMatrix[r, c])?.Trim() ?? "";
                                if (HasKnownLaborRowPlaceholder(cellText))
                                {
                                    startRow = r;
                                    rowMatched = true;
                                    break;
                                }
                            }
                            if (rowMatched) break;
                        }

                        // 10.2 定位数据模板行下方的底部合计行 (含 SUM 公式或“合计/总计”且非大写金额行)
                        int detectedTotalRow = -1;
                        for (int r = startRow + 1; r <= scanRows; r++)
                        {
                            for (int c = 1; c <= scanCols; c++)
                            {
                                string cellText = Convert.ToString(scanMatrix[r, c])?.Trim() ?? "";
                                if (string.IsNullOrEmpty(cellText)) continue;

                                bool isSumFormula = cellText.StartsWith("=") && cellText.IndexOf("SUM(", StringComparison.OrdinalIgnoreCase) >= 0;
                                bool isTotalLabel = !cellText.StartsWith("=")
                                    && (cellText.Contains("合计") || cellText.Contains("总计"))
                                    && cellText.IndexOf("RMB", StringComparison.OrdinalIgnoreCase) < 0
                                    && !cellText.Contains("大写");

                                if (isSumFormula || isTotalLabel)
                                {
                                    detectedTotalRow = r;
                                    break;
                                }
                            }
                            if (detectedTotalRow > 0) break;
                        }

                        if (detectedTotalRow > startRow)
                        {
                            hasTotalRow = true;
                            defaultTemplateRows = detectedTotalRow - startRow;
                        }

                        // 10.3 探测有效最大列宽 (覆盖表头行、数据模板行与合计行，自动适配 A~I 及任意扩展列)
                        int headerCheckStart = Math.Max(1, startRow - 1);
                        int colCheckEndRow = hasTotalRow ? detectedTotalRow : startRow;
                        int detectedMaxCol = 0;
                        for (int r = headerCheckStart; r <= colCheckEndRow; r++)
                        {
                            for (int c = scanCols; c >= 1; c--)
                            {
                                string cellText = Convert.ToString(scanMatrix[r, c])?.Trim() ?? "";
                                if (!string.IsNullOrEmpty(cellText))
                                {
                                    if (c > detectedMaxCol) detectedMaxCol = c;
                                    break;
                                }
                            }
                        }
                        if (detectedMaxCol > 0) maxCol = detectedMaxCol;
                    }
                    catch (Exception exMap)
                    {
                        LogHelper.WriteLog($"[人工清单] 模板结构自适应解析容错: {exMap.Message}");
                    }

                    // 11. 替换表头全局占位符 ([公司名称]/[[公司名称]]、[项目名称]/[[项目名称]])，无 [] 保持原内容不动
                    if (startRow > 1)
                    {
                        ReplaceLaborGlobalPlaceholders(laborSheet, 1, startRow - 1, maxCol, companyName, projectName);
                    }

                    // 12. 自适应排版扩展 (当数据行数超出模板预留行时，在合计行上方插入差额行)
                    int itemCount = laborItems.Count;
                    double templateRowHeight = 0;
                    try { templateRowHeight = Convert.ToDouble(laborSheet.Rows[startRow].RowHeight); } catch { }

                    if (itemCount > defaultTemplateRows)
                    {
                        int needInsert = itemCount - defaultTemplateRows;
                        int insertStartRow = startRow + defaultTemplateRows;
                        int insertEndRow = insertStartRow + needInsert - 1;

                        // 整块向下推挤插入空行 (xlShiftDown = -4121)
                        dynamic insertRows = laborSheet.Rows[$"{insertStartRow}:{insertEndRow}"];
                        insertRows.Insert(-4121);

                        // 复制数据模板行单元格格式 (xlPasteFormats = -4122)
                        laborSheet.Rows[startRow].Copy();
                        dynamic formatTarget = laborSheet.Rows[$"{insertStartRow}:{insertEndRow}"];
                        formatTarget.PasteSpecial(-4122);
                        if (templateRowHeight > 0)
                        {
                            try { formatTarget.RowHeight = templateRowHeight; } catch { }
                        }
                        app.CutCopyMode = 0;
                    }

                    // 计算数据实际末行与合计行行号
                    int endDataRow = startRow + Math.Max(itemCount, defaultTemplateRows) - 1;
                    int actualItemEndRow = startRow + itemCount - 1;
                    int finalTotalRow = endDataRow + 1;

                    // 13. 模板行向下延展 (保留所有非 [] 静态值、公式自动随行号递增与原样式)，仅替换含已知 [] 占位符的列
                    object[,] templateRowFormulas = (object[,])laborSheet.Range[
                        laborSheet.Cells[startRow, 1],
                        laborSheet.Cells[startRow, maxCol]].Formula;

                    if (itemCount > 1)
                    {
                        dynamic srcTemplateRow = laborSheet.Range[
                            laborSheet.Cells[startRow, 1],
                            laborSheet.Cells[startRow, maxCol]];
                        dynamic dstDataRows = laborSheet.Range[
                            laborSheet.Cells[startRow + 1, 1],
                            laborSheet.Cells[actualItemEndRow, maxCol]];
                        srcTemplateRow.Copy(dstDataRows);
                        app.CutCopyMode = 0;

                        if (templateRowHeight > 0)
                        {
                            try
                            {
                                laborSheet.Rows[$"{startRow + 1}:{actualItemEndRow}"].RowHeight = templateRowHeight;
                            }
                            catch { }
                        }
                    }

                    // 逐列检查模板行：仅对含已知 [] 占位符且非公式的列批量写入替换值；不含 [] 或未知 [xxx] 保持原内容不动
                    for (int col = 1; col <= maxCol; col++)
                    {
                        string rawTemplate = Convert.ToString(templateRowFormulas[1, col]) ?? "";
                        if (!HasKnownLaborRowPlaceholder(rawTemplate)) continue;

                        string trimmed = rawTemplate.Trim();
                        bool isPureIndex = IsPurePlaceholder(trimmed, "箱柜序号", "序号");
                        bool isPureQuantity = IsPurePlaceholder(trimmed, "数量");
                        bool isPureUnitPrice = IsPurePlaceholder(trimmed, "人工费", "单价");

                        object[,] colMatrix = new object[itemCount, 1];
                        for (int i = 0; i < itemCount; i++)
                        {
                            var it = laborItems[i];
                            if (isPureIndex)
                            {
                                string escapedSheet = (it.SheetName ?? "").Replace("'", "''");
                                colMatrix[i, 0] = $"=HYPERLINK(\"#'{escapedSheet}'!A{it.DetailStartRow}:H{it.DetailEndRow}\", {it.Index})";
                            }
                            else if (isPureQuantity)
                            {
                                colMatrix[i, 0] = it.Quantity;
                            }
                            else if (isPureUnitPrice)
                            {
                                colMatrix[i, 0] = it.UnitPrice;
                            }
                            else
                            {
                                colMatrix[i, 0] = ReplaceKnownLaborRowPlaceholders(rawTemplate, it);
                            }
                        }

                        dynamic targetColRange = laborSheet.Range[
                            laborSheet.Cells[startRow, col],
                            laborSheet.Cells[actualItemEndRow, col]];
                        if (isPureIndex)
                        {
                            targetColRange.Formula = colMatrix;
                        }
                        else
                        {
                            targetColRange.Value2 = colMatrix;
                        }
                    }

                    // 若实际数据小于预留行数，清空多余预留行的内容 (避免残留静态文本或 #VALUE!)，保留边框与格式
                    if (itemCount < defaultTemplateRows)
                    {
                        int cleanStartRow = actualItemEndRow + 1;
                        dynamic cleanRange = laborSheet.Range[
                            laborSheet.Cells[cleanStartRow, 1],
                            laborSheet.Cells[endDataRow, maxCol]];
                        cleanRange.ClearContents();
                    }

                    // 14. 保护底部合计行与表尾公式：不硬编码覆盖，仅动态修正合计行已有 SUM(...) 公式的结束行号
                    if (hasTotalRow)
                    {
                        try
                        {
                            object[,] totalFormulas = (object[,])laborSheet.Range[
                                laborSheet.Cells[finalTotalRow, 1],
                                laborSheet.Cells[finalTotalRow, maxCol]].Formula;

                            for (int c = 1; c <= maxCol; c++)
                            {
                                string f = Convert.ToString(totalFormulas[1, c]) ?? "";
                                if (!f.StartsWith("=") || f.IndexOf("SUM(", StringComparison.OrdinalIgnoreCase) < 0) continue;

                                string updated = AdjustSumFormulaEndRow(f, startRow, endDataRow);
                                if (!string.Equals(updated, f, StringComparison.Ordinal))
                                {
                                    laborSheet.Cells[finalTotalRow, c].Formula = updated;
                                }
                            }
                        }
                        catch (Exception exFormula)
                        {
                            LogHelper.WriteLog($"[人工清单] 合计公式自适应修正容错: {exFormula.Message}");
                        }
                    }

                    // 15. 同步检查表尾区域的全局占位符 (如 [公司名称]/[项目名称])，无 [] 保持原内容不动
                    ReplaceLaborGlobalPlaceholders(laborSheet, finalTotalRow, finalTotalRow + 10, maxCol, companyName, projectName);

                    // 16. 平滑聚焦与激活人工清单工作表
                    try
                    {
                        laborSheet.Activate();
                        laborSheet.Range["A1"].Select();
                    }
                    catch { }

                    // 回填执行成功结果
                    result.Success = true;
                    result.CabinetCount = itemCount;
                    result.TotalAmount = laborItems.Sum(x => x.TotalPrice);
                    result.Message = "成套设备【人工清单】已成功生成并完成排版！";
                }
                finally
                {
                    // 恢复 Excel 屏幕更新与事件监听
                    app.CutCopyMode = 0;
                    app.ScreenUpdating = true;
                    app.EnableEvents = true;
                    app.DisplayAlerts = true;
                }
            }
            catch (Exception exGlobal)
            {
                // 全局未捕获异常记录
                result.Success = false;
                result.Message = $"生成人工清单过程发生异常: {exGlobal.Message}";
                LogHelper.WriteLog($"[人工清单] 严重异常: {exGlobal}");
            }

            return result;
        }

        /// <summary>
        /// 判断模板单元格文本是否包含已知的人工清单行级 [] 占位符 (跳过以 '=' 开头的公式)
        /// </summary>
        private static bool HasKnownLaborRowPlaceholder(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            string t = text!.Trim();
            if (t.StartsWith("=") || !t.Contains("[")) return false;

            string[] knownTokens = new[]
            {
                "[箱柜序号]", "[序号]",
                "[箱柜名称]", "[名称]",
                "[柜号]", "[型号]",
                "[数量]",
                "[单位]",
                "[人工费]", "[单价]",
                "[备注]"
            };

            foreach (string token in knownTokens)
            {
                if (t.Contains(token)) return true;
            }
            return false;
        }

        /// <summary>
        /// 判断单元格是否仅包含指定的单个占位符 (兼容单括号 [...] 与双括号 [[...]])
        /// </summary>
        private static bool IsPurePlaceholder(string trimmedText, params string[] names)
        {
            foreach (string name in names)
            {
                if (string.Equals(trimmedText, $"[{name}]", StringComparison.Ordinal) ||
                    string.Equals(trimmedText, $"[[{name}]]", StringComparison.Ordinal))
                {
                    return true;
                }
            }
            return false;
        }

        /// <summary>
        /// 替换行级模板文本中所有已知 [] 占位符 (空值置空，未识别的 [xxx] 保持原样不动)
        /// </summary>
        private static string ReplaceKnownLaborRowPlaceholders(string templateText, LaborListItem item)
        {
            string result = templateText;
            result = ReplacePlaceholderToken(result, "箱柜序号", item.Index.ToString());
            result = ReplacePlaceholderToken(result, "序号", item.Index.ToString());
            result = ReplacePlaceholderToken(result, "箱柜名称", item.Name ?? "");
            result = ReplacePlaceholderToken(result, "名称", item.Name ?? "");
            result = ReplacePlaceholderToken(result, "柜号", item.Model ?? "");
            result = ReplacePlaceholderToken(result, "型号", item.Model ?? "");
            result = ReplacePlaceholderToken(result, "数量", item.Quantity.ToString());
            result = ReplacePlaceholderToken(result, "单位", item.Unit ?? "");
            result = ReplacePlaceholderToken(result, "人工费", item.UnitPrice.ToString());
            result = ReplacePlaceholderToken(result, "单价", item.UnitPrice.ToString());
            result = ReplacePlaceholderToken(result, "备注", item.Remark ?? "");
            return result;
        }

        /// <summary>
        /// 替换指定占位符 (优先替换双括号 [[name]]，再替换单括号 [name])
        /// </summary>
        private static string ReplacePlaceholderToken(string text, string placeholderName, string value)
        {
            string dbl = $"[[{placeholderName}]]";
            string sgl = $"[{placeholderName}]";
            if (text.Contains(dbl)) text = text.Replace(dbl, value);
            if (text.Contains(sgl)) text = text.Replace(sgl, value);
            return text;
        }

        /// <summary>
        /// 扫描指定区域并替换全局占位符 ([公司名称]/[项目名称])，空值置空，无 [] 或未知 [xxx] 保持原样不动
        /// 仅对发生变化的单个单元格写回，100% 兼容合并单元格与公式单元格
        /// </summary>
        private static void ReplaceLaborGlobalPlaceholders(dynamic sheet, int startR, int endR, int maxCol, string companyName, string projectName)
        {
            if (endR < startR || maxCol < 1) return;

            try
            {
                object[,] matrix = (object[,])sheet.Range[sheet.Cells[startR, 1], sheet.Cells[endR, maxCol]].Formula;
                int rowCount = endR - startR + 1;
                string safeCompany = companyName ?? "";
                string safeProject = projectName ?? "";

                for (int r = 1; r <= rowCount; r++)
                {
                    for (int c = 1; c <= maxCol; c++)
                    {
                        string cellText = Convert.ToString(matrix[r, c]) ?? "";
                        if (string.IsNullOrWhiteSpace(cellText) || cellText.StartsWith("=") || !cellText.Contains("["))
                        {
                            continue;
                        }

                        string updated = cellText;
                        updated = ReplacePlaceholderToken(updated, "公司名称", safeCompany);
                        updated = ReplacePlaceholderToken(updated, "项目名称", safeProject);

                        if (!string.Equals(updated, cellText, StringComparison.Ordinal))
                        {
                            sheet.Cells[startR + r - 1, c].Value2 = updated;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[人工清单] 替换全局占位符容错: {ex.Message}");
            }
        }

        /// <summary>
        /// 自适应修正合计行 SUM(...) 公式的结束行号，保留模板原有列与外层函数 (如 ROUND)
        /// </summary>
        private static string AdjustSumFormulaEndRow(string formula, int dataStartRow, int dataEndRow)
        {
            return Regex.Replace(
                formula,
                @"(?i)(SUM\(\s*\$?[A-Z]+\$?)(\d+)(\s*:\s*\$?[A-Z]+\$?)(\d+)(\s*\))",
                m =>
                {
                    if (int.TryParse(m.Groups[2].Value, out int r1) &&
                        int.TryParse(m.Groups[4].Value, out int r2) &&
                        r1 <= dataStartRow && r2 >= dataStartRow)
                    {
                        return $"{m.Groups[1].Value}{r1}{m.Groups[3].Value}{dataEndRow}{m.Groups[5].Value}";
                    }
                    return m.Value;
                });
        }
    }
}
