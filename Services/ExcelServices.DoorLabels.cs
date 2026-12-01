using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using ExcelAddInDemo.Models;
using ExcelAddInDemo.Services;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 业务服务分部类：成套设备【9x41标签】门板标签统计与打印排版导出
    /// </summary>
    public static partial class ExcelServices
    {
        // 门板标签模板与导出目标工作表名称 --硬编码: 目标工作表名称--
        private const string DoorLabelSheetName = "9x41标签";

        // 9x41 标签模板每行固定列数 (A~E 共 5 列) --硬编码: 标签模板列数--
        private const int DoorLabelGridCols = 5;

        // 分类明细表中二次回路绑定图号所在列索引 (AF 列 = 第 32 列) --硬编码: AF列索引--
        private const int DoorLabelBoundCodeCol = 32;

        // 声明门板标签分类选择向导窗口静态单例引用
        private static Forms.DoorLabelForm? _doorLabelForm;

        /// <summary>
        /// 扫描当前活动工作簿，获取有效分类明细表清单及是否已存在【9x41标签】工作表
        /// </summary>
        /// <returns>门板标签统计初始化数据模型</returns>
        public static DoorLabelInitDataDto GetDoorLabelInitData()
        {
            // 初始化返回数据传输模型
            var initData = new DoorLabelInitDataDto();

            try
            {
                // 获取 Excel 宿主应用程序实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return initData;

                // 获取当前活动的算价工作簿
                dynamic? activeWb = app.ActiveWorkbook;
                if (activeWb == null) return initData;

                // 默认使用工作簿文件名作为项目名称回退值
                string projectName = Path.GetFileNameWithoutExtension(Convert.ToString(activeWb.Name) ?? "");

                // 遍历当前工作簿下所有工作表
                foreach (dynamic sheet in activeWb.Worksheets)
                {
                    // 读取工作表名称并去除首尾空白
                    string sName = Convert.ToString(sheet.Name)?.Trim() ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(sName)) continue;

                    // 检测是否已存在【9x41标签】工作表
                    if (string.Equals(sName, DoorLabelSheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        initData.HasExistingLabelSheet = true;
                        continue;
                    }

                    // 若命中【项目信息】工作表，读取 B5 作为项目名称
                    if (string.Equals(sName, "项目信息", StringComparison.OrdinalIgnoreCase))
                    {
                        try
                        {
                            // 从 B5 读取工程项目名称
                            string pName = Convert.ToString(sheet.Range["B5"].Value2)?.Trim() ?? string.Empty;
                            if (!string.IsNullOrWhiteSpace(pName)) projectName = pName;
                        }
                        catch { }
                        continue;
                    }

                    // 排除系统保留与衍生报表工作表 --硬编码: 系统保留表名--
                    if (IsNonCategoryReportSheet(sName)) continue;

                    // 白名单守门校验是否为有效分类明细表
                    if (!Tool.IsProjectCategorySheet(sheet)) continue;

                    // 规则 8: 校验前确保箱柜定义名称拓扑健康
                    Tool.FixAndFillCabinetNamesForSheet(sheet);

                    // 统计当前分类表下汇总行数量 > 0 的有效箱柜台数
                    int validCabCount = CountValidCabinetsInSheet(sheet, activeWb);
                    if (validCabCount > 0)
                    {
                        // 加入前端可选分类列表
                        initData.Categories.Add(new DoorLabelCategoryDto
                        {
                            SheetName = sName,
                            CabinetCount = validCabCount,
                            IsSelected = true
                        });
                    }
                }

                // 填充解析到的工程项目名称
                initData.ProjectName = projectName;
            }
            catch (Exception ex)
            {
                // 记录初始化异常日志
                LogHelper.WriteLog($"[门板标签] 初始化数据获取异常: {ex.Message}");
            }

            return initData;
        }

        /// <summary>
        /// 功能区 Ribbon 入口：根据有效分类表数量智能分流（单表直出，多表弹出选择向导）
        /// </summary>
        public static void ShowDoorLabelDialogOrExport()
        {
            try
            {
                // 获取当前工作簿分类表初始化数据
                var initData = GetDoorLabelInitData();

                // 无有效分类表时直接提示并中止
                if (initData.Categories.Count == 0)
                {
                    MessageBox.Show("当前工作簿未检测到任何包含有效箱柜的分类明细表！\n请先完善分类及箱柜数量后再统计门板标签。",
                        "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                // 场景 1: 仅有 1 个有效分类表时一键直出
                if (initData.Categories.Count == 1)
                {
                    // 若工作簿已存在【9x41标签】，先弹框防误触确认覆盖
                    if (initData.HasExistingLabelSheet)
                    {
                        var confirm = MessageBox.Show(
                            $"当前工作簿已存在【{DoorLabelSheetName}】工作表！\n重新生成将覆盖并重置该表，是否继续执行？",
                            "覆盖确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

                        if (confirm != DialogResult.Yes) return;
                    }

                    // 执行单分类表门板标签统计导出
                    var selectedSheets = new List<string> { initData.Categories[0].SheetName };
                    var exportResult = ExportDoorLabelsToCurrentWorkbook(selectedSheets);

                    // 根据导出结果弹框反馈（含未匹配图号告警）
                    if (exportResult.Success)
                    {
                        MessageBox.Show(exportResult.Message, "导出成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show($"统计门板标签失败：{exportResult.Message}", "导出提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                    return;
                }

                // 场景 2: 存在多个有效分类表时弹出 WebView2 + Vue 3 分类选择向导
                ShowModelessForm(ref _doorLabelForm, () => new Forms.DoorLabelForm());
            }
            catch (Exception ex)
            {
                // 顶层异常提示
                MessageBox.Show($"打开门板标签统计功能失败: {ex.Message}", "错误提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 核心导出服务：统计所选分类明细中绑定元件组的门板标签，并在最后一页生成【9x41标签】工作表
        /// 全程静默执行（零 MessageBox 阻塞），采用二维数组批量读写
        /// </summary>
        /// <param name="selectedCategorySheets">用户选中的分类工作表名称集合</param>
        /// <returns>导出执行结果对象</returns>
        public static DoorLabelExportResult ExportDoorLabelsToCurrentWorkbook(List<string> selectedCategorySheets)
        {
            // 初始化导出结果对象
            var result = new DoorLabelExportResult();

            // 校验入参选中分类集合非空
            if (selectedCategorySheets == null || selectedCategorySheets.Count == 0)
            {
                result.Message = "未勾选任何需要统计门板标签的分类明细表！";
                return result;
            }

            try
            {
                // 1. 获取 Excel 宿主应用程序与当前活动工作簿
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null)
                {
                    result.Message = "无法连接至 Excel 宿主应用程序实例！";
                    return result;
                }

                dynamic? activeWb = app.ActiveWorkbook;
                if (activeWb == null)
                {
                    result.Message = "当前没有打开的活动 Excel 工作簿！";
                    return result;
                }

                // 2. 一次性加载本地 SQLite 二次回路方案库
                List<SecondarySchemeEntity> allSchemes = PersonalComponentDbService.GetAllSecondarySchemes()
                    ?? new List<SecondarySchemeEntity>();

                // 3. 按选中分类表逐一扫描箱柜与绑定元件组并聚合门板标签
                var labelMap = new Dictionary<string, DoorLabelSummaryItem>(StringComparer.OrdinalIgnoreCase);
                var unmatchedCodeSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                int orderSeq = 0;

                foreach (string rawSheetName in selectedCategorySheets)
                {
                    string sheetName = rawSheetName?.Trim() ?? string.Empty;
                    if (string.IsNullOrEmpty(sheetName)) continue;

                    // 查找目标分类工作表实例
                    dynamic? sheet = FindWorksheetByName(activeWb, sheetName);
                    if (sheet == null)
                    {
                        result.Message = $"未在当前工作簿中找到分类工作表【{sheetName}】！";
                        return result;
                    }

                    // 规则 8: 操作前先校验并自愈该分类表的箱柜定义名称
                    Tool.FixAndFillCabinetNamesForSheet(sheet);

                    // 读取分类表全部有效箱柜锚点 (显式转 object 阻断 dynamic 传播)
                    var validCabinets = Tool.GetSheetValidCabinets((object)sheet, (object)activeWb);
                    if (validCabinets == null || validCabinets.Count == 0) continue;

                    // 遍历各个箱柜聚合门板标签
                    foreach (var kvp in validCabinets)
                    {
                        var anchor = kvp.Value;
                        if (anchor == null) continue;

                        // 读取箱柜汇总台数（台数 <= 0 或为空的箱柜直接跳过）
                        int cabinetQty = ReadCabinetSummaryQuantity(sheet, anchor);
                        if (cabinetQty <= 0) continue;

                        // 校验箱柜明细区锚点与行范围有效性
                        if (anchor.Det == null || anchor.Subsum == null) continue;
                        int compStartRow = Convert.ToInt32(anchor.Det.Row) + 2;
                        int compEndRow = Convert.ToInt32(anchor.Subsum.Row) - 1;
                        if (compStartRow > compEndRow) continue;

                        // 规则 7: 一次性将元器件明细区域 A~AF (1~32 列) 读入内存二维数组
                        int rowCount = compEndRow - compStartRow + 1;
                        dynamic compRange = sheet.Range[sheet.Cells[compStartRow, 1], sheet.Cells[compEndRow, DoorLabelBoundCodeCol]];
                        object[,] compMatrix = ConvertTo2DArray(compRange.Value2, rowCount, DoorLabelBoundCodeCol);

                        // 在内存中扫描该箱柜下的绑定元件组行
                        CollectCabinetDoorLabels(compMatrix, rowCount, cabinetQty, allSchemes, labelMap, unmatchedCodeSet, ref orderSeq);
                    }
                }

                // 保存未匹配图号告警清单
                result.UnmatchedCodes = unmatchedCodeSet.ToList();

                // 若未提取到任何有效门板标签，返回明确提示信息
                if (labelMap.Count == 0)
                {
                    result.Message = unmatchedCodeSet.Count > 0
                        ? $"未统计到任何门板标签！以下已绑定图号在本地方案库中未找到对应方案：{string.Join("、", unmatchedCodeSet)}"
                        : "所选分类明细中未统计到任何门板标签（请确认元件组已绑定第32列二次图号且方案已配置门板标签）。";
                    return result;
                }

                // 4. 按统计总数量降序、首次出现顺序升序排列标签，保证同类标签连续平铺
                var sortedItems = labelMap.Values
                    .OrderByDescending(x => x.Quantity)
                    .ThenBy(x => x.FirstOrder)
                    .ToList();

                // 计算标签总只数及 5 列网格总行数
                int totalLabels = sortedItems.Sum(x => x.Quantity);
                int gridRowCount = (totalLabels + DoorLabelGridCols - 1) / DoorLabelGridCols;

                // 5. 挂起 Excel 刷新、事件与警告后克隆模板并批量写出
                app.ScreenUpdating = false;
                app.EnableEvents = false;
                app.DisplayAlerts = false;

                try
                {
                    // 移除当前工作簿中已存在的旧【9x41标签】工作表
                    dynamic? oldLabelSheet = FindWorksheetByName(activeWb, DoorLabelSheetName);
                    if (oldLabelSheet != null)
                    {
                        oldLabelSheet.Delete();
                    }

                    // 定位标准模板 CabinetTemplate.xlsx 并将【9x41标签】克隆到当前工作簿最后一页
                    string templatePath = Controllers.ProjectController.EnsureCabinetTemplate(app);
                    if (!File.Exists(templatePath))
                    {
                        result.Message = $"未找到标准模板文件: {templatePath}";
                        return result;
                    }

                    dynamic? targetSheet = CloneLabelTemplateToEnd(app, activeWb, templatePath, out string cloneError);
                    if (targetSheet == null)
                    {
                        result.Message = cloneError;
                        return result;
                    }

                    // 6. 写入 9x41 标签网格区域与下方汇总统计表，并锁定打印区域
                    WriteDoorLabelGridAndSummary(app, targetSheet, sortedItems, totalLabels, gridRowCount);

                    // 激活新生成的【9x41标签】工作表并聚焦 A1
                    try
                    {
                        targetSheet.Activate();
                        targetSheet.Range["A1"].Select();
                    }
                    catch { }

                    // 组装成功状态与摘要（若存在未匹配图号则在消息中附带告警）
                    result.Success = true;
                    result.LabelTypeCount = sortedItems.Count;
                    result.TotalLabelCount = totalLabels;
                    result.Message = $"门板标签统计完成！共 {sortedItems.Count} 种标签、合计 {totalLabels} 只，已生成至【{DoorLabelSheetName}】。";
                    if (unmatchedCodeSet.Count > 0)
                    {
                        result.Message += $"\n注意：以下已绑定图号在本地方案库中未找到方案，已跳过：{string.Join("、", unmatchedCodeSet)}";
                    }
                }
                finally
                {
                    // 严格恢复 Excel 屏幕刷新、事件监听与警告弹窗状态
                    app.ScreenUpdating = true;
                    app.EnableEvents = true;
                    app.DisplayAlerts = true;
                }
            }
            catch (Exception ex)
            {
                // 捕获全局异常并返回友好报错
                result.Success = false;
                result.Message = $"统计门板标签时发生异常：{ex.Message}";
                LogHelper.WriteLog($"[门板标签] 导出异常: {ex}");
            }

            return result;
        }

        /// <summary>
        /// 判定工作表名是否属于非分类表的系统保留/衍生报表
        /// </summary>
        private static bool IsNonCategoryReportSheet(string sheetName)
        {
            // 排除标准系统保留工作表及各类衍生清单表 --硬编码: 系统保留表名--
            return string.Equals(sheetName, "项目信息", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(sheetName, "采购清单", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(sheetName, "领料清单", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(sheetName, "人工清单", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(sheetName, "成品交接单", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(sheetName, "尺寸安装方式", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(sheetName, DoorLabelSheetName, StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(sheetName, "二次元器件汇总", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(sheetName, "材料分布表", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(sheetName, "元件汇总分布表", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(sheetName, "元件汇总表", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(sheetName, "屏柜汇总表", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(sheetName, "元器件数据管理", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// 在工作簿中按名称查找指定工作表对象
        /// </summary>
        private static dynamic? FindWorksheetByName(dynamic wb, string targetName)
        {
            // 遍历工作表集合执行忽略大小写匹配
            foreach (dynamic ws in wb.Worksheets)
            {
                string wsName = Convert.ToString(ws.Name)?.Trim() ?? string.Empty;
                if (string.Equals(wsName, targetName, StringComparison.OrdinalIgnoreCase))
                {
                    return ws;
                }
            }
            return null;
        }

        /// <summary>
        /// 统计指定分类表中汇总行 F 列台数 > 0 的有效箱柜数量
        /// </summary>
        private static int CountValidCabinetsInSheet(dynamic sheet, dynamic wb)
        {
            int count = 0;
            // 显式转 object 阻断 dynamic 类型传播
            var validCabinets = Tool.GetSheetValidCabinets((object)sheet, (object)wb);
            if (validCabinets == null || validCabinets.Count == 0) return 0;

            // 遍历箱柜锚点校验汇总行数量
            foreach (var kvp in validCabinets)
            {
                if (ReadCabinetSummaryQuantity(sheet, kvp.Value) > 0)
                {
                    count++;
                }
            }
            return count;
        }

        /// <summary>
        /// 从箱柜顶部汇总行 (Cab_Sum_k) 读取 F 列箱柜台数（备选 E 列）
        /// </summary>
        private static int ReadCabinetSummaryQuantity(dynamic sheet, CabinetAnchorModel anchor)
        {
            if (anchor.Sum == null) return 0;

            // 规则 7: 一次性读取汇总行 A~F 列至内存数组
            int sumRow = Convert.ToInt32(anchor.Sum.Row);
            dynamic sumRange = sheet.Range[sheet.Cells[sumRow, 1], sheet.Cells[sumRow, 6]];
            object[,] sumMatrix = ConvertTo2DArray(sumRange.Value2, 1, 6);

            // 优先读取 F 列 (第 6 列)，空则回退 E 列 (第 5 列)
            object? qVal = sumMatrix[1, 6] ?? sumMatrix[1, 5];
            if (qVal != null && decimal.TryParse(Convert.ToString(qVal)?.Trim(), out decimal q) && q > 0)
            {
                // 四舍五入为正整数台数
                return (int)Math.Round(q);
            }
            return 0;
        }

        /// <summary>
        /// 在内存中遍历单个箱柜元器件矩阵，提取已绑定 AF 列元件组的门板标签并乘以数量
        /// </summary>
        private static void CollectCabinetDoorLabels(
            object[,] compMatrix,
            int rowCount,
            int cabinetQty,
            List<SecondarySchemeEntity> allSchemes,
            Dictionary<string, DoorLabelSummaryItem> labelMap,
            HashSet<string> unmatchedCodeSet,
            ref int orderSeq)
        {
            // 逐行扫描箱柜内元器件矩阵 (索引从 1 开始)
            for (int r = 1; r <= rowCount; r++)
            {
                // 提取第 32 列 (AF 列) 绑定的二次回路图号，未绑定则直接跳过
                string boundCode = Convert.ToString(compMatrix[r, DoorLabelBoundCodeCol])?.Trim() ?? string.Empty;
                if (string.IsNullOrWhiteSpace(boundCode)) continue;

                // 在本地 SQLite 方案库中匹配二次方案，未命中记录告警
                SecondarySchemeEntity? matchedScheme = MatchSecondarySchemeByBoundCode(allSchemes, boundCode);
                if (matchedScheme == null)
                {
                    unmatchedCodeSet.Add(boundCode);
                    continue;
                }

                // 若无子 BOM 项则跳过
                if (matchedScheme.BomItems == null || matchedScheme.BomItems.Count == 0) continue;

                // 读取元件组 F 列 (第 6 列) 套数，无效或 <= 0 按 1 计；若勾选“只调一次”则套数强制按 1 计
                int groupQty = 1;
                if (!matchedScheme.OnlyOnce)
                {
                    object? gVal = compMatrix[r, 6];
                    if (gVal != null && decimal.TryParse(Convert.ToString(gVal)?.Trim(), out decimal parsedQty) && parsedQty > 0)
                    {
                        groupQty = (int)Math.Round(parsedQty);
                    }
                }

                // 计算该元件组在当前箱柜下的总倍率 = 箱柜台数 × 元件组有效套数
                int multiplier = cabinetQty * groupQty;
                if (multiplier <= 0) continue;

                // 遍历该二次方案的子 BOM 项展开并累计门板标签
                foreach (var bomItem in matchedScheme.BomItems)
                {
                    if (string.IsNullOrWhiteSpace(bomItem.DoorLabels)) continue;

                    // 按中英文逗号拆分门板标签，保留中间空格（如 "手动 自动"）
                    string[] splitLabels = bomItem.DoorLabels
                        .Split(new[] { ',', '，' })
                        .Select(s => s.Trim())
                        .ToArray();

                    if (splitLabels.Length == 0 || splitLabels.All(string.IsNullOrWhiteSpace)) continue;

                    // 按 BOM 数量展开各实例（第 k 个实例取第 k 个标签，不足回退首标签，与云方案端一致）
                    int bomQty = Math.Max(1, bomItem.Quantity);
                    string fallbackLabel = splitLabels.FirstOrDefault(s => !string.IsNullOrWhiteSpace(s)) ?? string.Empty;

                    for (int k = 0; k < bomQty; k++)
                    {
                        string instanceLabel = k < splitLabels.Length && !string.IsNullOrWhiteSpace(splitLabels[k])
                            ? splitLabels[k]
                            : fallbackLabel;

                        if (string.IsNullOrWhiteSpace(instanceLabel)) continue;

                        // 按标签文本合并同类项并累加总只数
                        if (labelMap.TryGetValue(instanceLabel, out var summaryItem))
                        {
                            summaryItem.Quantity += multiplier;
                        }
                        else
                        {
                            orderSeq++;
                            labelMap[instanceLabel] = new DoorLabelSummaryItem
                            {
                                LabelText = instanceLabel,
                                Quantity = multiplier,
                                FirstOrder = orderSeq
                            };
                        }
                    }
                }
            }
        }

        /// <summary>
        /// 根据 AF 列绑定图号在本地二次方案库中匹配唯一方案（适用代号 → CAD图名 → 方案名）
        /// </summary>
        private static SecondarySchemeEntity? MatchSecondarySchemeByBoundCode(List<SecondarySchemeEntity> allSchemes, string boundCode)
        {
            if (allSchemes.Count == 0 || string.IsNullOrWhiteSpace(boundCode)) return null;

            // 1. 优先精确匹配方案适用回路代号
            var matched = allSchemes.FirstOrDefault(s =>
                s.ApplicableCodes != null &&
                s.ApplicableCodes.Any(c => string.Equals(c?.Trim(), boundCode, StringComparison.OrdinalIgnoreCase)));
            if (matched != null) return matched;

            // 2. 次选匹配 CAD 图纸名称（去除扩展名对比）
            string pureBound = Path.GetFileNameWithoutExtension(boundCode);
            matched = allSchemes.FirstOrDefault(s =>
                !string.IsNullOrWhiteSpace(s.CadDrawingName) &&
                string.Equals(Path.GetFileNameWithoutExtension(s.CadDrawingName.Trim()), pureBound, StringComparison.OrdinalIgnoreCase));
            if (matched != null) return matched;

            // 3. 备选匹配方案主名称
            return allSchemes.FirstOrDefault(s =>
                string.Equals(s.SchemeName?.Trim(), boundCode, StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>
        /// 只读打开 CabinetTemplate.xlsx 并将【9x41标签】模板克隆到当前工作簿最后一页
        /// </summary>
        private static dynamic? CloneLabelTemplateToEnd(dynamic app, dynamic activeWb, string templatePath, out string errorMsg)
        {
            errorMsg = string.Empty;
            dynamic templateWb = app.Workbooks.Open(templatePath, ReadOnly: true);

            try
            {
                // 严格查找【9x41标签】工作表，缺失直接报错（不做自以为是的兜底）
                dynamic? tplSheet = FindWorksheetByName(templateWb, DoorLabelSheetName);
                if (tplSheet == null)
                {
                    errorMsg = $"模板文件 {templatePath} 中未包含【{DoorLabelSheetName}】工作表！";
                    return null;
                }

                // 将模板工作表复制到当前工作簿最后一页
                tplSheet.Copy(After: activeWb.Sheets[activeWb.Sheets.Count]);
                dynamic targetSheet = activeWb.Sheets[activeWb.Sheets.Count];
                try { targetSheet.Name = DoorLabelSheetName; } catch { }
                return targetSheet;
            }
            finally
            {
                // 复制完成后立即关闭模板工作簿句柄释放文件锁
                try { templateWb.Close(false); } catch { }
            }
        }

        /// <summary>
        /// 批量扩展 9x41 标签网格行、填充标签矩阵并在下方空两行输出汇总统计表及锁定打印区域
        /// </summary>
        private static void WriteDoorLabelGridAndSummary(
            dynamic app,
            dynamic targetSheet,
            List<DoorLabelSummaryItem> sortedItems,
            int totalLabels,
            int gridRowCount)
        {
            // 1. 若总行数大于 1，复制第 1 行模板格式与行高扩展至第 gridRowCount 行
            if (gridRowCount > 1)
            {
                double templateRowHeight = Convert.ToDouble(targetSheet.Rows[1].RowHeight);
                targetSheet.Rows[1].Copy();
                dynamic formatTarget = targetSheet.Rows[$"2:{gridRowCount}"];
                // 仅粘贴样式格式 (xlPasteFormats = -4122) 并同步精确行高 --硬编码: xlPasteFormats--
                formatTarget.PasteSpecial(-4122);
                formatTarget.RowHeight = templateRowHeight;
                app.CutCopyMode = 0;
            }

            // 2. 在内存中按顺序连续平铺构造 gridRowCount × 5 标签二维矩阵
            object[,] gridMatrix = new object[gridRowCount, DoorLabelGridCols];
            int flatIndex = 0;

            foreach (var item in sortedItems)
            {
                // 将当前标签连续写入其数量个格子
                for (int q = 0; q < item.Quantity; q++)
                {
                    int r = flatIndex / DoorLabelGridCols;
                    int c = flatIndex % DoorLabelGridCols;
                    gridMatrix[r, c] = item.LabelText;
                    flatIndex++;
                }
            }

            // 尾行不足 5 列的多余单元格置为空字符串以清除模板 [标签] 占位符
            int totalGridCells = gridRowCount * DoorLabelGridCols;
            for (int idx = flatIndex; idx < totalGridCells; idx++)
            {
                int r = idx / DoorLabelGridCols;
                int c = idx % DoorLabelGridCols;
                gridMatrix[r, c] = string.Empty;
            }

            // 规则 7: 一次性批量写入标签网格二维矩阵
            targetSheet.Range[$"A1:E{gridRowCount}"].Value2 = gridMatrix;

            // 3. 在网格下方空 2 行生成“门板标签统计汇总表” (A~D 列，总宽不超过 A~E)
            int summaryStartRow = gridRowCount + 3;
            int summaryDataCount = sortedItems.Count;
            int summaryTotalRows = summaryDataCount + 2; // 表头 1 行 + 明细 N 行 + 合计 1 行
            int summaryEndRow = summaryStartRow + summaryTotalRows - 1;

            object[,] summaryMatrix = new object[summaryTotalRows, 4];
            // 填充汇总表头行
            summaryMatrix[0, 0] = "序号";
            summaryMatrix[0, 1] = "门板标签";
            summaryMatrix[0, 2] = "数量";
            summaryMatrix[0, 3] = "单位";

            // 填充各门板标签统计明细行
            for (int i = 0; i < summaryDataCount; i++)
            {
                summaryMatrix[i + 1, 0] = i + 1;
                summaryMatrix[i + 1, 1] = sortedItems[i].LabelText;
                summaryMatrix[i + 1, 2] = sortedItems[i].Quantity;
                summaryMatrix[i + 1, 3] = "只"; // --硬编码: 标签计数单位--
            }

            // 填充底部合计行 (使用动态 SUM 公式联动数量列)
            int firstDataRow = summaryStartRow + 1;
            int lastDataRow = summaryStartRow + summaryDataCount;
            summaryMatrix[summaryTotalRows - 1, 0] = "合计";
            summaryMatrix[summaryTotalRows - 1, 1] = string.Empty;
            summaryMatrix[summaryTotalRows - 1, 2] = $"=SUM(C{firstDataRow}:C{lastDataRow})";
            summaryMatrix[summaryTotalRows - 1, 3] = "只"; // --硬编码: 标签计数单位--

            // 规则 7: 一次性将汇总表矩阵批量写入 Excel
            dynamic summaryRange = targetSheet.Range[$"A{summaryStartRow}:D{summaryEndRow}"];
            summaryRange.Formula = summaryMatrix;

            // 美化汇总表网格边框、行高与表头/合计行样式
            ApplySummaryTableStyles(targetSheet, summaryStartRow, summaryEndRow);

            // 4. 锁定打印区域仅覆盖 A1:E{gridRowCount} 标签网格区域，确保打印贴纸不误打汇总表
            targetSheet.PageSetup.PrintArea = $"$A$1:$E${gridRowCount}";
        }

        /// <summary>
        /// 为下方门板标签汇总统计表设置规范边框、对齐方式与行高样式
        /// </summary>
        private static void ApplySummaryTableStyles(dynamic targetSheet, int startRow, int endRow)
        {
            try
            {
                // 设置汇总区统一行高与细线边框 (xlContinuous = 1, xlThin = 2) --硬编码: Excel边框常量--
                dynamic tableRange = targetSheet.Range[$"A{startRow}:D{endRow}"];
                tableRange.RowHeight = 22;
                tableRange.Font.Name = "微软雅黑"; // --硬编码: 汇总表字体--
                tableRange.Font.Size = 10;
                tableRange.VerticalAlignment = -4108; // xlCenter
                tableRange.HorizontalAlignment = -4108; // xlCenter
                tableRange.Borders.LineStyle = 1;
                tableRange.Borders.Weight = 2;

                // 标签名称列 (B 列) 明细左对齐更易阅读 (xlLeft = -4131)
                if (endRow - startRow >= 2)
                {
                    targetSheet.Range[$"B{startRow + 1}:B{endRow - 1}"].HorizontalAlignment = -4131;
                }

                // 表头行加粗并设置浅绿蓝主题底纹 (对应 #E6F7F5) --硬编码: 表头主题底色--
                dynamic headerRange = targetSheet.Range[$"A{startRow}:D{startRow}"];
                headerRange.Font.Bold = true;
                headerRange.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(230, 247, 245));

                // 合计行加粗并设置浅灰底纹
                dynamic totalRange = targetSheet.Range[$"A{endRow}:D{endRow}"];
                totalRange.Font.Bold = true;
                totalRange.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(241, 245, 249));
            }
            catch (Exception exStyle)
            {
                // 样式设置异常不影响核心数据写出
                LogHelper.WriteLog($"[门板标签] 设置汇总表样式容错: {exStyle.Message}");
            }
        }
    }
}
