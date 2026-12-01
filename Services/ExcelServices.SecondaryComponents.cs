using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using ExcelAddInDemo.Models;
using ExcelAddInDemo.Services;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 业务服务分部类：成套设备【二次元器件汇总】展开与采购风格报表生成
    /// </summary>
    public static partial class ExcelServices
    {
        // 二次元器件汇总目标工作表名称 --硬编码: 目标工作表名称--
        private const string SecondaryCompSheetName = "二次元器件汇总";

        // 克隆采购清单模板后覆写的 A2 报表主标题 --硬编码: 报表主标题--
        private const string SecondaryCompTitleA2 = "二 次 元 器 件 汇 总";

        // 声明二次元器件汇总分类选择向导窗口静态单例引用
        private static Forms.SecondaryComponentSummaryForm? _secondaryCompForm;

        /// <summary>
        /// 扫描当前活动工作簿，获取有效分类明细表清单及是否已存在【二次元器件汇总】工作表
        /// </summary>
        /// <returns>二次元器件汇总向导初始化数据</returns>
        public static SecondaryComponentSummaryInitDataDto GetSecondaryComponentSummaryInitData()
        {
            // 初始化返回数据传输模型
            var initData = new SecondaryComponentSummaryInitDataDto();

            try
            {
                // 获取 Excel 宿主应用程序与当前活动工作簿
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return initData;

                dynamic? activeWb = app.ActiveWorkbook;
                if (activeWb == null) return initData;

                // 读取项目名称 (显式转 object 阻断 dynamic 分派)
                ReadWorkbookProjectAndCompanyInfo((object)activeWb, out string projectName, out string _);
                initData.ProjectName = projectName;

                // 遍历工作簿中全部工作表
                foreach (dynamic sheet in activeWb.Worksheets)
                {
                    string sName = Convert.ToString(sheet.Name)?.Trim() ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(sName)) continue;

                    // 检测是否已存在【二次元器件汇总】工作表
                    if (string.Equals(sName, SecondaryCompSheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        initData.HasExistingSummarySheet = true;
                        continue;
                    }

                    // 排除系统保留与非分类工作表
                    if (IsNonCategoryReportSheet(sName)) continue;

                    // 白名单守门校验是否为有效分类明细表
                    if (!Tool.IsProjectCategorySheet((object)sheet)) continue;

                    // 规则 8: 校验前确保箱柜定义名称拓扑健康
                    Tool.FixAndFillCabinetNamesForSheet(sheet);

                    // 统计当前分类表下汇总行数量 > 0 的有效箱柜台数
                    int validCabCount = CountValidCabinetsInSheet(sheet, activeWb);
                    if (validCabCount > 0)
                    {
                        // 收录有效分类表
                        initData.Categories.Add(new SecondaryComponentCategoryDto
                        {
                            SheetName = sName,
                            CabinetCount = validCabCount,
                            IsSelected = true
                        });
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录初始化异常日志
                LogHelper.WriteLog($"[二次元器件汇总] 初始化数据获取异常: {ex.Message}");
            }

            return initData;
        }

        /// <summary>
        /// 功能区 Ribbon 入口：根据有效分类表数量智能分流（单表直出，多表弹出选择向导）
        /// </summary>
        public static void ShowSecondaryComponentSummaryDialogOrExport()
        {
            try
            {
                // 获取当前工作簿分类表初始化数据
                var initData = GetSecondaryComponentSummaryInitData();

                // 无有效分类表时直接提示并中止
                if (initData.Categories.Count == 0)
                {
                    MessageBox.Show("当前工作簿未检测到任何包含有效箱柜的分类明细表！\n请先完善分类及箱柜数量后再汇总二次元器件。",
                        "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                // 场景 1: 仅有 1 个有效分类表时一键直出
                if (initData.Categories.Count == 1)
                {
                    // 若工作簿已存在【二次元器件汇总】，弹框防误触确认覆盖
                    if (initData.HasExistingSummarySheet)
                    {
                        var confirm = MessageBox.Show(
                            $"当前工作簿已存在【{SecondaryCompSheetName}】工作表！\n重新生成将覆盖并重置该表，是否继续执行？",
                            "覆盖确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

                        if (confirm != DialogResult.Yes) return;
                    }

                    // 单分类场景默认按【品牌 + 名称 + 型号】排序导出
                    var selectedSheets = new List<string> { initData.Categories[0].SheetName };
                    var exportResult = ExportSecondaryComponentsToCurrentWorkbook(selectedSheets, "brand_name_model");

                    if (exportResult.Success)
                    {
                        MessageBox.Show(exportResult.Message, "导出成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else
                    {
                        MessageBox.Show($"汇总二次元器件失败：{exportResult.Message}", "导出提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                    return;
                }

                // 场景 2: 存在多个有效分类表时弹出 WebView2 + Vue 3 分类选择向导
                ShowModelessForm(ref _secondaryCompForm, () => new Forms.SecondaryComponentSummaryForm());
            }
            catch (Exception ex)
            {
                // 顶层异常提示
                MessageBox.Show($"打开二次元器件汇总功能失败: {ex.Message}", "错误提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 核心导出服务：展开所选分类明细中绑定元件组的二次方案子 BOM 并生成【二次元器件汇总】工作表
        /// 全程静默执行（零 MessageBox 阻塞），复用采购清单模板样式与批量写入引擎
        /// </summary>
        /// <param name="selectedCategorySheets">用户勾选的分类明细工作表列表</param>
        /// <param name="sortBy">排序规则: brand_name_model (默认) 或 name_model</param>
        /// <returns>导出执行结果</returns>
        public static SecondaryComponentSummaryExportResult ExportSecondaryComponentsToCurrentWorkbook(
            List<string> selectedCategorySheets,
            string sortBy = "brand_name_model")
        {
            // 初始化返回结果模型
            var result = new SecondaryComponentSummaryExportResult();

            // 校验选中分类表列表非空
            if (selectedCategorySheets == null || selectedCategorySheets.Count == 0)
            {
                result.Message = "未勾选任何需要汇总二次元器件的分类明细表！";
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

                // 2. 读取项目名称与公司名称，并一次性加载本地 SQLite 二次方案库
                ReadWorkbookProjectAndCompanyInfo((object)activeWb, out string projectName, out string companyName);
                List<SecondarySchemeEntity> allSchemes = PersonalComponentDbService.GetAllSecondarySchemes()
                    ?? new List<SecondarySchemeEntity>();

                // 3. 按【名称 + 型号】聚合展开各分类表中已绑定元件组的子 BOM 元器件
                var aggregatedDict = new Dictionary<string, PurchaseListItem>(StringComparer.OrdinalIgnoreCase);
                var unmatchedCodeSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                foreach (string rawSheetName in selectedCategorySheets)
                {
                    string sheetName = rawSheetName?.Trim() ?? string.Empty;
                    if (string.IsNullOrEmpty(sheetName)) continue;

                    // 定位目标分类工作表
                    dynamic? sheet = FindWorksheetByName(activeWb, sheetName);
                    if (sheet == null)
                    {
                        result.Message = $"未在当前工作簿中找到分类工作表【{sheetName}】！";
                        return result;
                    }

                    // 规则 8: 操作前先校验并自愈该分类表的箱柜定义名称
                    Tool.FixAndFillCabinetNamesForSheet(sheet);

                    // 读取有效箱柜锚点 (显式转 object 阻断 dynamic 类型传播)
                    var validCabinets = Tool.GetSheetValidCabinets((object)sheet, (object)activeWb);
                    if (validCabinets == null || validCabinets.Count == 0) continue;

                    // 遍历各个箱柜提取绑定元件组子 BOM
                    foreach (var kvp in validCabinets)
                    {
                        var anchor = kvp.Value;
                        if (anchor == null) continue;

                        // 读取箱柜汇总台数 (台数 <= 0 或为空的箱柜直接跳过)
                        int cabinetQty = ReadCabinetSummaryQuantity(sheet, anchor);
                        if (cabinetQty <= 0) continue;

                        // 校验明细区起止锚点行号
                        if (anchor.Det == null || anchor.Subsum == null) continue;
                        int compStartRow = Convert.ToInt32(anchor.Det.Row) + 2;
                        int compEndRow = Convert.ToInt32(anchor.Subsum.Row) - 1;
                        if (compStartRow > compEndRow) continue;

                        // 规则 7: 一次性将 A~AF (1~32 列) 读入内存二维数组
                        int rowCount = compEndRow - compStartRow + 1;
                        dynamic compRange = sheet.Range[sheet.Cells[compStartRow, 1], sheet.Cells[compEndRow, DoorLabelBoundCodeCol]];
                        object[,] compMatrix = ConvertTo2DArray(compRange.Value2, rowCount, DoorLabelBoundCodeCol);

                        // 在内存中扫描并聚合当前箱柜内绑定元件组的子 BOM 元器件
                        CollectCabinetSecondaryComponents(compMatrix, rowCount, cabinetQty, allSchemes, aggregatedDict, unmatchedCodeSet);
                    }
                }

                // 保存未匹配图号告警清单
                result.UnmatchedCodes = unmatchedCodeSet.ToList();

                // 若未提取到任何有效子元器件，返回明确提示信息
                if (aggregatedDict.Count == 0)
                {
                    result.Message = unmatchedCodeSet.Count > 0
                        ? $"未汇总到任何二次元器件！以下已绑定图号在本地方案库中未找到对应方案：{string.Join("、", unmatchedCodeSet)}"
                        : "所选分类明细中未汇总到任何二次元器件（请确认元件组已绑定第32列二次图号且方案包含子 BOM 明细）。";
                    return result;
                }

                // 4. 依据所选排序策略排列并填充序号
                List<PurchaseListItem> sortedItems = SortAndIndexMaterialItems(aggregatedDict, sortBy);
                decimal totalQty = sortedItems.Sum(x => x.TotalQuantity);

                // 5. 复用采购清单模板克隆引擎在工作簿最后一页生成【二次元器件汇总】
                if (!CloneAndWritePurchaseTemplateSheet(
                        (object)app,
                        (object)activeWb,
                        SecondaryCompSheetName,
                        SecondaryCompTitleA2,
                        projectName,
                        companyName,
                        sortedItems,
                        out string writeErr))
                {
                    result.Message = writeErr;
                    return result;
                }

                // 组装成功状态与告警摘要
                result.Success = true;
                result.ItemCount = sortedItems.Count;
                result.TotalQuantity = totalQty;
                result.Message = $"二次元器件汇总完成！共汇总 {sortedItems.Count} 种元器件、累计 {totalQty} 件，已生成至【{SecondaryCompSheetName}】。";
                if (unmatchedCodeSet.Count > 0)
                {
                    result.Message += $"\n注意：以下已绑定图号在本地方案库中未找到方案，已跳过：{string.Join("、", unmatchedCodeSet)}";
                }
            }
            catch (Exception ex)
            {
                // 捕获异常并返回友好报错
                result.Success = false;
                result.Message = $"汇总二次元器件时发生异常：{ex.Message}";
                LogHelper.WriteLog($"[二次元器件汇总] 导出异常: {ex}");
            }

            return result;
        }

        /// <summary>
        /// 在内存中遍历单个箱柜元器件矩阵，展开已绑定 AF 列元件组的全部二次方案子 BOM 元器件
        /// </summary>
        private static void CollectCabinetSecondaryComponents(
            object[,] compMatrix,
            int rowCount,
            int cabinetQty,
            List<SecondarySchemeEntity> allSchemes,
            Dictionary<string, PurchaseListItem> aggregatedDict,
            HashSet<string> unmatchedCodeSet)
        {
            // 逐行扫描箱柜内元器件矩阵 (索引从 1 开始)
            for (int r = 1; r <= rowCount; r++)
            {
                // 提取第 32 列 (AF 列) 绑定的二次回路图号，未绑定则跳过
                string boundCode = Convert.ToString(compMatrix[r, DoorLabelBoundCodeCol])?.Trim() ?? string.Empty;
                if (string.IsNullOrWhiteSpace(boundCode)) continue;

                // 在本地 SQLite 方案库匹配二次方案，未命中记录告警
                SecondarySchemeEntity? matchedScheme = MatchSecondarySchemeByBoundCode(allSchemes, boundCode);
                if (matchedScheme == null)
                {
                    unmatchedCodeSet.Add(boundCode);
                    continue;
                }

                // 跳过无子 BOM 明细的方案
                if (matchedScheme.BomItems == null || matchedScheme.BomItems.Count == 0) continue;

                // 读取元件组 F 列套数；若勾选“只调一次 (OnlyOnce)”则套数强制按 1 计
                int groupQty = 1;
                if (!matchedScheme.OnlyOnce)
                {
                    object? gVal = compMatrix[r, 6];
                    if (gVal != null && decimal.TryParse(Convert.ToString(gVal)?.Trim(), out decimal parsedQty) && parsedQty > 0)
                    {
                        groupQty = (int)Math.Round(parsedQty);
                    }
                }

                // 计算倍率 = 箱柜台数 × 元件组有效套数
                int multiplier = cabinetQty * groupQty;
                if (multiplier <= 0) continue;

                // 全量展开子 BOM 中所有有效元器件 (含二次、门上元器件及临时项)
                foreach (var bomItem in matchedScheme.BomItems)
                {
                    string compName = bomItem.Name?.Trim() ?? string.Empty;
                    string compModel = bomItem.Model?.Trim() ?? string.Empty;

                    // 名称与型号均为空的无效项跳过
                    if (string.IsNullOrWhiteSpace(compName) && string.IsNullOrWhiteSpace(compModel)) continue;

                    string compBrand = bomItem.Brand?.Trim() ?? string.Empty;
                    string compUnit = string.IsNullOrWhiteSpace(bomItem.Unit) ? "只" : bomItem.Unit.Trim(); // --硬编码: 默认BOM单位--
                    int itemQty = Math.Max(1, bomItem.Quantity);
                    decimal subTotalQty = (decimal)itemQty * multiplier;

                    // 调用公共聚合方法按【名称+型号】累加数量与去重拼接品牌
                    AggregateMaterialItem(aggregatedDict, compName, compModel, compBrand, compUnit, subTotalQty, "只");
                }
            }
        }
    }
}
