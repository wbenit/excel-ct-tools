using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using ExcelAddInDemo.Controllers;
using ExcelAddInDemo.Models;
using ExcelAddInDemo.Services;
using static ExcelAddInDemo.Tool;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 业务服务分部类：分布调价与【材料分布表】二维矩阵生成与反向更新
    /// </summary>
    public static partial class ExcelServices
    {
        // 分布调价无边框宿主窗体静态单例引用 (可空)
        private static DistributedAdjustPriceForm? _distributedAdjustPriceForm;

        // 元件汇总分布表工作表默认标准名称 --硬编码--
        public const string DistributionSheetName = "元件汇总分布表";

        /// <summary>
        /// 启动并弹出基于 WebView2 + Vue 3 的“分布调价”窗口 (非模态，可自由交互 Excel)
        /// </summary>
        public static void ShowDistributedAdjustPriceDialog()
        {
            try
            {
                // 以非模态方式展示分布调价窗口，允许用户在操作界面与 Excel 之间无缝切换
                ShowModelessForm(ref _distributedAdjustPriceForm, () => new DistributedAdjustPriceForm());
            }
            catch (Exception ex)
            {
                // 弹出异常提示对话框
                System.Windows.Forms.MessageBox.Show($"弹出分布调价窗口失败: {ex.Message}", "错误提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 检查当前活动工作簿中是否已存在【元件汇总分布表】
        /// </summary>
        public static bool CheckDistributionSheetExists()
        {
            try
            {
                // 获取 Excel 顶级 Application 实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                // 校验 Application 对象有效性
                if (app == null) return false;

                // 获取当前活动工作簿
                dynamic activeWb = app.ActiveWorkbook;
                // 校验工作簿有效性
                if (activeWb == null) return false;

                // 遍历当前工作簿的所有工作表
                foreach (dynamic sheet in activeWb.Worksheets)
                {
                    // 获取并修剪工作表名称
                    string sheetName = Convert.ToString(sheet.Name)?.Trim() ?? string.Empty;
                    // 比对是否为元件汇总分布表 --硬编码--
                    if (string.Equals(sheetName, DistributionSheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        // 命中存在
                        return true;
                    }
                }

                // 遍历完成未找到返回 false
                return false;
            }
            catch
            {
                // 异常时安全兜底返回不存在
                return false;
            }
        }

        /// <summary>
        /// 遍历当前工作簿，读取所有分类工作表（Sheet）及对应箱柜台数统计
        /// </summary>
        public static List<DistributionCategoryDto> GetCategorySheetsForDistribution()
        {
            // 初始化分类返回列表
            var result = new List<DistributionCategoryDto>();

            try
            {
                // 直接复用汇总调价的标准分类扫描逻辑（统一使用 Tool.IsReservedOrReportSheet 排除保留与模板表，并精准统计台数）
                LogHelper.WriteLog("[分布调价] 开始扫描当前工作簿的分类工作表...");
                var summaryCategories = GetCategorySheetsWithCabinetCount();

                // 转换为分布调价前端所需的分类数据传输对象
                foreach (var item in summaryCategories)
                {
                    result.Add(new DistributionCategoryDto
                    {
                        // 设定工作表名称
                        SheetName = item.SheetName,
                        // 设定箱柜统计台数
                        CabinetCount = item.CabinetCount,
                        // 默认全部选中
                        IsSelected = item.IsSelected
                    });
                }

                // 记录扫描结束日志
                LogHelper.WriteLog($"[分布调价] 分类工作表扫描完毕，共纳管 {result.Count} 个分类工作表");
            }
            catch (Exception ex)
            {
                // 输出调试日志
                LogHelper.WriteLog($"[分布调价] 读取分类工作表异常: {ex.Message}");
            }

            // 返回分类列表
            return result;
        }

        #region 内部临时数据结构

        /// <summary>
        /// 箱柜横向列信息实体
        /// </summary>
        private class CabinetColumnInfo
        {
            // 箱柜全局唯一索引
            public int Index { get; set; }

            // 所属分类工作表名称
            public string SheetName { get; set; } = string.Empty;

            // 箱柜柜号 (如 1AA, 11AA)
            public string CabinetNo { get; set; } = string.Empty;

            // 箱柜名称 (如 进线柜、联络柜)
            public string CabinetName { get; set; } = string.Empty;

            // 箱柜型号 (如 GCK)
            public string CabinetModel { get; set; } = string.Empty;

            // 箱柜类别 (如 低压抽屉柜、照明配电箱)
            public string CabinetCategory { get; set; } = string.Empty;

            // 明细行定义名称 (Cab_Det_X) 供设置跳转超链接
            public string DetNameTag { get; set; } = string.Empty;

            // 箱柜台数 (如 1、2)
            public int Quantity { get; set; } = 1;

            // 汇总行单价
            public decimal UnitPrice { get; set; } = 0;

            // 汇总行总价
            public decimal TotalPrice { get; set; } = 0;

            // 备注
            public string Remark { get; set; } = string.Empty;

            // 箱柜在横向分布表中的柜序号 (对应第 1 行: 1, 2, 3...)
            public int Seq { get; set; } = 1;

            // 明细起始行 (规则 6: detRow + 2)
            public int CompStartRow { get; set; }

            // 明细终止行 (规则 6: subsumRow - 1)
            public int CompEndRow { get; set; }
        }

        /// <summary>
        /// 箱柜明细元器件原始条目
        /// </summary>
        private class RawComponentItem
        {
            // 所属箱柜索引
            public int CabinetIndex { get; set; }

            // 物理所在行
            public int PhysicalRow { get; set; }

            // 元器件名称 (B列)
            public string Name { get; set; } = string.Empty;

            // 规格型号 (C列)
            public string Model { get; set; } = string.Empty;

            // 厂家 (D列)
            public string Manufacturer { get; set; } = string.Empty;

            // 单位 (E列)
            public string Unit { get; set; } = "个";

            // 单台数量 (F列)
            public decimal Quantity { get; set; } = 1;

            // 单价 (G列)
            public decimal UnitPrice { get; set; } = 0;

            // 合价 (H列)
            public decimal TotalPrice { get; set; } = 0;

            // 备注 (I列)
            public string Remark { get; set; } = string.Empty;

            // 方案名称 (AC列，第29列)
            public string TemplateName { get; set; } = string.Empty;

            // 分类明细表 M 列表价总额 (供按价格合并与隐藏主键生成使用)
            public decimal ListPriceM { get; set; } = 0;
        }

        /// <summary>
        /// 聚合后的分布元器件行数据实体
        /// </summary>
        private class AggregatedComponentRow
        {
            // 元件名称 (A列)
            public string Name { get; set; } = string.Empty;

            // 规格型号 (B列)
            public string Model { get; set; } = string.Empty;

            // 单位 (C列)
            public string Unit { get; set; } = string.Empty;

            // 汇总总数量 (D列)
            public decimal TotalQuantity { get; set; } = 0;

            // 调价单价 (E列)
            public decimal UnitPrice { get; set; } = 0;

            // 厂家 (G列)
            public string Manufacturer { get; set; } = string.Empty;

            // 表价/面价 (H列)
            public decimal ListPrice { get; set; } = 0;

            // 折扣系数 (I列)
            public decimal Discount { get; set; } = 1.0m;

            // 实际成本 (J列)
            public decimal CostPrice { get; set; } = 0;

            // 差价 (K列)
            public decimal PriceDifference { get; set; } = 0;

            // 备注 (只读记录)
            public string Remark { get; set; } = string.Empty;

            // 方案名称 (只读记录)
            public string TemplateName { get; set; } = string.Empty;

            // 各箱柜单台数量字典 (Key: 箱柜索引 0..M-1, Value: 该箱柜单台数量)
            public Dictionary<int, decimal> CabinetQuantities { get; set; } = new Dictionary<int, decimal>();

            // 分类明细表 M 列表价总额
            public decimal ListPriceM { get; set; } = 0;

            // 合并后的唯一主键 (写入右侧隐藏列，供一键更新精确匹配)
            public string MergeKey { get; set; } = string.Empty;
        }

        /// <summary>
        /// 分布表构建与回写配置持久化模型（存储于隐藏主键列第 1 行）
        /// </summary>
        private class DistributionBuildConfig
        {
            // 参与本次分布汇总的分类工作表名称列表
            public List<string> SelectedSheets { get; set; } = new List<string>();

            // 生成分布表时使用的合并条件配置
            public DistributionMergeConditionsDto MergeConditions { get; set; } = new DistributionMergeConditionsDto();
        }

        // 元件汇总分布表右侧隐藏主键列的第 8 行表头名称 --硬编码--
        private const string DistributionMergeKeyHeader = "合并主键";

        /// <summary>
        /// 根据分布表合并条件统一构造元器件合并主键（支持不区分大小写精确匹配）
        /// </summary>
        private static string BuildDistributionMergeKey(
            DistributionMergeConditionsDto? mergeConditions,
            string name,
            string model,
            string manufacturer,
            decimal listPriceM,
            string remark,
            string templateName)
        {
            // 确保合并条件对象非空
            var cond = mergeConditions ?? new DistributionMergeConditionsDto();
            // 初始化主键片段列表
            var keyParts = new List<string>();

            // 1. 按名称合并（明细表 B 列）
            if (cond.ByName)
            {
                keyParts.Add((name ?? string.Empty).Trim());
            }

            // 2. 按型号合并（明细表 C 列）
            if (cond.ByModel)
            {
                keyParts.Add((model ?? string.Empty).Trim());
            }

            // 3. 按厂家合并（明细表 D 列，勾选“包含无厂家”时空白厂家统一视为空串）
            if (cond.ByManufacturer)
            {
                string trimmedMfr = (manufacturer ?? string.Empty).Trim();
                keyParts.Add((cond.IncludeNoManufacturer && string.IsNullOrWhiteSpace(trimmedMfr)) ? string.Empty : trimmedMfr);
            }

            // 4. 按价格合并（明细表 M 列表价，统一保留 2 位小数消除格式差异）
            if (cond.ByPrice)
            {
                keyParts.Add(Math.Round(listPriceM, 2).ToString("0.00", CultureInfo.InvariantCulture));
            }

            // 5. 按备注合并（明细表 I 列）
            if (cond.ByRemark)
            {
                keyParts.Add((remark ?? string.Empty).Trim());
            }

            // 6. 按方案名称合并（明细表 AC 列）
            if (cond.ByTemplateName)
            {
                keyParts.Add((templateName ?? string.Empty).Trim());
            }

            // 7. 兜底：若所有合并选项均未勾选，默认以明细表 C 列型号作为主键
            if (keyParts.Count == 0)
            {
                keyParts.Add((model ?? string.Empty).Trim());
            }

            // 使用固定双竖线分隔符拼接完整主键 --硬编码--
            return string.Join("||", keyParts);
        }

        /// <summary>
        /// 在【元件汇总分布表】表头行中定位隐藏“合并主键”列的物理列号（找不到返回 0）
        /// </summary>
        private static int LocateDistributionMergeKeyColumn(dynamic distrSheet, int rowCompHeader, int totalUsedCols, int fixedColCount = 11)
        {
            // 若总列数未超过固定列区间，则不存在隐藏主键列
            if (totalUsedCols <= fixedColCount) return 0;

            try
            {
                // 一次性批量读取表头行右侧动态区间（规则 7）
                string startColLetter = GetExcelColumnLetter(fixedColCount + 1);
                string endColLetter = GetExcelColumnLetter(totalUsedCols);
                object[,]? headerVals = distrSheet.Range[$"{startColLetter}{rowCompHeader}:{endColLetter}{rowCompHeader}"].Value2 as object[,];
                if (headerVals != null)
                {
                    int colLen = headerVals.GetLength(1);
                    // 从右向左优先检索“合并主键”表头，通常位于最末列
                    for (int c = colLen; c >= 1; c--)
                    {
                        string title = Convert.ToString(headerVals[1, c])?.Trim() ?? string.Empty;
                        if (string.Equals(title, DistributionMergeKeyHeader, StringComparison.OrdinalIgnoreCase))
                        {
                            // 返回 1-based 实际物理列号
                            return fixedColCount + c;
                        }
                    }
                }
            }
            catch { }

            // 单列兜底探测最末列（防止仅 1 个箱柜且未返回二维数组时的极端 COM 兼容情况）
            try
            {
                string tailTitle = Convert.ToString(distrSheet.Cells[rowCompHeader, totalUsedCols].Value2)?.Trim() ?? string.Empty;
                if (string.Equals(tailTitle, DistributionMergeKeyHeader, StringComparison.OrdinalIgnoreCase))
                {
                    return totalUsedCols;
                }
            }
            catch { }

            return 0;
        }

        #endregion

        /// <summary>
        /// 智能推断箱柜类别 (对应截图第 6 行: 低压抽屉柜、照明配电箱、高压开关柜等)
        /// </summary>
        private static string InferCabinetCategory(string model, string name, string sheet)
        {
            // 组合并转为大写以便特征匹配
            string combined = $"{model} {name} {sheet}".ToUpperInvariant();

            // 1. 低压抽屉柜特征 (GCK, GCS, MNS, 抽屉)
            if (combined.Contains("GCK") || combined.Contains("GCS") || combined.Contains("MNS") || combined.Contains("抽屉"))
            {
                // 命中抽屉柜
                return "低压抽屉柜";
            }

            // 2. 低压固定柜特征 (GGD, 固定)
            if (combined.Contains("GGD") || combined.Contains("固定"))
            {
                // 命中固定柜
                return "低压固定柜";
            }

            // 3. 高压开关柜特征 (KYN, KYN28, 高压, 中置, 10KV)
            if (combined.Contains("KYN") || combined.Contains("高压") || combined.Contains("中置") || combined.Contains("10KV"))
            {
                // 命中高压柜
                return "高压开关柜";
            }

            // 4. 照明配电箱/双电源箱特征 (双电源, 照明, PZ30, 配电箱, 箱)
            if (combined.Contains("双电源") || combined.Contains("照明") || combined.Contains("PZ") || combined.Contains("箱"))
            {
                // 命中照明配电箱
                return "照明配电箱";
            }

            // 5. 动力配电箱特征 (动力, XL-21)
            if (combined.Contains("动力") || combined.Contains("XL-21") || combined.Contains("XL21"))
            {
                // 命中动力箱
                return "动力配电箱";
            }

            // 6. 箱式变电站特征 (变, 美变, 欧变, 箱变)
            if (combined.Contains("变") || combined.Contains("箱变") || combined.Contains("美变") || combined.Contains("欧变"))
            {
                // 命中箱变
                return "美式箱变";
            }

            // 兜底返回所属分类工作表名或通用配电柜
            return !string.IsNullOrWhiteSpace(sheet) ? sheet : "低压抽屉柜";
        }

        /// <summary>
        /// 核心服务：生成【元件汇总分布表】(二维矩阵交叉表，完全按截图标准设计)
        /// </summary>
        public static bool GenerateComponentDistributionSheet(GenerateDistributionRequest request)
        {
            try
            {
                // 1. 获取 Excel 顶层应用对象
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return false;

                // 获取活动工作簿
                dynamic activeWb = app.ActiveWorkbook;
                if (activeWb == null) return false;

                // 2. 准备容器收集所有参与分布调价的箱柜与元器件
                var cabinetList = new List<CabinetColumnInfo>();
                var rawComponentList = new List<RawComponentItem>();

                // 冻结屏幕刷新与警告，提升批量执行速度
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;

                int globalCabIndex = 0;

                // 3. 遍历用户选中的各个分类工作表
                foreach (string sheetName in request.SelectedSheets)
                {
                    dynamic? sheet = null;
                    try
                    {
                        // 获取当前分类工作表
                        sheet = activeWb.Worksheets[sheetName];
                    }
                    catch
                    {
                        continue;
                    }
                    if (sheet == null) continue;

                    // 严格遵守规则 8：在操作 Excel 表格前，显式调用 FixAndFillCabinetNamesForSheet 确保规则 6 定义名称正确性
                    Tool.FixAndFillCabinetNamesForSheet(sheet);

                    // 获取当前工作表经过自愈校准后的有效箱柜列表 (规则 6)
                    var validCabinets = Tool.GetSheetValidCabinets(sheet, activeWb);
                    if (validCabinets.Count == 0) continue;

                    // 遍历当前分类表中的每个箱柜
                    foreach (var cabEntry in validCabinets)
                    {
                        var anchor = cabEntry.Value;
                        // 校验箱柜明细行锚点是否存在
                        if (anchor.Det == null) continue;

                        int detRow = Convert.ToInt32(anchor.Det.Row);
                        // 若未绑定小计行，则容错安全跳过
                        if (anchor.Subsum == null) continue;
                        int subsumRow = Convert.ToInt32(anchor.Subsum.Row);

                        // 按照规则 6 定义：detRow + 2 为元器件起始行，subsumRow - 1 为元器件终止行
                        int compStartRow = detRow + 2;
                        int compEndRow = subsumRow - 1;

                        // 提取箱柜汇总行数据
                        string cabNo = "";
                        string cabName = "";
                        string cabModel = "";
                        int cabQty = 1;
                        decimal cabUnitPrice = 0;
                        decimal cabTotalPrice = 0;
                        string cabRemark = "";
                        // 分类明细顶部汇总行 A 列真实箱柜序号 (如 1, 2, 3...)
                        int cabSeqInSheet = 0;

                        if (anchor.Sum != null)
                        {
                            int sumRow = Convert.ToInt32(anchor.Sum.Row);
                            // 一次性读取汇总行 A:H 区域数据 (覆盖柜号B、名称C、型号D、单位E、数量F、单价G、总价H，规则 7)
                            object[,] sumMatrix = (object[,])sheet.Range[$"A{sumRow}:H{sumRow}"].Value2;
                            // 提取 A 列 (第 1 列) 真实箱柜序号
                            object seqObj = sumMatrix[1, 1];
                            if (seqObj != null && int.TryParse(Convert.ToString(seqObj)?.Trim(), out int parsedSeq) && parsedSeq > 0)
                            {
                                cabSeqInSheet = parsedSeq;
                            }
                            cabNo = Convert.ToString(sumMatrix[1, 2])?.Trim() ?? "";
                            cabName = Convert.ToString(sumMatrix[1, 3])?.Trim() ?? "";
                            cabModel = Convert.ToString(sumMatrix[1, 4])?.Trim() ?? "";

                            // 数量一定在 F 列 (第 6 列)，直接读取 F 列，不解析 E 列
                            object qObj = sumMatrix[1, 6];
                            // 采用 double 容错解析台数
                            if (qObj != null && double.TryParse(Convert.ToString(qObj)?.Trim(), out double parsedDQ))
                            {
                                // 核心修复：若顶部汇总行箱柜数量明确为 0 或负数，则跳过该箱柜不纳入材料分布统计
                                if (parsedDQ <= 0)
                                {
                                    continue;
                                }
                                // 赋值有效箱柜台数
                                cabQty = (int)Math.Round(parsedDQ);
                            }

                            // 提取单价 (G列第7列) 与总价 (H列第8列)
                            decimal.TryParse(Convert.ToString(sumMatrix[1, 7]), out cabUnitPrice);
                            decimal.TryParse(Convert.ToString(sumMatrix[1, 8]), out cabTotalPrice);
                        }

                        // 拦截非箱柜行 (如合计、总计等)
                        if (cabNo.Contains("合计") || cabName.Contains("合计") || cabNo.Contains("总计") || cabName.Contains("总计"))
                        {
                            // 跳过非箱柜行
                            continue;
                        }

                        // 若汇总行柜号为空，则尝试从明细行提取
                        if (string.IsNullOrWhiteSpace(cabNo))
                        {
                            cabNo = Convert.ToString(sheet.Cells[detRow, 2].Value)?.Trim() ?? $"柜{globalCabIndex + 1}";
                        }
                        if (string.IsNullOrWhiteSpace(cabName))
                        {
                            cabName = cabNo;
                        }

                        // 规则 9: 不需要考虑兼容的情况，若分类表顶部汇总行 A 列缺少有效数字序号，坚决不做盲目兜底，直接弹窗告警提示用户修复
                        if (cabSeqInSheet <= 0)
                        {
                            // 弹出警告提示对话框
                            System.Windows.Forms.MessageBox.Show(
                                $"分类工作表【{sheetName}】中的箱柜【{cabNo}】顶部汇总行 A 列缺少有效数字序号，请在分类表中补齐 A 列序号后再生成分布表！",
                                "错误提示",
                                System.Windows.Forms.MessageBoxButtons.OK,
                                System.Windows.Forms.MessageBoxIcon.Warning);
                            return false;
                        }

                        // 封装箱柜列信息实体
                        var cabInfo = new CabinetColumnInfo
                        {
                            Index = globalCabIndex,
                            // 柜序号严格绑定分类明细表顶部汇总行 A 列真实序号 (如 1, 2...)
                            Seq = cabSeqInSheet,
                            SheetName = sheetName,
                            CabinetNo = cabNo,
                            CabinetName = cabName,
                            CabinetModel = cabModel,
                            CabinetCategory = InferCabinetCategory(cabModel, cabName, sheetName),
                            DetNameTag = $"Cab_Det_{cabEntry.Key}",
                            Quantity = cabQty,
                            UnitPrice = cabUnitPrice,
                            TotalPrice = cabTotalPrice,
                            Remark = cabRemark,
                            CompStartRow = compStartRow,
                            CompEndRow = compEndRow
                        };
                        cabinetList.Add(cabInfo);

                        // 提取元器件区域数据（规则 6：detRow + 2 至 subsumRow - 1）
                        if (compEndRow >= compStartRow)
                        {
                            // 使用二维数组一次性读取元器件 A 列至 AC 列（第1列至第29列）的值与公式矩阵 (规则 7)
                            dynamic compRange = sheet.Range[$"A{compStartRow}:AC{compEndRow}"];
                            object[,] compMatrix = (object[,])compRange.Value2;
                            object[,] compFormulaMatrix = (object[,])compRange.Formula;
                            int totalCompRows = compEndRow - compStartRow + 1;

                            for (int r = 1; r <= totalCompRows; r++)
                            {
                                string cName = Convert.ToString(compMatrix[r, 2])?.Trim() ?? "";
                                string cModel = Convert.ToString(compMatrix[r, 3])?.Trim() ?? "";
                                string cMfg = Convert.ToString(compMatrix[r, 4])?.Trim() ?? "";
                                string cUnit = Convert.ToString(compMatrix[r, 5])?.Trim() ?? "";

                                // 若名称与型号均为空，则属于元器件区域空行，跳过提取
                                if (string.IsNullOrWhiteSpace(cName) && string.IsNullOrWhiteSpace(cModel))
                                {
                                    continue;
                                }

                                // 过滤可能误入的局部小计字样
                                if (cName.Contains("小计") || cModel.Contains("小计"))
                                {
                                    continue;
                                }

                                decimal cQty = 0;
                                decimal cPrice = 0;
                                decimal cTotal = 0;
                                decimal.TryParse(Convert.ToString(compMatrix[r, 6]), out cQty);
                                decimal.TryParse(Convert.ToString(compMatrix[r, 7]), out cPrice);
                                decimal.TryParse(Convert.ToString(compMatrix[r, 8]), out cTotal);

                                string cRemark = Convert.ToString(compMatrix[r, 9])?.Trim() ?? "";
                                // 解析第 13 列（M 列）表价总额供按价格合并与主键构造
                                decimal cListPriceM = ParseListPriceM(compMatrix[r, 13], compFormulaMatrix[r, 13]);
                                // 提取 AC 列（第 29 列）方案名称
                                string cTemplate = Convert.ToString(compMatrix[r, 29])?.Trim() ?? "";

                                rawComponentList.Add(new RawComponentItem
                                {
                                    CabinetIndex = globalCabIndex,
                                    PhysicalRow = compStartRow + r - 1,
                                    Name = cName,
                                    Model = cModel,
                                    Manufacturer = cMfg,
                                    Unit = string.IsNullOrWhiteSpace(cUnit) ? "个" : cUnit,
                                    Quantity = cQty > 0 ? cQty : 1,
                                    UnitPrice = cPrice,
                                    TotalPrice = cTotal,
                                    Remark = cRemark,
                                    TemplateName = cTemplate,
                                    // 记录 M 列表价总额
                                    ListPriceM = cListPriceM
                                });
                            }
                        }

                        // 递增全局箱柜计数
                        globalCabIndex++;
                    }
                }

                // 校验是否存在有效箱柜
                if (cabinetList.Count == 0)
                {
                    throw new InvalidOperationException("所选分类工作表中未探测到有效的箱柜数据");
                }

                // 4. 按照合并规则聚合元器件，形成纵向分布行集合（不区分大小写）
                var cond = request.MergeConditions ?? new DistributionMergeConditionsDto();
                var groupedComponents = new Dictionary<string, AggregatedComponentRow>(StringComparer.OrdinalIgnoreCase);

                foreach (var raw in rawComponentList)
                {
                    // 调用统一口径构造分组聚合 Key，后续写入右侧隐藏主键列
                    string groupKey = BuildDistributionMergeKey(cond, raw.Name, raw.Model, raw.Manufacturer, raw.ListPriceM, raw.Remark, raw.TemplateName);

                    if (!groupedComponents.TryGetValue(groupKey, out var aggRow))
                    {
                        aggRow = new AggregatedComponentRow
                        {
                            Name = raw.Name,
                            Model = raw.Model,
                            Manufacturer = raw.Manufacturer,
                            Unit = raw.Unit,
                            UnitPrice = raw.UnitPrice,
                            ListPrice = raw.UnitPrice,
                            Discount = 1.0m,
                            Remark = raw.Remark,
                            TemplateName = raw.TemplateName,
                            // 记录 M 列表价与唯一合并主键
                            ListPriceM = raw.ListPriceM,
                            MergeKey = groupKey
                        };
                        groupedComponents[groupKey] = aggRow;
                    }

                    // 累加该箱柜内的单台数量
                    if (!aggRow.CabinetQuantities.ContainsKey(raw.CabinetIndex))
                    {
                        aggRow.CabinetQuantities[raw.CabinetIndex] = 0;
                    }
                    aggRow.CabinetQuantities[raw.CabinetIndex] += raw.Quantity;
                }

                // 计算每个聚合元器件的总汇总数量（加权箱柜台数）
                foreach (var kvp in groupedComponents)
                {
                    var agg = kvp.Value;
                    decimal sumQty = 0;
                    foreach (var cabQtyKvp in agg.CabinetQuantities)
                    {
                        int cabIdx = cabQtyKvp.Key;
                        decimal singleQty = cabQtyKvp.Value;
                        int cabCount = cabinetList[cabIdx].Quantity;
                        sumQty += singleQty * cabCount;
                    }
                    agg.TotalQuantity = sumQty;
                }

                // 转换为列表并执行排序
                var compRowList = groupedComponents.Values.ToList();
                var sortSettings = request.SortSettings ?? new DistributionSortSettingsDto();

                if (sortSettings.SortType == "mfg_name_model")
                {
                    // 按厂家、名称、型号排序
                    compRowList = compRowList.OrderBy(c => c.Manufacturer, StringComparer.OrdinalIgnoreCase)
                        .ThenBy(c => c.Name, StringComparer.OrdinalIgnoreCase)
                        .ThenBy(c => c.Model, StringComparer.OrdinalIgnoreCase)
                        .ToList();
                }
                else if (sortSettings.SortType == "type_location_name")
                {
                    // 按名称、型号、厂家排序
                    compRowList = compRowList.OrderBy(c => c.Name, StringComparer.OrdinalIgnoreCase)
                        .ThenBy(c => c.Model, StringComparer.OrdinalIgnoreCase)
                        .ThenBy(c => c.Manufacturer, StringComparer.OrdinalIgnoreCase)
                        .ToList();
                }
                else
                {
                    // 默认按「默认名称排序表」关键词首次包含命中下标排布，未命中项排在【未收录元件】占位项所在位置
                    var sortKeywords = GetDistributionNameSortKeywords();
                    // 计算【未收录元件】占位分隔项权重下标
                    int unlistedIdx = GetUnlistedPlaceholderIndex(sortKeywords);
                    compRowList = compRowList
                        .OrderBy(c =>
                        {
                            // 匹配当前元件名称在默认排序表中的首个命中关键词序号，未命中归入占位下标
                            return MatchDistributionSortKeyword(c.Name, sortKeywords, out int kwIndex, out _)
                                ? kwIndex
                                : unlistedIdx;
                        })
                        .ThenBy(c => c.Name, StringComparer.OrdinalIgnoreCase)
                        .ThenBy(c => c.Model, StringComparer.OrdinalIgnoreCase)
                        .ThenBy(c => c.Manufacturer, StringComparer.OrdinalIgnoreCase)
                        .ToList();
                }

                // 5. 准备在 Excel 中创建或重置【元件汇总分布表】
                dynamic? distrSheet = null;
                foreach (dynamic ws in activeWb.Worksheets)
                {
                    if (string.Equals(Convert.ToString(ws.Name)?.Trim(), DistributionSheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        distrSheet = ws;
                        break;
                    }
                }

                if (distrSheet == null)
                {
                    // 新建工作表，并放置在所有工作表最前面
                    distrSheet = activeWb.Worksheets.Add(activeWb.Worksheets[1]);
                    distrSheet.Name = DistributionSheetName;
                }
                else
                {
                    // 若已存在，先清空全表内容与格式
                    distrSheet.Cells.Clear();
                }

                // 6. 确定左侧固定列数: 11列 (A~K列，见截图设计) 与箱柜横向总列数
                int fixedColCount = 11;
                // 箱柜总列数
                int totalCabCols = cabinetList.Count;
                // 整个大矩阵总列数 (A~K + 箱柜列)
                int totalMatrixCols = fixedColCount + totalCabCols;

                // 严格按照用户截图布局设定行号：
                int rowCabSeq = 1;       // 行 1: 柜序号 (K1: 柜序号, L1起: 1, 2, 3...)
                int rowCabSheet = 2;     // 行 2: 所属分类 (K2: 所属分类, L2起: 低压配电室...)
                int rowCabName = 3;      // 行 3: 箱柜名称 (K3: 箱柜名称, L3起: 进线柜, 联络柜...)
                int rowCabModel = 4;     // 行 4: 箱柜型号 (K4: 箱柜型号, L4起: GCK...)
                int rowCabNo = 5;        // 行 5: 柜号 (K5: 柜号, L5起: 蓝色超链接 1AA, 11AA...)
                int rowCabCategory = 6;  // 行 6: 箱柜类别 (K6: 箱柜类别, L6起: 低压抽屉柜, 照明配电箱...)
                int rowCabQty = 7;       // 行 7: 箱柜数量 (K7: 箱柜数量, L7起: 2, 1, 2...；A7: 项目名称)
                int rowCompHeader = 8;   // 行 8: 元件汇总表头 (A8~K8 为字段名，L8起各箱柜列标题为“数量”，整行开启 AutoFilter)
                int rowDataStart = 9;    // 行 9: 元器件数据起始行

                // 提取项目名称
                string projectName = "成套电气设备工程";
                try
                {
                    // 尝试从【项目信息】表中读取真实工程名称
                    dynamic projSheet = activeWb.Worksheets["项目信息"];
                    if (projSheet != null)
                    {
                        // 读取 B2 单元格工程名称
                        string pName = Convert.ToString(projSheet.Cells[2, 2].Value);
                        if (!string.IsNullOrWhiteSpace(pName)) projectName = pName.Trim();
                    }
                }
                catch { }

                // 在 A7 单元格写入项目名称加粗标题 (见截图设计)
                distrSheet.Cells[rowCabQty, 1].Value = $"项目名称: {projectName}";
                distrSheet.Cells[rowCabQty, 1].Font.Bold = true;
                distrSheet.Cells[rowCabQty, 1].Font.Size = 11;

                // 在行 4 与行 6 写入红色提示说明文字 (与截图红字一致)
                distrSheet.Cells[4, 4].Value = "*排序ID：指在箱柜中的排列位置，可输入任意数字(支持小数)。";
                distrSheet.Cells[4, 4].Font.Color = ColorTranslator.ToOle(Color.Red);
                distrSheet.Cells[4, 4].Font.Size = 9;
                distrSheet.Cells[4, 4].Font.Bold = true;

                distrSheet.Cells[6, 4].Value = "*更新到项目时，数量为空删除，为0保留。";
                distrSheet.Cells[6, 4].Font.Color = ColorTranslator.ToOle(Color.Red);
                distrSheet.Cells[6, 4].Font.Size = 9;
                distrSheet.Cells[6, 4].Font.Bold = true;

                // 写入 K1:K7 表头引导标签 (居中对齐，浅灰色底)
                distrSheet.Cells[rowCabSeq, fixedColCount].Value = "柜序号";
                distrSheet.Cells[rowCabSheet, fixedColCount].Value = "所属分类";
                distrSheet.Cells[rowCabName, fixedColCount].Value = "箱柜名称";
                distrSheet.Cells[rowCabModel, fixedColCount].Value = "箱柜型号";
                distrSheet.Cells[rowCabNo, fixedColCount].Value = "柜号";
                distrSheet.Cells[rowCabCategory, fixedColCount].Value = "箱柜类别";
                distrSheet.Cells[rowCabQty, fixedColCount].Value = "箱柜数量";

                dynamic labelRange = distrSheet.Range[$"K1:K7"];
                labelRange.Font.Bold = true;
                labelRange.HorizontalAlignment = -4108; // 居中
                labelRange.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(242, 242, 242));

                // 构建横向箱柜表头二维数组 (共 7 行，从 L 列展开)
                object[,] cabHeaderMatrix = new object[7, totalCabCols];
                for (int j = 0; j < totalCabCols; j++)
                {
                    // 行 1: 柜序号 (严格取自各分类明细表顶部汇总行 A 列真实序号，确保 100% 一致)
                    cabHeaderMatrix[0, j] = cabinetList[j].Seq;
                    // 行 2: 所属分类工作表名称
                    cabHeaderMatrix[1, j] = cabinetList[j].SheetName;
                    // 行 3: 箱柜名称 (进线柜、联络柜等)
                    cabHeaderMatrix[2, j] = cabinetList[j].CabinetName;
                    // 行 4: 箱柜型号 (GCK等)
                    cabHeaderMatrix[3, j] = cabinetList[j].CabinetModel;
                    // 行 5: 箱柜柜号 (文本预填，随后设为超链接)
                    cabHeaderMatrix[4, j] = cabinetList[j].CabinetNo;
                    // 行 6: 箱柜类别 (低压抽屉柜、照明配电箱等)
                    cabHeaderMatrix[5, j] = cabinetList[j].CabinetCategory;
                    // 行 7: 箱柜数量 (台数)
                    cabHeaderMatrix[6, j] = cabinetList[j].Quantity;
                }

                // 转换为 Excel 列名 (第 12 列 L 列开始)
                string startCabColLetter = GetExcelColumnLetter(fixedColCount + 1);
                string endCabColLetter = GetExcelColumnLetter(totalMatrixCols);

                // 一次性写入横向箱柜表头 (规则 7)
                distrSheet.Range[$"{startCabColLetter}1:{endCabColLetter}7"].Value2 = cabHeaderMatrix;
                distrSheet.Range[$"{startCabColLetter}1:{endCabColLetter}7"].HorizontalAlignment = -4108; // 居中

                // 针对行 2(所属分类) 与 行 6(箱柜类别) 设定浅灰低饱和度字体，与截图视觉完全一致
                distrSheet.Range[$"{startCabColLetter}2:{endCabColLetter}2"].Font.Color = ColorTranslator.ToOle(Color.FromArgb(120, 120, 120));
                distrSheet.Range[$"{startCabColLetter}6:{endCabColLetter}6"].Font.Color = ColorTranslator.ToOle(Color.FromArgb(120, 120, 120));

                // 为行 5 (柜号) 添加可点击的超链接，跳转至各分类工作表该箱柜明细位置 (规则 6 联动)
                for (int j = 0; j < totalCabCols; j++)
                {
                    int col = fixedColCount + 1 + j;
                    var cab = cabinetList[j];
                    string detTarget = !string.IsNullOrWhiteSpace(cab.DetNameTag) ? cab.DetNameTag : $"Cab_Det_{j + 1}";
                    try
                    {
                        distrSheet.Hyperlinks.Add(
                            Anchor: distrSheet.Cells[rowCabNo, col],
                            Address: "",
                            SubAddress: $"'{cab.SheetName}'!{detTarget}",
                            ScreenTip: $"点击跳转至【{cab.SheetName}】{cab.CabinetNo} 明细",
                            TextToDisplay: cab.CabinetNo
                        );
                    }
                    catch { }
                }

                // 7. 写入行 8：列标题行 (A8~K8 固定列标题，L8向右每一列为“数量”)
                object[,] compHeaderRow = new object[1, totalMatrixCols];
                compHeaderRow[0, 0] = "排序ID";
                compHeaderRow[0, 1] = "元件名称";
                compHeaderRow[0, 2] = "型号规格";
                compHeaderRow[0, 3] = "生产厂家";
                compHeaderRow[0, 4] = "表价";
                compHeaderRow[0, 5] = "折扣";
                compHeaderRow[0, 6] = "报出";
                compHeaderRow[0, 7] = "备注";
                compHeaderRow[0, 8] = "单位";
                compHeaderRow[0, 9] = "类别";
                compHeaderRow[0, 10] = "元件总数";

                // 横向各箱柜列标题：截图显示全部为“数量”
                for (int j = 0; j < totalCabCols; j++)
                {
                    compHeaderRow[0, fixedColCount + j] = "数量";
                }

                // 一次性写入行 8 列标题 (规则 7)
                distrSheet.Range[$"A{rowCompHeader}:{endCabColLetter}{rowCompHeader}"].Value2 = compHeaderRow;
                distrSheet.Range[$"A{rowCompHeader}:{endCabColLetter}{rowCompHeader}"].Font.Bold = true;
                distrSheet.Range[$"A{rowCompHeader}:{endCabColLetter}{rowCompHeader}"].HorizontalAlignment = -4108; // 居中
                distrSheet.Range[$"A{rowCompHeader}:{endCabColLetter}{rowCompHeader}"].Interior.Color = ColorTranslator.ToOle(Color.FromArgb(242, 242, 242));
                distrSheet.Rows[rowCompHeader].RowHeight = 22;

                // 8. 构建元器件数据大矩阵并批量写入 (行 9 起)
                int totalCompRowsCount = compRowList.Count;
                if (totalCompRowsCount > 0)
                {
                    object[,] mainDataMatrix = new object[totalCompRowsCount, totalMatrixCols];

                    for (int r = 0; r < totalCompRowsCount; r++)
                    {
                        var comp = compRowList[r];

                        // A 列 (第 1 列): 排序ID (从 1 递增)
                        mainDataMatrix[r, 0] = r + 1;
                        // B 列 (第 2 列): 元件名称
                        mainDataMatrix[r, 1] = comp.Name;
                        // C 列 (第 3 列): 型号规格
                        mainDataMatrix[r, 2] = comp.Model;
                        // D 列 (第 4 列): 生产厂家
                        mainDataMatrix[r, 3] = comp.Manufacturer;
                        // E 列 (第 5 列): 表价
                        mainDataMatrix[r, 4] = comp.ListPrice > 0 ? (object)comp.ListPrice : "";
                        // F 列 (第 6 列): 折扣
                        mainDataMatrix[r, 5] = comp.Discount > 0 ? (object)comp.Discount : 1.0m;
                        // G 列 (第 7 列): 报出 (调价核心输入列)
                        mainDataMatrix[r, 6] = comp.UnitPrice;
                        // H 列 (第 8 列): 备注
                        mainDataMatrix[r, 7] = comp.Remark;
                        // I 列 (第 9 列): 单位
                        mainDataMatrix[r, 8] = comp.Unit;
                        // J 列 (第 10 列): 类别 (固定填“元件”)
                        mainDataMatrix[r, 9] = "元件";
                        // K 列 (第 11 列): 元件总数 (预填数值，后续写入 SUMPRODUCT 公式)
                        mainDataMatrix[r, 10] = comp.TotalQuantity;

                        // L 列及以后: 各箱柜单台数量
                        for (int c = 0; c < totalCabCols; c++)
                        {
                            if (comp.CabinetQuantities.TryGetValue(c, out decimal q) && q > 0)
                            {
                                mainDataMatrix[r, fixedColCount + c] = q;
                            }
                            else
                            {
                                mainDataMatrix[r, fixedColCount + c] = ""; // 无此器件留空
                            }
                        }
                    }

                    int endDataRow = rowDataStart + totalCompRowsCount - 1;
                    // 一次性将全部数据矩阵写入 Excel (规则 7)
                    distrSheet.Range[$"A{rowDataStart}:{endCabColLetter}{endDataRow}"].Value2 = mainDataMatrix;

                    // 批量写入 A 列动态行号排序公式：=ROW()-ROW(A$8)，确保用户在 Excel 移动/剪切行时序号自动联动连续
                    object[,] formulasColA = new object[totalCompRowsCount, 1];
                    // 遍历构建 A 列动态自适应序号公式
                    for (int r = 0; r < totalCompRowsCount; r++)
                    {
                        // 动态引用表头行 rowCompHeader (第8行)，实现从 1 递增
                        formulasColA[r, 0] = $"=ROW()-ROW(A${rowCompHeader})";
                    }
                    // 一次性批量写入 A 列公式 (规则 7)
                    distrSheet.Range[$"A{rowDataStart}:A{endDataRow}"].Formula = formulasColA;

                    // 一次性批量写入 K 列动态公式 (规则 7)：元件总数 = SUMPRODUCT($L$7:$末尾$7, L9:末尾9)
                    object[,] formulasColK = new object[totalCompRowsCount, 1];
                    // 遍历构建 K 列乘积求和公式
                    for (int r = 0; r < totalCompRowsCount; r++)
                    {
                        // 计算当前元器件绝对物理行号
                        int currRow = rowDataStart + r;
                        // 组装 SUMPRODUCT 公式
                        formulasColK[r, 0] = $"=SUMPRODUCT(${startCabColLetter}${rowCabQty}:${endCabColLetter}${rowCabQty}, {startCabColLetter}{currRow}:{endCabColLetter}{currRow})";
                    }
                    // 一次性批量写入 K 列公式 (规则 7)
                    distrSheet.Range[$"K{rowDataStart}:K{endDataRow}"].Formula = formulasColK;

                    // 样式设定 (白底黑字可编辑，细黑色网格边框)：
                    distrSheet.Range[$"A{rowDataStart}:{endCabColLetter}{endDataRow}"].Interior.Color = ColorTranslator.ToOle(Color.White);
                    // J 列(类别) 灰字居中
                    distrSheet.Range[$"J{rowDataStart}:J{endDataRow}"].Font.Color = ColorTranslator.ToOle(Color.FromArgb(128, 128, 128));

                    // 对齐与数字格式设定 (与截图完全一致)
                    distrSheet.Range[$"A{rowDataStart}:A{endDataRow}"].HorizontalAlignment = -4108; // 排序ID居中
                    distrSheet.Range[$"B{rowDataStart}:D{endDataRow}"].HorizontalAlignment = -4131; // 名称型号厂家靠左
                    distrSheet.Range[$"E{rowDataStart}:G{endDataRow}"].HorizontalAlignment = -4152; // 表价折扣报出靠右
                    distrSheet.Range[$"E{rowDataStart}:E{endDataRow}"].NumberFormat = "0.00";       // 表价两位小数
                    distrSheet.Range[$"G{rowDataStart}:G{endDataRow}"].NumberFormat = "0.00";       // 报出单价两位小数
                    distrSheet.Range[$"H{rowDataStart}:H{endDataRow}"].HorizontalAlignment = -4131; // 备注靠左
                    distrSheet.Range[$"I{rowDataStart}:K{endDataRow}"].HorizontalAlignment = -4108; // 单位类别总数居中
                    distrSheet.Range[$"{startCabColLetter}{rowDataStart}:{endCabColLetter}{endDataRow}"].HorizontalAlignment = -4108; // 箱柜单台数量居中

                    // 全表网格细实线边框
                    dynamic allTableRange = distrSheet.Range[$"A1:{endCabColLetter}{endDataRow}"];
                    allTableRange.Borders.LineStyle = 1; // 实线
                    allTableRange.Borders.Weight = 2;    // xlThin
                    allTableRange.Borders.Color = ColorTranslator.ToOle(Color.FromArgb(218, 220, 224));

                    // 开启第 8 行自动筛选 (AutoFilter)
                    try
                    {
                        distrSheet.Range[$"A{rowCompHeader}:{endCabColLetter}{endDataRow}"].AutoFilter();
                    }
                    catch { }
                }

                // 9. 在最后一个箱柜列紧邻右侧写入隐藏“合并主键”列与构建配置，供一键更新精准匹配
                int mergeKeyCol = totalMatrixCols + 1;
                string mergeKeyColLetter = GetExcelColumnLetter(mergeKeyCol);

                // 第 1 行写入本次生成配置（参与分类表与合并条件 JSON），强制设为纯文本防止公式误解析
                var buildConfig = new DistributionBuildConfig
                {
                    SelectedSheets = request.SelectedSheets ?? new List<string>(),
                    MergeConditions = cond
                };
                dynamic cfgCell = distrSheet.Cells[1, mergeKeyCol];
                cfgCell.NumberFormatLocal = "@";
                cfgCell.Value2 = System.Text.Json.JsonSerializer.Serialize(buildConfig);

                // 第 8 行写入固定表头“合并主键”以便后续动态定位箱柜末列边界
                distrSheet.Cells[rowCompHeader, mergeKeyCol].Value2 = DistributionMergeKeyHeader;

                // 若存在元器件数据行，强制设文本格式后批量写入合并主键矩阵（避免特殊符号被算成公式）
                if (totalCompRowsCount > 0)
                {
                    int endDataRow = rowDataStart + totalCompRowsCount - 1;
                    object[,] keyMatrix = new object[totalCompRowsCount, 1];
                    for (int r = 0; r < totalCompRowsCount; r++)
                    {
                        // 赋值每行唯一合并主键
                        keyMatrix[r, 0] = compRowList[r].MergeKey;
                    }
                    dynamic keyRange = distrSheet.Range[$"{mergeKeyColLetter}{rowDataStart}:{mergeKeyColLetter}{endDataRow}"];
                    keyRange.NumberFormatLocal = "@";
                    keyRange.Value2 = keyMatrix;
                }

                // 整列隐藏合并主键列，不干扰用户界面操作
                try
                {
                    distrSheet.Columns[mergeKeyCol].Hidden = true;
                }
                catch { }

                // 10. 精确列宽设定 (完美匹配截图比例)
                distrSheet.Columns[1].ColumnWidth = 7;      // A 列: 排序ID
                distrSheet.Columns[2].ColumnWidth = 16;     // B 列: 元件名称
                distrSheet.Columns[3].ColumnWidth = 20;     // C 列: 型号规格
                distrSheet.Columns[4].ColumnWidth = 14;     // D 列: 生产厂家
                distrSheet.Columns[5].ColumnWidth = 11;     // E 列: 表价
                distrSheet.Columns[6].ColumnWidth = 6;      // F 列: 折扣
                distrSheet.Columns[7].ColumnWidth = 10;     // G 列: 报出
                distrSheet.Columns[8].ColumnWidth = 10;     // H 列: 备注
                distrSheet.Columns[9].ColumnWidth = 6;      // I 列: 单位
                distrSheet.Columns[10].ColumnWidth = 6;     // J 列: 类别
                distrSheet.Columns[11].ColumnWidth = 9;     // K 列: 元件总数
                // 各箱柜列 (L列向右) 设为 8.5
                for (int c = fixedColCount + 1; c <= totalMatrixCols; c++)
                {
                    distrSheet.Columns[c].ColumnWidth = 8.5;
                }

                // 激活并选中【元件汇总分布表】
                distrSheet.Activate();

                // 冻结前 8 行表头 (1~8 行为表头与柜号，第 9 行起为元器件数据)
                try
                {
                    // 获取当前 Excel 活动窗口
                    dynamic win = app.ActiveWindow;
                    if (win != null)
                    {
                        // 先解除历史冻结状态以保证窗口干净
                        win.FreezePanes = false;
                        // 视口滚动复位至第 1 行第 1 列
                        win.ScrollRow = 1;
                        win.ScrollColumn = 1;
                        // 设定在第 8 行下方拆分窗格
                        win.SplitRow = rowCompHeader;
                        // 不进行列拆分
                        win.SplitColumn = 0;
                        // 锁定开启冻结窗格
                        win.FreezePanes = true;
                    }
                }
                catch (Exception ex)
                {
                    // 记录冻结窗格失败日志
                    LogHelper.WriteLog($"[分布调价] 冻结前8行表头窗格异常: {ex.Message}");
                }

                distrSheet.Cells[rowDataStart, 7].Select(); // 选中第一个报出单价单元格 (G9)

                // 恢复屏幕刷新与提示
                app.ScreenUpdating = true;
                app.DisplayAlerts = true;

                // 成功返回
                return true;
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[分布调价] 生成材料分布表发生严重异常: {ex.Message}\r\n{ex.StackTrace}");
                return false;
            }
            finally
            {
                try
                {
                    dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                    if (app != null)
                    {
                        app.ScreenUpdating = true;
                        app.DisplayAlerts = true;
                    }
                }
                catch { }
            }
        }

        /// <summary>
        /// 箱柜反向回写元器件项实体 (供分布调价反向回写精准匹配各柜数量与参数)
        /// </summary>
        private class CabinetUpdateComponentItem
        {
            // 元件名称
            public string Name { get; set; } = string.Empty;
            // 规格型号
            public string Model { get; set; } = string.Empty;
            // 计量单位
            public string Unit { get; set; } = "个";
            // 生产厂家
            public string Manufacturer { get; set; } = string.Empty;
            // 单价
            public decimal UnitPrice { get; set; } = 0;
            // 表价/面价 (对应分布表 E 列)
            public decimal ListPrice { get; set; } = 0;
            // 折扣系数 (对应分布表 F 列)
            public decimal Discount { get; set; } = 1.0m;
            // 该箱柜在分布表中配置的单台数量
            public decimal Quantity { get; set; } = 0;
            // 是否在分布表单元格中具体填写了有效数量
            public bool HasQuantitySpecified { get; set; } = false;
            // 排序ID (对应分布表 A 列，支持任意小数)
            public double SortId { get; set; } = 0;
            // 备注说明 (对应分布表 H 列)
            public string Remark { get; set; } = string.Empty;
            // 隐藏合并主键 (对应分布表右侧隐藏“合并主键”列)
            public string MergeKey { get; set; } = string.Empty;
            // 该分布项是否已在阶段 1 匹配认领，防止重复认领或在阶段 2 误当新增项
            public bool IsConsumed { get; set; } = false;
        }

        /// <summary>
        /// 核心服务：从【材料分布表】反向一键更新调价与数量数据到所有分类工作表各箱柜明细中 (支持数量修改与自动插入新增行)
        /// </summary>
        public static DistributionUpdateResult UpdateFromComponentDistributionSheet(DistributionUpdateOptions options, Action<int, string>? progressCallback = null)
        {
            var result = new DistributionUpdateResult();
            // 暂存 Excel 原始计算模式 (用于异常与正常结束时的可靠恢复)
            dynamic? prevCalc = null;
            // 暂存 Excel 原始事件启用状态
            bool prevEvents = true;

            try
            {
                // 发送初始进度通知 (5%)
                progressCallback?.Invoke(5, "正在获取 Excel 实例并定位【元件汇总分布表】...");

                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null)
                {
                    result.Message = "无法获取 Excel 应用程序实例";
                    return result;
                }

                dynamic activeWb = app.ActiveWorkbook;
                if (activeWb == null)
                {
                    result.Message = "未打开有效的工作簿";
                    return result;
                }

                // 1. 定位【元件汇总分布表】
                dynamic? distrSheet = null;
                foreach (dynamic ws in activeWb.Worksheets)
                {
                    if (string.Equals(Convert.ToString(ws.Name)?.Trim(), DistributionSheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        distrSheet = ws;
                        break;
                    }
                }

                if (distrSheet == null)
                {
                    result.Message = $"当前工作簿中未找到【{DistributionSheetName}】，请先生成分布表";
                    return result;
                }

                // 发送解析数据中进度通知 (8%)
                progressCallback?.Invoke(8, "正在读取并解析【元件汇总分布表】调价数据...");

                // 2. 从【元件汇总分布表】中动态定位元器件表头行 (自适应第 8 行与历史排版)
                int rowCompHeader = 8;
                // 遍历前 25 行寻找“元件名称”所在行
                for (int r = 1; r <= 25; r++)
                {
                    string bVal = Convert.ToString(distrSheet.Cells[r, 2].Value)?.Trim() ?? "";
                    string aVal = Convert.ToString(distrSheet.Cells[r, 1].Value)?.Trim() ?? "";
                    if (bVal.Contains("元件名称") || aVal.Contains("元件名称") || aVal.Contains("排序ID"))
                    {
                        rowCompHeader = r;
                        break;
                    }
                }

                // 动态推导各行物理行号 (新版标准: rowCompHeader = 8)
                int rowCabSeq = Math.Max(1, rowCompHeader - 7);     // 柜序号行 (第 1 行)
                int rowCabSheet = Math.Max(1, rowCompHeader - 6);   // 所属分类行 (第 2 行)
                int rowCabNo = Math.Max(1, rowCompHeader - 3);      // 箱柜柜号行 (第 5 行)
                int rowCabQty = Math.Max(1, rowCompHeader - 1);     // 箱柜数量行 (第 7 行)
                int rowDataStart = rowCompHeader + 1;               // 元器件数据起始行 (第 9 行)

                dynamic usedRange = distrSheet.UsedRange;
                int lastRow = usedRange.Rows.Count + usedRange.Row - 1;

                // 如果末尾行为总合计行，排除之
                string lastCellText = Convert.ToString(distrSheet.Cells[lastRow, 1].Value)?.Trim() ?? "";
                if (lastCellText.Contains("合计"))
                {
                    lastRow--;
                }

                if (lastRow < rowDataStart)
                {
                    result.Message = "【元件汇总分布表】中未提取到有效的元器件调价数据";
                    return result;
                }

                // 确定左侧固定列数: 11列 (A~K列，见截图设计)
                int fixedColCount = 11;
                // 检测使用区域总列数
                int totalUsedCols = distrSheet.UsedRange.Columns.Count + distrSheet.UsedRange.Column - 1;

                // 严格定位第 8 行右侧隐藏“合并主键”列，缺失时（旧版分布表）直接报错退出
                int mergeKeyCol = LocateDistributionMergeKeyColumn(distrSheet, rowCompHeader, totalUsedCols, fixedColCount);
                if (mergeKeyCol <= fixedColCount)
                {
                    result.Message = "当前【元件汇总分布表】缺少隐藏合并主键列（可能为旧版分布表），请重新生成分布表后再执行一键更新！";
                    return result;
                }

                // 严格读取并校验构建配置 JSON（第 1 行合并主键列），缺失或损坏直接报错拒绝旧逻辑兜底
                DistributionBuildConfig? buildConfig = null;
                try
                {
                    string rawCfg = Convert.ToString(distrSheet.Cells[1, mergeKeyCol].Value2)?.Trim() ?? string.Empty;
                    if (!string.IsNullOrWhiteSpace(rawCfg))
                    {
                        buildConfig = System.Text.Json.JsonSerializer.Deserialize<DistributionBuildConfig>(rawCfg);
                    }
                }
                catch
                {
                    // 反序列化异常置空以触发下方严格报错
                    buildConfig = null;
                }

                if (buildConfig == null)
                {
                    result.Message = "当前【元件汇总分布表】缺少构建配置，请重新生成分布表后再执行一键更新！";
                    return result;
                }

                // 获取生成分布表时使用的合并条件与参与分类表
                var mergeCond = buildConfig.MergeConditions ?? new DistributionMergeConditionsDto();
                // 严格界定箱柜列范围：L 列 (fixedColCount + 1) 至 合并主键列前 1 列
                int cabEndCol = mergeKeyCol - 1;
                int totalCabCols = Math.Max(0, cabEndCol - fixedColCount);

                // 存储横向箱柜列元数据列表
                var cabColumns = new List<CabinetColumnInfo>();

                if (totalCabCols > 0)
                {
                    string startCabColLetter = GetExcelColumnLetter(fixedColCount + 1);
                    string endCabColLetter = GetExcelColumnLetter(cabEndCol);
                    // 批量读取箱柜表头: 柜序号(行1)、所属分类(行2)、箱柜数量(行7)、柜号(行5)等 (规则 7)
                    object[,] headerMatrix = (object[,])distrSheet.Range[$"{startCabColLetter}1:{endCabColLetter}{rowCabQty}"].Value2;

                    for (int c = 1; c <= totalCabCols; c++)
                    {
                        // 提取第 1 行柜序号 (如 1, 2, 3...)
                        int seq = c;
                        int.TryParse(Convert.ToString(headerMatrix[rowCabSeq, c]), out seq);
                        // 提取第 2 行所属分类 (如 20)
                        string sName = Convert.ToString(headerMatrix[rowCabSheet, c])?.Trim() ?? "";
                        // 提取第 5 行箱柜柜号 (如 AL21)
                        string cNo = Convert.ToString(headerMatrix[rowCabNo, c])?.Trim() ?? "";
                        // 提取第 7 行箱柜台数
                        int q = 1;
                        int.TryParse(Convert.ToString(headerMatrix[rowCabQty, c]), out q);

                        cabColumns.Add(new CabinetColumnInfo
                        {
                            Index = c - 1,
                            Seq = seq,
                            SheetName = sName,
                            Quantity = q > 0 ? q : 1,
                            CabinetNo = cNo
                        });
                    }
                }

                // 预先重算分布表以确保 A 列自适应行号公式与 SUMPRODUCT 处于最新计算结果状态
                try
                {
                    // 触发单表公式刷新重算
                    distrSheet.Calculate();
                }
                catch { }

                // 一次性读取数据大矩阵 (从 A9 到隐藏合并主键列) (规则 7)
                string maxDataColLetter = GetExcelColumnLetter(mergeKeyCol);
                object[,] distrMatrix = (object[,])distrSheet.Range[$"A{rowDataStart}:{maxDataColLetter}{lastRow}"].Value2;
                int totalCompRows = lastRow - rowDataStart + 1;

                // 统计成功解析的数据行数量
                int parsedRowCount = 0;
                // 记录分布表每行顺序与名称，供开启「记住当前顺序」时增量保存到默认排序表
                var parsedOrderRows = new List<(double sortId, int rowIdx, string name)>();
                // 按用户建议采用极简标准单一字典映射键: $"所属分类|柜序号|柜号" (如 "20|1|AL21")
                var cabSpecificComponentsMap = new Dictionary<string, List<CabinetUpdateComponentItem>>(StringComparer.OrdinalIgnoreCase);

                for (int r = 1; r <= totalCompRows; r++)
                {
                    // A 列: 排序ID (第 1 列)
                    double sortId = r;
                    double.TryParse(Convert.ToString(distrMatrix[r, 1]), out sortId);

                    // B 列: 元件名称 (第 2 列)
                    string name = Convert.ToString(distrMatrix[r, 2])?.Trim() ?? "";
                    // C 列: 型号规格 (第 3 列)
                    string model = Convert.ToString(distrMatrix[r, 3])?.Trim() ?? "";
                    // D 列: 生产厂家 (第 4 列)
                    string mfg = Convert.ToString(distrMatrix[r, 4])?.Trim() ?? "";
                    // E 列: 表价 (第 5 列)
                    decimal listPrice = 0;
                    decimal.TryParse(Convert.ToString(distrMatrix[r, 5]), out listPrice);
                    // F 列: 折扣 (第 6 列)
                    decimal discount = 1.0m;
                    if (decimal.TryParse(Convert.ToString(distrMatrix[r, 6]), out decimal dc) && dc > 0) discount = dc;
                    // G 列: 报出单价 (第 7 列，核心调价输入列)
                    decimal unitPrice = 0;
                    decimal.TryParse(Convert.ToString(distrMatrix[r, 7]), out unitPrice);
                    // H 列: 备注 (第 8 列)
                    string remark = Convert.ToString(distrMatrix[r, 8])?.Trim() ?? "";
                    // I 列: 单位 (第 9 列)
                    string unit = Convert.ToString(distrMatrix[r, 9])?.Trim() ?? "个";
                    // 右侧隐藏列: 合并主键 (手工插入的新行此处为空，合法进入新增逻辑)
                    string mergeKey = distrMatrix.GetLength(1) >= mergeKeyCol
                        ? (Convert.ToString(distrMatrix[r, mergeKeyCol])?.Trim() ?? string.Empty)
                        : string.Empty;

                    // 名称、型号与主键均为空的行跳过
                    if (string.IsNullOrWhiteSpace(name) && string.IsNullOrWhiteSpace(model) && string.IsNullOrWhiteSpace(mergeKey))
                    {
                        continue;
                    }

                    // 累加有效解析行数
                    parsedRowCount++;
                    // 记录有效行排序权重与元件名称，用于后续联动更新默认名称排序表
                    if (!string.IsNullOrWhiteSpace(name))
                    {
                        parsedOrderRows.Add((sortId, r, name));
                    }

                    // 遍历横向箱柜列，提取该器件在各箱柜的单台数量并归集至 $"所属分类|柜序号|柜号" 字典中
                    for (int c = 0; c < cabColumns.Count; c++)
                    {
                        // 获取当前横向箱柜列信息
                        var colInfo = cabColumns[c];
                        // 组装极简单一字典键: $"所属分类|柜序号|柜号" (如 "20|1|AL21")
                        string key = $"{colInfo.SheetName}|{colInfo.Seq}|{colInfo.CabinetNo}";
                        if (!cabSpecificComponentsMap.TryGetValue(key, out var compList))
                        {
                            compList = new List<CabinetUpdateComponentItem>();
                            cabSpecificComponentsMap[key] = compList;
                        }

                        // 从二维大矩阵中提取该元器件在当前箱柜列填写的数量值
                        object qObj = distrMatrix[r, fixedColCount + 1 + c];
                        decimal parsedQty = 0;
                        bool hasQty = false;
                        // 判断单元格是否填写了非空有效内容
                        if (qObj != null && !string.IsNullOrWhiteSpace(Convert.ToString(qObj)))
                        {
                            // 解析填写的单台数量数值
                            if (decimal.TryParse(Convert.ToString(qObj), out parsedQty))
                            {
                                hasQty = true;
                            }
                        }

                        // 将解析出的用量与调价属性存入字典列表中
                        compList.Add(new CabinetUpdateComponentItem
                        {
                            // 器件名称
                            Name = name,
                            // 规格型号
                            Model = model,
                            // 计量单位
                            Unit = string.IsNullOrWhiteSpace(unit) ? "个" : unit,
                            // 生产厂家
                            Manufacturer = mfg,
                            // 报出单价
                            UnitPrice = unitPrice,
                            // 表价
                            ListPrice = listPrice,
                            // 折扣
                            Discount = discount,
                            // 备注说明
                            Remark = remark,
                            // 隐藏合并主键 (手工新增行此值为空)
                            MergeKey = mergeKey,
                            // 单台数量
                            Quantity = parsedQty,
                            // 是否明确填写了数量 (未填写为空删除，填0保留)
                            HasQuantitySpecified = hasQty,
                            // 排序权重 ID
                            SortId = sortId
                        });
                    }
                }

                if (parsedRowCount == 0)
                {
                    result.Message = "【元件汇总分布表】中未能解析出有效调价规则项";
                    return result;
                }

                // 3. 冻结计算、事件与屏幕刷新以极致提升反向回写性能 (核心性能优化)
                try
                {
                    // 记录原有计算模式
                    prevCalc = app.Calculation;
                }
                catch { }
                try
                {
                    // 记录原有事件启用状态
                    prevEvents = app.EnableEvents;
                }
                catch { }

                try
                {
                    // 强制设为手动计算，避免每次写入单元格或插入行时 Excel 在后台触发全簿公式重算风暴
                    app.Calculation = -4135; // XlCalculation.xlCalculationManual
                }
                catch { }

                try
                {
                    // 禁用事件触发，杜绝 COM 内部监听频繁响应
                    app.EnableEvents = false;
                }
                catch { }

                // 禁用屏幕刷新与系统提示弹窗
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;

                // 从分布表箱柜列中提取涉及的有效目标分类工作表名称集合
                // 按分布表横向箱柜列分类表出现的次序收集目标分类表，确保从左到右严格一致
                var orderedSheetNames = cabColumns
                    .Select(c => c.SheetName)
                    .Where(s => !string.IsNullOrWhiteSpace(s))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();

                // 收集工作簿中实际存在的有效目标工作表列表，跳过所有无关表
                var validTargetSheets = new List<dynamic>();
                foreach (string sName in orderedSheetNames)
                {
                    try
                    {
                        dynamic ws = activeWb.Worksheets[sName];
                        if (ws != null && !string.Equals(sName, DistributionSheetName, StringComparison.OrdinalIgnoreCase))
                        {
                            validTargetSheets.Add(ws);
                        }
                    }
                    catch { }
                }

                // 预先统计总箱柜数以计算平滑进度
                int totalCabCountAcrossSheets = 0;
                // 缓存各表的有效箱柜列表映射 (使用正确的 CabinetAnchorModel 类型)
                var sheetCabMap = new Dictionary<string, List<KeyValuePair<int, Models.CabinetAnchorModel>>>(StringComparer.OrdinalIgnoreCase);
                // 遍历目标表执行自愈并统计箱柜
                foreach (dynamic sheet in validTargetSheets)
                {
                    // 提取表名
                    string sName = Convert.ToString(sheet.Name)?.Trim() ?? "";
                    // 严格遵守规则 8：在回写前显式调用自愈校准箱柜名称
                    Tool.FixAndFillCabinetNamesForSheet(sheet);
                    // 获取当前工作表的有效箱柜列表
                    var validCabs = Tool.GetSheetValidCabinets(sheet, activeWb);
                    // 登记字典缓存
                    sheetCabMap[sName] = validCabs;
                    // 累加总箱柜台数
                    totalCabCountAcrossSheets += validCabs.Count;
                }

                int updatedSheetCount = 0;
                int updatedCabCount = 0;
                int updatedCompCount = 0;
                int currentCabIndex = 0;

                // 收集所有发生更新的箱柜差量切片 (用于支持整簿跨表跨箱柜一键撤销与还原)
                var undoSlices = new List<DistributionCabinetSlice>();

                // 4. 仅遍历涉及的目标分类工作表并精准回写 (避免对无关表执行空转)
                foreach (dynamic sheet in validTargetSheets)
                {
                    string sheetName = Convert.ToString(sheet.Name)?.Trim() ?? "";
                    if (!sheetCabMap.TryGetValue(sheetName, out var validCabinets) || validCabinets.Count == 0)
                    {
                        continue;
                    }

                    bool sheetModified = false;

                    // 遍历工作表下的每个箱柜 (按从上到下明细物理顺序)
                    foreach (var cabEntry in validCabinets)
                    {
                        // 递增全局柜序号计数器 (1, 2, 3... 对应分布表第 1 行柜序号)
                        currentCabIndex++;
                        // 提取箱柜锚点数据
                        var anchor = cabEntry.Value;
                        // 校验明细行与小计行有效性
                        if (anchor.Det == null || anchor.Subsum == null) continue;

                        int detRow = Convert.ToInt32(anchor.Det.Row);
                        int subsumRow = Convert.ToInt32(anchor.Subsum.Row);
                        int compStartRow = detRow + 2;
                        int compEndRow = subsumRow - 1;
                        // 计算当前箱柜明细表头行 (detRow + 1)，用于生成动态序号公式 =ROW()-ROW(A${headerRow})
                        int headerRow = detRow + 1;

                        if (compEndRow < compStartRow) continue;

                        // 提取箱柜柜号与顶部汇总行 A 列真实序号
                        string cabNo = "";
                        // 分类明细顶部汇总行 A 列真实序号
                        int cabSeqInSheet = 0;

                        if (anchor.Sum != null)
                        {
                            // 汇总行存在时从汇总行提取柜号 (B列) 与 A 列序号 (规则 7)
                            int sumRow = Convert.ToInt32(anchor.Sum.Row);
                            object aVal = sheet.Cells[sumRow, 1].Value;
                            if (aVal != null && int.TryParse(Convert.ToString(aVal)?.Trim(), out int parsedSeq) && parsedSeq > 0)
                            {
                                cabSeqInSheet = parsedSeq;
                            }
                            cabNo = Convert.ToString(sheet.Cells[sumRow, 2].Value)?.Trim() ?? "";
                        }
                        if (string.IsNullOrWhiteSpace(cabNo))
                        {
                            // 汇总行无柜号时从明细行提取
                            cabNo = Convert.ToString(sheet.Cells[detRow, 2].Value)?.Trim() ?? "";
                        }

                        // 规则 9: 不需要考虑兼容的情况，若分类表顶部汇总行 A 列缺少有效数字序号，坚决不做盲目兜底，直接返回错误提示前端告警
                        if (cabSeqInSheet <= 0)
                        {
                            // 格式化当前箱柜名称标签
                            string cabDisplay = string.IsNullOrWhiteSpace(cabNo) ? $"第 {currentCabIndex} 柜" : cabNo;
                            // 标记执行失败
                            result.Success = false;
                            // 组装具体告警提示信息，明确指出工作表与箱柜位置，提示用户到分类表中补齐 A 列序号
                            result.Message = $"【分布调价同步失败】分类工作表【{sheetName}】中的箱柜【{cabDisplay}】顶部汇总行 A 列缺少有效数字序号，请在分类表中补齐 A 列序号后重试！";
                            return result;
                        }

                        // 计算当前箱柜进度百分比 (10% ~ 90%)
                        int cabProgress = totalCabCountAcrossSheets > 0
                            ? 10 + (int)Math.Round((double)currentCabIndex / totalCabCountAcrossSheets * 80.0)
                            : 50;
                        // 触发进度回调通知前端当前正在更新的工作表与箱柜号
                        progressCallback?.Invoke(cabProgress, $"正在更新: [{sheetName}] - {cabNo} ({currentCabIndex}/{totalCabCountAcrossSheets})...");

                        // 采用极简标准单一字典映射键: $"所属分类|柜序号|柜号" (如 "20|1|AL21")，其中柜序号直接对应顶部汇总 A 列序号
                        string cabKey = $"{sheetName}|{cabSeqInSheet}|{cabNo}";
                        cabSpecificComponentsMap.TryGetValue(cabKey, out var expectedCompItems);

                        // 重置该箱柜所有分布项的消费认领状态，确保状态纯净
                        if (expectedCompItems != null)
                        {
                            // 遍历条目重置消费标记
                            foreach (var item in expectedCompItems)
                            {
                                item.IsConsumed = false;
                            }
                        }

                        int cabRowsCount = compEndRow - compStartRow + 1;
                        // 一次性读取该箱柜的全部 30 列区域公式与值矩阵 (覆盖 A 列至 AD 列 CAD 句柄，规则 7)
                        dynamic compRange = sheet.Range[$"A{compStartRow}:AD{compEndRow}"];
                        object[,] compMatrix = (object[,])compRange.Formula;
                        object[,] compValMatrix = (object[,])compRange.Value2;
                        // 克隆修改前的完整 30 列公式矩阵，作为撤销时的底层快照 (包含原序号、原单价公式、原合价公式等)
                        object[,] origFormulaMatrix = (object[,])compMatrix.Clone();
                        // 记录更新前的关键行号
                        int origCompEndRow = compEndRow;
                        int origSubsumRow = subsumRow;
                        int insertedRowCount = 0;
                        int insertedRowStart = 0;
                        bool cabModified = false;

                        // 记录可用空白行相对索引列表 (1..cabRowsCount)
                        var availableEmptyRowIndices = new List<int>();
                        // 记录箱柜内首次出现的器件合并主键与对应主行行号 (用于合并相同元器件)
                        var primaryRowMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                        // 记录相对行号到分布表 SortId 的映射，供阶段 3 精准重排使用
                        var rowSortIdMap = new Dictionary<int, double>();
                        // 判定是否执行合并相同元件：未勾选“不合并相同元件”时默认合并
                        bool shouldMergeSameBom = options == null || !options.NotMergeSameBom;

                        // 1. 扫描并更新已有行
                        for (int r = 1; r <= cabRowsCount; r++)
                        {
                            // 提取明细表现有行器件名称 (B列)、型号 (C列)、厂家 (D列)、备注 (I列)、表价 (M列)、方案名 (AC列)
                            string cName = Convert.ToString(compValMatrix[r, 2])?.Trim() ?? "";
                            string cModel = Convert.ToString(compValMatrix[r, 3])?.Trim() ?? "";
                            string cMfg = Convert.ToString(compValMatrix[r, 4])?.Trim() ?? "";
                            string cRemark = Convert.ToString(compValMatrix[r, 9])?.Trim() ?? "";
                            decimal cListPriceM = ParseListPriceM(compValMatrix[r, 13], compMatrix[r, 13]);
                            string cTemplateName = compValMatrix.GetLength(1) >= 29
                                ? (Convert.ToString(compValMatrix[r, 29])?.Trim() ?? "")
                                : "";

                            // 识别空白行并记录
                            if (string.IsNullOrWhiteSpace(cName) && string.IsNullOrWhiteSpace(cModel))
                            {
                                // 登记可用空白行索引
                                availableEmptyRowIndices.Add(r);
                                continue;
                            }

                            // 调用统一口径构造明细行合并主键，供相同元件合并及隐藏列匹配共用
                            string rowKey = BuildDistributionMergeKey(mergeCond, cName, cModel, cMfg, cListPriceM, cRemark, cTemplateName);

                            // 若启用了合并相同元件，且前面已经登记过该相同主键的主行
                            if (shouldMergeSameBom && primaryRowMap.TryGetValue(rowKey, out int mainR))
                            {
                                // 提取重复行的 CAD 句柄 (AD 列，第 30 列)
                                string subHandle = Convert.ToString(compMatrix[r, 30])?.Trim() ?? "";
                                // 提取主行的 CAD 句柄
                                string mainHandle = Convert.ToString(compMatrix[mainR, 30])?.Trim() ?? "";

                                // 若重复行有 CAD 句柄，将其安全追加合并至主行 AD 列，杜绝句柄丢失
                                if (!string.IsNullOrWhiteSpace(subHandle))
                                {
                                    if (string.IsNullOrWhiteSpace(mainHandle))
                                    {
                                        // 主行无句柄直接继承
                                        compMatrix[mainR, 30] = subHandle;
                                    }
                                    else
                                    {
                                        // 拆分现有句柄以去重
                                        var existingHandles = mainHandle.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
                                            .Select(h => h.Trim())
                                            .ToList();
                                        if (!existingHandles.Contains(subHandle))
                                        {
                                            // 逗号拼接追加句柄
                                            compMatrix[mainR, 30] = $"{mainHandle},{subHandle}";
                                        }
                                    }
                                }

                                // 清空当前重复行的全部 30 列数据 (实现合并消除重复行)
                                for (int col = 1; col <= 30; col++)
                                {
                                    compMatrix[r, col] = "";
                                }

                                // 将清空后的重复行登记为可用空行
                                availableEmptyRowIndices.Add(r);
                                cabModified = true;
                                updatedCompCount++;
                                continue;
                            }

                            // 登记该元器件首次出现的主行索引 (供后续相同元器件合并)
                            if (shouldMergeSameBom)
                            {
                                primaryRowMap[rowKey] = r;
                            }

                            // 仅通过隐藏合并主键精确匹配当前箱柜分布项（手工插入行因 MergeKey 为空不参与阶段 1 匹配）
                            CabinetUpdateComponentItem? matchedExpected = null;
                            if (expectedCompItems != null)
                            {
                                // 合并模式要求未被消费认领；不合并模式允许箱柜内多行同主键复用同一分布项
                                matchedExpected = expectedCompItems.FirstOrDefault(item =>
                                    !string.IsNullOrWhiteSpace(item.MergeKey) &&
                                    (!shouldMergeSameBom || !item.IsConsumed) &&
                                    string.Equals(item.MergeKey, rowKey, StringComparison.OrdinalIgnoreCase));
                            }

                            if (matchedExpected != null)
                            {
                                // 立即标记为已消费认领，防止后续重复认领或在阶段 2 被当成新增项
                                matchedExpected.IsConsumed = true;

                                // 🌟 核心践行截图红字规范：*更新到项目时，数量为空删除，为0保留
                                if (!matchedExpected.HasQuantitySpecified)
                                {
                                    // 单元格为空：在该箱柜中删除该器件 (清空整行全部 30 列单元格内容)
                                    for (int col = 2; col <= 30; col++)
                                    {
                                        compMatrix[r, col] = "";
                                    }

                                    // 登记清空后的可用空白行
                                    availableEmptyRowIndices.Add(r);
                                    cabModified = true;
                                    updatedCompCount++;
                                }
                                else
                                {
                                    // 当前元器件对应的工作表实际物理行号
                                    int physRow = compStartRow + r - 1;

                                    // 回写元件名称 (若分布表中填写或修改了有效名称，B列第2列)
                                    if (!string.IsNullOrWhiteSpace(matchedExpected.Name))
                                    {
                                        // 赋值回写至明细矩阵第2列(B列)
                                        compMatrix[r, 2] = matchedExpected.Name;
                                    }

                                    // 回写新规格型号 (若修改了，C列第3列)
                                    if (!string.IsNullOrWhiteSpace(matchedExpected.Model))
                                    {
                                        compMatrix[r, 3] = matchedExpected.Model;
                                    }

                                    // 回写生产厂家 (D列第4列，取消防空处理允许清空覆盖原厂家)
                                    compMatrix[r, 4] = matchedExpected.Manufacturer;

                                    // 回写单位 (E列第5列，非空回写)
                                    if (!string.IsNullOrWhiteSpace(matchedExpected.Unit))
                                    {
                                        compMatrix[r, 5] = matchedExpected.Unit;
                                    }

                                    // 回写备注 (I列第9列，允许空覆盖)
                                    compMatrix[r, 9] = matchedExpected.Remark;

                                    // 数量更新策略：
                                    // 若允许合并 (shouldMergeSameBom)，主行采用分布表中聚合总数量；
                                    // 若用户勾选了“不合并相同元件”，则保持当前行原有的数量不变，仅调价。
                                    if (shouldMergeSameBom)
                                    {
                                        // 采用分布表聚合总数量
                                        compMatrix[r, 6] = matchedExpected.Quantity;
                                    }

                                    // 核心调价公式回写：将单价沉淀至 M 列表价 (索引 13)，折扣写入 N 列 (索引 14)
                                    decimal listPrice = matchedExpected.ListPrice > 0 ? matchedExpected.ListPrice : matchedExpected.UnitPrice;
                                    if (listPrice > 0) compMatrix[r, 13] = (double)listPrice;
                                    if (matchedExpected.Discount > 0) compMatrix[r, 14] = (double)matchedExpected.Discount;
                                    // 补齐 L 列 (报出系数，索引 12) 默认值
                                    string lVal = Convert.ToString(compMatrix[r, 12])?.Trim() ?? "";
                                    if (string.IsNullOrWhiteSpace(lVal) || lVal == "0") compMatrix[r, 12] = 1;

                                    // G 列 (索引 7): 保持并恢复标准联动单价公式 =ROUND(M*L*N, 2)
                                    compMatrix[r, 7] = $"=IF(AND(B{physRow}=\"\",C{physRow}=\"\"),\"\",ROUND(M{physRow}*L{physRow}*N{physRow},2))";
                                    // H 列 (索引 8): 保持标准销售总价联动公式 =ROUND(F*G, 2)
                                    compMatrix[r, 8] = $"=IF(AND(B{physRow}=\"\",C{physRow}=\"\"),\"\",ROUND(F{physRow}*G{physRow},2))";
                                    // J 列 (索引 10): 保持标准成本单价联动公式 =ROUND(M*N, 2)
                                    compMatrix[r, 10] = $"=IF(AND(B{physRow}=\"\",C{physRow}=\"\"),\"\",ROUND(M{physRow}*N{physRow},2))";
                                    // K 列 (索引 11): 保持标准成本总价联动公式 =ROUND(J*F, 2)
                                    compMatrix[r, 11] = $"=IF(AND(B{physRow}=\"\",C{physRow}=\"\"),\"\",ROUND(J{physRow}*F{physRow},2))";

                                    // 记录当前行对应的分布表排序ID，供阶段 3 精准重排
                                    rowSortIdMap[r] = matchedExpected.SortId;
                                    cabModified = true;
                                    updatedCompCount++;
                                }
                            }
                        }

                        // 将已有行的修改通过 Formula 一次性批量写回当前 30 列区域，确保公式 100% 存续 (规则 7)
                        compRange.Formula = compMatrix;

                        // 2. 🌟 核心处理：对于分布表中针对该箱柜有数量 (> 0) 但未在阶段 1 被消费认领的“真正新增器件”
                        if (expectedCompItems != null)
                        {
                            // 筛选当前箱柜有数量且未被消费的新增器件
                            var pendingNewItems = expectedCompItems
                                .Where(item => item.Quantity > 0 && !item.IsConsumed)
                                .ToList();

                            if (pendingNewItems.Count > 0)
                            {
                                // 计算当前元器件区域缺少多少可用空行
                                int neededRows = pendingNewItems.Count - availableEmptyRowIndices.Count;
                                if (neededRows > 0)
                                {
                                    // 记录插行起始物理行与插入行数，供撤销时倒序物理删除
                                    insertedRowStart = subsumRow;
                                    insertedRowCount = neededRows;
                                    // 严格遵守规则 6：“如果元器件数量多于区域行数，先要插入行”
                                    // 批量一次性在小计行前插入 neededRows 整行，避免循环内单行多次插入导致的反复重排与重算
                                    sheet.Range[$"{subsumRow}:{subsumRow + neededRows - 1}"].Insert(-4121); // xlDown 批量插入新行

                                    // 将新插入的多行相对行号追加登记为可用空行
                                    for (int i = 0; i < neededRows; i++)
                                    {
                                        // 计算插入行相对元器件起始行的索引
                                        int newRelIdx = (subsumRow + i) - compStartRow + 1;
                                        // 登记为可用空行
                                        availableEmptyRowIndices.Add(newRelIdx);
                                    }

                                    // 插入行后元器件终止行与小计行顺延
                                    compEndRow += neededRows;
                                    subsumRow += neededRows;
                                }

                                // 遍历逐个追加新增器件到可用空行中
                                foreach (var newItem in pendingNewItems)
                                {
                                    // 标记消费状态
                                    newItem.IsConsumed = true;

                                    // 从可用空行列表中取出空行索引
                                    if (availableEmptyRowIndices.Count > 0)
                                    {
                                        // 提取并移出第一个空行
                                        int emptyIdx = availableEmptyRowIndices[0];
                                        availableEmptyRowIndices.RemoveAt(0);

                                        // 计算目标物理行号
                                        int targetRow = compStartRow + emptyIdx - 1;
                                        // 填入新增器件各项属性与公式 (动态使用当前箱柜表头行 headerRow)
                                        sheet.Cells[targetRow, 1].Formula = $"=ROW()-ROW(A${headerRow})";
                                        sheet.Cells[targetRow, 2].Value = newItem.Name;
                                        sheet.Cells[targetRow, 3].Value = newItem.Model;
                                        sheet.Cells[targetRow, 4].Value = newItem.Manufacturer;
                                        sheet.Cells[targetRow, 5].Value = newItem.Unit;
                                        sheet.Cells[targetRow, 6].Value = newItem.Quantity;
                                        // 补充写入 I 列备注 (第 9 列)
                                        sheet.Cells[targetRow, 9].Value = newItem.Remark;
                                        // 表价(M列)、报出系数(L列)、折扣系数(N列)规范沉淀
                                        decimal itemLp = newItem.ListPrice > 0 ? newItem.ListPrice : newItem.UnitPrice;
                                        sheet.Cells[targetRow, 13].Value = (double)itemLp;
                                        sheet.Cells[targetRow, 12].Value = 1;
                                        sheet.Cells[targetRow, 14].Value = (double)(newItem.Discount > 0 ? newItem.Discount : 1.0m);
                                        // G/H/J/K 列标准联动公式
                                        sheet.Cells[targetRow, 7].Formula = $"=IF(AND(B{targetRow}=\"\",C{targetRow}=\"\"),\"\",ROUND(M{targetRow}*L{targetRow}*N{targetRow},2))";
                                        sheet.Cells[targetRow, 8].Formula = $"=IF(AND(B{targetRow}=\"\",C{targetRow}=\"\"),\"\",ROUND(F{targetRow}*G{targetRow},2))";
                                        sheet.Cells[targetRow, 10].Formula = $"=IF(AND(B{targetRow}=\"\",C{targetRow}=\"\"),\"\",ROUND(M{targetRow}*N{targetRow},2))";
                                        sheet.Cells[targetRow, 11].Formula = $"=IF(AND(B{targetRow}=\"\",C{targetRow}=\"\"),\"\",ROUND(J{targetRow}*F{targetRow},2))";
                                        sheet.Cells[targetRow, 17].Value = "元件";

                                        // 记录新增行的 SortId 供阶段 3 排序使用
                                        rowSortIdMap[emptyIdx] = newItem.SortId;
                                        cabModified = true;
                                        updatedCompCount++;
                                    }
                                }
                            }
                        }

                        // 3. 元器件行紧凑排版与重排序 (第一行主元器件固定不动，空行整齐沉底，30列全数据联动)
                        // 条件：若勾选了调整排序，或者执行了相同元件合并，则触发紧凑规整与排版
                        bool needReorder = options != null && options.UpdateBomOrder;
                        if ((needReorder || shouldMergeSameBom) && cabModified && compEndRow >= compStartRow)
                        {
                            try
                            {
                                int currentCompRows = compEndRow - compStartRow + 1;
                                // 只有当行数大于 1 时才有排版必要 (第一行主开关保持不动，仅对从第 2 行起的元件整理)
                                if (currentCompRows > 1)
                                {
                                    // 一次性读取整整 30 列公式矩阵 (从 A 列至 AD 列 CAD 句柄，规则 7)
                                    dynamic fullCompRange = sheet.Range[$"A{compStartRow}:AD{compEndRow}"];
                                    object[,] fullMatrix = (object[,])fullCompRange.Formula;

                                    // 收集从第 2 行起的有效元器件 (第 1 行主器件保留原位，不参与排序)
                                    var validTailRows = new List<(double sortId, object[] rowCells)>();

                                    // 从第 2 行遍历至末尾
                                    for (int r = 2; r <= currentCompRows; r++)
                                    {
                                        string cName = Convert.ToString(fullMatrix[r, 2])?.Trim() ?? "";
                                        string cModel = Convert.ToString(fullMatrix[r, 3])?.Trim() ?? "";
                                        // 过滤合并或删除后的空白行
                                        if (string.IsNullOrWhiteSpace(cName) && string.IsNullOrWhiteSpace(cModel)) continue;

                                        // 完整提取该行的全部 30 列数据 (保证 AD 列 CAD 句柄及右侧所有属性完整跟随平移)
                                        object[] rowCells = new object[30];
                                        for (int c = 0; c < 30; c++)
                                        {
                                            rowCells[c] = fullMatrix[r, c + 1];
                                        }

                                        // 确定该元件的排序权重 (勾选排序优先读取行映射 SortId，未命中再回退分布表匹配)
                                        double itemSortId = needReorder ? 999999 + r : r;
                                        if (needReorder)
                                        {
                                            if (rowSortIdMap.TryGetValue(r, out double mappedSortId) && mappedSortId > 0)
                                            {
                                                itemSortId = mappedSortId;
                                            }
                                            else if (expectedCompItems != null)
                                            {
                                                // 兜底按名称与型号匹配分布表排序 ID
                                                var m = expectedCompItems.FirstOrDefault(it =>
                                                    string.Equals(it.Name, cName, StringComparison.OrdinalIgnoreCase) &&
                                                    string.Equals(it.Model, cModel, StringComparison.OrdinalIgnoreCase));
                                                if (m != null && m.SortId > 0) itemSortId = m.SortId;
                                            }
                                        }

                                        validTailRows.Add((itemSortId, rowCells));
                                    }

                                    // 排序整理：勾选排序按 SortId 升序，未勾选排序保持原出现顺序，空行自动沉底
                                    var sortedTailRows = validTailRows.OrderBy(v => v.sortId).ToList();

                                    // 重构 30 列大矩阵写回
                                    object[,] reorderedMatrix = new object[currentCompRows, 30];

                                    // 1. 第 1 行元器件原位保留，整行 30 列数据纹丝不动 (包含 AD 列 CAD 句柄)
                                    for (int c = 0; c < 30; c++)
                                    {
                                        reorderedMatrix[0, c] = fullMatrix[1, c + 1];
                                    }

                                    // 2. 从第 2 行开始填入排序与紧凑排列后的有效元器件
                                    int availableTailRows = currentCompRows - 1;
                                    for (int i = 0; i < availableTailRows; i++)
                                    {
                                        int destR = i + 1; // 目标行索引 (1..currentCompRows-1)
                                        if (i < sortedTailRows.Count)
                                        {
                                            // 写入有效元器件的 30 列数据
                                            var rowData = sortedTailRows[i].rowCells;
                                            for (int c = 0; c < 30; c++)
                                            {
                                                reorderedMatrix[destR, c] = rowData[c];
                                            }
                                        }
                                        else
                                        {
                                            // 超出有效元件数的剩余行变为空白行 (清空整行 30 列，空行整齐沉底)
                                            for (int c = 0; c < 30; c++)
                                            {
                                                reorderedMatrix[destR, c] = "";
                                            }
                                        }
                                    }

                                    // 一次性批量写回 30 列大公式矩阵，防止单元格公式被降级 (规则 7)
                                    fullCompRange.Formula = reorderedMatrix;

                                    // 3. 统一批量重新灌入与校准自适应动态序号、单价公式与合价公式 (范围批量赋值，消除数十次 COM 细碎往返)
                                    object[,] formulasColA = new object[currentCompRows, 1];
                                    object[,] formulasColG = new object[currentCompRows, 1];
                                    object[,] formulasColH = new object[currentCompRows, 1];
                                    object[,] formulasColJ = new object[currentCompRows, 1];
                                    object[,] formulasColK = new object[currentCompRows, 1];

                                    // 刷新第 1 行序号、单价与合价联动公式
                                    formulasColA[0, 0] = $"=ROW()-ROW(A${headerRow})";
                                    formulasColG[0, 0] = $"=IF(AND(B{compStartRow}=\"\",C{compStartRow}=\"\"),\"\",ROUND(M{compStartRow}*L{compStartRow}*N{compStartRow},2))";
                                    formulasColH[0, 0] = $"=IF(AND(B{compStartRow}=\"\",C{compStartRow}=\"\"),\"\",ROUND(F{compStartRow}*G{compStartRow}, 2))";
                                    formulasColJ[0, 0] = $"=IF(AND(B{compStartRow}=\"\",C{compStartRow}=\"\"),\"\",ROUND(M{compStartRow}*N{compStartRow},2))";
                                    formulasColK[0, 0] = $"=IF(AND(B{compStartRow}=\"\",C{compStartRow}=\"\"),\"\",ROUND(J{compStartRow}*F{compStartRow},2))";

                                    // 刷新第 2 行起有效元器件行的序号与各项核心公式
                                    for (int i = 0; i < sortedTailRows.Count; i++)
                                    {
                                        int relIdx = 1 + i;
                                        int realR = compStartRow + relIdx;
                                        formulasColA[relIdx, 0] = $"=ROW()-ROW(A${headerRow})";
                                        formulasColG[relIdx, 0] = $"=IF(AND(B{realR}=\"\",C{realR}=\"\"),\"\",ROUND(M{realR}*L{realR}*N{realR},2))";
                                        formulasColH[relIdx, 0] = $"=IF(AND(B{realR}=\"\",C{realR}=\"\"),\"\",ROUND(F{realR}*G{realR}, 2))";
                                        formulasColJ[relIdx, 0] = $"=IF(AND(B{realR}=\"\",C{realR}=\"\"),\"\",ROUND(M{realR}*N{realR},2))";
                                        formulasColK[relIdx, 0] = $"=IF(AND(B{realR}=\"\",C{realR}=\"\"),\"\",ROUND(J{realR}*F{realR},2))";
                                    }

                                    // 清空多余沉底空行的公式，保持表格纯净
                                    for (int relIdx = 1 + sortedTailRows.Count; relIdx < currentCompRows; relIdx++)
                                    {
                                        formulasColA[relIdx, 0] = "";
                                        formulasColG[relIdx, 0] = "";
                                        formulasColH[relIdx, 0] = "";
                                        formulasColJ[relIdx, 0] = "";
                                        formulasColK[relIdx, 0] = "";
                                    }

                                    // 一次性范围批量写入 A 列序号公式、G 列单价公式、H 列合价公式、J 列成本单价公式与 K 列成本总价公式 (规则 7)
                                    sheet.Range[$"A{compStartRow}:A{compEndRow}"].Formula = formulasColA;
                                    sheet.Range[$"G{compStartRow}:G{compEndRow}"].Formula = formulasColG;
                                    sheet.Range[$"H{compStartRow}:H{compEndRow}"].Formula = formulasColH;
                                    sheet.Range[$"J{compStartRow}:J{compEndRow}"].Formula = formulasColJ;
                                    sheet.Range[$"K{compStartRow}:K{compEndRow}"].Formula = formulasColK;
                                }
                            }
                            catch (Exception ex)
                            {
                                // 记录排序与规整异常日志
                                LogHelper.WriteLog($"[分布调价] 箱柜 {cabNo} 调整元件排序/合并规整异常: {ex.Message}");
                            }
                        }

                        // 若该箱柜有元器件发生更新或新增，重新联动刷新公式 (规则 6 & 8)
                        if (cabModified)
                        {
                            int tolsumRow = anchor.Tolsum != null ? Convert.ToInt32(anchor.Tolsum.Row) : (subsumRow + 5);
                            // 触发自愈与计费联动公式刷新 (规则 8)
                            RefreshCabinetFeeAreaFormulas(sheet, detRow, compStartRow, subsumRow, tolsumRow);

                            // 重新联动总计行公式 (规则 6: Cab_Tolsum_k)
                            if (anchor.Tolsum != null)
                            {
                                // 若总计行物理位置大于小计行，联动求和
                                if (tolsumRow > subsumRow)
                                {
                                    sheet.Cells[tolsumRow, 8].Formula = $"=SUM(H{subsumRow}:H{tolsumRow - 1})";
                                }
                            }

                            sheetModified = true;
                            updatedCabCount++;

                            // 提取修改后该箱柜完整的 30 列公式矩阵快照 (覆盖 A 列至 AD 列 CAD 句柄，规则 7)
                            object[,] newFormulaMatrix = (object[,])((object[,])sheet.Range[$"A{compStartRow}:AD{compEndRow}"].Formula).Clone();

                            // 收集该箱柜的分布调价差量切片
                            undoSlices.Add(new DistributionCabinetSlice
                            {
                                // 记录工作表名称
                                SheetName = sheetName,
                                // 记录箱柜柜号
                                CabinetNo = cabNo,
                                // 记录元器件起始行
                                CompStartRow = compStartRow,
                                // 记录修改前的元器件终止行
                                OrigCompEndRow = origCompEndRow,
                                // 记录修改前的小计行
                                OrigSubsumRow = origSubsumRow,
                                // 记录插入的新行数
                                InsertedRowCount = insertedRowCount,
                                // 记录插入行的起始物理行号
                                InsertedRowStart = insertedRowStart,
                                // 记录修改后的元器件终止行
                                NewCompEndRow = compEndRow,
                                // 记录修改后的小计行
                                NewSubsumRow = subsumRow,
                                // 记录修改前的完整公式与数值快照
                                OldFormulas = origFormulaMatrix,
                                // 记录修改后的完整公式与数值快照
                                NewFormulas = newFormulaMatrix
                            });
                        }
                    }

                    if (sheetModified)
                    {
                        // 严格执行规则 8：闭环自愈校准工作表超链接与 4 个定义名称
                        Tool.FixAndFillCabinetNamesForSheet(sheet);
                        updatedSheetCount++;
                    }
                }

                // 若未能匹配到任何可更新的分类明细行，保留元件汇总分布表与窗体并明确报错提醒
                if (updatedCompCount == 0)
                {
                    result.Success = false;
                    result.Message = "未匹配到任何可更新的分类明细行，已保留【元件汇总分布表】，请检查分类表内容或重新生成分布表！";
                    return result;
                }

                // 若勾选了「记住当前顺序」，将当前分布表最终排序增量合并并写入默认名称排序表
                bool savedOrderToDefault = false;
                if (options != null && options.SaveCurrentOrder && parsedOrderRows.Count > 0)
                {
                    try
                    {
                        // 读取当前默认排序表关键词列表
                        var currentKeywords = GetDistributionNameSortKeywords();
                        // 按分布表最终排序顺序收集去重后的关键词或未收录名称
                        var orderedEntries = new List<string>();
                        var seenEntries = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        foreach (var rowOrder in parsedOrderRows.OrderBy(x => x.sortId).ThenBy(x => x.rowIdx))
                        {
                            // 匹配所属关键词；未命中时保留原名称
                            string entry = MatchDistributionSortKeyword(rowOrder.name, currentKeywords, out _, out string matchedKw)
                                ? matchedKw
                                : rowOrder.name.Trim();
                            if (!string.IsNullOrWhiteSpace(entry) && seenEntries.Add(entry))
                            {
                                orderedEntries.Add(entry);
                            }
                        }

                        // 执行智能增量合并并持久化保存
                        if (orderedEntries.Count > 0)
                        {
                            var mergedKeywords = MergeSortKeywordsIncremental(currentKeywords, orderedEntries);
                            SaveDistributionNameSortKeywords(mergedKeywords);
                            savedOrderToDefault = true;
                        }
                    }
                    catch (Exception saveOrderEx)
                    {
                        // 记录增量保存异常日志，不阻断主更新流程
                        LogHelper.WriteLog($"[分布调价] 记住当前顺序增量保存默认排序表异常: {saveOrderEx.Message}");
                    }
                }

                // 在 DisplayAlerts=false 保护下先激活首个可见分类表，再静默删除临时【元件汇总分布表】
                try
                {
                    dynamic? targetActivateSheet = null;
                    // 1. 优先从本次参与更新的可见分类表中寻找激活目标
                    foreach (dynamic candidate in validTargetSheets)
                    {
                        // -1 对应 XlSheetVisibility.xlSheetVisible --硬编码--
                        if (candidate is not null && Convert.ToInt32(candidate.Visible) == -1)
                        {
                            targetActivateSheet = candidate;
                            break;
                        }
                    }

                    // 2. 若未命中则回退查找工作簿中除元件汇总分布表外的第一张可见工作表
                    if (targetActivateSheet == null)
                    {
                        foreach (dynamic ws in activeWb.Worksheets)
                        {
                            string wsName = Convert.ToString(ws.Name)?.Trim() ?? string.Empty;
                            if (!string.Equals(wsName, DistributionSheetName, StringComparison.OrdinalIgnoreCase) &&
                                Convert.ToInt32(ws.Visible) == -1)
                            {
                                targetActivateSheet = ws;
                                break;
                            }
                        }
                    }

                    // 3. 确认工作簿至少有两张工作表且存在可激活表后，切换激活并删除分布表
                    if (targetActivateSheet is not null && Convert.ToInt32(activeWb.Worksheets.Count) > 1)
                    {
                        targetActivateSheet.Activate();
                        distrSheet.Delete();
                    }
                }
                catch (Exception delEx)
                {
                    // 记录删除分布表异常日志，不阻断主更新成功状态
                    LogHelper.WriteLog($"[分布调价] 一键更新后自动删除分布表异常: {delEx.Message}");
                }

                // 发送最终重算与校准进度通知 (95%)
                progressCallback?.Invoke(95, "正在执行公式重算与最终工作表自愈校准...");

                // 统一触发一次全簿公式重新计算，刷新所有小计、总计与跨表联动
                try
                {
                    app.Calculate();
                }
                catch { }

                // 恢复 Excel 原始计算模式
                if (prevCalc != null)
                {
                    try { app.Calculation = prevCalc; } catch { }
                }

                // 恢复事件监听响应
                try { app.EnableEvents = prevEvents; } catch { }

                // 恢复屏幕刷新与提示
                app.ScreenUpdating = true;
                app.DisplayAlerts = true;

                // 发送 100% 完成通知
                progressCallback?.Invoke(100, "分布调价同步完成！");

                // 若有箱柜发生数据更新，打包为分布调价专有可撤销命令推入撤销栈
                if (undoSlices.Count > 0 && updatedCabCount > 0)
                {
                    // 构建整簿分布调价可逆命令
                    var distCmd = new DistributionAdjustPriceCommand($"分布调价同步 ({updatedCabCount}台箱柜)", undoSlices);
                    // 压入全局撤销管理中心
                    UndoRedoManager.Instance.PushCommand(distCmd);
                }

                result.Success = true;
                result.UpdatedSheetCount = updatedSheetCount;
                result.UpdatedCabinetCount = updatedCabCount;
                result.UpdatedComponentCount = updatedCompCount;
                // 组装完成提示（若联动保存了默认排序表一并说明）
                string savedOrderNotice = savedOrderToDefault ? "，并已将本次排序增量保存至默认名称排序表" : string.Empty;
                result.Message = $"分布调价同步成功！共更新 {updatedSheetCount} 个分类表，{updatedCabCount} 台箱柜，{updatedCompCount} 项元器件{savedOrderNotice}，并已自动关闭【{DistributionSheetName}】（可通过功能区【撤销/还原】随时撤销数据修改）。";
            }
            catch (Exception ex)
            {
                result.Success = false;
                result.Message = $"分布调价更新执行失败: {ex.Message}";
                LogHelper.WriteLog($"[分布调价] 反向更新异常: {ex.Message}\r\n{ex.StackTrace}");
            }
            finally
            {
                try
                {
                    dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                    if (app != null)
                    {
                        // 确保计算模式恢复
                        if (prevCalc != null)
                        {
                            try { app.Calculation = prevCalc; } catch { }
                        }
                        // 确保事件恢复
                        try { app.EnableEvents = prevEvents; } catch { }
                        // 确保屏幕刷新恢复
                        app.ScreenUpdating = true;
                        app.DisplayAlerts = true;
                    }
                }
                catch { }
            }

            return result;
        }

        #region 元件汇总分布表专属右键菜单业务方法

        /// <summary>
        /// 在【元件汇总分布表】当前活动单元格上方插入一个新元器件行，并自愈序号公式与 SUMPRODUCT 元件总数公式
        /// </summary>
        public static void InsertDistributionComponentRow()
        {
            try
            {
                // 获取 Excel 顶层应用实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return;

                // 获取当前活动工作簿与活动表
                dynamic activeWb = app.ActiveWorkbook;
                if (activeWb == null) return;
                dynamic activeSheet = app.ActiveSheet;
                if (activeSheet == null) return;

                // 校验当前工作表是否为【元件汇总分布表】
                string sName = Convert.ToString(activeSheet.Name)?.Trim() ?? "";
                if (!string.Equals(sName, DistributionSheetName, StringComparison.OrdinalIgnoreCase))
                {
                    // 仅允许在元件汇总分布表中调用
                    System.Windows.Forms.MessageBox.Show($"当前操作仅适用于【{DistributionSheetName}】！", "提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
                    return;
                }

                // 获取当前活动单元格所在物理行号
                dynamic? activeCell = app.ActiveCell;
                if (activeCell == null) return;
                int targetRow = Convert.ToInt32(activeCell.Row);

                // 越界安全防护：第 1~8 行为箱柜信息与表头行，元器件数据必须在第 9 行及以后插入
                const int minDataRow = 9;
                if (targetRow < minDataRow)
                {
                    targetRow = minDataRow;
                }

                // 冻结屏幕刷新提升流畅度
                app.ScreenUpdating = false;

                // 1. 在目标行上方插入新的一整行 (xlShiftDown: -4121)
                activeSheet.Rows[targetRow].Insert(-4121);

                // 2. 检测使用区域总列数并排除右侧隐藏“合并主键”列，防止 SUMPRODUCT 与样式越界
                int fixedColCount = 11; // A~K 列
                int totalUsedCols = activeSheet.UsedRange.Columns.Count + activeSheet.UsedRange.Column - 1;
                int mergeKeyCol = LocateDistributionMergeKeyColumn(activeSheet, 8, totalUsedCols, fixedColCount);
                int endCabCol = mergeKeyCol > fixedColCount ? mergeKeyCol - 1 : totalUsedCols;
                int totalCabCols = Math.Max(0, endCabCol - fixedColCount);
                string startCabColLetter = GetExcelColumnLetter(fixedColCount + 1); // L 列
                string endCabColLetter = totalCabCols > 0 ? GetExcelColumnLetter(endCabCol) : "K";

                // 3. 初始化固定属性列 (A~K 列)
                // A 列: 序号自适应动态公式 =ROW()-ROW(A$8)
                activeSheet.Cells[targetRow, 1].Formula = $"=ROW()-ROW(A$8)";
                // B 列: 元件名称留空
                activeSheet.Cells[targetRow, 2].Value = "";
                // C 列: 型号规格留空
                activeSheet.Cells[targetRow, 3].Value = "";
                // D 列: 生产厂家留空
                activeSheet.Cells[targetRow, 4].Value = "";
                // E 列: 表价留空
                activeSheet.Cells[targetRow, 5].Value = "";
                // F 列: 折扣预设为 1.0
                activeSheet.Cells[targetRow, 6].Value = 1.0;
                // G 列: 报出单价预设为 0
                activeSheet.Cells[targetRow, 7].Value = 0;
                // H 列: 备注留空
                activeSheet.Cells[targetRow, 8].Value = "";
                // I 列: 单位预设为 "个"
                activeSheet.Cells[targetRow, 9].Value = "个";
                // J 列: 类别固定为 "元件" (灰字居中)
                activeSheet.Cells[targetRow, 10].Value = "元件";
                activeSheet.Cells[targetRow, 10].Font.Color = ColorTranslator.ToOle(Color.FromArgb(128, 128, 128));
                activeSheet.Cells[targetRow, 10].HorizontalAlignment = -4108; // 居中

                // K 列: 注入 SUMPRODUCT 自动求和公式
                if (totalCabCols > 0)
                {
                    activeSheet.Cells[targetRow, 11].Formula = $"=SUMPRODUCT(${startCabColLetter}$7:${endCabColLetter}$7, {startCabColLetter}{targetRow}:{endCabColLetter}{targetRow})";
                }
                else
                {
                    activeSheet.Cells[targetRow, 11].Value = 0;
                }

                // 4. 清空并初始化横向箱柜数量列 (L 列到末列)
                if (totalCabCols > 0)
                {
                    dynamic cabQtyRange = activeSheet.Range[$"{startCabColLetter}{targetRow}:{endCabColLetter}{targetRow}"];
                    cabQtyRange.Value = "";
                    cabQtyRange.HorizontalAlignment = -4108; // 居中
                }

                // 5. 格式与边框美化：设定整行白底与细网格边框
                dynamic fullRowRange = activeSheet.Range[$"A{targetRow}:{endCabColLetter}{targetRow}"];
                fullRowRange.Interior.Color = ColorTranslator.ToOle(Color.White);
                fullRowRange.Borders.LineStyle = 1; // xlContinuous
                fullRowRange.Borders.Weight = 2; // xlThin
                fullRowRange.Borders.Color = ColorTranslator.ToOle(Color.FromArgb(217, 217, 217)); // 浅灰细边框
                activeSheet.Rows[targetRow].RowHeight = 20;

                // 若存在隐藏主键列，将手工插入行的主键格清空并保持整列隐藏（标识为新增项）
                if (mergeKeyCol > fixedColCount)
                {
                    activeSheet.Cells[targetRow, mergeKeyCol].Value2 = string.Empty;
                    activeSheet.Columns[mergeKeyCol].Hidden = true;
                }

                // 6. 光标定位至新插入行的 B 列 (元件名称) 以便立即输入
                activeSheet.Cells[targetRow, 2].Select();
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[分布调价] 插入元件行异常: {ex.Message}");
            }
            finally
            {
                try
                {
                    dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                    if (app != null) app.ScreenUpdating = true;
                }
                catch { }
            }
        }

        /// <summary>
        /// 删除【元件汇总分布表】当前选区中的元器件数据行，带用量防误删提示与序号自动重算
        /// </summary>
        public static void DeleteDistributionComponentRows()
        {
            try
            {
                // 获取 Excel 顶层应用实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return;

                // 获取活动工作簿与活动表
                dynamic activeWb = app.ActiveWorkbook;
                if (activeWb == null) return;
                dynamic activeSheet = app.ActiveSheet;
                if (activeSheet == null) return;

                // 校验工作表名称
                string sName = Convert.ToString(activeSheet.Name)?.Trim() ?? "";
                if (!string.Equals(sName, DistributionSheetName, StringComparison.OrdinalIgnoreCase))
                {
                    System.Windows.Forms.MessageBox.Show($"当前操作仅适用于【{DistributionSheetName}】！", "提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
                    return;
                }

                // 提取用户选区中的所有有效数据行号 (必须 >= 9，严格排除前 8 行表头)
                var rowsToDelete = new List<int>();
                foreach (dynamic area in app.Selection.Areas)
                {
                    int startRow = Convert.ToInt32(area.Row);
                    int count = Convert.ToInt32(area.Rows.Count);
                    for (int r = startRow; r < startRow + count; r++)
                    {
                        if (r >= 9 && !rowsToDelete.Contains(r))
                        {
                            rowsToDelete.Add(r);
                        }
                    }
                }

                if (rowsToDelete.Count == 0)
                {
                    System.Windows.Forms.MessageBox.Show("请先选中需要删除的元器件数据行（第 9 行及以下）！", "提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
                    return;
                }

                // 检查所选行中是否有在各箱柜中存在用量（K 列元件总数 > 0）
                decimal totalQtyInSelection = 0;
                var sampleNames = new List<string>();

                foreach (int r in rowsToDelete)
                {
                    // 读取 K 列总数
                    object kVal = activeSheet.Cells[r, 11].Value2;
                    if (kVal != null && decimal.TryParse(Convert.ToString(kVal), out decimal q) && q > 0)
                    {
                        totalQtyInSelection += q;
                    }
                    // 收集前 2 个元件名称作为提示样本
                    if (sampleNames.Count < 2)
                    {
                        string name = Convert.ToString(activeSheet.Cells[r, 2].Value)?.Trim() ?? "";
                        string model = Convert.ToString(activeSheet.Cells[r, 3].Value)?.Trim() ?? "";
                        if (!string.IsNullOrWhiteSpace(name) || !string.IsNullOrWhiteSpace(model))
                        {
                            sampleNames.Add($"{name} {model}".Trim());
                        }
                    }
                }

                // 若选中行包含已有用量，弹出防误删确认对话框
                if (totalQtyInSelection > 0)
                {
                    string sampleText = sampleNames.Count > 0 ? $"【{string.Join("，", sampleNames)}】等 " : "";
                    string confirmMsg = $"所选的 {rowsToDelete.Count} 个元件在横向各箱柜中共有 {totalQtyInSelection} 件用量！\n\n确定要从【元件汇总分布表】中删除 {sampleText}吗？\n(删除后点击【一键更新到明细】将同步从各箱柜中移除)";

                    var dlgResult = System.Windows.Forms.MessageBox.Show(confirmMsg, "删除元件确认", System.Windows.Forms.MessageBoxButtons.YesNo, System.Windows.Forms.MessageBoxIcon.Warning);
                    if (dlgResult != System.Windows.Forms.DialogResult.Yes)
                    {
                        return; // 用户取消
                    }
                }

                app.ScreenUpdating = false;

                // 从大行号到小行号降序删除，避免删除前面的行导致后续行号偏移
                rowsToDelete.Sort((a, b) => b.CompareTo(a));
                foreach (int r in rowsToDelete)
                {
                    activeSheet.Rows[r].Delete();
                }

                // 触发工作表重算以确保 A 列连号公式刷新
                try { activeSheet.Calculate(); } catch { }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[分布调价] 删除元件行异常: {ex.Message}");
            }
            finally
            {
                try
                {
                    dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                    if (app != null) app.ScreenUpdating = true;
                }
                catch { }
            }
        }

        /// <summary>
        /// 针对【元件汇总分布表】执行选中行聚焦筛选：
        /// 1. 纵向：A~K 列只显示选中行，其余数据行隐藏；
        /// 2. 横向：K 列向右各箱柜，若所选行内容全为空则隐藏对应箱柜列。
        /// </summary>
        public static void FocusFilterDistributionRows()
        {
            try
            {
                // 获取 Excel 顶层应用实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return;

                // 获取活动工作簿与活动表
                dynamic activeWb = app.ActiveWorkbook;
                if (activeWb == null) return;
                dynamic activeSheet = app.ActiveSheet;
                if (activeSheet == null) return;

                // 核心修复：若当前处于复制或剪切状态 (有跑马灯虚线框)，立即解除 CutCopyMode
                // 彻底消除虚线框，避免 Excel 状态机处于等待粘贴挂起模式导致筛选后卡住、无法输入
                try
                {
                    // 检测是否处于复制或剪切模式
                    if (app.CutCopyMode != 0)
                    {
                        // 强制解除挂起的复制剪切状态，消除跑马灯虚线
                        app.CutCopyMode = (Microsoft.Office.Interop.Excel.XlCutCopyMode)0;
                    }
                }
                catch { }

                // 校验工作表名称
                string sName = Convert.ToString(activeSheet.Name)?.Trim() ?? "";
                if (!string.Equals(sName, DistributionSheetName, StringComparison.OrdinalIgnoreCase))
                {
                    System.Windows.Forms.MessageBox.Show($"当前操作仅适用于【{DistributionSheetName}】！", "提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
                    return;
                }

                // 1. 提取用户当前选区中的所有元器件数据行号 (必须 >= 9，严格排除前 8 行表头)
                var selectedRows = new HashSet<int>();
                foreach (dynamic area in app.Selection.Areas)
                {
                    int startRow = Convert.ToInt32(area.Row);
                    int count = Convert.ToInt32(area.Rows.Count);
                    for (int r = startRow; r < startRow + count; r++)
                    {
                        if (r >= 9) selectedRows.Add(r);
                    }
                }

                if (selectedRows.Count == 0)
                {
                    System.Windows.Forms.MessageBox.Show("请先选中需要筛选的元器件数据行（第 9 行及以下）！", "提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
                    return;
                }

                // 冻结屏幕刷新提升速度
                app.ScreenUpdating = false;

                // 获取表格最后一行与最后一列
                dynamic usedRange = activeSheet.UsedRange;
                int lastRow = usedRange.Rows.Count + usedRange.Row - 1;
                int totalCols = usedRange.Columns.Count + usedRange.Column - 1;

                const int fixedColCount = 11; // A~K 列
                const int startCabCol = 12;   // L 列开始为箱柜
                int mergeKeyCol = LocateDistributionMergeKeyColumn(activeSheet, 8, totalCols, fixedColCount);
                // 仅扫描真实箱柜列，严格排除右侧隐藏主键列
                int endCabCol = mergeKeyCol > fixedColCount ? mergeKeyCol - 1 : totalCols;

                // ==================== 纵向行过滤 ====================
                // 1. 将第 9 行至最后一行全部隐藏
                if (lastRow >= 9)
                {
                    activeSheet.Range[$"A9:A{lastRow}"].EntireRow.Hidden = true;
                }

                // 2. 仅将选中的数据行恢复可见
                foreach (int r in selectedRows)
                {
                    activeSheet.Rows[r].Hidden = false;
                }

                // ==================== 横向箱柜列判定与过滤 ====================
                // 确保前 11 列固定属性列始终可见
                activeSheet.Range["A1:K1"].EntireColumn.Hidden = false;

                if (endCabCol >= startCabCol)
                {
                    int minRow = selectedRows.Min();
                    int maxRow = selectedRows.Max();

                    // 规则 7：一次性读取选中行在 L 列至末列的大矩形数据 (仅 1 次 COM 调用)
                    dynamic scanRange = activeSheet.Range[activeSheet.Cells[minRow, startCabCol], activeSheet.Cells[maxRow, endCabCol]];
                    object[,] matrix = (object[,])scanRange.Value2;

                    int totalCabColsCount = endCabCol - startCabCol + 1;

                    // 逐列检测在选中的各行中是否全为空内容
                    for (int c = 1; c <= totalCabColsCount; c++)
                    {
                        int actualCol = startCabCol + c - 1;
                        bool isAllEmpty = true;

                        foreach (int r in selectedRows)
                        {
                            int rowOffset = r - minRow + 1;
                            object val = matrix[rowOffset, c];

                            // 校验单元格是否非空 (null 或纯空白字符视为全为空)
                            if (val != null && !string.IsNullOrWhiteSpace(Convert.ToString(val)))
                            {
                                isAllEmpty = false;
                                break; // 只要有一行有数量，该箱柜列必须保留
                            }
                        }

                        // 若选中行全部为空，则隐藏该列，否则保持可见
                        activeSheet.Columns[actualCol].Hidden = isAllEmpty;
                    }
                }

                // 确保隐藏合并主键列始终维持隐藏状态
                if (mergeKeyCol > fixedColCount)
                {
                    activeSheet.Columns[mergeKeyCol].Hidden = true;
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[分布调价] 聚焦筛选异常: {ex.Message}");
            }
            finally
            {
                try
                {
                    dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                    if (app != null) app.ScreenUpdating = true;
                }
                catch { }
            }
        }

        /// <summary>
        /// 清除【元件汇总分布表】的聚焦筛选，恢复全部数据行和箱柜列的显示
        /// </summary>
        public static void ClearDistributionFilter()
        {
            try
            {
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return;

                dynamic activeWb = app.ActiveWorkbook;
                if (activeWb == null) return;
                dynamic activeSheet = app.ActiveSheet;
                if (activeSheet == null) return;

                string sName = Convert.ToString(activeSheet.Name)?.Trim() ?? "";
                if (!string.Equals(sName, DistributionSheetName, StringComparison.OrdinalIgnoreCase))
                {
                    System.Windows.Forms.MessageBox.Show($"当前操作仅适用于【{DistributionSheetName}】！", "提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
                    return;
                }

                app.ScreenUpdating = false;

                dynamic usedRange = activeSheet.UsedRange;
                int lastRow = usedRange.Rows.Count + usedRange.Row - 1;
                int totalCols = usedRange.Columns.Count + usedRange.Column - 1;
                // 定位隐藏主键列，避免清除筛选时意外将其显示出来
                int mergeKeyCol = LocateDistributionMergeKeyColumn(activeSheet, 8, totalCols, 11);
                int endCabCol = mergeKeyCol > 11 ? mergeKeyCol - 1 : totalCols;

                // 1. 恢复第 9 行及以后所有元器件数据行显示
                if (lastRow >= 9)
                {
                    activeSheet.Range[$"A9:A{lastRow}"].EntireRow.Hidden = false;
                }

                // 2. 恢复 L 列至末个箱柜列显示（排除隐藏合并主键列）
                if (endCabCol >= 12)
                {
                    string startLetter = GetExcelColumnLetter(12); // L 列
                    string endLetter = GetExcelColumnLetter(endCabCol);
                    activeSheet.Range[$"{startLetter}1:{endLetter}1"].EntireColumn.Hidden = false;
                }

                // 确保隐藏合并主键列始终保持隐藏
                if (mergeKeyCol > 11)
                {
                    activeSheet.Columns[mergeKeyCol].Hidden = true;
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[分布调价] 清除筛选异常: {ex.Message}");
            }
            finally
            {
                try
                {
                    dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                    if (app != null) app.ScreenUpdating = true;
                }
                catch { }
            }
        }

        #region 分布默认名称排序表与拖动名称排序服务

        // 默认名称排序表配置文件名 --硬编码: 分布默认名称排序表配置文件--
        private const string DistributionNameSortFileName = "distribution_name_sort.json";

        // 默认名称排序表中「未收录元件」可拖拽占位分隔项标识 --硬编码: 未收录元件占位分隔项--
        public const string UnlistedPlaceholderToken = "【未收录元件】";

        // 分布表默认排序分组键前缀 --硬编码: 排序分组前缀常量--
        private const string SortGroupKeywordPrefix = "kw:";
        private const string SortGroupRawPrefix = "raw:";

        /// <summary>
        /// 获取默认名称排序表配置文件完整路径（存储于共享数据目录）
        /// </summary>
        private static string GetDistributionNameSortFilePath()
        {
            // 统一落盘至全局共享数据目录（或默认 AppData\data）
            string dataDir = Tool.GetAppDataDirectory();
            // 拼接完整 JSON 路径
            return Path.Combine(dataDir, DistributionNameSortFileName);
        }

        /// <summary>
        /// 获取内置成套电气常用初始名称排序关键词列表（细分关键词置于通用词前，防止首次包含命中误吞）
        /// </summary>
        public static List<string> GetBuiltInDistributionNameSortKeywords()
        {
            // 返回预置的成套高低压开关柜常用元器件顺序列表
            return new List<string>
            {
                "柜体",
                "箱体",
                "框架断路器",
                "万能式断路器",
                "塑壳断路器",
                "负荷隔离开关",
                "隔离开关",
                "负荷开关",
                "双电源",
                "熔断器式隔离开关",
                "刀熔开关",
                "漏电断路器",
                "微型断路器",
                "小型断路器",
                "浪涌保护器",
                "电涌保护器",
                "断路器",
                "交流接触器",
                "接触器",
                "热继电器",
                "电动机保护器",
                "软启动器",
                "变频器",
                "时间继电器",
                "中间继电器",
                "继电器",
                "电流互感器",
                "电压互感器",
                "互感器",
                "多功能电力仪表",
                "电能表",
                "电度表",
                "电流表",
                "电压表",
                "仪表",
                "熔断器",
                "控制变压器",
                "变压器",
                "电容器",
                "电抗器",
                "功率因数控制器",
                "控制器",
                "开关电源",
                "转换开关",
                "急停按钮",
                "按钮",
                "指示灯",
                "信号灯",
                "蜂鸣器",
                "端子",
                // 未命中任何关键词的元件默认排在此占位位置（排/电线/辅材等可稳居底部）
                UnlistedPlaceholderToken,
                "铜排",
                "电线",
                "电缆",
                "导轨",
                "线槽",
                "辅材"
            };
        }

        /// <summary>
        /// 规范化关键词集合（去首尾空白、过滤空值、不区分大小写保序去重，并可选确保占位分隔项存在）
        /// </summary>
        private static List<string> NormalizeDistributionSortKeywords(IEnumerable<string>? raw, bool ensurePlaceholder = false)
        {
            // 初始化规范化结果集与去重集合
            var result = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (raw != null)
            {
                // 逐条清洗并保序去重
                foreach (string item in raw)
                {
                    string trimmed = (item ?? string.Empty).Trim();
                    if (string.IsNullOrWhiteSpace(trimmed)) continue;
                    if (seen.Add(trimmed))
                    {
                        result.Add(trimmed);
                    }
                }
            }

            // 当开启占位保护且当前列表缺失占位分隔项时，自动补全到末尾（兼容旧版配置文件）
            if (ensurePlaceholder && !seen.Contains(UnlistedPlaceholderToken))
            {
                result.Add(UnlistedPlaceholderToken);
            }
            // 返回清洗后的列表
            return result;
        }

        /// <summary>
        /// 获取「【未收录元件】」占位分隔项在排序表中的下标位置（找不到时返回列表长度即置底）
        /// </summary>
        private static int GetUnlistedPlaceholderIndex(IReadOnlyList<string>? keywords)
        {
            // 空集合直接返回 0
            if (keywords == null || keywords.Count == 0) return 0;
            for (int i = 0; i < keywords.Count; i++)
            {
                // 精准匹配占位符文本
                if (string.Equals((keywords[i] ?? string.Empty).Trim(), UnlistedPlaceholderToken, StringComparison.OrdinalIgnoreCase))
                {
                    return i;
                }
            }
            // 未找到占位符时默认置底
            return keywords.Count;
        }

        /// <summary>
        /// 读取当前生效的默认名称排序表关键词列表（首次不存在时自动初始化写入内置关键词）
        /// </summary>
        public static List<string> GetDistributionNameSortKeywords()
        {
            // 获取配置文件物理路径
            string filePath = GetDistributionNameSortFilePath();

            // 若文件尚未创建，写入并返回内置初始默认排序表
            if (!File.Exists(filePath))
            {
                var builtIn = GetBuiltInDistributionNameSortKeywords();
                SaveDistributionNameSortKeywords(builtIn);
                return builtIn;
            }

            // 读取本地 JSON 配置文件并反序列化
            string json = File.ReadAllText(filePath);
            var dto = JsonSerializer.Deserialize<DistributionNameSortConfigDto>(json, new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true
            });

            // 校验配置格式合法性（规则 9：损坏时记录并抛错，不静默覆盖用户配置）
            if (dto == null || dto.Keywords == null)
            {
                LogHelper.WriteLog($"[分布排序] 配置文件格式无效: {filePath}");
                throw new InvalidDataException($"默认名称排序表配置文件格式无效: {filePath}");
            }

            // 返回规范化去重后的关键词列表（自动兼容补全未收录占位项）
            return NormalizeDistributionSortKeywords(dto.Keywords, ensurePlaceholder: true);
        }

        /// <summary>
        /// 将默认名称排序表关键词列表持久化保存至本地 JSON 文件
        /// </summary>
        public static List<string> SaveDistributionNameSortKeywords(IEnumerable<string>? keywords)
        {
            // 对传入列表执行规范化清洗并确保包含未收录占位项
            var normalized = NormalizeDistributionSortKeywords(keywords, ensurePlaceholder: true);
            string filePath = GetDistributionNameSortFilePath();
            string? dir = Path.GetDirectoryName(filePath);

            // 确保目标目录存在
            if (!string.IsNullOrWhiteSpace(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            // 构造持久化载荷并采用中文友好缩进格式序列化
            var payload = new DistributionNameSortConfigDto { Keywords = normalized };
            string json = JsonSerializer.Serialize(payload, new JsonSerializerOptions
            {
                PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
                WriteIndented = true,
                Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
            });

            // 写入磁盘配置文件
            File.WriteAllText(filePath, json);
            return normalized;
        }

        /// <summary>
        /// 一键恢复并保存内置成套电气默认名称排序表
        /// </summary>
        public static List<string> ResetDistributionNameSortKeywords()
        {
            // 获取内置初始列表并落盘保存
            var builtIn = GetBuiltInDistributionNameSortKeywords();
            return SaveDistributionNameSortKeywords(builtIn);
        }

        /// <summary>
        /// 纯关键词包含匹配（不区分大小写，按排序表从上到下首次包含命中为准）
        /// </summary>
        private static bool MatchDistributionSortKeyword(
            string componentName,
            IReadOnlyList<string> keywords,
            out int matchedIndex,
            out string matchedKeyword)
        {
            // 初始化未命中输出参数
            matchedIndex = int.MaxValue;
            matchedKeyword = string.Empty;
            string target = (componentName ?? string.Empty).Trim();

            // 空名称或空排序表直接判定为未命中
            if (string.IsNullOrEmpty(target) || keywords == null || keywords.Count == 0)
            {
                return false;
            }

            // 从上到下遍历排序表，首个包含命中即返回（显式跳过占位分隔项）
            for (int i = 0; i < keywords.Count; i++)
            {
                string kw = keywords[i];
                if (string.IsNullOrWhiteSpace(kw)) continue;
                // 跳过「【未收录元件】」占位分隔项，防止误匹配元件名称
                if (string.Equals(kw.Trim(), UnlistedPlaceholderToken, StringComparison.OrdinalIgnoreCase)) continue;
                if (target.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    matchedIndex = i;
                    matchedKeyword = kw;
                    return true;
                }
            }
            // 全部未命中
            return false;
        }

        /// <summary>
        /// 智能增量合并排序表：保留原表中未出现的关键词原位不动，按新序列重排已出现关键词，并将新关键词精准插入相邻位置
        /// </summary>
        public static List<string> MergeSortKeywordsIncremental(
            IReadOnlyList<string> existingDefault,
            IReadOnlyList<string> orderedEntries)
        {
            // 1. 分别清洗去重形成基准列表 merged（保留占位项）与本次有序序列 incoming（剔除占位文本）
            var merged = NormalizeDistributionSortKeywords(existingDefault, ensurePlaceholder: true);
            var incoming = NormalizeDistributionSortKeywords(orderedEntries)
                .Where(x => !string.Equals(x, UnlistedPlaceholderToken, StringComparison.OrdinalIgnoreCase))
                .ToList();
            if (incoming.Count == 0) return merged;

            // 构建原默认排序表不区分大小写集合
            var existingSet = new HashSet<string>(merged, StringComparer.OrdinalIgnoreCase);

            // 2. 提取本次序列中属于原默认表的关键词及其集合
            var existingInIncoming = incoming.Where(x => existingSet.Contains(x)).ToList();
            var existingInIncomingSet = new HashSet<string>(existingInIncoming, StringComparer.OrdinalIgnoreCase);

            // 3. 槽位替换：定位 merged 中被命中的槽位下标，按本次拖拽相对顺序回填（未出现关键词原地不动）
            var slotIndices = new List<int>();
            for (int i = 0; i < merged.Count; i++)
            {
                if (existingInIncomingSet.Contains(merged[i]))
                {
                    slotIndices.Add(i);
                }
            }
            for (int k = 0; k < slotIndices.Count && k < existingInIncoming.Count; k++)
            {
                merged[slotIndices[k]] = existingInIncoming[k];
            }

            // 4. 查找本次序列中首个属于原表的项，以确定新关键词相邻锚点
            int firstExistingPos = -1;
            for (int i = 0; i < incoming.Count; i++)
            {
                if (existingSet.Contains(incoming[i]))
                {
                    firstExistingPos = i;
                    break;
                }
            }

            // 若本次全是未收录新词，优先插入到【未收录元件】占位项之前（避免越过底部固定项）
            if (firstExistingPos == -1)
            {
                int placeholderIdx = GetUnlistedPlaceholderIndex(merged);
                merged.InsertRange(placeholderIdx, incoming);
                return NormalizeDistributionSortKeywords(merged, ensurePlaceholder: true);
            }

            // 5. 将位于首个已有关键词之前的新词按顺序插入到该已有关键词前方
            string firstAnchor = incoming[firstExistingPos];
            int anchorIdxInMerged = merged.FindIndex(x => string.Equals(x, firstAnchor, StringComparison.OrdinalIgnoreCase));
            for (int i = 0; i < firstExistingPos; i++)
            {
                // 保序依次插入至锚点前
                merged.Insert(anchorIdxInMerged, incoming[i]);
                anchorIdxInMerged++;
            }

            // 6. 将其余新词依次插入到其在本次序列中直接前驱元素的后方
            for (int i = firstExistingPos + 1; i < incoming.Count; i++)
            {
                string curr = incoming[i];
                if (existingSet.Contains(curr)) continue;

                // 查找直接前驱在 merged 中的最新位置
                string prevItem = incoming[i - 1];
                int prevIdx = merged.FindIndex(x => string.Equals(x, prevItem, StringComparison.OrdinalIgnoreCase));
                if (prevIdx >= 0)
                {
                    merged.Insert(prevIdx + 1, curr);
                }
                else
                {
                    merged.Add(curr);
                }
            }

            // 最终再次规范化去重确保数据纯净且占位项存在
            return NormalizeDistributionSortKeywords(merged, ensurePlaceholder: true);
        }

        /// <summary>
        /// 探测【元件汇总分布表】表头行、数据起始行与数据末行（排除末尾合计行）
        /// </summary>
        private static bool TryLocateDistributionSheetLayout(
            dynamic distrSheet,
            out int rowCompHeader,
            out int rowCabQty,
            out int rowDataStart,
            out int lastRow,
            out int totalUsedCols,
            out string errorMessage)
        {
            // 初始化输出参数
            rowCompHeader = 8;
            rowCabQty = 7;
            rowDataStart = 9;
            lastRow = 0;
            totalUsedCols = 0;
            errorMessage = string.Empty;

            // 遍历前 25 行探测“元件名称”或“排序ID”表头行
            bool headerFound = false;
            for (int r = 1; r <= 25; r++)
            {
                string bVal = Convert.ToString(distrSheet.Cells[r, 2].Value2)?.Trim() ?? string.Empty;
                string aVal = Convert.ToString(distrSheet.Cells[r, 1].Value2)?.Trim() ?? string.Empty;
                if (bVal.Contains("元件名称") || aVal.Contains("元件名称") || aVal.Contains("排序ID"))
                {
                    rowCompHeader = r;
                    headerFound = true;
                    break;
                }
            }

            // 规则 9：未找到标准表头行直接报错
            if (!headerFound)
            {
                errorMessage = $"【{DistributionSheetName}】缺少标准表头行（未找到“排序ID/元件名称”），请重新生成分布表！";
                return false;
            }

            // 推导关联行号
            rowCabQty = Math.Max(1, rowCompHeader - 1);
            rowDataStart = rowCompHeader + 1;

            // 获取已用区域行列边界
            dynamic usedRange = distrSheet.UsedRange;
            lastRow = usedRange.Rows.Count + usedRange.Row - 1;
            totalUsedCols = usedRange.Columns.Count + usedRange.Column - 1;

            // 若末行为合计行则前移排除
            string lastCellText = Convert.ToString(distrSheet.Cells[lastRow, 1].Value2)?.Trim() ?? string.Empty;
            if (lastCellText.Contains("合计"))
            {
                lastRow--;
            }

            // 校验是否存在有效数据行
            if (lastRow < rowDataStart)
            {
                errorMessage = $"【{DistributionSheetName}】中不存在有效元器件数据行！";
                return false;
            }

            // 布局探测成功
            return true;
        }

        /// <summary>
        /// 获取当前【元件汇总分布表】按默认排序表关键词分组的有序列表（供前端拖动排序弹窗展示）
        /// </summary>
        public static bool GetCurrentDistributionSortGroups(
            out List<DistributionSortGroupItemDto> groups,
            out List<string> keywords,
            out string errorMessage)
        {
            // 初始化输出集合
            groups = new List<DistributionSortGroupItemDto>();
            keywords = new List<string>();
            errorMessage = string.Empty;

            try
            {
                // 获取 Excel Application 与活动工作簿
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null || app.ActiveWorkbook == null)
                {
                    errorMessage = "未检测到已打开的 Excel 工作簿！";
                    return false;
                }
                dynamic activeWb = app.ActiveWorkbook;

                // 定位【元件汇总分布表】
                dynamic? distrSheet = null;
                foreach (dynamic ws in activeWb.Worksheets)
                {
                    if (string.Equals(Convert.ToString(ws.Name)?.Trim(), DistributionSheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        distrSheet = ws;
                        break;
                    }
                }
                if (distrSheet == null)
                {
                    errorMessage = $"当前工作簿中未找到【{DistributionSheetName}】，请先生成分布表！";
                    return false;
                }

                // 规则 9：若处于 AutoFilter 筛选状态，直接提示用户先清除筛选
                bool isFiltered = false;
                try { isFiltered = Convert.ToBoolean(distrSheet.FilterMode); } catch { }
                if (isFiltered)
                {
                    errorMessage = $"当前【{DistributionSheetName}】处于筛选状态，请先清除筛选后再打开拖动排序！";
                    return false;
                }

                // 探测表头与数据起止行（转为 object 静态绑定以规避 dynamic 无法推断 out _）
                if (!TryLocateDistributionSheetLayout(
                    (object)distrSheet,
                    out _,
                    out _,
                    out int rowDataStart,
                    out int lastRow,
                    out _,
                    out errorMessage))
                {
                    return false;
                }

                // 加载当前生效默认排序表关键词
                keywords = GetDistributionNameSortKeywords();

                // 规则 7：一次性二维数组批量读取 B~C 列（元件名称与型号规格）
                object[,]? nameModelVals = distrSheet.Range[$"B{rowDataStart}:C{lastRow}"].Value2 as object[,];
                if (nameModelVals == null)
                {
                    errorMessage = $"读取【{DistributionSheetName}】元器件名称列失败！";
                    return false;
                }

                // 按当前表格从上到下首次出现顺序归集分组
                var groupLookup = new Dictionary<string, DistributionSortGroupItemDto>(StringComparer.OrdinalIgnoreCase);
                int rowCount = nameModelVals.GetLength(0);

                for (int r = 1; r <= rowCount; r++)
                {
                    // 读取 B 列元件名称与 C 列型号规格
                    string cName = Convert.ToString(nameModelVals[r, 1])?.Trim() ?? string.Empty;
                    string cModel = Convert.ToString(nameModelVals[r, 2])?.Trim() ?? string.Empty;

                    // 跳过完全空白行
                    if (string.IsNullOrWhiteSpace(cName) && string.IsNullOrWhiteSpace(cModel)) continue;

                    // 以默认排序表执行纯关键词包含匹配，构造分组键
                    bool isMatched = MatchDistributionSortKeyword(cName, keywords, out _, out string matchedKw);
                    string displayName = isMatched ? matchedKw : (string.IsNullOrWhiteSpace(cName) ? cModel : cName);
                    string groupKey = isMatched ? $"{SortGroupKeywordPrefix}{matchedKw}" : $"{SortGroupRawPrefix}{displayName}";

                    // 首次遇到该分组时初始化分组项
                    if (!groupLookup.TryGetValue(groupKey, out var item))
                    {
                        item = new DistributionSortGroupItemDto
                        {
                            GroupKey = groupKey,
                            DisplayName = displayName,
                            IsMatchedKeyword = isMatched,
                            RowCount = 0,
                            SampleNames = new List<string>(),
                            SaveToDefault = true,
                            SaveKeyword = displayName
                        };
                        groupLookup[groupKey] = item;
                        groups.Add(item);
                    }

                    // 累加组内行数
                    item.RowCount++;
                    // 已命中关键词组最多收集 5 个不重复实际元件名称供预览
                    if (isMatched && !string.IsNullOrWhiteSpace(cName) && item.SampleNames.Count < 5)
                    {
                        if (!item.SampleNames.Any(s => string.Equals(s, cName, StringComparison.OrdinalIgnoreCase)))
                        {
                            item.SampleNames.Add(cName);
                        }
                    }
                }

                // 校验是否提取到有效分组
                if (groups.Count == 0)
                {
                    errorMessage = $"【{DistributionSheetName}】中未读取到有效的元器件名称！";
                    return false;
                }
                return true;
            }
            catch (Exception ex)
            {
                // 记录并返回异常信息
                LogHelper.WriteLog($"[分布排序] 读取当前分布表分组失败: {ex.Message}");
                errorMessage = $"读取分布表分组异常: {ex.Message}";
                return false;
            }
        }

        /// <summary>
        /// 应用前端拖动排序后的分组顺序到【元件汇总分布表】物理行，并按需智能增量保存到默认名称排序表
        /// </summary>
        public static ApplyDistributionDragSortResult ApplyDistributionDragSort(ApplyDistributionDragSortRequest request)
        {
            // 初始化执行结果
            var result = new ApplyDistributionDragSortResult();
            // 暂存 Excel 屏幕刷新与警告状态
            dynamic? app = null;

            try
            {
                // 校验输入参数
                if (request == null || request.OrderedGroups == null || request.OrderedGroups.Count == 0)
                {
                    result.Message = "排序分组列表不能为空！";
                    return result;
                }

                // 获取 Excel Application 与活动工作簿
                app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null || app.ActiveWorkbook == null)
                {
                    result.Message = "未检测到已打开的 Excel 工作簿！";
                    return result;
                }
                dynamic activeWb = app.ActiveWorkbook;

                // 定位【元件汇总分布表】
                dynamic? distrSheet = null;
                foreach (dynamic ws in activeWb.Worksheets)
                {
                    if (string.Equals(Convert.ToString(ws.Name)?.Trim(), DistributionSheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        distrSheet = ws;
                        break;
                    }
                }
                if (distrSheet == null)
                {
                    result.Message = $"当前工作簿中未找到【{DistributionSheetName}】，请先生成分布表！";
                    return result;
                }

                // 规则 9：处于 AutoFilter 筛选状态时拒绝执行并提醒先清除筛选
                bool isFiltered = false;
                try { isFiltered = Convert.ToBoolean(distrSheet.FilterMode); } catch { }
                if (isFiltered)
                {
                    result.Message = $"当前【{DistributionSheetName}】处于筛选状态，请先清除筛选后再应用排序！";
                    return result;
                }

                // 探测表头及数据区域边界（转为 object 静态绑定）
                if (!TryLocateDistributionSheetLayout(
                    (object)distrSheet,
                    out int rowCompHeader,
                    out int rowCabQty,
                    out int rowDataStart,
                    out int lastRow,
                    out int totalUsedCols,
                    out string layoutError))
                {
                    result.Message = layoutError;
                    return result;
                }

                // 严格定位右侧隐藏「合并主键」列（规则 9）
                const int fixedColCount = 11;
                int mergeKeyCol = LocateDistributionMergeKeyColumn(distrSheet, rowCompHeader, totalUsedCols, fixedColCount);
                if (mergeKeyCol <= fixedColCount)
                {
                    result.Message = $"当前【{DistributionSheetName}】缺少隐藏合并主键列，请重新生成分布表后再进行排序！";
                    return result;
                }

                // 计算各区域列边界与列名
                int cabEndCol = mergeKeyCol - 1;
                string endCabColLetter = GetExcelColumnLetter(cabEndCol);
                string startCabColLetter = GetExcelColumnLetter(fixedColCount + 1);
                string mergeKeyColLetter = GetExcelColumnLetter(mergeKeyCol);

                // 加载当前默认排序表并构建前端拖动分组顺序映射字典
                var currentKeywords = GetDistributionNameSortKeywords();
                var groupRankMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < request.OrderedGroups.Count; i++)
                {
                    string gk = (request.OrderedGroups[i].GroupKey ?? string.Empty).Trim();
                    if (!string.IsNullOrEmpty(gk) && !groupRankMap.ContainsKey(gk))
                    {
                        groupRankMap[gk] = i;
                    }
                }

                // 冻结屏幕刷新与提示以加速批量重排
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;

                // 规则 7：一次性批量读取数据大矩阵的公式与显示值
                dynamic fullRange = distrSheet.Range[$"A{rowDataStart}:{mergeKeyColLetter}{lastRow}"];
                object[,]? formulaMatrix = fullRange.Formula as object[,];
                object[,]? valueMatrix = fullRange.Value2 as object[,];
                if (formulaMatrix == null || valueMatrix == null)
                {
                    result.Message = $"读取【{DistributionSheetName}】数据矩阵失败！";
                    return result;
                }

                int totalRows = lastRow - rowDataStart + 1;
                // 分离有效数据行与空白行（空白行整齐沉底）
                var validRows = new List<(int rank, string name, string model, string mfg, int origIdx, object[] cells, string mergeKey)>();
                var emptyRowCount = 0;

                for (int r = 1; r <= totalRows; r++)
                {
                    // 读取名称、型号、厂家与隐藏合并主键
                    string cName = Convert.ToString(valueMatrix[r, 2])?.Trim() ?? string.Empty;
                    string cModel = Convert.ToString(valueMatrix[r, 3])?.Trim() ?? string.Empty;
                    string cMfg = Convert.ToString(valueMatrix[r, 4])?.Trim() ?? string.Empty;
                    string cMergeKey = Convert.ToString(valueMatrix[r, mergeKeyCol])?.Trim() ?? string.Empty;

                    // 空白行统一计数并置底
                    if (string.IsNullOrWhiteSpace(cName) && string.IsNullOrWhiteSpace(cModel) && string.IsNullOrWhiteSpace(cMergeKey))
                    {
                        emptyRowCount++;
                        continue;
                    }

                    // 计算所属分组键及拖动顺序权重
                    bool isMatched = MatchDistributionSortKeyword(cName, currentKeywords, out _, out string matchedKw);
                    string displayName = isMatched ? matchedKw : (string.IsNullOrWhiteSpace(cName) ? cModel : cName);
                    string groupKey = isMatched ? $"{SortGroupKeywordPrefix}{matchedKw}" : $"{SortGroupRawPrefix}{displayName}";
                    int rank = groupRankMap.TryGetValue(groupKey, out int mappedRank) ? mappedRank : int.MaxValue;

                    // 拷贝 A~末箱柜列的全部单元格公式/值
                    object[] rowCells = new object[cabEndCol];
                    for (int c = 0; c < cabEndCol; c++)
                    {
                        rowCells[c] = formulaMatrix[r, c + 1] ?? string.Empty;
                    }

                    validRows.Add((rank, cName, cModel, cMfg, r, rowCells, cMergeKey));
                }

                // 按分组顺序 -> 名称 -> 型号 -> 厂家 -> 原行号执行稳定排序
                var sortedRows = validRows
                    .OrderBy(x => x.rank)
                    .ThenBy(x => x.name, StringComparer.OrdinalIgnoreCase)
                    .ThenBy(x => x.model, StringComparer.OrdinalIgnoreCase)
                    .ThenBy(x => x.mfg, StringComparer.OrdinalIgnoreCase)
                    .ThenBy(x => x.origIdx)
                    .ToList();

                // 构造写回二维矩阵：左侧 A~末箱柜列（含重建 A/K 列行号公式）与右侧纯文本合并主键列
                object[,] mainOutMatrix = new object[totalRows, cabEndCol];
                object[,] keyOutMatrix = new object[totalRows, 1];

                for (int i = 0; i < totalRows; i++)
                {
                    if (i < sortedRows.Count)
                    {
                        var rowItem = sortedRows[i];
                        int currRow = rowDataStart + i;
                        // 回填各列原始值或公式
                        for (int c = 0; c < cabEndCol; c++)
                        {
                            mainOutMatrix[i, c] = rowItem.cells[c];
                        }
                        // 重建 A 列动态连续行号公式
                        mainOutMatrix[i, 0] = $"=ROW()-ROW(A${rowCompHeader})";
                        // 重建 K 列 SUMPRODUCT 乘积求和公式，确保引用新行号 currRow
                        if (cabEndCol >= fixedColCount + 1)
                        {
                            mainOutMatrix[i, 10] = $"=SUMPRODUCT(${startCabColLetter}${rowCabQty}:${endCabColLetter}${rowCabQty}, {startCabColLetter}{currRow}:{endCabColLetter}{currRow})";
                        }
                        // 写入对应的隐藏合并主键
                        keyOutMatrix[i, 0] = rowItem.mergeKey;
                    }
                    else
                    {
                        // 尾部空行清空全部列
                        for (int c = 0; c < cabEndCol; c++)
                        {
                            mainOutMatrix[i, c] = string.Empty;
                        }
                        keyOutMatrix[i, 0] = string.Empty;
                    }
                }

                // 规则 7：一次性批量写回主矩阵公式与纯文本合并主键列（主键单独设文本格式防公式误解析）
                distrSheet.Range[$"A{rowDataStart}:{endCabColLetter}{lastRow}"].Formula = mainOutMatrix;
                dynamic keyRange = distrSheet.Range[$"{mergeKeyColLetter}{rowDataStart}:{mergeKeyColLetter}{lastRow}"];
                keyRange.NumberFormatLocal = "@";
                keyRange.Value2 = keyOutMatrix;

                // 立即刷新分布表公式计算结果
                try { distrSheet.Calculate(); } catch { }

                // 若勾选了「同时保存到默认名称排序表」，提取关键词序列并执行智能增量合并
                if (request.SaveToDefaultTable)
                {
                    var orderedToSave = new List<string>();
                    foreach (var grp in request.OrderedGroups)
                    {
                        if (grp.IsMatchedKeyword)
                        {
                            string kw = (grp.DisplayName ?? string.Empty).Trim();
                            if (!string.IsNullOrEmpty(kw)) orderedToSave.Add(kw);
                        }
                        else if (grp.SaveToDefault)
                        {
                            // 未收录项优先采用用户编辑后的关键词，留空则回退原名称
                            string customKw = !string.IsNullOrWhiteSpace(grp.SaveKeyword)
                                ? grp.SaveKeyword.Trim()
                                : (grp.DisplayName ?? string.Empty).Trim();
                            if (!string.IsNullOrEmpty(customKw)) orderedToSave.Add(customKw);
                        }
                    }

                    // 执行智能增量合并并持久化保存
                    var mergedKeywords = MergeSortKeywordsIncremental(currentKeywords, orderedToSave);
                    result.UpdatedKeywords = SaveDistributionNameSortKeywords(mergedKeywords);
                    result.SavedDefaultTable = true;
                }
                else
                {
                    result.UpdatedKeywords = currentKeywords;
                    result.SavedDefaultTable = false;
                }

                result.Success = true;
                result.ReorderedRowCount = sortedRows.Count;
                result.Message = result.SavedDefaultTable
                    ? $"已重排【{DistributionSheetName}】共 {sortedRows.Count} 行元件，并已增量保存至默认名称排序表！"
                    : $"已重排【{DistributionSheetName}】共 {sortedRows.Count} 行元件！";
                return result;
            }
            catch (Exception ex)
            {
                // 记录并返回异常信息
                LogHelper.WriteLog($"[分布排序] 应用拖动排序异常: {ex.Message}\r\n{ex.StackTrace}");
                result.Success = false;
                result.Message = $"应用分布排序失败: {ex.Message}";
                return result;
            }
            finally
            {
                // 恢复 Excel 屏幕刷新与警告开关
                try
                {
                    if (app != null)
                    {
                        app.ScreenUpdating = true;
                        app.DisplayAlerts = true;
                    }
                }
                catch { }
            }
        }

        #endregion

        #endregion
    }
}
