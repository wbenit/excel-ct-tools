using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ExcelDna.Integration;
using ExcelAddInDemo.Models;
using ExcelAddInDemo.Services;
using static ExcelAddInDemo.Tool;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 业务服务分部类：汇总调价与元件汇总表生成 (对应 summary_adjust_price.html)
    /// </summary>
    public static partial class ExcelServices
    {
        // 汇总调价窗口静态单例引用 (可空)
        private static SummaryAdjustPriceForm? _summaryAdjustPriceForm;

        /// <summary>
        /// 启动并弹出基于 WebView2 + Vue 3 的“汇总调价”窗口 (非模态，可编辑 Excel)
        /// </summary>
        public static void ShowSummaryAdjustPriceDialog()
        {
            try
            {
                // 以非模态方式展示汇总调价窗口，保持 Excel 处于可交互编辑状态
                ShowModelessForm(ref _summaryAdjustPriceForm, () => new SummaryAdjustPriceForm());
            }
            catch (Exception ex)
            {
                // 弹出异常提示信息
                System.Windows.Forms.MessageBox.Show($"弹出汇总调价窗口失败: {ex.Message}", "错误提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 探测当前活动工作簿中是否存在有效的“元件汇总表”
        /// 若存在有效汇总表，自动激活聚焦该工作表供用户即时编辑调价
        /// </summary>
        /// <param name="autoActivate">若存在是否自动激活切换至该表，默认为 true</param>
        /// <returns>汇总表存在状态数据模型</returns>
        public static Controllers.SummarySheetStatusDto CheckSummarySheetStatus(bool autoActivate = true)
        {
            // 初始化返回实体模型
            var status = new Controllers.SummarySheetStatusDto();

            try
            {
                // 获取 Excel Application 实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                // 若未获取到应用程序实例则直接返回未找到
                if (app == null) return status;

                // 获取当前活动工作簿
                dynamic? activeWb = app.ActiveWorkbook;
                // 若工作簿为空则直接返回未找到
                if (activeWb == null) return status;

                // 目标汇总表标准名称 (元件汇总表) --硬编码--
                string targetName = ComponentMatchDefaults.ComponentSummarySheetName;

                // 遍历活动工作簿下的所有工作表寻找目标表
                foreach (dynamic ws in activeWb.Worksheets)
                {
                    // 获取当前工作表名称文本
                    string wsName = Convert.ToString(ws.Name)?.Trim() ?? string.Empty;

                    // 比对是否为“元件汇总表”
                    if (string.Equals(wsName, targetName, StringComparison.OrdinalIgnoreCase))
                    {
                        // 探测已用行数，校验是否为具有有效元器件数据的表 (至少包含大标题、表头与数据行，行数 >= 5)
                        int usedRows = 0;
                        try { usedRows = ws.UsedRange.Rows.Count; } catch { }

                        // 若已用行数大于等于 5，判定为有效存在
                        if (usedRows >= 5)
                        {
                            // 标记存在状态为 true
                            status.Exists = true;
                            // 记录工作表名称
                            status.SheetName = wsName;
                            // 记录已用行数
                            status.RowCount = usedRows;
                            // 记录提示信息
                            status.Message = $"检测到已有有效【{wsName}】(包含 {usedRows} 行数据)";

                            // 若开启自动激活且当前活动表不是汇总表，平滑切换激活
                            if (autoActivate)
                            {
                                try
                                {
                                    // 激活聚焦至元件汇总表，提升用户即时交互体验
                                    ws.Activate();
                                }
                                catch { }
                            }

                            // 成功命中直接跳出遍历
                            break;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"CheckSummarySheetStatus 异常: {ex.Message}");
                // 异常时记录说明
                status.Message = ex.Message;
            }

            // 返回检测结果模型
            return status;
        }

        /// <summary>
        /// 遍历当前工作簿，读取所有分类工作表（Sheet）及对应箱柜台数统计
        /// 遵循规则 7 采用内存二维数组极速只读扫描，实现毫秒级瞬间打开弹窗
        /// </summary>
        public static List<Controllers.SummaryCategoryDto> GetCategorySheetsWithCabinetCount()
        {
            // 初始化分类返回数据容器
            var result = new List<Controllers.SummaryCategoryDto>();

            try
            {
                // 安全获取 Excel Application COM 接口实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return result;

                // 获取当前活动工作簿
                dynamic activeWb = app.ActiveWorkbook;
                if (activeWb == null) return result;

                // 确保 Excel 界面渲染处于开启状态，杜绝视口被意外冻结
                try { app.ScreenUpdating = true; } catch { }

                // 遍历工作簿中的所有工作表
                foreach (dynamic sheet in activeWb.Worksheets)
                    {
                        // 提取工作表名称文本
                        string sheetName = Convert.ToString(sheet.Name) ?? string.Empty;
                        string trimmedName = sheetName.Trim();

                        // 复用公共保留表/报表过滤逻辑，统一排除系统保留表及隐藏模板表 _CabinetTemplate_ 等
                        if (Tool.IsReservedOrReportSheet(trimmedName))
                        {
                            // 忽略系统保留表与非业务分类表
                            continue;
                        }

                        // 排除插件内部极深隐藏模板工作表 (xlSheetVeryHidden = 2) --硬编码--
                        try
                        {
                            // 校验工作表可见性，极深隐藏表绝不作为分类展示
                            if (Convert.ToInt32(sheet.Visible) == 2) continue;
                        }
                        catch { }

                        // 声明当前分类下的箱柜累计总台数及是否已命中有效箱柜行标记
                        int totalCount = 0;
                        bool hasValidCabinetRow = false;

                        // 规则 7: 优先通过内存二维数组极速只读扫描顶部汇总表区域 (以首个箱柜的 Det.Row - 8 作为汇总区末行边界)
                        try
                        {
                            // 默认扫描前 60 行；若存在带明细块的箱柜，则以第一个箱柜的 det.row - 8 为准
                            int scanEndRow = 60;
                            try
                            {
                                // 复用公共箱柜锚点映射，获取所有有效箱柜中的最小 Det 物理行号
                                var validCabinets = Tool.GetSheetValidCabinets((object)sheet, (object)activeWb);
                                // 过滤出具备有效明细起始行 (DetRow > 0) 的第一个箱柜行号
                                int firstDetRow = validCabinets
                                    .Where(c => c.Value.DetRow > 0)
                                    .Select(c => c.Value.DetRow)
                                    .DefaultIfEmpty(0)
                                    .Min();
                                // 有效 Det 行号大于 8 时，取 det.row - 8 作为顶部汇总区扫描末行
                                if (firstDetRow > 8)
                                {
                                    // 限定汇总区读取截止行，避免读取庞大明细区
                                    scanEndRow = firstDetRow - 8;
                                }
                            }
                            catch { }

                            // 一次性读取 A1:H{scanEndRow} 矩形区域到内存二维数组
                            dynamic topRange = sheet.Range[$"A1:H{scanEndRow}"];
                            object[,]? topMatrix = topRange?.Value2 as object[,];

                            if (topMatrix != null)
                            {
                                int rowCount = topMatrix.GetLength(0);
                                int colCount = topMatrix.GetLength(1);

                                // 1. 定位顶部箱柜汇总表的表头行 (通常在前 15 行内)
                                int headerRow = 0;
                                for (int r = 1; r <= Math.Min(15, rowCount); r++)
                                {
                                    // 提取当前行第 1~3 列文本
                                    string c1 = Convert.ToString(topMatrix[r, 1])?.Trim() ?? "";
                                    string c2 = Convert.ToString(topMatrix[r, 2])?.Trim() ?? "";
                                    string c3 = (colCount >= 3) ? (Convert.ToString(topMatrix[r, 3])?.Trim() ?? "") : "";

                                    // 命中标准表头关键字特征
                                    if (c1.Contains("序号") || c2.Contains("序号") || c2.Contains("柜号") || c2.Contains("设备") || c3.Contains("型号"))
                                    {
                                        headerRow = r;
                                        break;
                                    }
                                }

                                // 2. 若成功识别到汇总表头，向下遍历各箱柜汇总数据行
                                if (headerRow > 0)
                                {
                                    for (int r = headerRow + 1; r <= rowCount; r++)
                                    {
                                        // 提取 A 列序号、B 列柜号与 C 列设备名称/型号
                                        string noStr = Convert.ToString(topMatrix[r, 1])?.Trim() ?? "";
                                        string cabNo = (colCount >= 2) ? (Convert.ToString(topMatrix[r, 2])?.Trim() ?? "") : "";
                                        string cabName = (colCount >= 3) ? (Convert.ToString(topMatrix[r, 3])?.Trim() ?? "") : "";

                                        // 关键截断：遇到合计、总计、小计、大写、说明或签字落款等行，立即终止扫描 (绝不穿透至落款区)
                                        if (noStr.Contains("合计") || cabNo.Contains("合计") || cabName.Contains("合计") ||
                                            noStr.Contains("总计") || cabNo.Contains("总计") || cabName.Contains("总计") ||
                                            noStr.Contains("小计") || cabNo.Contains("小计") || cabName.Contains("小计") ||
                                            cabNo.Contains("大写") || cabName.Contains("大写") || noStr.Contains("说明") ||
                                            cabNo.Contains("说明") || cabNo.Contains("审核") || cabNo.Contains("批准") ||
                                            cabNo.Contains("制表") || cabNo.Contains("编制") || cabNo.Contains("明细") ||
                                            cabName.Contains("明细") || cabNo.Contains("元件"))
                                        {
                                            break;
                                        }

                                        // 排除 B 列(柜号)与 C 列(箱柜名称)同时为空的预留空行（防止仅 A 列有序号的空行被误计为 1 台）
                                        if (string.IsNullOrWhiteSpace(cabNo) && string.IsNullOrWhiteSpace(cabName))
                                        {
                                            // 跳过未录入箱柜内容的空白行
                                            continue;
                                        }

                                        // 排除中间可能重复出现的表头文本行
                                        if (noStr.Contains("序号") || cabNo.Contains("柜号") || cabName.Contains("设备"))
                                        {
                                            continue;
                                        }

                                        // 标记已成功探测到至少一条有效箱柜汇总行
                                        hasValidCabinetRow = true;

                                        // 默认单台箱柜数量为 1
                                        int cabQty = 1;
                                        // 用户明确要求：数量一定在 F 列 (第 6 列)，直接读取 F 列单元格内容，绝不尝试解析 E 列
                                        if (colCount >= 6)
                                        {
                                            object qVal = topMatrix[r, 6];
                                            // 采用 double 容错解析 (明确填写 0 或负数时按 0 计，不再误按默认 1 计)
                                            if (qVal != null && double.TryParse(Convert.ToString(qVal)?.Trim(), out double dQty))
                                            {
                                                cabQty = dQty > 0 ? (int)Math.Round(dQty) : 0;
                                            }
                                        }

                                        // 累加当前箱柜有效台数
                                        totalCount += cabQty;
                                    }
                                }
                            }
                        }
                        catch { }

                        // 3. 兜底 1: 仅当未探测到任何有效汇总箱柜行且台数为 0 时，尝试轻量统计 Cab_Sum_ 数量 (防止全填 0 被误兜底)
                        if (!hasValidCabinetRow && totalCount == 0)
                        {
                            try
                            {
                                int existingSumCount = 0;
                                dynamic sNames = sheet.Names;
                                if (sNames != null)
                                {
                                    // 遍历工作表现存定义名称
                                    foreach (dynamic n in sNames)
                                    {
                                        string nStr = Convert.ToString(n.Name) ?? "";
                                        // 匹配 Cab_Sum_ 汇总行定义名称前缀
                                        if (nStr.IndexOf("Cab_Sum_", StringComparison.OrdinalIgnoreCase) >= 0)
                                        {
                                            existingSumCount++;
                                        }
                                    }
                                }
                                if (existingSumCount > 0)
                                {
                                    // 采用现存汇总行数量
                                    totalCount = existingSumCount;
                                }
                            }
                            catch { }
                        }

                        // 4. 兜底 2: 最终保底（仅当未探测到有效箱柜行且已用行数超过 5 行时，默认保底计 1 台）
                        if (!hasValidCabinetRow && totalCount == 0)
                        {
                            try
                            {
                                dynamic usedRange = sheet.UsedRange;
                                if (usedRange != null && Convert.ToInt32(usedRange.Rows.Count) > 5)
                                {
                                    // 保底计 1 台
                                    totalCount = 1;
                                }
                            }
                            catch { }
                        }

                        // 将解析出的分类与台数加入结果列表
                        result.Add(new Controllers.SummaryCategoryDto
                        {
                            SheetName = sheetName,
                            CabinetCount = totalCount,
                            IsSelected = true
                        });
                    }
            }
            catch
            {
                // 捕获异常静默处理
            }

            return result;
        }

        /// <summary>
        /// 内存汇总聚合模型辅助类（支持 16 列完整字段与本体/附件拆分）
        /// </summary>
        private class AggregatedComponent
        {
            // 元件名称 (对应 Excel B 列)
            public string Name { get; set; } = string.Empty;

            // 型号规格 (对应 Excel C 列)
            public string Model { get; set; } = string.Empty;

            // 生产厂家 / 品牌 (对应 Excel H 列 / 原明细 D 列)
            public string Manufacturer { get; set; } = string.Empty;

            // 计量单位 (对应 Excel D 列 / 原明细 E 列)
            public string Unit { get; set; } = string.Empty;

            // 数量 (包含箱柜台数乘积计算后的汇总总数量，对应 Excel E 列)
            public decimal Quantity { get; set; } = 0;

            // 销售单价 (加权平均单价，对应 Excel F 列)
            public decimal UnitPrice { get; set; } = 0;

            // 销售总价 (包含箱柜台数乘积计算后的汇总总金额，对应 Excel G 列)
            public decimal TotalPrice { get; set; } = 0;

            // 成本单价 (加权平均成本单价，对应 Excel I 列)
            public decimal CostUnitPrice { get; set; } = 0;

            // 成本总价 (包含箱柜台数乘积计算后的汇总成本金额)
            public decimal CostTotalPrice { get; set; } = 0;

            // 报出系数 (销售单价/成本单价 或 原明细 L 列加价系数，对应 Excel J 列)
            public decimal MarkupFactor { get; set; } = 1.0m;

            // 本体表价 (从明细 M 列公式第一项解析提取，对应 Excel K 列)
            public decimal BasePrice { get; set; } = 0;

            // 本体折扣 (从明细 N 列公式解析提取，对应 Excel L 列)
            public decimal BaseDiscount { get; set; } = 1.0m;

            // 附件表价 (从明细 M 列公式第二项及之后项累加解析，对应 Excel M 列)
            public decimal AccessoryPrice { get; set; } = 0;

            // 附件折扣 (从明细 N 列公式解析提取，对应 Excel N 列)
            public decimal AccessoryDiscount { get; set; } = 1.0m;

            // 备注说明 (对应 Excel O 列 / 原明细 I 列)
            public string Remark { get; set; } = string.Empty;

            // 所属类别 (对应 Excel P 列 / 原明细 Q 列，默认“元件”)
            public string Category { get; set; } = "元件";

            // 原始型号规格 (预留扩展)
            public string OriginalModel { get; set; } = string.Empty;

            // 明细表 U 列原始型号 (汇总表 R 列对应，相同规格合并时用“，”连接)
            public string RawModelFromU { get; set; } = string.Empty;

            // 额定电流 (对应明细表 W 列 / 汇总表 T 列)
            public string Current { get; set; } = string.Empty;

            // 极数 (对应明细表 X 列 / 汇总表 U 列)
            public string Poles { get; set; } = string.Empty;

            // 脱扣方式 (对应明细表 Y 列 / 汇总表 V 列)
            public string Tripping { get; set; } = string.Empty;

            // 配套附件 (对应明细表 Z 列 / 汇总表 W 列)
            public string Accessory { get; set; } = string.Empty;

            // 扩展参数 1 / 图块名称 (对应明细表 AA 列 / 汇总表 X 列)
            public string Param1 { get; set; } = string.Empty;

            // 扩展参数 2 / 图块类别 (对应明细表 AB 列 / 汇总表 Y 列)
            public string Param2 { get; set; } = string.Empty;

            // CAD 图元句柄 (对应明细表 AD 列 / 汇总表 AD 列)
            public string Handle { get; set; } = string.Empty;

            // 所属分类工作表 Sheet 名称
            public string SheetName { get; set; } = string.Empty;

            // 分类明细表 M 列表价总额 (供按价格合并与 AA 列主键生成使用)
            public decimal ListPriceM { get; set; } = 0;

            // 合并后的主键字符串 (写入汇总表隐藏列 AA，供一键更新精确匹配)
            public string MergeKey { get; set; } = string.Empty;
        }

        /// <summary>
        /// 从明细 M 列（面价/表价）中拆分本体表价与附件表价
        /// 规则：形如 =159.05+336.2 时，第一个加数 159.05 为本体，后续所有加数 336.2 累加为附件
        /// </summary>
        /// <param name="valM">单元格计算值 (Value2)</param>
        /// <param name="formulaM">单元格公式字符串 (Formula)</param>
        /// <param name="basePrice">输出解析出的本体表价</param>
        /// <param name="accPrice">输出解析出的附件表价</param>
        private static void ParseBaseAndAccessoryPrice(
            object? valM,
            object? formulaM,
            out decimal basePrice,
            out decimal accPrice)
        {
            // 初始化默认本体表价为 0
            basePrice = 0;
            // 初始化默认附件表价为 0
            accPrice = 0;

            // 提取公式字符串与数值字符串
            string formulaStr = Convert.ToString(formulaM)?.Trim() ?? string.Empty;
            // 提取纯数值字符串
            string valStr = Convert.ToString(valM)?.Trim() ?? string.Empty;

            // 优先分析公式字符串：若公式以 "=" 开头且包含加号 "+"
            if (!string.IsNullOrEmpty(formulaStr) && formulaStr.StartsWith("="))
            {
                // 去除前导等号
                string cleanFormula = formulaStr.Substring(1).Trim();
                // 若包含加号说明有本体和附件组合
                if (cleanFormula.Contains("+"))
                {
                    // 按加号分割各项表达式
                    string[] parts = cleanFormula.Split('+');
                    if (parts.Length > 0)
                    {
                        // 第一项为本体表价
                        if (decimal.TryParse(parts[0].Trim(), out decimal p0))
                        {
                            basePrice = p0;
                        }

                        // 第二项及后续所有项累加为附件表价
                        decimal sumAcc = 0;
                        for (int i = 1; i < parts.Length; i++)
                        {
                            if (decimal.TryParse(parts[i].Trim(), out decimal pi))
                            {
                                sumAcc += pi;
                            }
                        }
                        // 赋值附件总表价
                        accPrice = sumAcc;
                        return;
                    }
                }
                else
                {
                    // 单项公式，如 =22000
                    if (decimal.TryParse(cleanFormula, out decimal pSingle))
                    {
                        basePrice = pSingle;
                        accPrice = 0;
                        return;
                    }
                }
            }

            // 若无公式或公式为纯数值，直接解析计算后的数值 Value2
            if (decimal.TryParse(valStr, out decimal directVal))
            {
                basePrice = directVal;
                accPrice = 0;
            }
        }

        /// <summary>
        /// 从明细 N 列（折扣）中拆分本体折扣与附件折扣
        /// 规则：形如 =(159.05*1*0.5+336.2*1*1)/495.25 时，拆分提取本体折扣 0.5 与附件折扣 1.0
        /// </summary>
        /// <param name="valN">单元格计算值 (Value2)</param>
        /// <param name="formulaN">单元格公式字符串 (Formula)</param>
        /// <param name="basePrice">已解析出的本体表价</param>
        /// <param name="accPrice">已解析出的附件表价</param>
        /// <param name="baseDiscount">输出解析出的本体折扣</param>
        /// <param name="accDiscount">输出解析出的附件折扣</param>
        private static void ParseBaseAndAccessoryDiscount(
            object? valN,
            object? formulaN,
            decimal basePrice,
            decimal accPrice,
            out decimal baseDiscount,
            out decimal accDiscount)
        {
            // 初始化默认本体折扣为 1.0
            baseDiscount = 1.0m;
            // 初始化默认附件折扣为 1.0
            accDiscount = 1.0m;

            // 提取公式字符串与数值字符串
            string formulaStr = Convert.ToString(formulaN)?.Trim() ?? string.Empty;
            // 提取纯数值字符串
            string valStr = Convert.ToString(valN)?.Trim() ?? string.Empty;

            // 优先分析公式字符串
            if (!string.IsNullOrEmpty(formulaStr) && formulaStr.StartsWith("="))
            {
                // 去除前导等号
                string expr = formulaStr.Substring(1).Trim();

                // 兼容外层 ROUND(...) 函数包裹：如 =ROUND((159.05*1*0.5+336.2*1*1)/495.25 ,2)
                if (expr.StartsWith("ROUND(", StringComparison.OrdinalIgnoreCase) && expr.EndsWith(")"))
                {
                    // 去除前导 "ROUND(" 和末尾 ")"
                    string inner = expr.Substring(6, expr.Length - 7).Trim();
                    // 查找末尾的小数位参数分隔逗号（如 ,2 或 , 2）
                    int lastComma = inner.LastIndexOf(',');
                    if (lastComma > 0)
                    {
                        expr = inner.Substring(0, lastComma).Trim();
                    }
                    else
                    {
                        expr = inner;
                    }
                }

                // 检查是否为复合公式，形如 (A*B*C + D*E*F)/G 或 A*B*C + D*E*F
                if (expr.Contains("*") && expr.Contains("+"))
                {
                    // 提取分子部分：若包含除号 "/" 则截取分子，并去除外层括号
                    string numerator = expr;
                    int slashIdx = expr.LastIndexOf('/');
                    if (slashIdx > 0)
                    {
                        numerator = expr.Substring(0, slashIdx).Trim();
                    }
                    // 清理外层可能存在的圆括号
                    while (numerator.StartsWith("(") && numerator.EndsWith(")"))
                    {
                        numerator = numerator.Substring(1, numerator.Length - 2).Trim();
                    }

                    // 按加号分割各加数项
                    string[] terms = numerator.Split('+');
                    if (terms.Length > 0)
                    {
                        // 解析第一项（本体项）：如 159.05*1*0.5，保留 2 位小数
                        baseDiscount = Math.Round(ExtractDiscountFromTerm(terms[0], basePrice), 2);

                        // 解析第二项及后续项（附件项）：如 336.2*1*1
                        if (terms.Length > 1)
                        {
                            decimal totalAccWeighted = 0;
                            decimal totalAccBase = 0;
                            for (int i = 1; i < terms.Length; i++)
                            {
                                string[] termFactors = terms[i].Split('*');
                                decimal d = ExtractDiscountFromTerm(terms[i], 0);
                                decimal p = 0;
                                if (termFactors.Length > 0 && decimal.TryParse(termFactors[0].Trim().Trim('(', ')'), out decimal pFactor))
                                {
                                    p = pFactor;
                                }
                                decimal qty = 1;
                                if (termFactors.Length > 2 && decimal.TryParse(termFactors[1].Trim().Trim('(', ')'), out decimal qFactor))
                                {
                                    qty = qFactor;
                                }

                                totalAccWeighted += (p * qty * d);
                                totalAccBase += (p * qty);
                            }

                            if (totalAccBase > 0)
                            {
                                // 附件折扣按加权平均计算，保留 2 位小数 (如 0.85)
                                accDiscount = Math.Round(totalAccWeighted / totalAccBase, 2);
                            }
                            else
                            {
                                accDiscount = Math.Round(ExtractDiscountFromTerm(terms[1], accPrice), 2);
                            }
                        }
                        return;
                    }
                }
                else
                {
                    // 简单公式，如 =0.85 或 =1 或 =ROUND(0.852, 2)
                    string cleanSimple = expr.Trim();
                    if (decimal.TryParse(cleanSimple, out decimal simpleD))
                    {
                        baseDiscount = Math.Round(simpleD, 2);
                        accDiscount = accPrice > 0 ? baseDiscount : 1.0m;
                        return;
                    }
                }
            }

            // 若无公式或为纯数值，直接解析 Value2 并保留 2 位小数
            if (decimal.TryParse(valStr, out decimal parsedVal))
            {
                baseDiscount = Math.Round(parsedVal, 2);
                accDiscount = accPrice > 0 ? baseDiscount : 1.0m;
            }
        }

        /// <summary>
        /// 从单项乘积表达式（如 159.05*1*0.5 或 159.05*0.5 或 0.5）中提取折扣系数
        /// </summary>
        /// <param name="termStr">单项表达式字符串</param>
        /// <param name="expectedPrice">预期的表价值（辅助匹配）</param>
        /// <returns>提取出的折扣数值</returns>
        private static decimal ExtractDiscountFromTerm(string termStr, decimal expectedPrice)
        {
            // 清洗首尾空格与圆括号
            termStr = termStr.Trim().Trim('(', ')');
            if (string.IsNullOrEmpty(termStr)) return 1.0m;

            // 按乘号分割因子
            string[] factors = termStr.Split('*');
            if (factors.Length == 1)
            {
                // 仅一个因子，直接解析为折扣
                if (decimal.TryParse(factors[0].Trim(), out decimal dSingle))
                {
                    return dSingle;
                }
                return 1.0m;
            }

            if (factors.Length == 2)
            {
                // 两个因子，形如 159.05*0.5 或 0.5*159.05
                if (decimal.TryParse(factors[0].Trim(), out decimal f0) && decimal.TryParse(factors[1].Trim(), out decimal f1))
                {
                    if (expectedPrice > 0 && Math.Abs(f0 - expectedPrice) < 0.01m)
                    {
                        return f1;
                    }
                    if (expectedPrice > 0 && Math.Abs(f1 - expectedPrice) < 0.01m)
                    {
                        return f0;
                    }
                    // 默认取较小者为折扣
                    return Math.Min(f0, f1);
                }
            }

            if (factors.Length >= 3)
            {
                // 三个及以上因子，标准结构为 价格 * 数量 * 折扣
                // 优先取第 3 个因子（索引 2）
                if (decimal.TryParse(factors[2].Trim(), out decimal f2))
                {
                    return f2;
                }
                // 兜底取最后一个因子
                if (decimal.TryParse(factors[factors.Length - 1].Trim(), out decimal fLast))
                {
                    return fLast;
                }
            }

            // 默认返回 1.0
            return 1.0m;
        }

        /// <summary>
        /// 解析分类明细表 M 列（表价/面价）总数值，优先读取 Value2，异常或空值时回退解析公式之和
        /// </summary>
        /// <param name="valM">M 列单元格计算值 (Value2)</param>
        /// <param name="formulaM">M 列单元格公式字符串 (Formula)</param>
        /// <returns>解析后的 M 列表价数值</returns>
        private static decimal ParseListPriceM(object? valM, object? formulaM)
        {
            // 若 COM 直接返回数值类型，优先安全转换避免字符串格式化误差
            if (valM is double dVal)
            {
                // 校验有效有限数值范围
                if (!double.IsNaN(dVal) && !double.IsInfinity(dVal))
                {
                    return Convert.ToDecimal(dVal);
                }
            }
            else if (valM is decimal decVal)
            {
                // 本身为 decimal 直接返回
                return decVal;
            }
            else if (valM is int intVal)
            {
                // 整数安全转换
                return intVal;
            }
            else if (valM != null)
            {
                // 清洗字符串并使用 InvariantCulture 兼容科学计数法与千分位格式
                string valStr = Convert.ToString(valM)?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(valStr) &&
                    double.TryParse(valStr, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out double parsedDouble) &&
                    !double.IsNaN(parsedDouble) && !double.IsInfinity(parsedDouble))
                {
                    // 转换为高精度 decimal 返回
                    return Convert.ToDecimal(parsedDouble);
                }
            }

            // 若 Value2 为空或不可解析（例如手动计算模式未计算），回退拆分公式本体与附件并相加
            ParseBaseAndAccessoryPrice(valM, formulaM, out decimal basePrice, out decimal accPrice);
            return basePrice + accPrice;
        }

        /// <summary>
        /// 根据合并条件统一生成主键字符串（用于元件汇总表分组聚合与 AA 列匹配键生成）
        /// </summary>
        private static string BuildSummaryMergeKey(
            Controllers.MergeConditionsDto? mergeConditions,
            string name,
            string model,
            string manufacturer,
            decimal listPriceM,
            string remark,
            string rawModelFromU)
        {
            // 确保合并条件对象非空
            var cond = mergeConditions ?? new Controllers.MergeConditionsDto();
            // 构建主键片段集合
            var keyParts = new List<string>();

            // 有效原始型号：优先取明细表 U 列，U 列为空时自动回退取 C 列型号
            string effectiveRawModel = !string.IsNullOrWhiteSpace(rawModelFromU)
                ? rawModelFromU.Trim()
                : (model ?? string.Empty).Trim();

            // 1. 按名称合并（明细表 B 列）
            if (cond.ByName)
            {
                keyParts.Add((name ?? string.Empty).Trim());
            }

            // 2. 按型号合并（明细表 U 列原始型号，为空时回退 C 列型号）
            if (cond.ByModel)
            {
                keyParts.Add(effectiveRawModel);
            }

            // 3. 按厂家合并（明细表 D 列，勾选“无厂家”时空白厂家统一为空串）
            if (cond.ByManufacturer)
            {
                string trimmedMfr = (manufacturer ?? string.Empty).Trim();
                keyParts.Add((cond.IncludeNoManufacturer && string.IsNullOrWhiteSpace(trimmedMfr)) ? string.Empty : trimmedMfr);
            }

            // 4. 按价格合并（明细表 M 列表价，统一保留 2 位小数消除浮点格式差异）
            if (cond.ByPrice)
            {
                keyParts.Add(Math.Round(listPriceM, 2).ToString("0.00", CultureInfo.InvariantCulture));
            }

            // 5. 按备注合并（明细表 I 列）
            if (cond.ByRemark)
            {
                keyParts.Add((remark ?? string.Empty).Trim());
            }

            // 6. 兼容旧配置：按原图型号合并（同样使用有效原始型号）
            if (cond.ByOriginalModel)
            {
                keyParts.Add(effectiveRawModel);
            }

            // 7. 兜底：若所有合并选项均未勾选，默认使用有效原始型号作为主键
            if (keyParts.Count == 0)
            {
                keyParts.Add(effectiveRawModel);
            }

            // 使用固定双竖线分隔符拼接完整主键 --硬编码--
            return string.Join("||", keyParts);
        }

        /// <summary>
        /// <summary>
        /// 执行元件数据提取、内存合并聚合并在当前工作簿生成“元件汇总表” (17 列双层表头版，包含“原型号规格”基准参考列)
        /// 支持过程进度委托回调
        /// </summary>
        public static bool GenerateComponentSummarySheet(Controllers.GenerateSummaryRequest request, Action<int, string>? onProgress = null)
        {
            // 校验请求参数有效性
            // 记录进入前的原始计算模式与事件监听状态，以便在 finally 中无损还原
            object? oldCalculation = null;
            bool? oldEnableEvents = null;

            try
            {
                // 获取当前活动的 Excel Application 实例 (安全访问)
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                // 若未获取到 Excel 实例直接返回失败
                if (app == null) return false;

                // 获取活动工作簿
                dynamic activeWb = app.ActiveWorkbook;
                // 若工作簿为空则返回失败
                if (activeWb == null) return false;

                // 读取环境初始配置
                try { oldCalculation = app.Calculation; } catch { }
                try { oldEnableEvents = app.EnableEvents; } catch { }

                // 核心提速：临时关闭 Excel 自动计算，防止写入数百行公式及设置样式时触发公式级联重算风暴
                try { app.Calculation = -4135; /* -4135 代表 XlCalculation.xlCalculationManual 手动计算 --硬编码-- */ } catch { }
                // 临时抑制工作表事件广播
                try { app.EnableEvents = false; } catch { }
                // 临时关闭屏幕刷新与提示警告以提升处理速度
                app.ScreenUpdating = false;
                // 关闭 Excel 警告弹窗
                app.DisplayAlerts = false;

                // 原始元器件提取列表
                var rawComponents = new List<AggregatedComponent>();
                // 获取选中的分类表总数
                int totalSheets = request.SelectedSheets.Count;
                int currentSheetIndex = 0;

                // 遍历用户选中的所有分类工作表
                foreach (string sheetName in request.SelectedSheets)
                {
                    currentSheetIndex++;
                    // 阶段进度上报：计算当前分类表扫描百分比
                    int progressVal = (int)(5 + (double)currentSheetIndex / (totalSheets + 1) * 70);
                    onProgress?.Invoke(progressVal, $"正在读取分类表 [{sheetName}] ({currentSheetIndex}/{totalSheets})...");

                    // 定义工作表动态对象
                    dynamic? sheet = null;
                    try
                    {
                        // 按名称获取工作表 COM 实例
                        sheet = activeWb.Worksheets[sheetName];
                    }
                    catch { continue; }
                    // 校验工作表非空
                    if (sheet == null) continue;

                    // 规则 8: 在操作/生成元件汇总表前，强制调用 FixAndFillCabinetNamesForSheet 自愈并校准定义名称
                    Tool.FixAndFillCabinetNamesForSheet(sheet);

                    // 调用公共方法构建当前分类表的有效箱柜锚点字典 (规则 6)
                    var validCabinets = Tool.GetSheetValidCabinets(sheet, activeWb);
                    if (validCabinets.Count == 0) continue;

                    // 规则 7 终极优化：单次 COM 调用抓取该分类表整表 A1:AD{maxUsedRow} 大二维数组到内存
                    // 彻底消除对 200+ 台箱柜进行数百次 Range 切片与单格读取的巨量 COM 往返
                    int maxUsedRow = 200;
                    try
                    {
                        // 动态获取当前分类表已用区域下边界
                        dynamic uRange = sheet.UsedRange;
                        if (uRange != null)
                        {
                            // 计算最大行号
                            int uRow = Convert.ToInt32(uRange.Row);
                            int uCount = Convert.ToInt32(uRange.Rows.Count);
                            // 预留容错行
                            maxUsedRow = Math.Max(uRow + uCount + 10, 200);
                        }
                    }
                    catch { }

                    // 一次性读取整张分类表 A1:AD{maxUsedRow} 共 30 列的值与公式矩阵 (单表仅 1 次 COM 调用)
                    dynamic sheetDataRange = sheet.Range[$"A1:AD{maxUsedRow}"];
                    object[,] sheetValMatrix = (object[,])sheetDataRange.Value2;
                    object[,] sheetFormulaMatrix = (object[,])sheetDataRange.Formula;
                    int maxArrRow = sheetValMatrix.GetLength(0);
                    int maxArrCol = sheetValMatrix.GetLength(1);

                    // 本地安全提取委托 (0 次 COM 调用)
                    object? GetSheetVal(int r, int c)
                    {
                        if (r >= 1 && r <= maxArrRow && c >= 1 && c <= maxArrCol) return sheetValMatrix[r, c];
                        return null;
                    }
                    object? GetSheetFormula(int r, int c)
                    {
                        if (r >= 1 && r <= maxArrRow && c >= 1 && c <= maxArrCol) return sheetFormulaMatrix[r, c];
                        return null;
                    }

                    // 统计当前分类表自动补齐 U 列原始型号的箱柜数量与行数
                    int backfilledCabinetCount = 0;
                    int backfilledRowCount = 0;

                    // 遍历当前分类表中的每个箱柜 (全内存切片提取，零 COM 开销)
                    foreach (var cab in validCabinets)
                    {
                        // 缺少明细锚点则跳过
                        if (cab.Value.Det == null) continue;

                        // 获取明细起始行号与小计行号
                        int detRow = Convert.ToInt32(cab.Value.Det.Row);
                        // 小计行号默认为 detRow + 27 --硬编码--
                        int subsumRow = cab.Value.Subsum != null ? Convert.ToInt32(cab.Value.Subsum.Row) : detRow + 27;
                        // 元器件区域起始行与终止行
                        int compStartRow = detRow + 2;
                        // 终止行为小计行前一行 (规则 6)
                        int compEndRow = subsumRow - 1;
                        // 行号倒置则跳过当前箱柜
                        if (compEndRow < compStartRow) continue;

                        // 汇总前按行检查：只要 Q 列为“元件”、U 列为空且 C 列型号非空，即标记需要补齐 U 列（含台数为 0 的箱柜）
                        bool needBackfillU = false;
                        for (int curR = compStartRow; curR <= compEndRow; curR++)
                        {
                            // 提取当前行 Q 列 (索引 17)、U 列 (索引 21) 与 C 列 (索引 3) 文本
                            string qValCheck = Convert.ToString(GetSheetVal(curR, 17))?.Trim() ?? string.Empty;
                            string uValCheck = Convert.ToString(GetSheetVal(curR, 21))?.Trim() ?? string.Empty;
                            string cValCheck = Convert.ToString(GetSheetVal(curR, 3))?.Trim() ?? string.Empty;
                            // 只要发现任意一行类别为元件、U 列为空且 C 列非空，即触发该柜单次批量回填
                            if (string.Equals(qValCheck, "元件", StringComparison.Ordinal) &&
                                string.IsNullOrWhiteSpace(uValCheck) &&
                                !string.IsNullOrWhiteSpace(cValCheck))
                            {
                                needBackfillU = true;
                                break;
                            }
                        }

                        // 若该箱柜存在待补齐的“元件”空 U 列行，构造单列数组保留原有 U 列并补齐空行
                        if (needBackfillU)
                        {
                            // 计算箱柜元器件总行数并构造单列回填矩阵
                            int cabCompRows = compEndRow - compStartRow + 1;
                            object[,] uFillMatrix = new object[cabCompRows, 1];
                            for (int offset = 0; offset < cabCompRows; offset++)
                            {
                                // 计算当前物理行号并读取原有 U 列、Q 列类别与 C 列型号
                                int curRow = compStartRow + offset;
                                string uRaw = Convert.ToString(GetSheetVal(curRow, 21)) ?? string.Empty;
                                string qVal = Convert.ToString(GetSheetVal(curRow, 17))?.Trim() ?? string.Empty;
                                string cVal = Convert.ToString(GetSheetVal(curRow, 3))?.Trim() ?? string.Empty;
                                // 仅当该行 U 列为空、Q 列为“元件”且 C 列非空时用 C 列补齐
                                if (string.IsNullOrWhiteSpace(uRaw) &&
                                    string.Equals(qVal, "元件", StringComparison.Ordinal) &&
                                    !string.IsNullOrWhiteSpace(cVal))
                                {
                                    // 写入 C 列型号并累加已补齐行数
                                    uFillMatrix[offset, 0] = cVal;
                                    backfilledRowCount++;
                                    // 校验边界后同步刷新内存矩阵中的 U 列，保证后续汇总无需再次 COM 读取
                                    if (curRow >= 1 && curRow <= maxArrRow && 21 <= maxArrCol)
                                    {
                                        sheetValMatrix[curRow, 21] = cVal;
                                    }
                                }
                                else
                                {
                                    // 保留原有 U 列内容不变（不覆盖已有原始型号，也不填充非元件行）
                                    uFillMatrix[offset, 0] = uRaw;
                                }
                            }

                            // 规则 7：先设为文本格式防止型号被科学计数法或日期转义，再单次批量写入 Value2
                            dynamic uFillRange = sheet.Range[$"U{compStartRow}:U{compEndRow}"];
                            uFillRange.NumberFormatLocal = "@";
                            uFillRange.Value2 = uFillMatrix;
                            // 累计本分类表已回填箱柜数
                            backfilledCabinetCount++;
                        }

                        // 汇总行号
                        int sumRow = cab.Value.Sum != null ? Convert.ToInt32(cab.Value.Sum.Row) : 0;
                        // 默认单台箱柜台数
                        int cabQty = 1;

                        // 获取柜体台数（规则 6 & 8，优先从内存大矩阵读取汇总行 F 列数量，0 COM 调用）
                        bool skipCab = false;
                        if (sumRow > 0)
                        {
                            try
                            {
                                // 优先从内存大矩阵读取汇总行数量 (第 6 列 F 列与第 5 列 E 列)
                                object? qVal = GetSheetVal(sumRow, 6) ?? GetSheetVal(sumRow, 5);
                                // 解析汇总行填写的箱柜数量
                                if (qVal != null && decimal.TryParse(Convert.ToString(qVal)?.Trim(), out decimal pQty))
                                {
                                    // 核心修复：若顶部汇总行箱柜数量明确为 0 或负数，则标记跳过该箱柜不纳入统计
                                    if (pQty <= 0)
                                    {
                                        skipCab = true;
                                    }
                                    else
                                    {
                                        cabQty = (int)Math.Round(pQty);
                                    }
                                }
                            }
                            catch { }
                        }

                        // 若该箱柜数量明确为 0 则直接跳过不纳入元件汇总
                        if (skipCab) continue;

                        // 逐行解析元器件字段 (直接在内存二维大数组中切片提取)
                        for (int curR = compStartRow; curR <= compEndRow; curR++)
                        {
                            // B 列 (索引 2): 元件名称
                            string compName = Convert.ToString(GetSheetVal(curR, 2)) ?? string.Empty;
                            // C 列 (索引 3): 型号规格 (从分类表中提取时的原始型号规格)
                            string model = Convert.ToString(GetSheetVal(curR, 3)) ?? string.Empty;

                            // 跳过名称与型号均为空的空白行
                            if (string.IsNullOrWhiteSpace(compName) && string.IsNullOrWhiteSpace(model))
                            {
                                continue;
                            }

                            // D 列 (索引 4): 生产厂家
                            string mfg = Convert.ToString(GetSheetVal(curR, 4)) ?? string.Empty;
                            // E 列 (索引 5): 单位
                            string unit = Convert.ToString(GetSheetVal(curR, 5)) ?? string.Empty;

                            // F 列 (索引 6): 数量
                            decimal qty = 0;
                            // 解析数量数值
                            if (decimal.TryParse(Convert.ToString(GetSheetVal(curR, 6)), out decimal q)) qty = q;

                            // G 列 (索引 7): 销售单价
                            decimal unitPrice = 0;
                            // 解析单价值
                            if (decimal.TryParse(Convert.ToString(GetSheetVal(curR, 7)), out decimal p)) unitPrice = p;

                            // H 列 (索引 8): 销售总价
                            decimal totalP = 0;
                            // 解析销售总价
                            if (decimal.TryParse(Convert.ToString(GetSheetVal(curR, 8)), out decimal tp)) totalP = tp;
                            // 若总价未填写则自动计算
                            else totalP = qty * unitPrice;

                            // I 列 (索引 9): 备注
                            string remark = Convert.ToString(GetSheetVal(curR, 9)) ?? string.Empty;

                            // J 列 (索引 10): 成本单价
                            decimal costUnitPrice = 0;
                            // 解析成本单价
                            if (decimal.TryParse(Convert.ToString(GetSheetVal(curR, 10)), out decimal cp)) costUnitPrice = cp;

                            // K 列 (索引 11): 成本总价
                            decimal costTotalPrice = 0;
                            // 解析成本总价
                            if (decimal.TryParse(Convert.ToString(GetSheetVal(curR, 11)), out decimal ctp)) costTotalPrice = ctp;
                            // 缺省时自动计算成本总价
                            else costTotalPrice = qty * costUnitPrice;

                            // L 列 (索引 12): 报出系数 / 加价系数
                            decimal markupFactor = 1.0m;
                            // 解析报出系数值
                            if (decimal.TryParse(Convert.ToString(GetSheetVal(curR, 12)), out decimal mf) && mf > 0) markupFactor = mf;
                            // 若未指定则根据售价与成本计算加价系数
                            else if (costUnitPrice > 0 && unitPrice > 0) markupFactor = Math.Round(unitPrice / costUnitPrice, 2);

                            // M 列 (索引 13): 表价 / 面价公式与拆分
                            object? valM = GetSheetVal(curR, 13);
                            // 获取 M 列公式
                            object? formulaM = GetSheetFormula(curR, 13);
                            // 解析 M 列表价总额（供按价格合并与 AA 列主键生成使用）
                            decimal listPriceM = ParseListPriceM(valM, formulaM);
                            // 拆分本体与附件表价
                            ParseBaseAndAccessoryPrice(valM, formulaM, out decimal basePrice, out decimal accPrice);

                            // N 列 (索引 14): 折扣公式与拆分
                            object? valN = GetSheetVal(curR, 14);
                            // 获取 N 列公式
                            object? formulaN = GetSheetFormula(curR, 14);
                            // 拆分本体与附件折扣
                            ParseBaseAndAccessoryDiscount(valN, formulaN, basePrice, accPrice, out decimal baseDiscount, out decimal accDiscount);

                            // Q 列 (索引 17): 类别
                            string compCategory = Convert.ToString(GetSheetVal(curR, 17)) ?? string.Empty;
                            // 默认分类名称为“元件” --硬编码--
                            if (string.IsNullOrWhiteSpace(compCategory)) compCategory = "元件";

                            // U 列 (索引 21): 原始型号 (分类明细表中该元件的原始信息)
                            string uColModel = Convert.ToString(GetSheetVal(curR, 21)) ?? string.Empty;

                            // W 列 (索引 23): Current 额定电流
                            string currentVal = Convert.ToString(GetSheetVal(curR, 23))?.Trim() ?? string.Empty;
                            // X 列 (索引 24): Poles 极数
                            string polesVal = Convert.ToString(GetSheetVal(curR, 24))?.Trim() ?? string.Empty;
                            // Y 列 (索引 25): trip 脱扣方式
                            string tripVal = Convert.ToString(GetSheetVal(curR, 25))?.Trim() ?? string.Empty;
                            // Z 列 (索引 26): Accessory 配套附件
                            string accVal = Convert.ToString(GetSheetVal(curR, 26))?.Trim() ?? string.Empty;
                            // AA 列 (索引 27): BlockName 扩展参数1 / 图块名称
                            string param1Val = Convert.ToString(GetSheetVal(curR, 27))?.Trim() ?? string.Empty;
                            // AB 列 (索引 28): BlockCategory 扩展参数2 / 图块类别
                            string param2Val = Convert.ToString(GetSheetVal(curR, 28))?.Trim() ?? string.Empty;
                            // AD 列 (索引 30): CAD 句柄
                            string handleVal = Convert.ToString(GetSheetVal(curR, 30))?.Trim() ?? string.Empty;

                            // 计算经过箱柜台数放大后的实际总数量与实际总金额
                            decimal totalQty = qty * cabQty;
                            // 计算放大后的销售总金额
                            decimal finalTotalPrice = totalP * cabQty;
                            // 计算放大后的成本总金额
                            decimal finalCostTotalPrice = costTotalPrice * cabQty;

                            // 计算有效原始型号：U 列非空取 U 列，U 列为空时回退取 C 列型号
                            string effectiveUModel = !string.IsNullOrWhiteSpace(uColModel) ? uColModel.Trim() : model.Trim();

                            // 将提取到的元件明细添加至临时列表
                            rawComponents.Add(new AggregatedComponent
                            {
                                Name = compName.Trim(),
                                OriginalModel = effectiveUModel, // 记录有效原始型号（U 列优先，空则回退 C 列）
                                RawModelFromU = effectiveUModel, // 记录有效原始型号供合并与汇总表 C 列展示
                                Model = model.Trim(), // 当前分类表 C 列型号规格（汇总至汇总表 D 列）
                                Manufacturer = mfg.Trim(),
                                Unit = unit.Trim(),
                                Quantity = totalQty,
                                UnitPrice = unitPrice,
                                TotalPrice = finalTotalPrice,
                                CostUnitPrice = costUnitPrice,
                                CostTotalPrice = finalCostTotalPrice,
                                MarkupFactor = markupFactor,
                                BasePrice = basePrice,
                                BaseDiscount = baseDiscount,
                                AccessoryPrice = accPrice,
                                AccessoryDiscount = accDiscount,
                                Current = currentVal,
                                Poles = polesVal,
                                Tripping = tripVal,
                                Accessory = accVal,
                                Param1 = param1Val,
                                Param2 = param2Val,
                                Handle = handleVal,
                                Remark = remark.Trim(),
                                Category = compCategory.Trim(),
                                SheetName = sheetName,
                                // 记录 M 列表价总额供合并主键构造
                                ListPriceM = listPriceM
                            });
                        }
                    }

                    // 若当前分类表存在自动补齐 U 列原始型号的箱柜，记录日志并上报进度提示
                    if (backfilledCabinetCount > 0)
                    {
                        LogHelper.WriteLog($"[汇总调价] 分类表 [{sheetName}] 检测到 {backfilledCabinetCount} 个箱柜共 {backfilledRowCount} 行（类别为元件）U 列为空，已用 C 列型号自动补齐");
                        onProgress?.Invoke(progressVal, $"分类表 [{sheetName}] 已自动补齐 {backfilledCabinetCount} 个箱柜共 {backfilledRowCount} 行的 U 列原始型号...");
                    }
                }

                // 进度上报：进入内存合并阶段
                onProgress?.Invoke(80, "正在进行元器件多维合并与加权聚合...");

                // 内存合并聚合
                var mergeConditions = request.MergeConditions;
                // 根据前端指定的合并条件调用统一主键构造器进行不区分大小写分组
                var grouped = rawComponents.GroupBy(
                    c => BuildSummaryMergeKey(mergeConditions, c.Name, c.Model, c.Manufacturer, c.ListPriceM, c.Remark, c.RawModelFromU),
                    StringComparer.OrdinalIgnoreCase
                ).Select(g =>
                {
                    // 获取组内首个元素
                    var first = g.First();
                    // 汇总总数量
                    decimal sumQty = g.Sum(x => x.Quantity);
                    // 汇总销售总额
                    decimal sumTotal = g.Sum(x => x.TotalPrice);
                    // 汇总成本总额
                    decimal sumCost = g.Sum(x => x.CostTotalPrice);
                    // 加权平均单价计算
                    decimal avgPrice = sumQty > 0 ? Math.Round(sumTotal / sumQty, 2) : first.UnitPrice;
                    // 加权平均成本单价计算
                    decimal avgCostPrice = sumQty > 0 ? Math.Round(sumCost / sumQty, 2) : first.CostUnitPrice;
                    // 加权报出系数计算
                    decimal markupFactor = avgCostPrice > 0 ? Math.Round(avgPrice / avgCostPrice, 2) : first.MarkupFactor;

                    // 提取所有不为空的明细 U 列原始型号，去重并以全角逗号“，”连接 (需求规定)
                    var distinctUModels = g.Select(x => x.RawModelFromU)
                        .Where(u => !string.IsNullOrWhiteSpace(u))
                        .Distinct()
                        .ToList();
                    // 用全角逗号拼接所有不重复的原始型号
                    string combinedUModel = string.Join("，", distinctUModels);

                    // 构建聚合后的元件实体
                    return new AggregatedComponent
                    {
                        Name = first.Name,
                        OriginalModel = first.OriginalModel, // 保留原型号规格基准
                        RawModelFromU = combinedUModel, // 原始型号 (U 列多项逗号拼接)
                        Model = first.Model,
                        Manufacturer = first.Manufacturer,
                        Unit = first.Unit,
                        Quantity = sumQty,
                        UnitPrice = avgPrice,
                        TotalPrice = sumTotal,
                        CostUnitPrice = avgCostPrice,
                        CostTotalPrice = sumCost,
                        MarkupFactor = markupFactor,
                        BasePrice = first.BasePrice,
                        BaseDiscount = first.BaseDiscount,
                        AccessoryPrice = first.AccessoryPrice,
                        AccessoryDiscount = first.AccessoryDiscount,
                        Current = g.Select(x => x.Current).FirstOrDefault(x => !string.IsNullOrWhiteSpace(x)) ?? string.Empty,
                        Poles = g.Select(x => x.Poles).FirstOrDefault(x => !string.IsNullOrWhiteSpace(x)) ?? string.Empty,
                        Tripping = g.Select(x => x.Tripping).FirstOrDefault(x => !string.IsNullOrWhiteSpace(x)) ?? string.Empty,
                        Accessory = g.Select(x => x.Accessory).FirstOrDefault(x => !string.IsNullOrWhiteSpace(x)) ?? string.Empty,
                        Param1 = g.Select(x => x.Param1).FirstOrDefault(x => !string.IsNullOrWhiteSpace(x)) ?? string.Empty,
                        Param2 = g.Select(x => x.Param2).FirstOrDefault(x => !string.IsNullOrWhiteSpace(x)) ?? string.Empty,
                        // 聚合该型号所有来源行的 CAD 图元句柄 (去重并以逗号拼接，防止丢失后续图元)
                        Handle = string.Join(",", g.Select(x => x.Handle).Where(h => !string.IsNullOrWhiteSpace(h)).Distinct()),
                        Remark = string.Join(";", g.Select(x => x.Remark).Where(r => !string.IsNullOrWhiteSpace(r)).Distinct()),
                        Category = string.IsNullOrWhiteSpace(first.Category) ? "元件" : first.Category,
                        SheetName = first.SheetName,
                        // 记录 M 列表价与本次分组生成的唯一合并主键
                        ListPriceM = first.ListPriceM,
                        MergeKey = g.Key
                    };
                }).ToList();

                // 排序处理
                if (request.SortSettings.SortType == "mfg_name_model")
                {
                    // 按厂家、名称、型号排序
                    grouped = grouped.OrderBy(x => x.Manufacturer).ThenBy(x => x.Name).ThenBy(x => x.Model).ToList();
                }
                else
                {
                    // 默认按工作表、名称、厂家、型号排序
                    grouped = grouped.OrderBy(x => x.SheetName).ThenBy(x => x.Name).ThenBy(x => x.Manufacturer).ThenBy(x => x.Model).ToList();
                }

                // 进度上报：进入汇总表构建与格式化阶段
                onProgress?.Invoke(90, "正在生成【元件汇总表】并渲染格式...");

                // 创建或清空“元件汇总表”
                string summarySheetName = "元件汇总表"; // --硬编码--
                dynamic summarySheet = null;
                try
                {
                    // 尝试获取已有的“元件汇总表”
                    summarySheet = activeWb.Worksheets[summarySheetName];
                    // 先解除工作表保护，避免 C 列锁定导致清空旧汇总表失败
                    try { summarySheet.Unprotect(); } catch { }
                    // 仅轻量清空已用区域，杜绝 Cells.Clear() 对 104 万行的全盘清空开销
                    try { summarySheet.UsedRange.Clear(); }
                    catch { summarySheet.Cells.Clear(); }
                }
                catch
                {
                    // 不存在则在工作簿最后新增工作表
                    summarySheet = activeWb.Worksheets.Add(After: activeWb.Worksheets[activeWb.Worksheets.Count]);
                    // 重命名为“元件汇总表”
                    summarySheet.Name = summarySheetName;
                }

                // 写入大标题 (扩展为覆盖 A1:R1 共 18 列)
                // 持久化保存本次汇总的选表范围与合并条件配置至隐藏单元格 AB1 (供一键更新精准对齐)
                try
                {
                    var buildConfig = new SummaryBuildConfig
                    {
                        SelectedSheets = request.SelectedSheets ?? new List<string>(),
                        MergeConditions = request.MergeConditions ?? new Controllers.MergeConditionsDto()
                    };
                    string jsonConfig = System.Text.Json.JsonSerializer.Serialize(buildConfig);
                    summarySheet.Range["AB1"].Value2 = jsonConfig;
                }
                catch { }
                summarySheet.Cells[1, 1].Value = "元件汇总调价清单";
                // 合并大标题区域
                dynamic titleRange = summarySheet.Range["A1:R1"];
                titleRange.Merge();
                // 设置标题字号与加粗
                titleRange.Font.Size = 14;
                titleRange.Font.Bold = true;
                // 居中对齐
                titleRange.HorizontalAlignment = -4108; // 居中 xlCenter --硬编码--

                // 设置表头第 4 行与第 5 行行高
                summarySheet.Range["4:4"].RowHeight = 22; // --硬编码--
                summarySheet.Range["5:5"].RowHeight = 22; // --硬编码--

                // 合并第 4~5 行的常规列 (A~J 列)
                // A 列: 序号
                summarySheet.Range["A4:A5"].Merge();
                summarySheet.Cells[4, 1].Value = "序号";

                // B 列: 元件名称
                summarySheet.Range["B4:B5"].Merge();
                summarySheet.Cells[4, 2].Value = "元件名称";

                // C 列: 原始型号 (放置在元件名称后，来自明细表 U 列，只读基准参考)
                summarySheet.Range["C4:C5"].Merge();
                summarySheet.Cells[4, 3].Value = "原始型号";

                // D 列: 型号规格 (汇总明细表 C 列型号，允许工程师编辑替换)
                summarySheet.Range["D4:D5"].Merge();
                summarySheet.Cells[4, 4].Value = "型号规格";

                // E 列: 单位
                summarySheet.Range["E4:E5"].Merge();
                summarySheet.Cells[4, 5].Value = "单位";

                // F 列: 数量
                summarySheet.Range["F4:F5"].Merge();
                summarySheet.Cells[4, 6].Value = "数量";

                // G 列: 单价
                summarySheet.Range["G4:G5"].Merge();
                summarySheet.Cells[4, 7].Value = "单价";

                // H 列: 总价
                summarySheet.Range["H4:H5"].Merge();
                summarySheet.Cells[4, 8].Value = "总价";

                // I 列: 生产厂家
                summarySheet.Range["I4:I5"].Merge();
                summarySheet.Cells[4, 9].Value = "生产厂家";

                // J 列: 成本单价
                summarySheet.Range["J4:J5"].Merge();
                summarySheet.Cells[4, 10].Value = "成本单价";

                // K 列: 报出系数 (合并第 4~5 行，粉色表头)
                summarySheet.Range["K4:K5"].Merge();
                summarySheet.Cells[4, 11].Value = "报出系数";

                // L~M 列: 本体复合表头 (第 4 行合并“本体”，第 5 行“表价”与“折扣”)
                summarySheet.Range["L4:M4"].Merge();
                summarySheet.Cells[4, 12].Value = "本体";
                summarySheet.Cells[5, 12].Value = "表价";
                summarySheet.Cells[5, 13].Value = "折扣";

                // N~O 列: 附件复合表头 (第 4 行合并“附件”，第 5 行“表价”与“折扣”)
                summarySheet.Range["N4:O4"].Merge();
                summarySheet.Cells[4, 14].Value = "附件";
                summarySheet.Cells[5, 14].Value = "表价";
                summarySheet.Cells[5, 15].Value = "折扣";

                // P 列: 备注
                summarySheet.Range["P4:P5"].Merge();
                summarySheet.Cells[4, 16].Value = "备注";

                // Q 列: 类别
                summarySheet.Range["Q4:Q5"].Merge();
                summarySheet.Cells[4, 17].Value = "类别";

                // R 列: 原始型号 (合并第 4~5 行，对应明细表 U 列内容，多项逗号拼接)
                summarySheet.Range["R4:R5"].Merge();
                summarySheet.Cells[4, 18].Value = "原始型号";

                // T 列: 额定电流 (第 20 列)
                summarySheet.Range["T4:T5"].Merge();
                summarySheet.Cells[4, 20].Value = "额定电流";

                // U 列: 极数 (第 21 列)
                summarySheet.Range["U4:U5"].Merge();
                summarySheet.Cells[4, 21].Value = "极数";

                // V 列: 脱扣方式 (第 22 列)
                summarySheet.Range["V4:V5"].Merge();
                summarySheet.Cells[4, 22].Value = "脱扣方式";

                // W 列: 附件 (第 23 列)
                summarySheet.Range["W4:W5"].Merge();
                summarySheet.Cells[4, 23].Value = "附件";

                // X 列: 参数1 (第 24 列)
                summarySheet.Range["X4:X5"].Merge();
                summarySheet.Cells[4, 24].Value = "参数1";

                // Y 列: 参数2 (第 25 列)
                summarySheet.Range["Y4:Y5"].Merge();
                summarySheet.Cells[4, 25].Value = "参数2";

                // AA 列: 合并主键 (第 27 列，供一键更新精确匹配，生成末尾自动整列隐藏)
                summarySheet.Range["AA4:AA5"].Merge();
                summarySheet.Cells[4, 27].Value = "合并主键";

                // 设置全表头基础文字与对齐样式 (覆盖 A4:R5 与 T4:Y5 共 24 列)
                dynamic headerAllRange = summarySheet.Range["A4:R5"];
                headerAllRange.Font.Name = "宋体"; // --硬编码--
                headerAllRange.Font.Size = 10; // --硬编码--
                headerAllRange.Font.Bold = true;
                headerAllRange.HorizontalAlignment = -4108; // 居中 xlCenter --硬编码--
                headerAllRange.VerticalAlignment = -4108; // 居中 xlCenter --硬编码--
                headerAllRange.WrapText = true;

                // 设置扩展表头基础样式 (T4:Y5)
                dynamic headerExtRange = summarySheet.Range["T4:Y5"];
                headerExtRange.Font.Name = "宋体"; // --硬编码--
                headerExtRange.Font.Size = 10; // --硬编码--
                headerExtRange.Font.Bold = true;
                headerExtRange.HorizontalAlignment = -4108; // 居中
                headerExtRange.VerticalAlignment = -4108;
                headerExtRange.WrapText = true;

                // 常规列灰色背景 (A4:J5, P4:R5 与 T4:Y5) --硬编码--
                int headerGrayColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.ColorTranslator.FromHtml("#E8ECEF"));
                summarySheet.Range["A4:J5"].Interior.Color = headerGrayColor;
                summarySheet.Range["P4:R5"].Interior.Color = headerGrayColor;
                summarySheet.Range["T4:Y5"].Interior.Color = headerGrayColor;

                // 调价核心列粉色背景 (K4:O5，包含报出系数、本体与附件) --硬编码--
                int headerPinkColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.ColorTranslator.FromHtml("#E6A8A8"));
                summarySheet.Range["K4:O5"].Interior.Color = headerPinkColor;

                // 柔和浅蓝色强调底色 (基准参考列专属色) --硬编码--
                int softBlueColor = System.Drawing.ColorTranslator.ToOle(System.Drawing.ColorTranslator.FromHtml("#A8C7EB"));

                // 原型号规格表头 (C4:C5) 显式设置为浅蓝色底色，与后续数据列保持蓝底一致风格
                summarySheet.Range["C4:C5"].Interior.Color = softBlueColor;

                // 批量回写 18 列数据 (从第 6 行开始)
                int dataRowCount = grouped.Count;
                int startDataRow = 6;
                int endDataRow = startDataRow + dataRowCount - 1;

                if (dataRowCount > 0)
                {
                    // 构建 18 列数据输出矩阵
                    object[,] outMatrix = new object[dataRowCount, 18];
                    // 构建 T~Y 列扩展参数输出矩阵 (6 列)、AA 列合并主键矩阵与 AD 列 CAD 句柄矩阵
                    object[,] paramMatrix = new object[dataRowCount, 6];
                    object[,] mergeKeyMatrix = new object[dataRowCount, 1];
                    object[,] handleMatrix = new object[dataRowCount, 1];

                    for (int i = 0; i < dataRowCount; i++)
                    {
                        var comp = grouped[i];
                        // 计算当前数据行在 Excel 中的实际物理行号 (从 startDataRow 起算)
                        int currentRow = startDataRow + i;
                        outMatrix[i, 0] = i + 1; // A: 序号
                        outMatrix[i, 1] = comp.Name; // B: 元件名称
                        outMatrix[i, 2] = comp.RawModelFromU; // C: 原始型号 (明细表 U 列，为空时回退 C 列，不可编辑)
                        // D: 型号规格 (汇总写入分类明细表 C 列型号，支持编辑与一键更新)
                        outMatrix[i, 3] = comp.Model;
                        outMatrix[i, 4] = comp.Unit; // E: 单位
                        outMatrix[i, 5] = (double)comp.Quantity; // F: 数量
                        // G: 单价 (采用公式计算: 报出系数 * (本体表价 * 本体折扣 + 附件表价 * 附件折扣))
                        outMatrix[i, 6] = $"=ROUND(K{currentRow}*(L{currentRow}*M{currentRow}+N{currentRow}*O{currentRow}),2)";
                        // H: 总价 (采用公式计算: 数量 * 单价，F列为数量，G列为单价)
                        outMatrix[i, 7] = $"=ROUND(F{currentRow}*G{currentRow},2)";
                        outMatrix[i, 8] = comp.Manufacturer; // I: 生产厂家
                        // J: 成本单价 (采用公式计算: 本体表价 * 本体折扣 + 附件表价 * 附件折扣)
                        outMatrix[i, 9] = $"=ROUND(L{currentRow}*M{currentRow}+N{currentRow}*O{currentRow},2)";
                        outMatrix[i, 10] = (double)comp.MarkupFactor; // K: 报出系数
                        outMatrix[i, 11] = comp.BasePrice > 0 ? (object)(double)comp.BasePrice : string.Empty; // L: 本体表价
                        outMatrix[i, 12] = comp.BaseDiscount > 0 ? (object)(double)comp.BaseDiscount : 1; // M: 本体折扣
                        outMatrix[i, 13] = comp.AccessoryPrice > 0 ? (object)(double)comp.AccessoryPrice : string.Empty; // N: 附件表价
                        outMatrix[i, 14] = (comp.AccessoryPrice > 0 && comp.AccessoryDiscount > 0) ? (object)(double)comp.AccessoryDiscount : string.Empty; // O: 附件折扣
                        outMatrix[i, 15] = comp.Remark; // P: 备注
                        outMatrix[i, 16] = comp.Category; // Q: 类别
                        // R 列保留占位结构不变，内容留空
                        outMatrix[i, 17] = string.Empty;

                        // T~Y 列扩展参数
                        paramMatrix[i, 0] = comp.Current;  // T 列: 额定电流
                        paramMatrix[i, 1] = comp.Poles;    // U 列: 极数
                        paramMatrix[i, 2] = comp.Tripping; // V 列: 脱扣方式
                        // W 列: 附件 (回写分类明细表 Z 列提取的配套附件 Accessory，防止遗漏与一键更新误清空)
                        paramMatrix[i, 3] = comp.Accessory;
                        paramMatrix[i, 4] = comp.Param1;   // X 列: 参数1
                        paramMatrix[i, 5] = comp.Param2;   // Y 列: 参数2

                        // AA 列合并主键 (严格匹配定位 Key)
                        mergeKeyMatrix[i, 0] = comp.MergeKey;

                        // AD 列 CAD 句柄
                        handleMatrix[i, 0] = comp.Handle;
                    }

                    // 一次性批量写入数据与公式矩阵 (覆盖 A6:R{endDataRow}) (规则 7)
                    summarySheet.Range[$"A{startDataRow}:R{endDataRow}"].Formula = outMatrix;

                    // 一次性批量写入 T~Y 列扩展参数、AA 列合并主键与 AD 列句柄矩阵 (规则 7)
                    summarySheet.Range[$"T{startDataRow}:Y{endDataRow}"].Value2 = paramMatrix;
                    // 获取 AA 列 Range 范围对象，强制设文本格式后再写入 Value2，防止特殊符号型号被误算为公式
                    dynamic aaSummaryRange = summarySheet.Range[$"AA{startDataRow}:AA{endDataRow}"];
                    aaSummaryRange.NumberFormatLocal = "@";
                    aaSummaryRange.Value2 = mergeKeyMatrix;
                    // 获取 AD 列 Range 范围对象
                    dynamic adSummaryRange = summarySheet.Range[$"AD{startDataRow}:AD{endDataRow}"];
                    // 强制将 AD 列格式设置为文本类型 "@"，彻底杜绝 26E8 等十六进制 handle 被 Excel 误解析为科学计数法数值
                    adSummaryRange.NumberFormatLocal = "@";
                    adSummaryRange.Value2 = handleMatrix;

                    // 设置数据行行高
                    summarySheet.Range[$"{startDataRow}:{endDataRow}"].RowHeight = 20; // --硬编码--

                    // 设置单元格对齐方式 (完整对应 18 列布局)
                    summarySheet.Range[$"A{startDataRow}:A{endDataRow}"].HorizontalAlignment = -4108; // A 序号居中
                    summarySheet.Range[$"B{startDataRow}:D{endDataRow}"].HorizontalAlignment = -4131; // B~D 名称、原型号、型号靠左
                    summarySheet.Range[$"E{startDataRow}:F{endDataRow}"].HorizontalAlignment = -4108; // E~F 单位、数量居中
                    summarySheet.Range[$"G{startDataRow}:H{endDataRow}"].HorizontalAlignment = -4152; // G~H 单价、总价靠右
                    summarySheet.Range[$"I{startDataRow}:I{endDataRow}"].HorizontalAlignment = -4131; // I 厂家靠左
                    summarySheet.Range[$"J{startDataRow}:J{endDataRow}"].HorizontalAlignment = -4152; // J 成本单价靠右
                    summarySheet.Range[$"K{startDataRow}:K{endDataRow}"].HorizontalAlignment = -4108; // K 报出系数居中
                    summarySheet.Range[$"L{startDataRow}:L{endDataRow}"].HorizontalAlignment = -4152; // L 本体表价靠右
                    summarySheet.Range[$"M{startDataRow}:M{endDataRow}"].HorizontalAlignment = -4108; // M 本体折扣居中
                    summarySheet.Range[$"N{startDataRow}:N{endDataRow}"].HorizontalAlignment = -4152; // N 附件表价靠右
                    summarySheet.Range[$"O{startDataRow}:O{endDataRow}"].HorizontalAlignment = -4108; // O 附件折扣居中
                    summarySheet.Range[$"P{startDataRow}:P{endDataRow}"].HorizontalAlignment = -4131; // P 备注靠左
                    summarySheet.Range[$"Q{startDataRow}:Q{endDataRow}"].HorizontalAlignment = -4108; // Q 类别居中
                    summarySheet.Range[$"R{startDataRow}:R{endDataRow}"].HorizontalAlignment = -4131; // R 原始型号靠左

                    // T~V 列对齐居中，W~Y 列靠左
                    summarySheet.Range[$"T{startDataRow}:V{endDataRow}"].HorizontalAlignment = -4108; // 电流、极数、脱扣居中
                    summarySheet.Range[$"W{startDataRow}:Y{endDataRow}"].HorizontalAlignment = -4131; // 附件、参数1、参数2靠左

                    // 设置基准参考列的浅蓝色强调底色 (序号 A 列、原型号规格 C 列、数量 F 列、成本单价 J 列) --硬编码--
                    summarySheet.Range[$"A{startDataRow}:A{endDataRow}"].Interior.Color = softBlueColor;
                    summarySheet.Range[$"C{startDataRow}:C{endDataRow}"].Interior.Color = softBlueColor; // 原型号规格蓝色底色
                    summarySheet.Range[$"F{startDataRow}:F{endDataRow}"].Interior.Color = softBlueColor; // 数量列蓝色底色
                    summarySheet.Range[$"J{startDataRow}:J{endDataRow}"].Interior.Color = softBlueColor; // 成本单价蓝色底色

                    // 设置各数值列的显示格式（双轨安全容错机制，兼容中英文 Excel） --硬编码--
                    // F 列数量格式：优先使用中文本地化通用格式 G/通用格式，容错回退 General
                    try { summarySheet.Range[$"F{startDataRow}:F{endDataRow}"].NumberFormatLocal = "G/通用格式"; }
                    catch { try { summarySheet.Range[$"F{startDataRow}:F{endDataRow}"].NumberFormat = "General"; } catch { } }

                    // G~H 列：销售单价与总价格式
                    try { summarySheet.Range[$"G{startDataRow}:H{endDataRow}"].NumberFormat = "#,##0.00"; } catch { }
                    // J 列：成本单价格式
                    try { summarySheet.Range[$"J{startDataRow}:J{endDataRow}"].NumberFormat = "#,##0.00"; } catch { }
                    // K 列：报出系数格式
                    try { summarySheet.Range[$"K{startDataRow}:K{endDataRow}"].NumberFormat = "0.00"; } catch { }
                    // L 列：本体表价格式
                    try { summarySheet.Range[$"L{startDataRow}:L{endDataRow}"].NumberFormat = "#,##0.00"; } catch { }
                    // M 列：本体折扣格式
                    try { summarySheet.Range[$"M{startDataRow}:M{endDataRow}"].NumberFormat = "0.####"; } catch { }
                    // N 列：附件表价格式
                    try { summarySheet.Range[$"N{startDataRow}:N{endDataRow}"].NumberFormat = "#,##0.00"; } catch { }
                    // O 列：附件折扣格式
                    try { summarySheet.Range[$"O{startDataRow}:O{endDataRow}"].NumberFormat = "0.####"; } catch { }

                    // 写入底部合计行
                    int totalRow = endDataRow + 1;
                    summarySheet.Range[$"{totalRow}:{totalRow}"].RowHeight = 22; // --硬编码--
                    // 合计行标签写入 B 列 (元件名称)
                    summarySheet.Cells[totalRow, 2].Value = "合计";
                    summarySheet.Cells[totalRow, 2].Font.Bold = true;
                    summarySheet.Cells[totalRow, 2].HorizontalAlignment = -4108; // 居中

                    // 数量总计公式写入 F 列
                    summarySheet.Cells[totalRow, 6].Formula = $"=SUM(F{startDataRow}:F{endDataRow})";
                    summarySheet.Cells[totalRow, 6].Font.Bold = true;
                    summarySheet.Cells[totalRow, 6].HorizontalAlignment = -4108;
                    // 合计行 F 列数量格式
                    try { summarySheet.Cells[totalRow, 6].NumberFormatLocal = "G/通用格式"; }
                    catch { try { summarySheet.Cells[totalRow, 6].NumberFormat = "General"; } catch { } }

                    // 销售总价合计公式写入 H 列
                    summarySheet.Cells[totalRow, 8].Formula = $"=SUM(H{startDataRow}:H{endDataRow})";
                    summarySheet.Cells[totalRow, 8].Font.Bold = true;
                    summarySheet.Cells[totalRow, 8].HorizontalAlignment = -4152;
                    try { summarySheet.Cells[totalRow, 8].NumberFormat = "#,##0.00"; } catch { }

                    // 设置表格全区域边框 (覆盖 A4:R{totalRow} 与 U4:Y{endDataRow}) --硬编码--
                    dynamic tableRange = summarySheet.Range[$"A4:R{totalRow}"];
                    tableRange.Borders.LineStyle = 1; // 实线 xlContinuous
                    tableRange.Borders.Weight = 2; // 细线 xlThin

                    dynamic tableExtRange = summarySheet.Range[$"T4:Y{endDataRow}"];
                    tableExtRange.Borders.LineStyle = 1;
                    tableExtRange.Borders.Weight = 2;
                }
                else
                {
                    // 若无数据，至少设置表头区域边框 (A4:R5 与 T4:Y5)
                    dynamic tableRange = summarySheet.Range["A4:R5"];
                    tableRange.Borders.LineStyle = 1;
                    tableRange.Borders.Weight = 2;

                    dynamic tableExtRange = summarySheet.Range["T4:Y5"];
                    tableExtRange.Borders.LineStyle = 1;
                    tableExtRange.Borders.Weight = 2;
                }

                // 聚合按相同宽度批量设置列宽，大幅削减跨进程 COM 往返 --硬编码: 列宽尺寸--
                try
                {
                    // 宽度 6: A 序号, E 单位 --硬编码--
                    summarySheet.Range["A:A, E:E"].ColumnWidth = 6;
                    // 宽度 8: F 数量, M/O 折扣, Q 类别, U 极数 --硬编码--
                    summarySheet.Range["F:F, M:M, O:O, Q:Q, U:U"].ColumnWidth = 8;
                    // 宽度 9: K 报出系数, P 备注 (备注列原宽18缩小一半为9) --硬编码--
                    summarySheet.Range["K:K, P:P"].ColumnWidth = 9;
                    // 宽度 10: T 额定电流, V 脱扣方式 --硬编码--
                    summarySheet.Range["T:T, V:V"].ColumnWidth = 10;
                    // 宽度 12: L/N 表价, X/Y 扩展参数1/2 --硬编码--
                    summarySheet.Range["L:L, N:N, X:X, Y:Y"].ColumnWidth = 12;
                    // 宽度 14: G 单价, J 成本单价, W 附件 --硬编码--
                    summarySheet.Range["G:G, J:J, W:W"].ColumnWidth = 14;
                    // 宽度 15: H 总价 --硬编码--
                    summarySheet.Range["H:H"].ColumnWidth = 15;
                    // 宽度 18: B 名称, I 厂家 --硬编码--
                    summarySheet.Range["B:B, I:I"].ColumnWidth = 18;
                    // 宽度 24: C 原型号, D 新型号, R 原始型号 --硬编码--
                    summarySheet.Range["C:C, D:D, R:R"].ColumnWidth = 24;
                }
                catch
                {
                    // 容错逐列回退
                    summarySheet.Columns[1].ColumnWidth = 6;
                    summarySheet.Columns[2].ColumnWidth = 18;
                    summarySheet.Columns[3].ColumnWidth = 24;
                    summarySheet.Columns[4].ColumnWidth = 24;
                    summarySheet.Columns[5].ColumnWidth = 6;
                    summarySheet.Columns[6].ColumnWidth = 8;
                    summarySheet.Columns[7].ColumnWidth = 14;
                    summarySheet.Columns[8].ColumnWidth = 15;
                    summarySheet.Columns[9].ColumnWidth = 18;
                    summarySheet.Columns[10].ColumnWidth = 14;
                    summarySheet.Columns[11].ColumnWidth = 9;
                    summarySheet.Columns[12].ColumnWidth = 12;
                    summarySheet.Columns[13].ColumnWidth = 8;
                    summarySheet.Columns[14].ColumnWidth = 12;
                    summarySheet.Columns[15].ColumnWidth = 8;
                    summarySheet.Columns[16].ColumnWidth = 9; // P列 备注 (原宽18缩小一半为9) --硬编码--
                    summarySheet.Columns[17].ColumnWidth = 8;
                    summarySheet.Columns[18].ColumnWidth = 24;
                    summarySheet.Columns[20].ColumnWidth = 10;
                    summarySheet.Columns[21].ColumnWidth = 8;
                    summarySheet.Columns[22].ColumnWidth = 10;
                    summarySheet.Columns[23].ColumnWidth = 14;
                    summarySheet.Columns[24].ColumnWidth = 12;
                    summarySheet.Columns[25].ColumnWidth = 12;
                }

                // 挂载 AutoFilter 自动筛选下拉箭头至第 5 行 (A5:Y5)
                try
                {
                    summarySheet.Range["A5:Y5"].AutoFilter();
                }
                catch { }

                // 整列隐藏 AA 列（合并主键仅供一键更新匹配使用，不干扰用户界面视图）
                try
                {
                    summarySheet.Columns["AA"].Hidden = true;
                }
                catch { }

                // 设置 C 列（原始型号）不可编辑：先全表解锁再单独锁定 C 列，并启用无密码工作表保护
                try
                {
                    // 默认 Excel 所有单元格均为 Locked，需先全表解锁以保证 D 列等其余列可正常编辑
                    summarySheet.Cells.Locked = false;
                    // 单独锁定 C 列，使其在工作表保护下不可编辑
                    summarySheet.Columns["C"].Locked = true;
                    // 开启无密码工作表保护，放行筛选、排序、列隐藏/列宽、行高及单元格格式调整
                    summarySheet.Protect(
                        DrawingObjects: false,
                        Contents: true,
                        Scenarios: false,
                        UserInterfaceOnly: true,
                        AllowFormattingCells: true,
                        AllowFormattingColumns: true,
                        AllowFormattingRows: true,
                        AllowSorting: true,
                        AllowFiltering: true
                    );
                }
                catch (Exception protEx)
                {
                    // 记录保护设置异常日志，不阻断汇总表生成
                    LogHelper.WriteLog($"设置元件汇总表 C 列只读保护异常: {protEx.Message}");
                }

                // 激活并高亮显示元件汇总表
                summarySheet.Activate();

                // 根据显示设置配置冻结表头行（选中时冻结前 5 行，未选中时清除旧冻结）
                try
                {
                    dynamic? activeWin = app.ActiveWindow;
                    if (activeWin != null)
                    {
                        bool freezeHeader = request.DisplaySettings?.FreezeHeaderRows == true;
                        // 先重置已有冻结状态，避免重新生成时残留历史冻结位置
                        activeWin.FreezePanes = false;
                        activeWin.SplitRow = 0;
                        activeWin.SplitColumn = 0;

                        if (freezeHeader)
                        {
                            // 先将视口滚动复位至第 1 行第 1 列，保证 1~5 行表头完整位于可视区域顶部
                            try
                            {
                                activeWin.ScrollRow = 1;
                                activeWin.ScrollColumn = 1;
                            }
                            catch { }
                            // 在第 5 行下方拆分并冻结（前 5 行固定）
                            activeWin.SplitRow = 5;
                            activeWin.SplitColumn = 0;
                            activeWin.FreezePanes = true;
                        }
                    }
                }
                catch (Exception freezeEx)
                {
                    LogHelper.WriteLog($"设置元件汇总表冻结表头行异常: {freezeEx.Message}");
                }

                // 进度上报：100% 完成
                onProgress?.Invoke(100, "元件汇总表生成完成！");
                return true;
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"生成元件汇总表异常: {ex.Message}");
                return false;
            }
            finally
            {
                try
                {
                    dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                    if (app != null)
                    {
                        // 优先恢复原始计算模式，并触发一次全表重算确保公式即时呈现真实结果
                        if (oldCalculation != null)
                        {
                            // 还原原有的计算模式设置
                            try { app.Calculation = oldCalculation; } catch { }
                        }
                        else
                        {
                            // 默认兜底恢复为自动计算 --硬编码: xlCalculationAutomatic--
                            try { app.Calculation = -4105; } catch { }
                        }
                        // 强制触发一次重算使所有汇总公式生效
                        try { app.Calculate(); } catch { }

                        // 恢复原始事件监听状态
                        if (oldEnableEvents.HasValue)
                        {
                            // 还原原始事件状态
                            try { app.EnableEvents = oldEnableEvents.Value; } catch { }
                        }
                        else
                        {
                            // 默认恢复事件开启
                            try { app.EnableEvents = true; } catch { }
                        }

                        // 恢复屏幕刷新
                        app.ScreenUpdating = true;
                        // 恢复系统警告提示
                        app.DisplayAlerts = true;
                    }
                }
                catch { }
            }
        }

        /// <summary>
        /// 一键更新同步操作结果实体模型
        /// </summary>
        /// <summary>
        /// 汇总表构建与回写配置持久化模型
        /// </summary>
        public class SummaryBuildConfig
        {
            // 参与汇总的分类表名称列表
            public List<string> SelectedSheets { get; set; } = new List<string>();

            // 汇总时的合并条件
            public Controllers.MergeConditionsDto MergeConditions { get; set; } = new Controllers.MergeConditionsDto();
        }

        public class SummaryUpdateResult
        {
            // 是否成功
            public bool Success { get; set; } = false;

            // 结果提示消息
            public string Message { get; set; } = string.Empty;

            // 成功更新的分类工作表总数
            public int UpdatedSheetCount { get; set; } = 0;

            // 成功更新的箱柜总台数
            public int UpdatedCabinetCount { get; set; } = 0;

            // 成功更新的元器件明细项总数
            public int UpdatedComponentCount { get; set; } = 0;
        }

        /// <summary>
        /// 汇总调价反向同步单项数据模型
        /// </summary>
        private class SummaryAdjustItem
        {
            // 单位 (E 列)
            public string Unit { get; set; } = string.Empty;
            // 元件名称
            public string Name { get; set; } = string.Empty;

            // 原型号规格 (基准匹配键)
            public string OriginalModel { get; set; } = string.Empty;

            // 新型号规格 (D 列修改选型)
            public string NewModel { get; set; } = string.Empty;

            // 生产厂家
            public string Manufacturer { get; set; } = string.Empty;

            // 报出系数数值
            public decimal MarkupFactor { get; set; } = 1.0m;

            // 报出系数回写内容 (取消防空处理，支持回写空内容或数值)
            public object MarkupFactorContent { get; set; } = string.Empty;

            // 回写至分类表 M 列（表价）的内容（公式或数值）
            public object MColContent { get; set; } = string.Empty;

            // 回写至分类表 N 列（折扣）的内容（数值或公式）
            public object NColContent { get; set; } = 1.0m;

            // 备注说明
            public string Remark { get; set; } = string.Empty;

            // 额定电流 (T 列)
            public string Current { get; set; } = string.Empty;

            // 极数 (U 列)
            public string Poles { get; set; } = string.Empty;

            // 脱扣方式 (V 列)
            public string Tripping { get; set; } = string.Empty;

            // 附件说明与脱扣 (W 列)
            public string Accessory { get; set; } = string.Empty;

            // 扩展参数 1 (X 列)
            public string Param1 { get; set; } = string.Empty;

            // 扩展参数 2 (Y 列)
            public string Param2 { get; set; } = string.Empty;

            // U 列原始型号字符串 (多项逗号拼接)
            public string RawModelFromU { get; set; } = string.Empty;

            // AA 列合并主键 (供一键更新 O(1) 精确匹配使用)
            public string MergeKey { get; set; } = string.Empty;
        }

        /// <summary>
        /// 一键更新：从“元件汇总表”将修改后的型号规格、厂家、报出系数、面价公式、折扣、备注等反向同步更新至各分类表箱柜明细块
        /// </summary>
        public static SummaryUpdateResult UpdateFromComponentSummarySheet()
        {
            var result = new SummaryUpdateResult();
            try
            {
                // 获取当前活动工作簿
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null)
                {
                    result.Message = "无法连接到 Excel 应用程序实例";
                    return result;
                }

                dynamic wb = app.ActiveWorkbook;
                if (wb == null)
                {
                    result.Message = "当前未打开任何工作簿";
                    return result;
                }

                // 查找是否存在“元件汇总表”工作表
                dynamic? summarySheet = null;
                foreach (dynamic ws in wb.Worksheets)
                {
                    string wsName = Convert.ToString(ws.Name) ?? string.Empty;
                    if (string.Equals(wsName.Trim(), ComponentMatchDefaults.ComponentSummarySheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        summarySheet = ws;
                        break;
                    }
                }

                if (summarySheet == null)
                {
                    result.Message = $"未找到名为【{ComponentMatchDefaults.ComponentSummarySheetName}】的工作表";
                    return result;
                }

                // 严格校验隐藏单元格 AB1 的构建配置（参与汇总工作表列表与合并条件），缺失时拒绝使用旧逻辑兜底
                SummaryBuildConfig? buildConfig = null;
                try
                {
                    // 读取 AB1 单元格中的 JSON 配置字符串
                    string rawConfig = Convert.ToString(summarySheet.Range["AB1"].Value2)?.Trim() ?? string.Empty;
                    if (!string.IsNullOrWhiteSpace(rawConfig))
                    {
                        // 反序列化配置模型
                        buildConfig = System.Text.Json.JsonSerializer.Deserialize<SummaryBuildConfig>(rawConfig);
                    }
                }
                catch
                {
                    // 解析异常置空，统一走下方严格报错拦截
                    buildConfig = null;
                }

                // 若 AB1 构建配置缺失或解析失败，直接报错提醒重新生成汇总表
                if (buildConfig == null)
                {
                    result.Message = "当前【元件汇总表】缺少构建配置(AB1)，请重新生成元件汇总表后再执行一键更新！";
                    return result;
                }

                // 1. 从“元件汇总表”收集所有调价记录
                int startDataRow = 6; // 数据起始行
                int summaryUsedRows = summarySheet.UsedRange.Rows.Count;
                // 数据读取最大截止行
                int maxReadRow = Math.Max(summaryUsedRows + 5, 20);

                // 一次性批量读取汇总表 A6:AA{maxReadRow} 的值矩阵与公式矩阵 (覆盖 A~AA 共 27 列，包含 AA 列隐藏主键，规则 7)
                dynamic summaryRange = summarySheet.Range[$"A{startDataRow}:AA{maxReadRow}"];
                object[,] summaryValMatrix = (object[,])summaryRange.Value2;
                object[,] summaryFormulaMatrix = (object[,])summaryRange.Formula;

                if (summaryValMatrix == null || summaryFormulaMatrix == null)
                {
                    result.Message = "读取【元件汇总表】数据矩阵失败";
                    return result;
                }

                int totalSummaryRows = summaryValMatrix.GetLength(0);
                var adjustItems = new List<SummaryAdjustItem>();

                for (int r = 1; r <= totalSummaryRows; r++)
                {
                    // B 列 (索引 2): 元件名称
                    string name = Convert.ToString(summaryValMatrix[r, 2])?.Trim() ?? string.Empty;
                    // 若名称包含“合计”或遇到连续空行则终止读取 --硬编码--
                    if (name.Contains("合计"))
                    {
                        break;
                    }

                    // C 列 (索引 3): 原型号规格 (基准参考列)
                    string origModel = Convert.ToString(summaryValMatrix[r, 3])?.Trim() ?? string.Empty;
                    // D 列 (索引 4): 新型号规格 (工程师修改选型或追加附件后的内容)
                    string newModel = Convert.ToString(summaryValMatrix[r, 4])?.Trim() ?? string.Empty;
                    // AA 列 (索引 27): 隐藏合并主键
                    string mergeKey = summaryValMatrix.GetLength(1) >= 27 ? (Convert.ToString(summaryValMatrix[r, 27])?.Trim() ?? string.Empty) : string.Empty;

                    // 若名称、原型号、新型号与合并主键均为空，跳过空行
                    if (string.IsNullOrWhiteSpace(name) && string.IsNullOrWhiteSpace(origModel) &&
                        string.IsNullOrWhiteSpace(newModel) && string.IsNullOrWhiteSpace(mergeKey))
                    {
                        continue;
                    }

                    // 严格校验 AA 列合并主键：非空数据行缺失主键时（旧版汇总表）直接报错并拒绝更新
                    if (string.IsNullOrWhiteSpace(mergeKey))
                    {
                        result.Message = $"当前【元件汇总表】第 {startDataRow + r - 1} 行缺少 AA 列合并主键（可能为旧版汇总表），请重新生成元件汇总表后再执行一键更新！";
                        return result;
                    }

                    // E 列 (索引 5): 单位
                    string unit = Convert.ToString(summaryValMatrix[r, 5])?.Trim() ?? string.Empty;

                    // I 列 (索引 9): 生产厂家
                    string mfr = Convert.ToString(summaryValMatrix[r, 9])?.Trim() ?? string.Empty;

                    // K 列 (索引 11): 报出系数 (默认 1.0，支持取消防空覆盖)
                    decimal markupFactor = 1.0m;
                    // 初始化报出系数回写内容 (默认空字符串)
                    object markupFactorContent = string.Empty;
                    // 读取 K 列原始单元格对象
                    object valK = summaryValMatrix[r, 11];
                    // 校验是否非空
                    if (valK != null)
                    {
                        // 提取并去除首尾空白字符
                        string strK = Convert.ToString(valK)?.Trim() ?? string.Empty;
                        // 若填有非空字符
                        if (!string.IsNullOrWhiteSpace(strK))
                        {
                            // 尝试解析为有效浮点数值
                            if (decimal.TryParse(strK, out decimal mf))
                            {
                                // 赋值有效系数数值
                                markupFactor = mf;
                                // 转换为 double 供 Excel 单元格写入
                                markupFactorContent = (double)mf;
                            }
                            else
                            {
                                // 若为文本或公式则保留原内容
                                markupFactorContent = strK;
                            }
                        }
                    }

                    // L 列 (索引 12): 本体表价 (值与公式)
                    object valL = summaryValMatrix[r, 12];
                    object formulaL = summaryFormulaMatrix[r, 12];
                    decimal basePrice = 0;
                    if (decimal.TryParse(Convert.ToString(valL), out decimal bp)) basePrice = bp;

                    // M 列 (索引 13): 本体折扣
                    decimal baseDiscount = 1.0m;
                    if (decimal.TryParse(Convert.ToString(summaryValMatrix[r, 13]), out decimal bd) && bd > 0) baseDiscount = bd;

                    // N 列 (索引 14): 附件表价 (值与公式)
                    object valN = summaryValMatrix[r, 14];
                    object formulaN = summaryFormulaMatrix[r, 14];
                    decimal accPrice = 0;
                    if (decimal.TryParse(Convert.ToString(valN), out decimal ap)) accPrice = ap;

                    // O 列 (索引 15): 附件折扣
                    decimal accDiscount = 1.0m;
                    if (decimal.TryParse(Convert.ToString(summaryValMatrix[r, 15]), out decimal ad) && ad > 0) accDiscount = ad;

                    // P 列 (索引 16): 备注
                    string remark = Convert.ToString(summaryValMatrix[r, 16])?.Trim() ?? string.Empty;

                    // R 列 (索引 18): 原始型号 (U 列对应内容，全角逗号拼接)
                    string rawModelU = Convert.ToString(summaryValMatrix[r, 18])?.Trim() ?? string.Empty;

                    // T 列 (索引 20): 额定电流
                    string currentT = string.Empty;
                    if (summaryValMatrix.GetLength(1) >= 20) currentT = Convert.ToString(summaryValMatrix[r, 20])?.Trim() ?? string.Empty;

                    // U 列 (索引 21): 极数
                    string polesU = string.Empty;
                    if (summaryValMatrix.GetLength(1) >= 21) polesU = Convert.ToString(summaryValMatrix[r, 21])?.Trim() ?? string.Empty;

                    // V 列 (索引 22): 脱扣方式
                    string trippingV = string.Empty;
                    if (summaryValMatrix.GetLength(1) >= 22) trippingV = Convert.ToString(summaryValMatrix[r, 22])?.Trim() ?? string.Empty;

                    // W 列 (索引 23): 附件 (附件脱扣方式)
                    string accessoryW = string.Empty;
                    if (summaryValMatrix.GetLength(1) >= 23) accessoryW = Convert.ToString(summaryValMatrix[r, 23])?.Trim() ?? string.Empty;

                    // X 列 (索引 24): 参数1
                    string param1X = string.Empty;
                    if (summaryValMatrix.GetLength(1) >= 24) param1X = Convert.ToString(summaryValMatrix[r, 24])?.Trim() ?? string.Empty;

                    // Y 列 (索引 25): 参数2
                    string param2Y = string.Empty;
                    if (summaryValMatrix.GetLength(1) >= 25) param2Y = Convert.ToString(summaryValMatrix[r, 25])?.Trim() ?? string.Empty;

                    // 构造准备回写到分类表 M 列（表价）与 N 列（折扣）的内容
                    object mColContent;
                    object nColContent;

                    // 判断是否存在有效附件表价
                    string strFormulaN = Convert.ToString(formulaN)?.Trim() ?? string.Empty;
                    bool hasAccessory = accPrice > 0 || (!string.IsNullOrEmpty(strFormulaN) && strFormulaN.StartsWith("="));

                    if (hasAccessory)
                    {
                        // 1. 构建 M 列表价公式：本体表价 + 附件表价 (例如 =159.05+336.2*2)
                        string baseExpr = basePrice > 0 ? basePrice.ToString("0.##") : "0";
                        string strFormulaL = Convert.ToString(formulaL)?.Trim() ?? string.Empty;
                        if (!string.IsNullOrEmpty(strFormulaL) && strFormulaL.StartsWith("="))
                        {
                            baseExpr = strFormulaL.TrimStart('=').Trim();
                        }

                        string accExpr = accPrice > 0 ? accPrice.ToString("0.##") : "0";
                        if (!string.IsNullOrEmpty(strFormulaN) && strFormulaN.StartsWith("="))
                        {
                            accExpr = strFormulaN.TrimStart('=').Trim();
                        }

                        // 组合生成加法公式
                        mColContent = $"={baseExpr}+{accExpr}";

                        // 2. 构建 N 列折扣：生成 =ROUND(({本体表价}*{本体折扣}+{附件表价}*{附件折扣})/{总表价},2) 标准公式样式
                        string baseDiscStr = baseDiscount.ToString("0.####");
                        // 格式化附件折扣字符串
                        string accDiscStr = accDiscount.ToString("0.####");
                        // 计算本体与附件总表价 (分母)
                        decimal totalListPrice = Math.Round(basePrice + accPrice, 2);
                        // 格式化分母总表价字符串
                        string totalListStr = totalListPrice > 0 ? totalListPrice.ToString("0.##") : "1";

                        // 组装本体项 (例如 159.05*0.5)
                        string baseTerm = $"{baseExpr}*{baseDiscStr}";
                        string accTerm;
                        // 若附件表达式包含多个加项 (如 150+80*2)
                        if (accExpr.Contains("+"))
                        {
                            // 拆分多个加项并逐项追加附件折扣乘数
                            string[] accParts = accExpr.Split('+');
                            accTerm = string.Join("+", accParts.Select(p => $"{p.Trim()}*{accDiscStr}"));
                        }
                        else
                        {
                            // 单项附件乘上附件折扣 (如 736.2*1 或 336.2*2*1)
                            accTerm = $"{accExpr}*{accDiscStr}";
                        }

                        // 组合生成完整的标准 ROUND 加权折扣公式
                        nColContent = $"=ROUND(({baseTerm}+{accTerm})/{totalListStr},2)";
                    }
                    else
                    {
                        // 无附件时：直接写入本体表价与本体折扣
                        string strFormulaL = Convert.ToString(formulaL)?.Trim() ?? string.Empty;
                        if (!string.IsNullOrEmpty(strFormulaL) && strFormulaL.StartsWith("="))
                        {
                            mColContent = strFormulaL;
                        }
                        else
                        {
                            mColContent = basePrice > 0 ? (object)(double)basePrice : string.Empty;
                        }

                        nColContent = baseDiscount > 0 ? (object)(double)baseDiscount : 1;
                    }

                    // 添加至调价规则列表
                    adjustItems.Add(new SummaryAdjustItem
                    {
                        Name = name,
                        OriginalModel = origModel,
                        NewModel = newModel,
                        Unit = unit,
                        Manufacturer = mfr,
                        MarkupFactor = markupFactor,
                        // 记录报出系数回写内容 (支持空值)
                        MarkupFactorContent = markupFactorContent,
                        MColContent = mColContent,
                        NColContent = nColContent,
                        Remark = remark,
                        Current = currentT,
                        Poles = polesU,
                        Tripping = trippingV,
                        Accessory = accessoryW,
                        Param1 = param1X,
                        Param2 = param2Y,
                        RawModelFromU = rawModelU,
                        // 记录 AA 列合并主键供后续字典匹配
                        MergeKey = mergeKey
                    });
                }

                // 校验是否存在调价项
                if (adjustItems.Count == 0)
                {
                    result.Message = "【元件汇总表】中未提取到有效的元器件调价数据";
                    return result;
                }

                // 按 AA 列合并主键构建 O(1) 查找字典（忽略大小写）
                var adjustMap = new Dictionary<string, SummaryAdjustItem>(StringComparer.OrdinalIgnoreCase);
                foreach (var item in adjustItems)
                {
                    adjustMap[item.MergeKey] = item;
                }

                // 2. 准备遍历所有分类工作表执行反向回写
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;

                int updatedSheetCount = 0;
                int updatedCabinetCount = 0;
                int updatedComponentCount = 0;

                // 收集所有发生更新的箱柜差量切片，用于支持整簿跨表跨箱柜一键撤销
                var undoSlices = new List<RangeDeltaSlice>();

                try
                {
                    // 遍历工作簿中的所有工作表
                    foreach (dynamic sheet in wb.Worksheets)
                    {
                        string sheetName = Convert.ToString(sheet.Name)?.Trim() ?? string.Empty;

                        // 排除系统特殊表 --硬编码--
                        if (string.Equals(sheetName, "项目信息", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(sheetName, "元件汇总表", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(sheetName, "元器件数据管理", StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        // 核心：若配置指定了参与汇总的工作表列表，仅处理包含在列表中的工作表 (未选中的工作表保持原样)
                        if (buildConfig.SelectedSheets != null && buildConfig.SelectedSheets.Count > 0)
                        {
                            if (!buildConfig.SelectedSheets.Contains(sheetName))
                            {
                                continue;
                            }
                        }

                        // 获取当前分类表的有效箱柜锚点 (规则 6)
                        var validCabinets = Tool.GetSheetValidCabinets(sheet, wb);
                        if (validCabinets.Count == 0) continue;

                        bool sheetModified = false;

                        // 遍历各个箱柜
                        foreach (var cab in validCabinets)
                        {
                            if (cab.Value.Det == null) continue;

                            int detRow = Convert.ToInt32(cab.Value.Det.Row);
                            int subsumRow = cab.Value.Subsum != null ? Convert.ToInt32(cab.Value.Subsum.Row) : detRow + 27;

                            // 元器件起始行与终止行 (规则 6)
                            int compStartRow = detRow + 2;
                            int compEndRow = subsumRow - 1;
                            if (compEndRow < compStartRow) continue;

                            int cabinetRowCount = compEndRow - compStartRow + 1;

                            // 采用 2D 数组一次性批量读入内存 (覆盖 A~AD 共 30 列，规则 7)
                            dynamic compRange = sheet.Range[$"A{compStartRow}:AD{compEndRow}"];
                            object[,] valMatrix = (object[,])compRange.Value2;
                            object[,] formulaMatrix = (object[,])compRange.Formula;

                            // 克隆修改前的完整 30 列公式与值矩阵，作为撤销时 100% 无损还原的底层快照
                            object[,] oldFormulaMatrix = (object[,])formulaMatrix.Clone();

                            bool cabinetModified = false;

                            // 遍历箱柜元器件每一行
                            for (int r = 1; r <= cabinetRowCount; r++)
                            {
                                // B 列 (索引 2): 元件名称
                                string cName = Convert.ToString(valMatrix[r, 2])?.Trim() ?? string.Empty;
                                // C 列 (索引 3): 型号规格
                                string cModel = Convert.ToString(valMatrix[r, 3])?.Trim() ?? string.Empty;

                                // 跳过名称与型号均为空的空白行
                                if (string.IsNullOrWhiteSpace(cName) && string.IsNullOrWhiteSpace(cModel))
                                {
                                    continue;
                                }

                                // 提取明细行其余合并维度字段：D 列厂家、I 列备注、M 列表价、U 列原始型号
                                string cMfr = Convert.ToString(valMatrix[r, 4])?.Trim() ?? string.Empty;
                                string cRemark = Convert.ToString(valMatrix[r, 9])?.Trim() ?? string.Empty;
                                decimal cListPriceM = ParseListPriceM(valMatrix[r, 13], formulaMatrix[r, 13]);
                                string cRawModelU = valMatrix.GetLength(1) >= 21
                                    ? (Convert.ToString(valMatrix[r, 21])?.Trim() ?? string.Empty)
                                    : string.Empty;

                                // 使用与汇总生成完全一致的算法生成行主键，通过 AA 列字典 O(1) 精确匹配（允许无型号行命中）
                                var mergeCond = buildConfig.MergeConditions ?? new Controllers.MergeConditionsDto();
                                string rowKey = BuildSummaryMergeKey(mergeCond, cName, cModel, cMfr, cListPriceM, cRemark, cRawModelU);
                                adjustMap.TryGetValue(rowKey, out var matchedItem);

                                // 只有按 AA 列主键成功命中匹配项后，才执行名称及相关属性的反向同步与替换
                                if (matchedItem != null)
                                {
                                    // 0. 主键匹配成功后，若汇总表名称非空，安全同步/替换名称至分类表 B 列 (索引 2)
                                    if (!string.IsNullOrWhiteSpace(matchedItem.Name))
                                    {
                                        formulaMatrix[r, 2] = matchedItem.Name;
                                    }

                                    // 1. 将汇总表 D 列型号规格同步回写至分类表 C 列 (索引 3)；D 列为空时保持分类表原 C 列型号不变
                                    if (!string.IsNullOrWhiteSpace(matchedItem.NewModel))
                                    {
                                        formulaMatrix[r, 3] = matchedItem.NewModel;
                                    }

                                    // 2. 更新生产厂家 D 列 (索引 4) (取消防空处理，允许空内容覆盖原厂家)
                                    formulaMatrix[r, 4] = matchedItem.Manufacturer;

                                    // 3. 不管什么条件，更新单位 E 列 (索引 5)
                                    if (!string.IsNullOrWhiteSpace(matchedItem.Unit))
                                    {
                                        formulaMatrix[r, 5] = matchedItem.Unit;
                                    }

                                    // 4. 更新备注 I 列 (索引 9)
                                    formulaMatrix[r, 9] = matchedItem.Remark;

                                    // 5. 更新报出系数 / 加价系数 L 列 (索引 12) (取消防空处理，允许空内容覆盖原系数)
                                    formulaMatrix[r, 12] = matchedItem.MarkupFactorContent;

                                    // 6. 更新表价 / 面价 M 列 (索引 13)
                                    formulaMatrix[r, 13] = matchedItem.MColContent;

                                    // 7. 更新折扣 N 列 (索引 14)
                                    formulaMatrix[r, 14] = matchedItem.NColContent;

                                    // 8. 更新额定电流: W 列 (Current, 索引 23) (取消防空处理，允许空内容覆盖)
                                    if (formulaMatrix.GetLength(1) >= 23)
                                    {
                                        // 直接回写额定电流至明细表 W 列
                                        formulaMatrix[r, 23] = matchedItem.Current;
                                    }

                                    // 9. 更新极数: X 列 (Poles, 索引 24) (取消防空处理，允许空内容覆盖)
                                    if (formulaMatrix.GetLength(1) >= 24)
                                    {
                                        // 直接回写极数至明细表 X 列
                                        formulaMatrix[r, 24] = matchedItem.Poles;
                                    }

                                    // 10. 更新脱扣方式: Y 列 (trip, 索引 25) (取消防空处理，允许空内容覆盖)
                                    if (formulaMatrix.GetLength(1) >= 25)
                                    {
                                        // 直接回写脱扣方式至明细表 Y 列
                                        formulaMatrix[r, 25] = matchedItem.Tripping;
                                    }

                                    // 11. 更新配套附件: Z 列 (Accessory, 索引 26) (取消防空处理，允许空内容覆盖)
                                    if (formulaMatrix.GetLength(1) >= 26)
                                    {
                                        // 直接回写配套附件至明细表 Z 列
                                        formulaMatrix[r, 26] = matchedItem.Accessory;
                                    }

                                    // 12. 更新图块名称: AA 列 (BlockName / 扩展参数1, 索引 27) (取消防空处理，允许空内容覆盖)
                                    if (formulaMatrix.GetLength(1) >= 27)
                                    {
                                        // 直接回写图块名称至明细表 AA 列
                                        formulaMatrix[r, 27] = matchedItem.Param1;
                                    }

                                    // 13. 更新图块类别: AB 列 (BlockCategory / 扩展参数2, 索引 28) (取消防空处理，允许空内容覆盖)
                                    if (formulaMatrix.GetLength(1) >= 28)
                                    {
                                        // 直接回写图块类别至明细表 AB 列
                                        formulaMatrix[r, 28] = matchedItem.Param2;
                                    }

                                    // 标记当前箱柜已修改
                                    cabinetModified = true;
                                    updatedComponentCount++;
                                }
                            }

                            // 若箱柜有更新，一次性批量回写 2D 矩阵 (规则 7)
                            if (cabinetModified)
                            {
                                compRange.Formula = formulaMatrix;
                                updatedCabinetCount++;
                                sheetModified = true;

                                // 收集当前箱柜的撤销差量切片 (包含修改前后的完整 30 列公式与值矩阵)
                                undoSlices.Add(new RangeDeltaSlice
                                {
                                    // 记录工作表名称
                                    SheetName = sheetName,
                                    // 记录元器件区间地址
                                    RangeAddress = $"A{compStartRow}:AD{compEndRow}",
                                    // 记录修改前的完整公式与文本快照
                                    OldFormulas = oldFormulaMatrix,
                                    // 独立深拷贝修改后的完整公式与文本快照
                                    NewFormulas = (object[,])formulaMatrix.Clone()
                                });
                            }
                        }

                        // 若分类表有修改则递增计数
                        if (sheetModified)
                        {
                            updatedSheetCount++;
                        }
                    }

                    // 若未能匹配到任何分类明细行，保留元件汇总表与窗体并明确报错提示
                    if (updatedComponentCount == 0)
                    {
                        result.Success = false;
                        result.Message = "未匹配到任何可更新的分类明细行，已保留【元件汇总表】，请检查分类表内容或重新生成汇总表！";
                        return result;
                    }

                    // 更新成功后自动切换至首个参与汇总的可见分类表，并删除临时“元件汇总表”工作表
                    try
                    {
                        dynamic? targetActivateSheet = null;
                        // 1. 优先从本次参与汇总的 SelectedSheets 中寻找首个可见分类表
                        if (buildConfig.SelectedSheets != null)
                        {
                            foreach (string selName in buildConfig.SelectedSheets)
                            {
                                try
                                {
                                    // 按名称获取候选分类表对象
                                    dynamic? candidate = wb.Worksheets[selName];
                                    // -1 对应 XlSheetVisibility.xlSheetVisible --硬编码--
                                    if (candidate is not null && Convert.ToInt32(candidate.Visible) == -1)
                                    {
                                        // 命中首个可见分类表，记录为目标激活表
                                        targetActivateSheet = candidate;
                                        break;
                                    }
                                }
                                catch { }
                            }
                        }

                        // 2. 若未命中则回退查找工作簿中除元件汇总表外的第一张可见工作表
                        if (targetActivateSheet == null)
                        {
                            foreach (dynamic ws in wb.Worksheets)
                            {
                                // 提取工作表名称并忽略元件汇总表本身
                                string wsName = Convert.ToString(ws.Name)?.Trim() ?? string.Empty;
                                if (!string.Equals(wsName, ComponentMatchDefaults.ComponentSummarySheetName, StringComparison.OrdinalIgnoreCase) &&
                                    Convert.ToInt32(ws.Visible) == -1)
                                {
                                    // 记录第一个非汇总可见工作表
                                    targetActivateSheet = ws;
                                    break;
                                }
                            }
                        }

                        // 3. 确认工作簿至少有两张表且存在目标激活表后，先激活分类表再静默删除元件汇总表
                        if (targetActivateSheet is not null && Convert.ToInt32(wb.Worksheets.Count) > 1)
                        {
                            // 先将活动焦点切换至分类表，防止删除汇总表触发异常
                            targetActivateSheet.Activate();
                            // 在 DisplayAlerts=false 保护下静默删除元件汇总表
                            summarySheet.Delete();
                        }
                    }
                    catch (Exception delEx)
                    {
                        // 记录清理元件汇总表异常日志，不阻断主更新结果
                        LogHelper.WriteLog($"一键更新后自动删除元件汇总表异常: {delEx.Message}");
                    }
                }
                finally
                {
                    // 恢复屏幕刷新、警告与系统事件
                    app.ScreenUpdating = true;
                    app.DisplayAlerts = true;
                    app.EnableEvents = true;
                }

                // 若有箱柜发生数据更新，打包为跨表跨箱柜差量命令推入撤销栈
                if (undoSlices.Count > 0 && updatedCabinetCount > 0)
                {
                    // 构建整簿一键更新撤销命令
                    var summaryUpdateCmd = new RangeDeltaCommand($"汇总表一键更新 ({updatedCabinetCount}台箱柜)", undoSlices);
                    // 压入全局撤销管理中心
                    UndoRedoManager.Instance.PushCommand(summaryUpdateCmd);
                }

                // 组装成功结果报文
                result.Success = true;
                result.UpdatedSheetCount = updatedSheetCount;
                result.UpdatedCabinetCount = updatedCabinetCount;
                result.UpdatedComponentCount = updatedComponentCount;
                result.Message = "一键更新成功：共同步 " + updatedSheetCount + " 个分类表、" + updatedCabinetCount + " 台箱柜、" + updatedComponentCount + " 项元器件明细，并已自动关闭【元件汇总表】！(可通过功能区【撤销/还原】随时撤销数据修改)";

                // 记录成功日志
                LogHelper.WriteLog(result.Message);
                return result;
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"UpdateFromComponentSummarySheet 异常: {ex.Message}");
                result.Success = false;
                result.Message = $"一键更新遇到异常: {ex.Message}";
                return result;
            }
        }

        /// <summary>
        /// 切换指定列区域的隐藏与显示状态（支持连续区间及逗号分隔多区域，如 "E:E, G:H, J:K, M:M, O:O, Q:S"）
        /// </summary>
        /// <param name="columnRange">列区域范围字符串</param>
        /// <param name="hidden">是否隐藏，true 为隐藏，false 为显示</param>
        /// <returns>操作是否成功</returns>
        public static bool SetSheetColumnsHidden(string columnRange, bool hidden)
        {
            try
            {
                // 验证列区域参数是否有效
                if (string.IsNullOrWhiteSpace(columnRange)) return false;

                // 获取当前活动 Excel 应用程序实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                // 若未获取到应用程序实例则返回失败
                if (app == null) return false;

                // 获取当前活动工作表
                dynamic activeSheet = app.ActiveSheet;
                // 若无活动工作表则返回失败
                if (activeSheet == null) return false;

                // 优化 Excel 渲染性能，临时关闭屏幕刷新
                app.ScreenUpdating = false;

                try
                {
                    // 支持按逗号分隔处理多个分散列段（如 E:E, G:H, J:K, M:M, O:O, Q:S）
                    string[] parts = columnRange.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
                    // 逐个设置每个列区域段的隐藏状态
                    foreach (string part in parts)
                    {
                        // 剔除前后空白字符
                        string trimmed = part.Trim();
                        // 空片段跳过
                        if (string.IsNullOrEmpty(trimmed)) continue;

                        try
                        {
                            // 优先使用 Range 对象的 EntireColumn 属性设置隐藏
                            activeSheet.Range[trimmed].EntireColumn.Hidden = hidden;
                        }
                        catch
                        {
                            try
                            {
                                // 容错回退使用 Columns 属性设置隐藏
                                string colExpr = trimmed.Contains(":") ? trimmed : $"{trimmed}:{trimmed}";
                                activeSheet.Columns[colExpr].Hidden = hidden;
                            }
                            catch (Exception innerEx)
                            {
                                // 记录局部列隐藏失败日志
                                LogHelper.WriteLog($"隐藏列 [{trimmed}] 局部异常: {innerEx.Message}");
                            }
                        }
                    }
                }
                finally
                {
                    // 恢复 Excel 屏幕刷新显示
                    app.ScreenUpdating = true;
                }

                // 返回操作成功标志
                return true;
            }
            catch (Exception ex)
            {
                // 记录异常日志并返回失败
                LogHelper.WriteLog($"SetSheetColumnsHidden 异常: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 原子同步隐藏列配置：批量恢复取消勾选的列并隐藏新勾选的列
        /// </summary>
        /// <param name="columnsToHide">需要隐藏的列字母集合</param>
        /// <param name="columnsToShow">需要恢复显示的列字母集合</param>
        /// <returns>操作是否成功</returns>
        public static bool ApplySheetHiddenColumnsConfig(IEnumerable<string>? columnsToHide, IEnumerable<string>? columnsToShow)
        {
            try
            {
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return false;

                dynamic activeSheet = app.ActiveSheet;
                if (activeSheet == null) return false;

                app.ScreenUpdating = false;
                try
                {
                    if (columnsToShow != null)
                    {
                        foreach (string col in columnsToShow)
                        {
                            if (string.IsNullOrWhiteSpace(col)) continue;
                            string trimmed = col.Trim().ToUpperInvariant();
                            try
                            {
                                activeSheet.Columns[trimmed].Hidden = false;
                            }
                            catch (Exception innerEx)
                            {
                                LogHelper.WriteLog($"恢复显示列 [{trimmed}] 异常: {innerEx.Message}");
                            }
                        }
                    }

                    if (columnsToHide != null)
                    {
                        foreach (string col in columnsToHide)
                        {
                            if (string.IsNullOrWhiteSpace(col)) continue;
                            string trimmed = col.Trim().ToUpperInvariant();
                            try
                            {
                                activeSheet.Columns[trimmed].Hidden = true;
                            }
                            catch (Exception innerEx)
                            {
                                LogHelper.WriteLog($"隐藏列 [{trimmed}] 异常: {innerEx.Message}");
                            }
                        }
                    }
                }
                finally
                {
                    app.ScreenUpdating = true;
                }

                return true;
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"ApplySheetHiddenColumnsConfig 异常: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 获取当前活动工作表中目标隐藏列集合的隐藏状态（所有已配置列均处于隐藏状态时返回 true）
        /// </summary>
        /// <param name="targetColumns">要检测的列字母集合；为 null 时兼容旧版检测 E 列</param>
        /// <returns>目标列是否处于隐藏状态</returns>
        public static bool GetSheetColumnsHiddenStatus(IEnumerable<string>? targetColumns = null)
        {
            try
            {
                // 获取当前活动 Excel 应用程序实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                // 未获取到实例则返回 false
                if (app == null) return false;

                // 获取当前活动工作表
                dynamic activeSheet = app.ActiveSheet;
                // 无活动工作表返回 false
                if (activeSheet == null) return false;

                if (targetColumns != null)
                {
                    var colList = targetColumns
                        .Where(c => !string.IsNullOrWhiteSpace(c))
                        .Select(c => c.Trim().ToUpperInvariant())
                        .Distinct()
                        .ToList();

                    if (colList.Count == 0) return false;

                    // 所有配置列均为隐藏状态时视为已隐藏
                    foreach (string col in colList)
                    {
                        try
                        {
                            if (!Convert.ToBoolean(activeSheet.Columns[col].Hidden))
                            {
                                return false;
                            }
                        }
                        catch
                        {
                            return false;
                        }
                    }
                    return true;
                }

                // 兼容无参旧版调用：优先读取 E 列的 Hidden 状态
                bool isTargetHidden = false;
                try
                {
                    isTargetHidden = Convert.ToBoolean(activeSheet.Columns["E"].Hidden);
                }
                catch
                {
                    isTargetHidden = Convert.ToBoolean(activeSheet.Columns["G"].Hidden);
                }

                return isTargetHidden;
            }
            catch
            {
                // 异常情况下默认返回未隐藏
                return false;
            }
        }
    }
}
