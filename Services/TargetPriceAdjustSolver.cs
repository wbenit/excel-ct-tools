using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo.Services
{
    /// <summary>
    /// 按目标表调价：纯内存数学求解与前置体检引擎（零 COM 依赖，支持动态公式灵敏度推导与多行注水式比例分摊）
    /// </summary>
    public static class TargetPriceAdjustSolver
    {
        /// <summary>
        /// 单行快照数据（从工作表二维内存矩阵切片提取）
        /// </summary>
        public sealed class RowSnapshot
        {
            public int Row { get; set; }
            public string NameB { get; set; } = string.Empty;
            public object? ValF { get; set; }
            public object? ValG { get; set; }
            public object? ValH { get; set; }
            public object? ValL { get; set; }
            public object? ValM { get; set; }
            public object? ValN { get; set; }
            public string FormulaG { get; set; } = string.Empty;
            public string FormulaH { get; set; } = string.Empty;
            public string FormulaM { get; set; } = string.Empty;
        }

        /// <summary>
        /// 单个箱柜的内存切片输入结构
        /// </summary>
        public sealed class CabinetSnapshot
        {
            public string CabinetId { get; set; } = string.Empty;
            public string CabinetKey { get; set; } = string.Empty;
            public int SumRow { get; set; }
            public int DetRow { get; set; }
            public int SubsumRow { get; set; }
            public int TolsumRow { get; set; }
            public object? SumValG { get; set; }
            public string SumFormulaG { get; set; } = string.Empty;
            public List<string> DuplicateNameIds { get; set; } = new List<string>();
            public Dictionary<int, RowSnapshot> Rows { get; set; } = new Dictionary<int, RowSnapshot>();
        }

        /// <summary>
        /// 对全部箱柜执行前置健康体检与目标价比例分摊测算
        /// </summary>
        public static TargetPriceAdjustResult Solve(
            string targetSheetName,
            List<CabinetSnapshot> cabinets,
            Dictionary<string, double> sourceDict,
            int sourceDuplicateCount,
            List<TargetPriceRuleItem> rules,
            double tolerance)
        {
            // 初始化返回实体并汇总来源字典统计
            var result = new TargetPriceAdjustResult
            {
                Success = true,
                SourceKeyCount = sourceDict.Count,
                SourceDuplicateOverwriteCount = sourceDuplicateCount,
                TotalCabinets = cabinets.Count
            };

            // 构建启用规则的精确匹配字典（保留去重后的有效规则）
            var activeRules = new Dictionary<string, TargetPriceRuleItem>(StringComparer.Ordinal);
            foreach (var r in rules ?? new List<TargetPriceRuleItem>())
            {
                if (r == null || !r.Enabled) continue;
                string cleanName = (r.Name ?? string.Empty).Trim();
                if (string.IsNullOrEmpty(cleanName)) continue;
                double minV = Math.Min(r.MinValue, r.MaxValue);
                double maxV = Math.Max(r.MinValue, r.MaxValue);
                activeRules[cleanName] = new TargetPriceRuleItem
                {
                    Name = cleanName,
                    MinValue = minV,
                    MaxValue = maxV,
                    Enabled = true
                };
            }

            // 建立标准化 Key 映射用于检测仅标点/大小写差异的疑似漏匹配
            var normalizedSourceMap = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
            foreach (var k in sourceDict.Keys)
            {
                string norm = NormalizeKeyForFuzzyCheck(k);
                if (string.IsNullOrEmpty(norm)) continue;
                if (!normalizedSourceMap.TryGetValue(norm, out var list))
                {
                    list = new List<string>();
                    normalizedSourceMap[norm] = list;
                }
                list.Add(k);
            }

            // 记录已命中的来源 Key，用于最终反查未使用的来源条目
            var usedSourceKeys = new HashSet<string>(StringComparer.Ordinal);

            // 逐箱柜执行体检与求解
            foreach (var cab in cabinets)
            {
                var plan = new TargetPriceCabinetPlan
                {
                    CabinetId = cab.CabinetId,
                    CabinetKey = cab.CabinetKey,
                    SumRow = cab.SumRow,
                    DetRow = cab.DetRow,
                    SubsumRow = cab.SubsumRow,
                    TolsumRow = cab.TolsumRow
                };

                // 体检 1：检测多个定义名称指向同一 Det.row 的重复锚点
                if (cab.DuplicateNameIds.Count > 1)
                {
                    result.HealthIssues.Add(new TargetPriceHealthIssue
                    {
                        Severity = "warning",
                        Category = "重复定义名称",
                        SheetName = targetSheetName,
                        CellAddress = $"B{cab.DetRow}",
                        CabinetKey = cab.CabinetKey,
                        Description = $"检测到多个定义名称 ({string.Join(", ", cab.DuplicateNameIds)}) 同时指向第 {cab.DetRow} 行，已自动按行去重，建议先清理多余定义名称。"
                    });
                }

                // 体检 2：检查箱柜基础行号合法性
                if (cab.SubsumRow <= cab.DetRow + 1 || cab.TolsumRow <= cab.SubsumRow)
                {
                    result.HealthIssues.Add(new TargetPriceHealthIssue
                    {
                        Severity = "error",
                        Category = "锚点结构异常",
                        SheetName = targetSheetName,
                        CellAddress = $"B{cab.DetRow}",
                        CabinetKey = cab.CabinetKey,
                        Description = $"箱柜行号顺序异常 (Det={cab.DetRow}, Subsum={cab.SubsumRow}, Tolsum={cab.TolsumRow})，已跳过本箱柜。"
                    });
                    plan.Status = "公式异常跳过";
                    plan.AdjustmentSummary = "箱柜定义名称行号异常";
                    result.ErrorSkippedCount++;
                    result.Cabinets.Add(plan);
                    continue;
                }

                // 体检 3：检查明细区/计费区是否存在文本型数字或公式错误（如 #VALUE! / #REF!）
                bool hasCriticalFormulaError = RunCabinetHealthChecks(targetSheetName, cab, activeRules, result.HealthIssues);

                // 获取总计行 G 列当前单价（严格校验：为空或非数值时报错跳过）
                cab.Rows.TryGetValue(cab.TolsumRow, out var tolRowSnap);
                bool tolOk = TryExtractNumeric(tolRowSnap?.ValG, out double currentTolsum);
                if (!tolOk || hasCriticalFormulaError)
                {
                    if (!tolOk)
                    {
                        result.HealthIssues.Add(new TargetPriceHealthIssue
                        {
                            Severity = "error",
                            Category = "总计行单价异常",
                            SheetName = targetSheetName,
                            CellAddress = $"G{cab.TolsumRow}",
                            CabinetKey = cab.CabinetKey,
                            Description = $"总计行单价 G{cab.TolsumRow} 为空或非有效数值（值: {FormatObj(tolRowSnap?.ValG)}，公式: {tolRowSnap?.FormulaG}），请先修复公式。"
                        });
                    }
                    plan.Status = "公式异常跳过";
                    plan.AdjustmentSummary = "总计行单价存在公式或数值异常，请先修复";
                    result.ErrorSkippedCount++;
                    result.Cabinets.Add(plan);
                    continue;
                }

                // 体检 4：核对顶部汇总行 G 列与底部总计行 G 列单价是否一致（防断链或手改常数）
                if (cab.SumRow > 0)
                {
                    bool sumOk = TryExtractNumeric(cab.SumValG, out double sumUnitPrice);
                    if (!sumOk || Math.Abs(sumUnitPrice - currentTolsum) > 0.01)
                    {
                        result.HealthIssues.Add(new TargetPriceHealthIssue
                        {
                            Severity = "warning",
                            Category = "汇总单价不一致",
                            SheetName = targetSheetName,
                            CellAddress = $"G{cab.SumRow}",
                            CabinetKey = cab.CabinetKey,
                            Description = $"顶部汇总行 G{cab.SumRow}（{FormatObj(cab.SumValG)}）与底部总计行单价 G{cab.TolsumRow}（{Math.Round(currentTolsum, 2)}）不一致，可能存在公式断链或手改常数，建议先核对。"
                        });
                    }
                }

                plan.OriginalTolsum = Math.Round(currentTolsum, 2);
                plan.PredictedTolsum = plan.OriginalTolsum;

                // 精确匹配来源表字典
                if (string.IsNullOrEmpty(cab.CabinetKey) || !sourceDict.TryGetValue(cab.CabinetKey, out double targetPrice))
                {
                    plan.HasTarget = false;
                    plan.Status = "目标表无匹配";
                    plan.AdjustmentSummary = "来源表中无此箱柜 Key";
                    result.UnmatchedCabinetCount++;

                    // 检查是否存在仅标点/空格/大小写差异的疑似匹配，给出提醒
                    string normCab = NormalizeKeyForFuzzyCheck(cab.CabinetKey);
                    if (!string.IsNullOrEmpty(normCab) && normalizedSourceMap.TryGetValue(normCab, out var candidates))
                    {
                        result.HealthIssues.Add(new TargetPriceHealthIssue
                        {
                            Severity = "warning",
                            Category = "疑似键名差异",
                            SheetName = targetSheetName,
                            CellAddress = $"B{cab.DetRow}",
                            CabinetKey = cab.CabinetKey,
                            Description = $"未精确匹配到目标价，但来源表存在相似键名：{string.Join(" / ", candidates)}，请核对标点或大小写。"
                        });
                    }

                    result.Cabinets.Add(plan);
                    continue;
                }

                // 命中目标表
                usedSourceKeys.Add(cab.CabinetKey);
                plan.HasTarget = true;
                plan.TargetPrice = Math.Round(targetPrice, 2);
                result.MatchedCabinets++;

                double needDelta = targetPrice - currentTolsum;

                // 情况 A：当前总价已在容差范围内，无需修改
                if (Math.Abs(needDelta) <= tolerance)
                {
                    plan.PredictedTolsum = Math.Round(currentTolsum, 2);
                    plan.PredictedDiff = Math.Round(currentTolsum - targetPrice, 2);
                    plan.Status = "已在容差内";
                    plan.WriteColumnsSummary = "无";
                    plan.AdjustmentSummary = "当前差额在容差内，保持原样";
                    result.WithinToleranceCount++;
                    result.Cabinets.Add(plan);
                    continue;
                }

                // 扫描 Det.row+2 .. Tolsum.row-1 中匹配动态规则的全部行（支持同行名多次出现，全部参与分摊）
                var matchedRows = new List<AdjustableRowContext>();
                var overwrittenFeeRows = new HashSet<int>();

                for (int r = cab.DetRow + 2; r <= cab.TolsumRow - 1; r++)
                {
                    if (r == cab.SubsumRow) continue;
                    if (!cab.Rows.TryGetValue(r, out var snap)) continue;
                    string itemName = (snap.NameB ?? string.Empty).Trim();
                    if (!activeRules.TryGetValue(itemName, out var rule)) continue;

                    // 优先判定是否具备 M -> G -> H（或 M -> H）公式联动链；若有则直接覆写 M 列，否则回退覆写 H 列
                    bool writeToM = HasMToHFormulaChain(snap, r, out bool usesL, out bool usesN);
                    bool isFeeArea = r > cab.SubsumRow;

                    // 若计费区行直接覆写 H 列，则该行变为常数，不再随 Subsum 比例联动
                    if (isFeeArea && !writeToM)
                    {
                        overwrittenFeeRows.Add(r);
                    }

                    // 读取当前有效值（M 列空白/非数按 0 计；H 列取当前缓存数值）
                    double curVal = 0.0;
                    if (writeToM)
                    {
                        TryExtractNumeric(snap.ValM, out curVal);
                    }
                    else
                    {
                        TryExtractNumeric(snap.ValH, out curVal);
                    }

                    // 计算本行写入列变动 +1 对本行 H{r} 的直接杠杆 dH_r / dWrite
                    double rowLever = 1.0;
                    if (writeToM)
                    {
                        double fVal = TryExtractNumeric(snap.ValF, out double fv) ? fv : 0.0;
                        double lVal = usesL ? (TryExtractNumeric(snap.ValL, out double lv) ? lv : 1.0) : 1.0;
                        double nVal = usesN ? (TryExtractNumeric(snap.ValN, out double nv) ? nv : 1.0) : 1.0;
                        rowLever = fVal * lVal * nVal;
                    }

                    matchedRows.Add(new AdjustableRowContext
                    {
                        Row = r,
                        ItemName = itemName,
                        WriteToM = writeToM,
                        IsFeeArea = isFeeArea,
                        OldValue = curVal,
                        MinValue = rule.MinValue,
                        MaxValue = rule.MaxValue,
                        RowLever = rowLever
                    });
                }

                // 若没有任何匹配行，无法调整
                if (matchedRows.Count == 0)
                {
                    plan.PredictedDiff = Math.Round(currentTolsum - targetPrice, 2);
                    plan.Status = "无匹配可调项";
                    plan.WriteColumnsSummary = "无";
                    plan.AdjustmentSummary = "箱柜内未匹配到已启用的可调行名称";
                    result.GapCount++;
                    result.Cabinets.Add(plan);
                    continue;
                }

                // 动态计算本箱柜计费区灵敏度（元件区行与计费区行分别前向传播至 Tolsum H 列）
                double compMultiplier = ComputeFeePropagationSensitivity(cab, -1, overwrittenFeeRows);
                plan.FeeMultiplier = Math.Round(compMultiplier, 4);

                foreach (var mr in matchedRows)
                {
                    double prop = mr.IsFeeArea
                        ? ComputeFeePropagationSensitivity(cab, mr.Row, overwrittenFeeRows)
                        : compMultiplier;
                    mr.Sensitivity = mr.RowLever * prop;
                }

                // 仅保留灵敏度 > 0 的有效可调行（如 F 列数量为 0 的行无法影响总价）
                var effectiveRows = matchedRows.Where(m => m.Sensitivity > 1e-9).ToList();
                if (effectiveRows.Count == 0)
                {
                    plan.PredictedDiff = Math.Round(currentTolsum - targetPrice, 2);
                    plan.Status = "无匹配可调项";
                    plan.WriteColumnsSummary = "无";
                    plan.AdjustmentSummary = "匹配到的可调行数量/系数为 0，无法带动总价变化";
                    result.GapCount++;
                    result.Cabinets.Add(plan);
                    continue;
                }

                // 执行注水式容量加权比例分摊 + 整数取整 + ±1 贪心微调
                SolveWaterFillingAllocation(effectiveRows, currentTolsum, targetPrice, out double predictedTolsum);

                double predictedDiff = predictedTolsum - targetPrice;
                plan.PredictedTolsum = Math.Round(predictedTolsum, 2);
                plan.PredictedDiff = Math.Round(predictedDiff, 2);

                // 生成逐行写入计划与摘要文本
                bool usedM = false;
                bool usedH = false;
                var summaryParts = new List<string>();
                foreach (var er in effectiveRows)
                {
                    string col = er.WriteToM ? "M" : "H";
                    if (er.WriteToM) usedM = true; else usedH = true;

                    plan.Writes.Add(new TargetPriceRowWritePlan
                    {
                        Row = er.Row,
                        ItemName = er.ItemName,
                        WriteColumn = col,
                        IsFeeArea = er.IsFeeArea,
                        OldValue = Math.Round(er.OldValue, 2),
                        NewValue = er.NewValue,
                        Sensitivity = Math.Round(er.Sensitivity, 4),
                        MinValue = er.MinValue,
                        MaxValue = er.MaxValue
                    });
                    summaryParts.Add($"{er.ItemName}({col}{er.Row}: {Math.Round(er.OldValue, 2)}→{er.NewValue})");
                }

                plan.WriteColumnsSummary = usedM && usedH ? "M+H" : (usedM ? "M" : "H");
                plan.AdjustmentSummary = string.Join("; ", summaryParts);

                // 判定最终状态
                if (Math.Abs(predictedDiff) <= tolerance)
                {
                    plan.Status = "已达标";
                    result.AdjustedOkCount++;
                }
                else if (predictedDiff < -tolerance)
                {
                    plan.Status = "达上限仍有差额";
                    result.GapCount++;
                }
                else
                {
                    plan.Status = "达下限仍有差额";
                    result.GapCount++;
                }

                result.Cabinets.Add(plan);
            }

            // 收集来源表中未被任何箱柜匹配的多余 Key
            foreach (var k in sourceDict.Keys)
            {
                if (!usedSourceKeys.Contains(k))
                {
                    result.UnusedSourceKeys.Add(k);
                }
            }

            result.Message = $"测算完成：共 {result.TotalCabinets} 台箱柜，命中 {result.MatchedCabinets} 台（已在容差内 {result.WithinToleranceCount}，可调达标 {result.AdjustedOkCount}，达极限/差额 {result.GapCount}），体检告警 {result.HealthIssues.Count} 项。";
            return result;
        }

        /// <summary>
        /// 内部可调行计算上下文
        /// </summary>
        private sealed class AdjustableRowContext
        {
            public int Row;
            public string ItemName = string.Empty;
            public bool WriteToM;
            public bool IsFeeArea;
            public double OldValue;
            public double MinValue;
            public double MaxValue;
            public double RowLever;
            public double Sensitivity;
            public double NewValue;
        }

        /// <summary>
        /// 方式 B：容量加权注水式比例分摊 + 整数取整 + ±1 贪心微调
        /// </summary>
        private static void SolveWaterFillingAllocation(
            List<AdjustableRowContext> rows,
            double currentTolsum,
            double targetPrice,
            out double predictedTolsum)
        {
            double needDelta = targetPrice - currentTolsum;

            // 计算区间上下限能达到的最小/最大总价变动量
            double minReachable = rows.Sum(r => (r.MinValue - r.OldValue) * r.Sensitivity);
            double maxReachable = rows.Sum(r => (r.MaxValue - r.OldValue) * r.Sensitivity);

            if (needDelta >= maxReachable - 1e-6)
            {
                // 超出上限：全部拉满至 MaxValue
                foreach (var r in rows) r.NewValue = Math.Floor(r.MaxValue);
            }
            else if (needDelta <= minReachable + 1e-6)
            {
                // 低于下限：全部压低至 MinValue
                foreach (var r in rows) r.NewValue = Math.Ceiling(r.MinValue);
            }
            else
            {
                // 初始起点钳位在 [MinValue, MaxValue] 内
                var x = new double[rows.Count];
                double achieved = 0.0;
                for (int i = 0; i < rows.Count; i++)
                {
                    x[i] = Clamp(rows[i].OldValue, rows[i].MinValue, rows[i].MaxValue);
                    achieved += (x[i] - rows[i].OldValue) * rows[i].Sensitivity;
                }

                double rem = needDelta - achieved;

                // 迭代注水式按剩余容量权重分配差额
                for (int iter = 0; iter < 32 && Math.Abs(rem) > 1e-6; iter++)
                {
                    double totalWeight = 0.0;
                    var weights = new double[rows.Count];

                    for (int i = 0; i < rows.Count; i++)
                    {
                        double cap = rem > 0 ? (rows[i].MaxValue - x[i]) : (x[i] - rows[i].MinValue);
                        if (cap > 1e-9)
                        {
                            weights[i] = cap * rows[i].Sensitivity;
                            totalWeight += weights[i];
                        }
                    }

                    if (totalWeight <= 1e-9) break;

                    double stepDelta = 0.0;
                    for (int i = 0; i < rows.Count; i++)
                    {
                        if (weights[i] <= 0) continue;
                        double share = rem * (weights[i] / totalWeight);
                        double nextX = Clamp(x[i] + share / rows[i].Sensitivity, rows[i].MinValue, rows[i].MaxValue);
                        stepDelta += (nextX - x[i]) * rows[i].Sensitivity;
                        x[i] = nextX;
                    }

                    if (Math.Abs(stepDelta) <= 1e-9) break;
                    rem -= stepDelta;
                }

                // 整数四舍五入并确保在区间内
                for (int i = 0; i < rows.Count; i++)
                {
                    double rounded = Math.Round(x[i], 0, MidpointRounding.AwayFromZero);
                    double minInt = Math.Ceiling(rows[i].MinValue);
                    double maxInt = Math.Floor(rows[i].MaxValue);
                    if (minInt <= maxInt)
                        rows[i].NewValue = Clamp(rounded, minInt, maxInt);
                    else
                        rows[i].NewValue = Clamp(x[i], rows[i].MinValue, rows[i].MaxValue);
                }

                // ±1 贪心微调以进一步缩小取整误差
                for (int step = 0; step < 24; step++)
                {
                    double curPred = currentTolsum + rows.Sum(r => (r.NewValue - r.OldValue) * r.Sensitivity);
                    double bestAbsErr = Math.Abs(curPred - targetPrice);
                    int bestIdx = -1;
                    double bestDelta = 0;

                    for (int i = 0; i < rows.Count; i++)
                    {
                        double[] nudges = { 1.0, -1.0 };
                        foreach (double d in nudges)
                        {
                            double cand = rows[i].NewValue + d;
                            if (cand < rows[i].MinValue - 1e-9 || cand > rows[i].MaxValue + 1e-9) continue;
                            double newErr = Math.Abs((curPred + d * rows[i].Sensitivity) - targetPrice);
                            if (newErr + 1e-6 < bestAbsErr)
                            {
                                bestAbsErr = newErr;
                                bestIdx = i;
                                bestDelta = d;
                            }
                        }
                    }

                    if (bestIdx < 0) break;
                    rows[bestIdx].NewValue += bestDelta;
                }
            }

            predictedTolsum = currentTolsum + rows.Sum(r => (r.NewValue - r.OldValue) * r.Sensitivity);
        }

        /// <summary>
        /// 检测目标行是否存在 M -> G -> H（或 M -> H）的联动公式链
        /// </summary>
        private static bool HasMToHFormulaChain(RowSnapshot snap, int row, out bool usesL, out bool usesN)
        {
            usesL = false;
            usesN = false;

            string fg = (snap.FormulaG ?? string.Empty).Trim().Replace("$", "");
            string fh = (snap.FormulaH ?? string.Empty).Trim().Replace("$", "");

            if (!fh.StartsWith("=")) return false;

            // 检测 H 列是否直接引用 M{row}
            bool hUsesM = Regex.IsMatch(fh, $@"(?<![A-Za-z0-9_])M{row}(?![0-9])", RegexOptions.IgnoreCase);
            if (hUsesM)
            {
                usesL = Regex.IsMatch(fh, $@"(?<![A-Za-z0-9_])L{row}(?![0-9])", RegexOptions.IgnoreCase);
                usesN = Regex.IsMatch(fh, $@"(?<![A-Za-z0-9_])N{row}(?![0-9])", RegexOptions.IgnoreCase);
                return true;
            }

            // 检测经典链路：G{row} 引用 M{row} 且 H{row} 引用 G{row}
            if (fg.StartsWith("="))
            {
                bool gUsesM = Regex.IsMatch(fg, $@"(?<![A-Za-z0-9_])M{row}(?![0-9])", RegexOptions.IgnoreCase);
                bool hUsesG = Regex.IsMatch(fh, $@"(?<![A-Za-z0-9_])G{row}(?![0-9])", RegexOptions.IgnoreCase);
                if (gUsesM && hUsesG)
                {
                    usesL = Regex.IsMatch(fg, $@"(?<![A-Za-z0-9_])L{row}(?![0-9])", RegexOptions.IgnoreCase);
                    usesN = Regex.IsMatch(fg, $@"(?<![A-Za-z0-9_])N{row}(?![0-9])", RegexOptions.IgnoreCase);
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        /// 前向传播计算单位扰动（sourceRow=-1 表示元件区某行 +1；否则表示计费区指定行 +1）对 Tolsum H 列的灵敏度
        /// </summary>
        private static double ComputeFeePropagationSensitivity(
            CabinetSnapshot cab,
            int sourceFeeRow,
            HashSet<int> overwrittenFeeRows)
        {
            var dH = new Dictionary<int, double>();

            // 初始化起点扰动：元件区行先进入 Subsum 行
            if (sourceFeeRow < 0)
            {
                dH[cab.SubsumRow] = 1.0;
            }
            else
            {
                dH[cab.SubsumRow] = 0.0;
                dH[sourceFeeRow] = 1.0;
            }

            // 按行号从 Subsum+1 顺序推演至 Tolsum-1（利润、税金、单台合计等）
            for (int r = cab.SubsumRow + 1; r <= cab.TolsumRow - 1; r++)
            {
                if (r == sourceFeeRow) continue;

                // 若该计费区行将被覆写为固定常数，则不随其他行联动
                if (overwrittenFeeRows.Contains(r))
                {
                    dH[r] = 0.0;
                    continue;
                }

                if (!cab.Rows.TryGetValue(r, out var snap))
                {
                    dH[r] = 0.0;
                    continue;
                }

                string fh = (snap.FormulaH ?? string.Empty).Trim().Replace("$", "");
                dH[r] = EvaluateLinearHFormulaDelta(fh, dH);
            }

            // 推演总计行 Tolsum 的 G 列单价灵敏度（单价口径，不乘 F 列台数）
            if (cab.Rows.TryGetValue(cab.TolsumRow, out var tolSnap))
            {
                string fg = (tolSnap.FormulaG ?? string.Empty).Trim().Replace("$", "");
                if (fg.StartsWith("="))
                {
                    double dG = EvaluateLinearHFormulaDelta(fg, dH);
                    if (Math.Abs(dG) > 1e-9) return dG;
                }
            }

            // 兜底：若总计行 G 列未匹配常规线性公式，取单台合计行（Tolsum-1）灵敏度
            if (dH.TryGetValue(cab.TolsumRow - 1, out double fallback) && Math.Abs(fallback) > 1e-9)
                return fallback;
            return 1.0;
        }

        /// <summary>
        /// 解析常见计费区线性公式（SUM、ROUND(SUM(...)*rate,2)、ROUND(H12*rate,2)、H1+H2 等）的灵敏度增量
        /// </summary>
        private static double EvaluateLinearHFormulaDelta(string formula, Dictionary<int, double> dH)
        {
            if (string.IsNullOrEmpty(formula) || !formula.StartsWith("=")) return 0.0;

            string f = formula.Substring(1).Trim();

            // 剥离最外层 ROUND(..., digits)
            var roundMatch = Regex.Match(f, @"^ROUND\s*\((.+),\s*\d+\s*\)$", RegexOptions.IgnoreCase);
            if (roundMatch.Success)
            {
                f = roundMatch.Groups[1].Value.Trim();
            }

            // 匹配 SUM(Ha:Hb) * rate 或 rate * SUM(Ha:Hb)
            var sumRateMatch = Regex.Match(f, @"^SUM\s*\(\s*H(\d+)\s*:\s*H(\d+)\s*\)\s*\*\s*([0-9]*\.?[0-9]+%?)$", RegexOptions.IgnoreCase);
            if (sumRateMatch.Success)
            {
                int r1 = int.Parse(sumRateMatch.Groups[1].Value);
                int r2 = int.Parse(sumRateMatch.Groups[2].Value);
                double rate = ParseRateLiteral(sumRateMatch.Groups[3].Value);
                return SumDeltaRange(dH, r1, r2) * rate;
            }

            // 匹配纯 SUM(Ha:Hb)
            var sumMatch = Regex.Match(f, @"^SUM\s*\(\s*H(\d+)\s*:\s*H(\d+)\s*\)$", RegexOptions.IgnoreCase);
            if (sumMatch.Success)
            {
                int r1 = int.Parse(sumMatch.Groups[1].Value);
                int r2 = int.Parse(sumMatch.Groups[2].Value);
                return SumDeltaRange(dH, r1, r2);
            }

            // 匹配单个单元格乘系数：Ha * rate
            var cellRateMatch = Regex.Match(f, @"^H(\d+)\s*\*\s*([0-9]*\.?[0-9]+%?)$", RegexOptions.IgnoreCase);
            if (cellRateMatch.Success)
            {
                int r1 = int.Parse(cellRateMatch.Groups[1].Value);
                double rate = ParseRateLiteral(cellRateMatch.Groups[2].Value);
                return (dH.TryGetValue(r1, out double v) ? v : 0.0) * rate;
            }

            // 匹配直接引用单个 H 单元格：=H123
            var singleCellMatch = Regex.Match(f, @"^H(\d+)$", RegexOptions.IgnoreCase);
            if (singleCellMatch.Success)
            {
                int r1 = int.Parse(singleCellMatch.Groups[1].Value);
                return dH.TryGetValue(r1, out double v) ? v : 0.0;
            }

            // 通用兜底：按加号拆分并累加每个 SUM(Ha:Hb) 或 H{row} 项（如 H10+H11+H12）
            double total = 0.0;
            foreach (Match m in Regex.Matches(f, @"SUM\s*\(\s*H(\d+)\s*:\s*H(\d+)\s*\)|(?<![A-Za-z0-9_])H(\d+)(?![0-9])", RegexOptions.IgnoreCase))
            {
                if (m.Groups[1].Success && m.Groups[2].Success)
                {
                    total += SumDeltaRange(dH, int.Parse(m.Groups[1].Value), int.Parse(m.Groups[2].Value));
                }
                else if (m.Groups[3].Success)
                {
                    int rIdx = int.Parse(m.Groups[3].Value);
                    if (dH.TryGetValue(rIdx, out double v)) total += v;
                }
            }

            // 若整体末尾存在 * rate（如 (H10+H11)*0.13）
            var trailingRate = Regex.Match(f, @"\*\s*([0-9]*\.?[0-9]+%?)\s*$");
            if (trailingRate.Success && total != 0.0)
            {
                total *= ParseRateLiteral(trailingRate.Groups[1].Value);
            }

            return total;
        }

        /// <summary>
        /// 汇总区间 [r1, r2] 内的灵敏度增量
        /// </summary>
        private static double SumDeltaRange(Dictionary<int, double> dH, int r1, int r2)
        {
            int lo = Math.Min(r1, r2);
            int hi = Math.Max(r1, r2);
            double sum = 0.0;
            for (int r = lo; r <= hi; r++)
            {
                if (dH.TryGetValue(r, out double v)) sum += v;
            }
            return sum;
        }

        /// <summary>
        /// 解析小数或百分数字面量（如 0.13 或 13%）
        /// </summary>
        private static double ParseRateLiteral(string text)
        {
            string s = text.Trim();
            if (s.EndsWith("%"))
            {
                if (double.TryParse(s.TrimEnd('%'), NumberStyles.Any, CultureInfo.InvariantCulture, out double pct))
                    return pct / 100.0;
                return 0.0;
            }
            return double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out double v) ? v : 0.0;
        }

        /// <summary>
        /// 箱柜前置健康体检：检测公式错误、文本型数字及计费区/总计行错位或自引用
        /// </summary>
        private static bool RunCabinetHealthChecks(
            string sheetName,
            CabinetSnapshot cab,
            Dictionary<string, TargetPriceRuleItem> activeRules,
            List<TargetPriceHealthIssue> issues)
        {
            bool hasCritical = false;

            // 1. 检查小计行、计费区行及总计行的错误值与自引用
            for (int r = cab.SubsumRow; r <= cab.TolsumRow; r++)
            {
                if (!cab.Rows.TryGetValue(r, out var snap)) continue;

                if (IsExcelErrorValue(snap.ValH) || IsExcelErrorValue(snap.ValG))
                {
                    hasCritical = true;
                    issues.Add(new TargetPriceHealthIssue
                    {
                        Severity = "error",
                        Category = "公式错误值",
                        SheetName = sheetName,
                        CellAddress = $"H{r}",
                        CabinetKey = cab.CabinetKey,
                        Description = $"第 {r} 行（{snap.NameB}）存在 Excel 公式错误（G={FormatObj(snap.ValG)}, H={FormatObj(snap.ValH)}），建议先修复后再调价。"
                    });
                }

                // 检测循环自引用（如 H125 公式内引用了 H125）
                string fh = (snap.FormulaH ?? string.Empty).Replace("$", "");
                if (fh.StartsWith("=") && Regex.IsMatch(fh, $@"(?<![A-Za-z0-9_])H{r}(?![0-9])", RegexOptions.IgnoreCase))
                {
                    hasCritical = true;
                    issues.Add(new TargetPriceHealthIssue
                    {
                        Severity = "error",
                        Category = "疑似循环引用",
                        SheetName = sheetName,
                        CellAddress = $"H{r}",
                        CabinetKey = cab.CabinetKey,
                        Description = $"第 {r} 行 H 列公式 ({snap.FormulaH}) 引用了自身单元格，存在循环引用风险。"
                    });
                }
            }

            // 2. 检查小计行 SUM 公式范围是否错位
            if (cab.Rows.TryGetValue(cab.SubsumRow, out var subSnap))
            {
                string fSub = (subSnap.FormulaH ?? string.Empty).Replace("$", "");
                var m = Regex.Match(fSub, @"SUM\s*\(\s*H(\d+)\s*:\s*H(\d+)\s*\)", RegexOptions.IgnoreCase);
                if (m.Success)
                {
                    int startR = int.Parse(m.Groups[1].Value);
                    int endR = int.Parse(m.Groups[2].Value);
                    if (startR < cab.DetRow || endR >= cab.SubsumRow || startR > endR)
                    {
                        issues.Add(new TargetPriceHealthIssue
                        {
                            Severity = "warning",
                            Category = "小计公式错位",
                            SheetName = sheetName,
                            CellAddress = $"H{cab.SubsumRow}",
                            CabinetKey = cab.CabinetKey,
                            Description = $"小计行公式 {subSnap.FormulaH} 的求和区间 H{startR}:H{endR} 与箱柜明细区间 H{cab.DetRow + 2}:H{cab.SubsumRow - 1} 不一致，建议核对。"
                        });
                    }
                }
            }

            // 3. 检查明细区文本型数字（如 F/L/N 列以文本存储数字，可能导致乘法 #VALUE!）
            for (int r = cab.DetRow + 2; r <= cab.SubsumRow - 1; r++)
            {
                if (!cab.Rows.TryGetValue(r, out var snap)) continue;
                string itemName = (snap.NameB ?? string.Empty).Trim();

                if (IsExcelErrorValue(snap.ValH) || IsExcelErrorValue(snap.ValG))
                {
                    hasCritical = true;
                    issues.Add(new TargetPriceHealthIssue
                    {
                        Severity = "error",
                        Category = "明细行公式错误",
                        SheetName = sheetName,
                        CellAddress = $"H{r}",
                        CabinetKey = cab.CabinetKey,
                        Description = $"明细第 {r} 行（{itemName}）出现公式错误（G={FormatObj(snap.ValG)}, H={FormatObj(snap.ValH)}），可能由文本型数量/系数导致。"
                    });
                }
                else if (activeRules.ContainsKey(itemName))
                {
                    if (IsNumericText(snap.ValF) || IsNumericText(snap.ValL) || IsNumericText(snap.ValN))
                    {
                        issues.Add(new TargetPriceHealthIssue
                        {
                            Severity = "warning",
                            Category = "文本型数字",
                            SheetName = sheetName,
                            CellAddress = $"F{r}",
                            CabinetKey = cab.CabinetKey,
                            Description = $"可调行第 {r} 行（{itemName}）的数量(F)或系数(L/N)为文本格式数字，可能引发公式计算异常。"
                        });
                    }
                }
            }

            return hasCritical;
        }

        /// <summary>
        /// 标准化 Key（去除空白、全角/半角标点并转大写），仅用于检测疑似漏匹配告警
        /// </summary>
        public static string NormalizeKeyForFuzzyCheck(string? key)
        {
            if (string.IsNullOrWhiteSpace(key)) return string.Empty;
            return Regex.Replace(key.Trim(), @"[\s\-_—–/\\.,，。()（）\[\]【】]+", "").ToUpperInvariant();
        }

        /// <summary>
        /// 安全提取单元格数值（兼容 double/decimal/int/string）
        /// </summary>
        public static bool TryExtractNumeric(object? val, out double num)
        {
            num = 0.0;
            if (val == null || val == DBNull.Value) return false;
            if (val is double d) { if (double.IsNaN(d) || double.IsInfinity(d)) return false; num = d; return true; }
            if (val is float f) { if (float.IsNaN(f) || float.IsInfinity(f)) return false; num = f; return true; }
            if (val is decimal m) { num = (double)m; return true; }
            if (val is int i)
            {
                // Excel COM 错误码在 Value2 中通常表现为负整数（如 -2146826273 = #VALUE!）
                if (i <= -2146826200 && i >= -2146826300) return false;
                num = i;
                return true;
            }
            if (val is long l) { num = l; return true; }
            string s = Convert.ToString(val)?.Trim() ?? string.Empty;
            if (string.IsNullOrEmpty(s) || s.StartsWith("#")) return false;
            return double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out num);
        }

        /// <summary>
        /// 判断是否为 Excel COM 错误值（#VALUE! / #REF! / -21468262xx）
        /// </summary>
        private static bool IsExcelErrorValue(object? val)
        {
            if (val == null) return false;
            if (val is int i && i <= -2146826200 && i >= -2146826300) return true;
            string s = Convert.ToString(val)?.Trim() ?? string.Empty;
            return s.StartsWith("#");
        }

        /// <summary>
        /// 判断对象是否为文本格式存储的数字
        /// </summary>
        private static bool IsNumericText(object? val)
        {
            if (val is string s)
            {
                string t = s.Trim();
                return !string.IsNullOrEmpty(t) && double.TryParse(t, NumberStyles.Any, CultureInfo.InvariantCulture, out _);
            }
            return false;
        }

        private static string FormatObj(object? val)
        {
            if (val == null) return "(空)";
            if (val is int i && i <= -2146826200 && i >= -2146826300) return $"ExcelError({i})";
            return Convert.ToString(val) ?? "(空)";
        }

        private static double Clamp(double value, double min, double max)
        {
            if (value < min) return min;
            if (value > max) return max;
            return value;
        }
    }
}
