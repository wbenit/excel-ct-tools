using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using ExcelAddInDemo.Forms;
using ExcelAddInDemo.Models;
using ExcelAddInDemo.Services;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 业务服务分部类：按目标表调价（支持动态可调行规则、M 列优先覆写、前置体检、另存副本与调价核对报告）
    /// </summary>
    public static partial class ExcelServices
    {
        // 非模态窗口单例引用
        private static TargetPriceAdjustForm? _targetPriceAdjustFormInstance;

        // 本地持久化配置文件名
        private const string TargetPriceConfigFileName = "target_price_adjust_config.json";

        // 匹配箱柜 4 类定义名称的正则表达式（Tolsum/Subsum 置于 Sum 之前避免前缀误匹配）
        private static readonly Regex CabNameRegex = new Regex(
            @"^(?:.*!)?Cab.*?(Tolsum|Subsum|Det|Sum)[^\d]*(\d+)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // 解析 RefersTo 文本中的工作表名与行号（兼容带单引号表名与整行/单元格引用）
        private static readonly Regex RefersToRegex = new Regex(
            @"^=(?:'((?:[^']|'')+)'|([^!]+))!(?:\$?[A-Z]+\$?(\d+)|\$?(\d+):\$?(\d+))",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        /// <summary>
        /// 弹出“按目标表调价”WebView2 工作台窗口（非模态单例）
        /// </summary>
        public static void ShowTargetPriceAdjustDialog()
        {
            try
            {
                // 若窗体已打开则置前激活
                if (_targetPriceAdjustFormInstance != null && !_targetPriceAdjustFormInstance.IsDisposed)
                {
                    if (_targetPriceAdjustFormInstance.WindowState == FormWindowState.Minimized)
                    {
                        _targetPriceAdjustFormInstance.WindowState = FormWindowState.Normal;
                    }
                    _targetPriceAdjustFormInstance.BringToFront();
                    _targetPriceAdjustFormInstance.Activate();
                    return;
                }

                // 创建新窗体并绑定释放回调
                _targetPriceAdjustFormInstance = new TargetPriceAdjustForm();
                _targetPriceAdjustFormInstance.FormClosed += (s, e) => _targetPriceAdjustFormInstance = null;
                _targetPriceAdjustFormInstance.Show();
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[按目标表调价] 弹出窗口异常: {ex.Message}");
                MessageBox.Show($"打开按目标表调价窗口失败: {ex.Message}", "错误提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 读取本地持久化的“按目标表调价”规则与参数配置
        /// </summary>
        public static TargetPriceAdjustConfig LoadTargetPriceAdjustConfig()
        {
            try
            {
                string path = Path.Combine(Tool.GetAppDataDirectory(), TargetPriceConfigFileName);
                if (File.Exists(path))
                {
                    string json = File.ReadAllText(path);
                    var cfg = JsonSerializer.Deserialize<TargetPriceAdjustConfig>(json, new JsonSerializerOptions
                    {
                        PropertyNameCaseInsensitive = true
                    });
                    if (cfg != null)
                    {
                        // 防御性补全默认规则与合法边界
                        if (cfg.Rules == null || cfg.Rules.Count == 0)
                            cfg.Rules = TargetPriceAdjustConfig.CreateDefaultRules();
                        if (string.IsNullOrWhiteSpace(cfg.SourceKeyColumn)) cfg.SourceKeyColumn = "D";
                        if (string.IsNullOrWhiteSpace(cfg.SourceValueColumn)) cfg.SourceValueColumn = "H";
                        if (cfg.SourceStartRow < 1) cfg.SourceStartRow = 7;
                        if (cfg.Tolerance < 0) cfg.Tolerance = 100;
                        return cfg;
                    }
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[按目标表调价] 读取本地配置异常: {ex.Message}");
            }

            return new TargetPriceAdjustConfig();
        }

        /// <summary>
        /// 保存“按目标表调价”规则与参数配置到本地数据目录
        /// </summary>
        public static bool SaveTargetPriceAdjustConfig(TargetPriceAdjustConfig config)
        {
            try
            {
                if (config == null) return false;
                string dir = Tool.GetAppDataDirectory();
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                string path = Path.Combine(dir, TargetPriceConfigFileName);

                var options = new JsonSerializerOptions
                {
                    WriteIndented = true,
                    PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
                    Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
                };
                File.WriteAllText(path, JsonSerializer.Serialize(config, options));
                return true;
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[按目标表调价] 保存本地配置异常: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 重置“按目标表调价”配置为默认规则（人工费 1~2000、辅材 1~1000、箱体 1~3000）并持久化
        /// </summary>
        public static TargetPriceAdjustConfig ResetTargetPriceAdjustConfig()
        {
            var def = new TargetPriceAdjustConfig();
            SaveTargetPriceAdjustConfig(def);
            return def;
        }

        /// <summary>
        /// 获取当前工作簿的初始化数据（全部可见工作表、智能推荐来源/目标表及本地持久化规则）
        /// </summary>
        public static TargetPriceAdjustInitData GetTargetPriceAdjustInitData()
        {
            var data = new TargetPriceAdjustInitData
            {
                Config = LoadTargetPriceAdjustConfig()
            };

            try
            {
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null)
                {
                    data.Success = false;
                    data.Message = "未检测到运行中的 Excel 实例。";
                    return data;
                }

                dynamic? wb = app.ActiveWorkbook;
                if (wb == null)
                {
                    data.Success = false;
                    data.Message = "当前未打开任何 Excel 工作簿。";
                    return data;
                }

                data.WorkbookName = Convert.ToString(wb.Name) ?? string.Empty;
                try { data.ActiveSheetName = Convert.ToString(wb.ActiveSheet?.Name) ?? string.Empty; } catch { }

                // 枚举全部可见工作表
                var sheets = new List<string>();
                foreach (dynamic ws in wb.Worksheets)
                {
                    try
                    {
                        int vis = Convert.ToInt32(ws.Visible);
                        if (vis != -1) continue; // 仅包含 xlSheetVisible (-1)
                        string name = Convert.ToString(ws.Name) ?? string.Empty;
                        if (!string.IsNullOrEmpty(name)) sheets.Add(name);
                    }
                    catch { }
                }

                data.SheetNames = sheets;

                // 智能推荐来源表（优先“安装”或含“目标/安装”字样的表）
                data.SuggestedSourceSheet = sheets.FirstOrDefault(s => s.Equals("安装", StringComparison.OrdinalIgnoreCase))
                    ?? sheets.FirstOrDefault(s => s.Contains("安装") || s.Contains("目标"))
                    ?? sheets.FirstOrDefault() ?? string.Empty;

                // 智能推荐待调价表（优先“调价”，其次当前活动表，再次不同于来源表的首张表）
                data.SuggestedTargetSheet = sheets.FirstOrDefault(s => s.Equals("调价", StringComparison.OrdinalIgnoreCase))
                    ?? (!string.IsNullOrEmpty(data.ActiveSheetName) && !data.ActiveSheetName.Equals(data.SuggestedSourceSheet, StringComparison.OrdinalIgnoreCase)
                        ? data.ActiveSheetName
                        : sheets.FirstOrDefault(s => !s.Equals(data.SuggestedSourceSheet, StringComparison.OrdinalIgnoreCase)))
                    ?? data.ActiveSheetName;

                data.Success = true;
                data.Message = "初始化成功";
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[按目标表调价] GetInitData 异常: {ex.Message}");
                data.Success = false;
                data.Message = $"读取工作簿信息失败: {ex.Message}";
            }

            return data;
        }

        /// <summary>
        /// 预览测算：读取当前工作簿的来源字典与目标表箱柜结构，执行前置体检与比例分摊（零写入）
        /// </summary>
        public static TargetPriceAdjustResult PreviewTargetPriceAdjust(TargetPriceAdjustRequest request)
        {
            try
            {
                // 同步持久化用户最新列设置与规则
                PersistRequestAsConfig(request);

                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                dynamic? wb = app?.ActiveWorkbook;
                if (app == null || wb == null)
                {
                    return new TargetPriceAdjustResult { Success = false, Message = "当前未打开任何 Excel 工作簿。" };
                }

                return RunSolveOnWorkbook((object)wb, request, out _);
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[按目标表调价] Preview 异常: {ex.Message}");
                return new TargetPriceAdjustResult { Success = false, Message = $"预览测算失败: {ex.Message}" };
            }
        }

        /// <summary>
        /// 正式执行：另存为新副本（绝不修改原文件），在副本中批量写入 M/H 列，重算并生成《调价核对报告》
        /// </summary>
        public static TargetPriceAdjustResult ExecuteTargetPriceAdjust(TargetPriceAdjustRequest request)
        {
            try
            {
                PersistRequestAsConfig(request);

                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                dynamic? activeWb = app?.ActiveWorkbook;
                if (app == null || activeWb == null)
                {
                    return new TargetPriceAdjustResult { Success = false, Message = "当前未打开任何 Excel 工作簿。" };
                }

                // 1. 在原工作簿上完成最新一次只读测算与体检
                var solveResult = RunSolveOnWorkbook((object)activeWb, request, out var sourceDict);
                if (!solveResult.Success) return solveResult;

                // 若存在体检告警且用户尚未二次确认忽略，则先提醒修改
                if (solveResult.HealthIssues.Count > 0 && !request.IgnoreWarnings)
                {
                    solveResult.Success = false;
                    solveResult.Executed = false;
                    solveResult.Message = $"检测到 {solveResult.HealthIssues.Count} 项前置体检问题，请先检查修复后再执行，或确认忽略告警继续生成副本。";
                    return solveResult;
                }

                // 2. 构造副本保存路径（同目录 + _已调价_时间戳，未保存过的新簿落到桌面）
                string origFullName = string.Empty;
                string origName = "未命名工作簿.xlsx";
                try { origFullName = Convert.ToString(activeWb.FullName) ?? string.Empty; } catch { }
                try { origName = Convert.ToString(activeWb.Name) ?? origName; } catch { }

                string dir = (!string.IsNullOrWhiteSpace(origFullName) && Path.IsPathRooted(origFullName))
                    ? (Path.GetDirectoryName(origFullName) ?? Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory))
                    : Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
                string baseName = Path.GetFileNameWithoutExtension(origName);
                string ext = Path.GetExtension(origName);
                if (string.IsNullOrWhiteSpace(ext)) ext = ".xlsx";

                string copyPath = Path.Combine(dir, $"{baseName}_已调价_{DateTime.Now:yyyyMMdd_HHmmss}{ext}");

                // 3. 使用 SaveCopyAs 无损另存副本（原工作簿保持未修改状态）
                activeWb.SaveCopyAs(copyPath);

                // 4. 在批量性能作用域内打开副本、执行批量回写、全量重算与生成《调价核对报告》
                dynamic? copyWb = null;
                dynamic? reportSheet = null;
                using (new ExcelBatchScope((object)app, disableAlerts: true, manualCalculation: true, calculateOnExit: false))
                {
                    copyWb = app.Workbooks.Open(copyPath);
                    dynamic copyTargetSheet = copyWb.Worksheets[request.TargetSheetName];

                    // 批量写入所有计划变更单元格（M 列 = 13，H 列 = 8） --硬编码: M列=13, H列=8--
                    int writtenCells = 0;
                    foreach (var cab in solveResult.Cabinets)
                    {
                        foreach (var w in cab.Writes)
                        {
                            int colIdx = w.WriteColumn.Equals("M", StringComparison.OrdinalIgnoreCase) ? 13 : 8;
                            copyTargetSheet.Cells[w.Row, colIdx].Value2 = w.NewValue;
                            writtenCells++;
                        }
                    }

                    // 恢复自动重算并强制触发公式重算，校验实际落盘结果
                    try { app.Calculation = -4105; /* xlCalculationAutomatic */ } catch { }
                    try { copyTargetSheet.Calculate(); } catch { }
                    try { app.Calculate(); } catch { }

                    // 一次性回读重算后的总计行 G 列真实单价
                    int maxTolRow = solveResult.Cabinets.Count > 0 ? solveResult.Cabinets.Max(c => c.TolsumRow) : 2;
                    maxTolRow = Math.Max(maxTolRow, 2);
                    object[,] recalcG = (object[,])copyTargetSheet.Range[$"G1:G{maxTolRow}"].Value2;

                    int actualOk = 0;
                    int actualGap = 0;
                    foreach (var cab in solveResult.Cabinets)
                    {
                        if (cab.TolsumRow >= 1 && cab.TolsumRow <= recalcG.GetLength(0) &&
                            TargetPriceAdjustSolver.TryExtractNumeric(recalcG[cab.TolsumRow, 1], out double actVal))
                        {
                            cab.ActualTolsum = Math.Round(actVal, 2);
                            if (cab.HasTarget && cab.TargetPrice.HasValue)
                            {
                                double diff = Math.Round(actVal - cab.TargetPrice.Value, 2);
                                cab.PredictedDiff = diff;
                                if (cab.Status != "已在容差内" && cab.Status != "无匹配可调项" && cab.Status != "公式异常跳过")
                                {
                                    if (Math.Abs(diff) <= request.Tolerance)
                                    {
                                        cab.Status = "已达标";
                                        actualOk++;
                                    }
                                    else if (diff < -request.Tolerance)
                                    {
                                        cab.Status = "达上限仍有差额";
                                        actualGap++;
                                    }
                                    else
                                    {
                                        cab.Status = "达下限仍有差额";
                                        actualGap++;
                                    }
                                }
                                else if (cab.Status == "无匹配可调项")
                                {
                                    actualGap++;
                                }
                            }
                        }
                    }

                    solveResult.AdjustedOkCount = actualOk;
                    solveResult.GapCount = actualGap;

                    // 生成或刷新《调价核对报告》工作表
                    reportSheet = BuildTargetPriceReportSheet(copyWb, request, solveResult, sourceDict);

                    // 保存副本工作簿
                    copyWb.Save();
                }

                // 退出批量作用域后激活《调价核对报告》方便用户即时核查
                try { copyWb?.Activate(); } catch { }
                try { reportSheet?.Activate(); } catch { }

                solveResult.Success = true;
                solveResult.Executed = true;
                solveResult.SavedCopyPath = copyPath;
                solveResult.Message = $"已另存副本并完成调价：{Path.GetFileName(copyPath)}（已达标 {solveResult.AdjustedOkCount} 台，已在容差内 {solveResult.WithinToleranceCount} 台，差额/未达标 {solveResult.GapCount} 台）。";
                return solveResult;
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[按目标表调价] Execute 异常: {ex.Message}");
                return new TargetPriceAdjustResult { Success = false, Message = $"执行另存副本调价失败: {ex.Message}" };
            }
        }

        /// <summary>
        /// 在当前活动工作簿中定位并选中指定工作表和单元格（供体检告警/预览列表双击跳转）
        /// </summary>
        public static bool LocateTargetPriceCell(string sheetName, string cellAddress)
        {
            try
            {
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                dynamic? wb = app?.ActiveWorkbook;
                if (app == null || wb == null || string.IsNullOrWhiteSpace(sheetName) || string.IsNullOrWhiteSpace(cellAddress))
                    return false;

                dynamic ws = wb.Worksheets[sheetName];
                ws.Activate();
                dynamic cell = ws.Range[cellAddress];
                cell.Select();
                try { app.ActiveWindow.ScrollRow = Math.Max(1, Convert.ToInt32(cell.Row) - 5); } catch { }
                return true;
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[按目标表调价] 定位单元格 {sheetName}!{cellAddress} 异常: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 在指定工作簿上读取来源字典与目标表矩阵并调用纯内存求解器
        /// </summary>
        private static TargetPriceAdjustResult RunSolveOnWorkbook(
            object wbObj,
            TargetPriceAdjustRequest request,
            out Dictionary<string, double> sourceDict)
        {
            dynamic wb = wbObj;
            sourceDict = new Dictionary<string, double>(StringComparer.Ordinal);

            if (string.IsNullOrWhiteSpace(request.SourceSheetName) || string.IsNullOrWhiteSpace(request.TargetSheetName))
            {
                return new TargetPriceAdjustResult { Success = false, Message = "请先选择来源目标表和待调价明细表。" };
            }

            if (request.SourceSheetName.Equals(request.TargetSheetName, StringComparison.OrdinalIgnoreCase))
            {
                return new TargetPriceAdjustResult { Success = false, Message = "来源目标表与待调价明细表不能为同一张工作表。" };
            }

            dynamic? srcSheet = null;
            dynamic? tgtSheet = null;
            try { srcSheet = wb.Worksheets[request.SourceSheetName]; } catch { }
            try { tgtSheet = wb.Worksheets[request.TargetSheetName]; } catch { }

            if (srcSheet == null) return new TargetPriceAdjustResult { Success = false, Message = $"未找到来源表：{request.SourceSheetName}" };
            if (tgtSheet == null) return new TargetPriceAdjustResult { Success = false, Message = $"未找到待调价表：{request.TargetSheetName}" };

            int keyCol = TargetPriceColLetterToIndex(request.SourceKeyColumn);
            int valCol = TargetPriceColLetterToIndex(request.SourceValueColumn);
            if (keyCol <= 0 || valCol <= 0)
            {
                return new TargetPriceAdjustResult { Success = false, Message = "来源表 Key 列或目标单价列字母无效（请输入如 D、H）。" };
            }

            // 1. 一次性批量读取来源表字典（重复 Key 后行覆盖前行）
            int srcDupCount = ReadSourceDictionary((object)srcSheet, keyCol, valCol, Math.Max(1, request.SourceStartRow), sourceDict);
            if (sourceDict.Count == 0)
            {
                return new TargetPriceAdjustResult
                {
                    Success = false,
                    Message = $"来源表 [{request.SourceSheetName}] 第 {request.SourceStartRow} 行起未读取到任何有效的 Key({request.SourceKeyColumn})→单价({request.SourceValueColumn}) 记录。"
                };
            }

            // 2. 扫描目标表全部箱柜定义名称锚点（含重复指向同一 Det.row 的锚点检测）
            var rawAnchors = ScanSheetCabinetAnchors((object)wb, (object)tgtSheet, request.TargetSheetName);
            if (rawAnchors.Count == 0)
            {
                return new TargetPriceAdjustResult
                {
                    Success = false,
                    Message = $"待调价表 [{request.TargetSheetName}] 中未检测到标准的箱柜定义名称（Cab*Det* / Cab*Subsum* / Cab*Tolsum*）。"
                };
            }

            // 3. 单次 COM 批量读取目标表 A1:N{maxRow} 值矩阵与公式矩阵
            int maxRow = Math.Max(2, rawAnchors.Max(a => Math.Max(a.TolsumRow, Math.Max(a.SubsumRow, a.DetRow))) + 5);
            dynamic tgtRange = tgtSheet.Range[$"A1:N{maxRow}"];
            object[,] valMatrix = (object[,])tgtRange.Value2;
            object[,] formulaMatrix = (object[,])tgtRange.Formula;

            // 4. 切片组装内存箱柜快照
            var snapshots = new List<TargetPriceAdjustSolver.CabinetSnapshot>(rawAnchors.Count);
            int arrRows = valMatrix.GetLength(0);

            foreach (var anchor in rawAnchors)
            {
                string cabKey = anchor.DetRow >= 1 && anchor.DetRow <= arrRows
                    ? (Convert.ToString(valMatrix[anchor.DetRow, 2]) ?? string.Empty).Trim()
                    : string.Empty;

                var snap = new TargetPriceAdjustSolver.CabinetSnapshot
                {
                    CabinetId = anchor.PrimaryId,
                    CabinetKey = cabKey,
                    SumRow = anchor.SumRow,
                    DetRow = anchor.DetRow,
                    SubsumRow = anchor.SubsumRow,
                    TolsumRow = anchor.TolsumRow,
                    SumValG = (anchor.SumRow >= 1 && anchor.SumRow <= arrRows) ? valMatrix[anchor.SumRow, 7] : null,
                    SumFormulaG = (anchor.SumRow >= 1 && anchor.SumRow <= arrRows) ? (Convert.ToString(formulaMatrix[anchor.SumRow, 7]) ?? string.Empty) : string.Empty,
                    DuplicateNameIds = anchor.AllIds
                };

                int rStart = Math.Max(1, anchor.DetRow);
                int rEnd = Math.Min(arrRows, anchor.TolsumRow);
                for (int r = rStart; r <= rEnd; r++)
                {
                    // 列映射：B=2, F=6, G=7, H=8, L=12, M=13, N=14 --硬编码: 标准报价表固定列索引--
                    snap.Rows[r] = new TargetPriceAdjustSolver.RowSnapshot
                    {
                        Row = r,
                        NameB = (Convert.ToString(valMatrix[r, 2]) ?? string.Empty).Trim(),
                        ValF = valMatrix[r, 6],
                        ValG = valMatrix[r, 7],
                        ValH = valMatrix[r, 8],
                        ValL = valMatrix[r, 12],
                        ValM = valMatrix[r, 13],
                        ValN = valMatrix[r, 14],
                        FormulaG = Convert.ToString(formulaMatrix[r, 7]) ?? string.Empty,
                        FormulaH = Convert.ToString(formulaMatrix[r, 8]) ?? string.Empty,
                        FormulaM = Convert.ToString(formulaMatrix[r, 13]) ?? string.Empty
                    };
                }

                snapshots.Add(snap);
            }

            // 5. 调用纯内存求解器执行体检与比例分摊
            return TargetPriceAdjustSolver.Solve(
                request.TargetSheetName,
                snapshots,
                sourceDict,
                srcDupCount,
                request.Rules,
                Math.Max(0, request.Tolerance));
        }

        /// <summary>
        /// 批量读取来源表字典（重复 Key 以后行覆盖前行）
        /// </summary>
        private static int ReadSourceDictionary(
            object srcSheetObj,
            int keyCol,
            int valCol,
            int startRow,
            Dictionary<string, double> dict)
        {
            dynamic srcSheet = srcSheetObj;
            int maxRow = startRow + 1;
            try
            {
                dynamic used = srcSheet.UsedRange;
                if (used != null)
                {
                    maxRow = Math.Max(maxRow, Convert.ToInt32(used.Row) + Convert.ToInt32(used.Rows.Count) + 2);
                }
            }
            catch { }

            int maxCol = Math.Max(keyCol, valCol);
            string endColLetter = TargetPriceIndexToColLetter(maxCol);
            object[,] mat = (object[,])srcSheet.Range[$"A1:{endColLetter}{maxRow}"].Value2;
            int rows = mat.GetLength(0);
            int dupCount = 0;

            for (int r = startRow; r <= rows; r++)
            {
                string key = (Convert.ToString(mat[r, keyCol]) ?? string.Empty).Trim();
                if (string.IsNullOrEmpty(key)) continue;

                if (TargetPriceAdjustSolver.TryExtractNumeric(mat[r, valCol], out double price))
                {
                    if (dict.ContainsKey(key)) dupCount++;
                    dict[key] = price;
                }
            }

            return dupCount;
        }

        /// <summary>
        /// 内部箱柜锚点聚合结构
        /// </summary>
        private sealed class RawCabinetAnchor
        {
            public string PrimaryId = string.Empty;
            public int SumRow;
            public int DetRow;
            public int SubsumRow;
            public int TolsumRow;
            public List<string> AllIds = new List<string>();
        }

        /// <summary>
        /// 快速扫描工作簿与工作表级定义名称，提取属于目标表的箱柜锚点并按 DetRow 去重检测重复定义名称
        /// </summary>
        private static List<RawCabinetAnchor> ScanSheetCabinetAnchors(object wbObj, object targetSheetObj, string targetSheetName)
        {
            dynamic wb = wbObj;
            dynamic targetSheet = targetSheetObj;
            var byId = new Dictionary<string, (int Sum, int Det, int Subsum, int Tolsum)>(StringComparer.OrdinalIgnoreCase);

            void CollectFromNames(dynamic? namesCollection)
            {
                if (namesCollection == null) return;
                int count = 0;
                try { count = Convert.ToInt32(namesCollection.Count); } catch { return; }

                for (int i = 1; i <= count; i++)
                {
                    try
                    {
                        dynamic nm = namesCollection.Item(i);
                        string nameStr = Convert.ToString(nm.Name) ?? string.Empty;
                        var m = CabNameRegex.Match(nameStr);
                        if (!m.Success) continue;

                        string role = m.Groups[1].Value;
                        string id = m.Groups[2].Value;
                        string refersTo = Convert.ToString(nm.RefersTo) ?? string.Empty;
                        if (string.IsNullOrEmpty(refersTo) || refersTo.IndexOf("#REF!", StringComparison.OrdinalIgnoreCase) >= 0)
                            continue;

                        // 优先通过正则 0-COM 解析表名与行号
                        int rowNum = 0;
                        var rm = RefersToRegex.Match(refersTo);
                        if (rm.Success)
                        {
                            string refSheet = rm.Groups[1].Success
                                ? rm.Groups[1].Value.Replace("''", "'")
                                : rm.Groups[2].Value;
                            if (!refSheet.Equals(targetSheetName, StringComparison.OrdinalIgnoreCase))
                                continue;

                            string rowStr = rm.Groups[3].Success ? rm.Groups[3].Value : rm.Groups[4].Value;
                            int.TryParse(rowStr, out rowNum);
                        }
                        else
                        {
                            // 正则未命中时回退至 RefersToRange
                            try
                            {
                                dynamic rng = nm.RefersToRange;
                                string refSheet = Convert.ToString(rng.Worksheet.Name) ?? string.Empty;
                                if (!refSheet.Equals(targetSheetName, StringComparison.OrdinalIgnoreCase)) continue;
                                rowNum = Convert.ToInt32(rng.Row);
                            }
                            catch { continue; }
                        }

                        if (rowNum <= 0) continue;

                        byId.TryGetValue(id, out var cur);
                        if (role.Equals("Sum", StringComparison.OrdinalIgnoreCase)) cur.Sum = rowNum;
                        else if (role.Equals("Det", StringComparison.OrdinalIgnoreCase)) cur.Det = rowNum;
                        else if (role.Equals("Subsum", StringComparison.OrdinalIgnoreCase)) cur.Subsum = rowNum;
                        else if (role.Equals("Tolsum", StringComparison.OrdinalIgnoreCase)) cur.Tolsum = rowNum;
                        byId[id] = cur;
                    }
                    catch { }
                }
            }

            // 分别扫描工作簿级与工作表级定义名称
            CollectFromNames(wb.Names);
            CollectFromNames(targetSheet.Names);

            // 按 DetRow 去重归并（保留所有指向同一 DetRow 的定义名称 ID 供体检告警）
            var byDetRow = new Dictionary<int, RawCabinetAnchor>();
            foreach (var kvp in byId.OrderBy(k => int.TryParse(k.Key, out int n) ? n : int.MaxValue))
            {
                var v = kvp.Value;
                if (v.Det <= 0 || v.Subsum <= 0 || v.Tolsum <= 0) continue;

                if (!byDetRow.TryGetValue(v.Det, out var existing))
                {
                    existing = new RawCabinetAnchor
                    {
                        PrimaryId = kvp.Key,
                        SumRow = v.Sum,
                        DetRow = v.Det,
                        SubsumRow = v.Subsum,
                        TolsumRow = v.Tolsum
                    };
                    existing.AllIds.Add($"Cab_Det_{kvp.Key}");
                    byDetRow[v.Det] = existing;
                }
                else
                {
                    existing.AllIds.Add($"Cab_Det_{kvp.Key}");
                }
            }

            return byDetRow.Values.OrderBy(a => a.DetRow).ToList();
        }

        /// <summary>
        /// 在副本工作簿中创建或重建《调价核对报告》工作表（含动态公式联动、KPI 汇总与异常清单）
        /// </summary>
        private static dynamic BuildTargetPriceReportSheet(
            dynamic copyWb,
            TargetPriceAdjustRequest request,
            TargetPriceAdjustResult result,
            Dictionary<string, double> sourceDict)
        {
            const string reportName = "调价核对报告";

            // 若已存在旧报告表则先删除重建
            try
            {
                dynamic oldSheet = copyWb.Worksheets[reportName];
                oldSheet.Delete();
            }
            catch { }

            dynamic ws = copyWb.Worksheets.Add(After: copyWb.Worksheets[copyWb.Worksheets.Count]);
            ws.Name = reportName;

            // 标题区
            ws.Range["A1"].Value2 = $"按目标表调价核对报告（来源表：{request.SourceSheetName} → 目标表：{request.TargetSheetName}）";
            ws.Range["A1:L1"].Merge();
            ws.Range["A1"].Font.Name = "微软雅黑";
            ws.Range["A1"].Font.Size = 14;
            ws.Range["A1"].Font.Bold = true;
            ws.Range["A1"].Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White);
            ws.Range["A1:L1"].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(0, 121, 107));
            ws.Rows[1].RowHeight = 30;
            ws.Range["A1"].VerticalAlignment = -4108; // xlCenter

            // KPI 概览行（第 2-3 行）
            ws.Range["A2"].Value2 = "生成时间";
            ws.Range["B2"].Value2 = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            ws.Range["C2"].Value2 = "允许容差(元)";
            ws.Range["D2"].Value2 = request.Tolerance;
            ws.Range["E2"].Value2 = "总箱柜数";
            ws.Range["F2"].Value2 = result.TotalCabinets;
            ws.Range["G2"].Value2 = "命中目标表";
            ws.Range["H2"].Value2 = result.MatchedCabinets;
            ws.Range["I2"].Value2 = "已达标/容差内";
            ws.Range["J2"].Value2 = result.AdjustedOkCount + result.WithinToleranceCount;
            ws.Range["K2"].Value2 = "达极限/差额";
            ws.Range["L2"].Value2 = result.GapCount;
            ws.Range["A2:L2"].Font.Name = "微软雅黑";
            ws.Range["A2:L2"].Font.Size = 10;
            ws.Range["A2:L2"].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(224, 242, 241));
            ws.Rows[2].RowHeight = 22;

            // 明细表头（第 4 行）
            string[] headers =
            {
                "序号", "箱柜编号(Det B列)", "Det行", "Tolsum行", "调价前单价",
                "目标单价", "调价后单价(联动)", "差额(实-目)", "状态", "写入列", "计费乘数", "调整明细"
            };
            object[,] headerRow = new object[1, headers.Length];
            for (int c = 0; c < headers.Length; c++) headerRow[0, c] = headers[c];
            ws.Range["A4:L4"].Value2 = headerRow;
            ws.Range["A4:L4"].Font.Name = "微软雅黑";
            ws.Range["A4:L4"].Font.Bold = true;
            ws.Range["A4:L4"].Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White);
            ws.Range["A4:L4"].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(0, 150, 136));
            ws.Rows[4].RowHeight = 24;

            // 批量写入箱柜明细数据（含实时链接目标表 Tolsum H 列的公式）
            string escapedTarget = request.TargetSheetName.Replace("'", "''");
            int startRow = 5;
            int rowCount = result.Cabinets.Count;

            if (rowCount > 0)
            {
                object[,] dataMat = new object[rowCount, headers.Length];
                for (int i = 0; i < rowCount; i++)
                {
                    var cab = result.Cabinets[i];
                    int r = startRow + i;
                    dataMat[i, 0] = i + 1;
                    dataMat[i, 1] = cab.CabinetKey;
                    dataMat[i, 2] = cab.DetRow;
                    dataMat[i, 3] = cab.TolsumRow;
                    dataMat[i, 4] = cab.OriginalTolsum;
                    dataMat[i, 5] = cab.TargetPrice.HasValue ? (object)cab.TargetPrice.Value : "";
                    dataMat[i, 6] = $"='{escapedTarget}'!G{cab.TolsumRow}";
                    dataMat[i, 7] = cab.TargetPrice.HasValue ? (object)$"=ROUND(G{r}-F{r},2)" : "";
                    dataMat[i, 8] = cab.Status;
                    dataMat[i, 9] = cab.WriteColumnsSummary;
                    dataMat[i, 10] = cab.FeeMultiplier;
                    dataMat[i, 11] = cab.AdjustmentSummary;
                }

                dynamic dataRange = ws.Range[$"A{startRow}:L{startRow + rowCount - 1}"];
                dataRange.Formula = dataMat;
                dataRange.Font.Name = "微软雅黑";
                dataRange.Font.Size = 10;
                ws.Range[$"E{startRow}:H{startRow + rowCount - 1}"].NumberFormat = "#,##0.00";
                ws.Range[$"K{startRow}:K{startRow + rowCount - 1}"].NumberFormat = "0.0000";

                // 异常/差额行浅红/浅黄底色高亮
                for (int i = 0; i < rowCount; i++)
                {
                    string st = result.Cabinets[i].Status;
                    int r = startRow + i;
                    if (st.Contains("差额") || st.Contains("异常") || st.Contains("无匹配可调项"))
                    {
                        ws.Range[$"A{r}:L{r}"].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(255, 235, 238));
                    }
                    else if (st == "目标表无匹配")
                    {
                        ws.Range[$"A{r}:L{r}"].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(255, 248, 225));
                    }
                }
            }

            int nextRow = startRow + rowCount + 2;

            // 附表 1：来源表未使用 Key 列表
            if (result.UnusedSourceKeys.Count > 0)
            {
                ws.Range[$"A{nextRow}"].Value2 = $"来源表 [{request.SourceSheetName}] 未被使用的 Key（共 {result.UnusedSourceKeys.Count} 项）";
                ws.Range[$"A{nextRow}:D{nextRow}"].Merge();
                ws.Range[$"A{nextRow}"].Font.Bold = true;
                ws.Range[$"A{nextRow}:D{nextRow}"].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(255, 243, 224));
                nextRow++;

                object[,] unusedMat = new object[result.UnusedSourceKeys.Count, 3];
                for (int i = 0; i < result.UnusedSourceKeys.Count; i++)
                {
                    string k = result.UnusedSourceKeys[i];
                    unusedMat[i, 0] = i + 1;
                    unusedMat[i, 1] = k;
                    unusedMat[i, 2] = sourceDict.TryGetValue(k, out double v) ? v : 0;
                }
                ws.Range[$"A{nextRow}:C{nextRow + result.UnusedSourceKeys.Count - 1}"].Value2 = unusedMat;
                nextRow += result.UnusedSourceKeys.Count + 2;
            }

            // 附表 2：前置体检告警清单
            if (result.HealthIssues.Count > 0)
            {
                ws.Range[$"A{nextRow}"].Value2 = $"前置体检告警清单（共 {result.HealthIssues.Count} 项）";
                ws.Range[$"A{nextRow}:L{nextRow}"].Merge();
                ws.Range[$"A{nextRow}"].Font.Bold = true;
                ws.Range[$"A{nextRow}:L{nextRow}"].Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(255, 235, 238));
                nextRow++;

                object[,] issueMat = new object[result.HealthIssues.Count, 5];
                for (int i = 0; i < result.HealthIssues.Count; i++)
                {
                    var iss = result.HealthIssues[i];
                    issueMat[i, 0] = iss.Severity.Equals("error", StringComparison.OrdinalIgnoreCase) ? "严重" : "提醒";
                    issueMat[i, 1] = iss.Category;
                    issueMat[i, 2] = $"{iss.SheetName}!{iss.CellAddress}";
                    issueMat[i, 3] = iss.CabinetKey;
                    issueMat[i, 4] = iss.Description;
                }
                ws.Range[$"A{nextRow}:E{nextRow + result.HealthIssues.Count - 1}"].Value2 = issueMat;
            }

            // 列宽自适应并限制最大宽度
            try
            {
                ws.Columns["A:L"].AutoFit();
                ws.Columns["L"].ColumnWidth = 46;
            }
            catch { }

            return ws;
        }

        /// <summary>
        /// 将前端请求参数同步写入本地配置文件
        /// </summary>
        private static void PersistRequestAsConfig(TargetPriceAdjustRequest request)
        {
            if (request == null) return;
            var cfg = new TargetPriceAdjustConfig
            {
                SourceKeyColumn = string.IsNullOrWhiteSpace(request.SourceKeyColumn) ? "D" : request.SourceKeyColumn.Trim().ToUpperInvariant(),
                SourceValueColumn = string.IsNullOrWhiteSpace(request.SourceValueColumn) ? "H" : request.SourceValueColumn.Trim().ToUpperInvariant(),
                SourceStartRow = Math.Max(1, request.SourceStartRow),
                Tolerance = Math.Max(0, request.Tolerance),
                Rules = (request.Rules != null && request.Rules.Count > 0)
                    ? request.Rules
                    : TargetPriceAdjustConfig.CreateDefaultRules()
            };
            SaveTargetPriceAdjustConfig(cfg);
        }

        /// <summary>
        /// Excel 列字母转 1 基索引（如 A=1, D=4, H=8, AA=27）
        /// </summary>
        private static int TargetPriceColLetterToIndex(string? colLetter)
        {
            if (string.IsNullOrWhiteSpace(colLetter)) return 0;
            string s = colLetter.Trim().ToUpperInvariant();
            int sum = 0;
            foreach (char ch in s)
            {
                if (ch < 'A' || ch > 'Z') return 0;
                sum = sum * 26 + (ch - 'A' + 1);
            }
            return sum;
        }

        /// <summary>
        /// 1 基列索引转 Excel 列字母
        /// </summary>
        private static string TargetPriceIndexToColLetter(int colIndex)
        {
            string res = string.Empty;
            int n = colIndex;
            while (n > 0)
            {
                int rem = (n - 1) % 26;
                res = (char)('A' + rem) + res;
                n = (n - 1) / 26;
            }
            return string.IsNullOrEmpty(res) ? "A" : res;
        }
    }
}
