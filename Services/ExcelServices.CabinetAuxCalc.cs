using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.RegularExpressions;
using ExcelAddInDemo.Models;
using ExcelAddInDemo.Services;
using Microsoft.Office.Interop.Excel;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 核心业务服务分部类：智能辅材、壳体、人工与铜排计算引擎
    /// </summary>
    public static partial class ExcelServices
    {
        // 规则配置文件默认存储路径
        private static readonly string RulesConfigFilePath = Path.Combine(Tool.GetAppDataDirectory(), "quotation_rules.json");

        // 缓存的计算定额规则实例
        private static QuotationRules? _cachedRules;

        // 缓存 DWG 图纸物理路径是否存在内存字典，避免在百度网盘等同步目录反复触发高延迟磁盘 I/O 阻塞
        private static readonly System.Collections.Concurrent.ConcurrentDictionary<string, bool> _existingDwgFileCache =
            new System.Collections.Concurrent.ConcurrentDictionary<string, bool>(StringComparer.OrdinalIgnoreCase);

        // JSON 序列化选项 (支持中文美化缩进)
        private static readonly JsonSerializerOptions RuleJsonOptions = new JsonSerializerOptions
        {
            WriteIndented = true,
            Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
            PropertyNameCaseInsensitive = true
        };

        /// <summary>
        /// 加载计算定额与规则配置 (优先从磁盘 JSON 读取，不存在则创建默认配置)
        /// </summary>
        /// <returns>QuotationRules 配置实例</returns>
        public static QuotationRules LoadQuotationRules()
        {
            // 判断内存缓存是否已存在
            if (_cachedRules != null)
            {
                // 直接返回已缓存的规则实例
                return _cachedRules;
            }

            try
            {
                // 判断磁盘上是否存在配置文件
                if (File.Exists(RulesConfigFilePath))
                {
                    // 读取磁盘文件中的 JSON 文本
                    string json = File.ReadAllText(RulesConfigFilePath);
                    // 反序列化为强类型配置对象
                    var rules = JsonSerializer.Deserialize<QuotationRules>(json, RuleJsonOptions);
                    // 校验解析结果
                    if (rules != null)
                    {
                        // 缓存并返回规则对象
                        _cachedRules = rules;
                        return _cachedRules;
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录配置文件读取异常信息
                System.Diagnostics.Debug.WriteLine($"读取规则配置发生异常: {ex.Message}");
            }

            // 若读取失败或文件不存在，生成并持久化默认规则配置
            _cachedRules = new QuotationRules();
            // 保存默认规则至磁盘
            SaveQuotationRules(_cachedRules);
            // 返回默认规则对象
            return _cachedRules;
        }

        /// <summary>
        /// 保存并持久化计算定额规则配置至磁盘
        /// </summary>
        /// <param name="rules">待保存的规则模型</param>
        /// <param name="notifyQuickPanel">是否通知已打开的 360×700 当前箱柜小窗同步刷新</param>
        public static void SaveQuotationRules(QuotationRules rules, bool notifyQuickPanel = true)
        {
            // 校验输入对象有效性
            if (rules == null) return;
            try
            {
                // 将配置对象序列化为格式化 JSON 字符串
                string json = JsonSerializer.Serialize(rules, RuleJsonOptions);
                // 确保 AppData 所在目录存在
                string dir = Path.GetDirectoryName(RulesConfigFilePath) ?? Tool.GetAppDataDirectory();
                if (!Directory.Exists(dir))
                {
                    // 创建目录
                    Directory.CreateDirectory(dir);
                }
                // 写入磁盘文件
                File.WriteAllText(RulesConfigFilePath, json);
                // 同步更新内存缓存
                _cachedRules = rules;
                // 若需要热同步且 360×700 伴随小窗已打开，通知其同步最新规则并重算
                if (notifyQuickPanel)
                {
                    NotifyCabinetAuxRulesChanged();
                }
            }
            catch (Exception ex)
            {
                // 记录保存异常信息
                System.Diagnostics.Debug.WriteLine($"保存规则配置发生异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 从规格型号文本中解析长宽高尺寸 (支持 1000*2200*1000, XM-800*600*200, 1000*2200, 1000×2200 等)
        /// </summary>
        /// <param name="modelOrSize">规格描述字符串</param>
        /// <param name="width">提取出的宽度(mm)</param>
        /// <param name="height">提取出的高度/长度(mm)</param>
        /// <param name="depth">提取出的深度(mm，若无则为0)</param>
        /// <returns>是否成功提取有效外形尺寸</returns>
        public static bool TryParseShellDimensions(string? modelOrSize, out int width, out int height, out int depth)
        {
            // 初始化输出参数
            width = 0;
            height = 0;
            depth = 0;
            // 空字符串直接返回失败
            if (string.IsNullOrWhiteSpace(modelOrSize)) return false;

            // 正则匹配连续 2 个或 3 个以乘号(*, x, X, ×)分隔的数字 (2~4位纯数字)
            var match = System.Text.RegularExpressions.Regex.Match(
                modelOrSize,
                @"(?<!\d)(\d{2,4})\s*[*×xX]\s*(\d{2,4})(?:\s*[*×xX]\s*(\d{2,4}))?(?!\d)"
            );

            // 若未匹配到有效数字结构直接返回
            if (!match.Success) return false;

            // 提取前两项为宽高 (长与宽)
            int.TryParse(match.Groups[1].Value, out width);
            int.TryParse(match.Groups[2].Value, out height);

            // 若存在第三组则提取为深度
            if (match.Groups[3].Success && !string.IsNullOrWhiteSpace(match.Groups[3].Value))
            {
                int.TryParse(match.Groups[3].Value, out depth);
            }

            // 必须满足长宽均大于等于 50mm 才视作有效外形尺寸 --硬编码: 最小有效箱体尺寸门限--
            return width >= 50 && height >= 50;
        }

        /// <summary>
        /// 判定并解析箱体型号是否为纯数字模数 (如 15, 20 或 15位)
        /// </summary>
        /// <param name="modelOrSize">规格描述字符串</param>
        /// <param name="digits">解析出的位数数字</param>
        /// <returns>是否为有效纯数字模数</returns>
        public static bool TryParsePz30Digit(string? modelOrSize, out int digits)
        {
            // 初始化输出位数变量
            digits = 0;
            // 空字符串直接返回失败
            if (string.IsNullOrWhiteSpace(modelOrSize)) return false;
            // 去除首尾空白字符
            string trimmed = modelOrSize.Trim();
            // 直接尝试解析纯正整数 (如 15, 20)
            if (int.TryParse(trimmed, out digits) && digits > 0) return true;
            // 兼容末尾带“位”字样 (如 15位)
            if (trimmed.EndsWith("位") && int.TryParse(trimmed.Substring(0, trimmed.Length - 1).Trim(), out digits) && digits > 0) return true;
            // 非纯数字模数返回失败
            return false;
        }

        /// <summary>
        /// 解析既有壳体行 C 列型号文本（支持 PZ30 纯数字模数与标准三维外形尺寸），并写入扫描结果
        /// </summary>
        /// <param name="scanData">箱柜扫描实体</param>
        /// <param name="cModel">壳体行 C 列原始文本</param>
        /// <param name="physicalRow">壳体行所在真实物理行号</param>
        /// <param name="isInFeeArea">是否位于计费区域</param>
        private static void TryApplyExistingShellModel(CabinetScanData scanData, string cModel, int physicalRow, bool isInFeeArea)
        {
            // 记录壳体所在物理行号与所在区域标记
            scanData.ExistingShellRow = physicalRow;
            scanData.IsShellInFeeArea = isInFeeArea;

            // 若 C 列为空则仅记录行定位，不锁定既有尺寸
            if (string.IsNullOrWhiteSpace(cModel)) return;

            // 优先检测箱体型号是否被改为纯数字模数 (如 15, 20，触发 PZ30 模数箱计费)
            if (TryParsePz30Digit(cModel, out int pzDigits))
            {
                // 标记为 PZ30 纯数字箱体模型并记录位数与原始文本
                scanData.IsPz30DigitModel = true;
                scanData.Pz30Digits = pzDigits;
                scanData.ExistingShellModel = cModel;
                return;
            }

            // 尝试解析 C 列外形尺寸 (宽*高*深)
            if (TryParseShellDimensions(cModel, out int w, out int h, out int d))
            {
                // 标记已锁定既有尺寸并记录宽高深与原始型号
                scanData.HasExistingShellSize = true;
                scanData.ExistingShellWidth = w;
                scanData.ExistingShellHeight = h;
                scanData.ExistingShellDepth = d;
                scanData.ExistingShellModel = cModel;
            }
        }

        /// <summary>
        /// 根据已有的箱柜锚点实体快速扫描指定箱柜元器件数据 (轻量免重复检索定义名称)
        /// 遵循规则 7 (2D数组一次性读入内存)
        /// </summary>
        /// <param name="ws">目标工作表</param>
        /// <param name="cabIndex">箱柜序号数字</param>
        /// <param name="anchor">已识别好的箱柜锚点实体</param>
        /// <returns>箱柜扫描实体</returns>
        public static CabinetScanData? ScanCabinetData(Worksheet ws, int cabIndex, CabinetAnchorModel anchor, QuotationRules? rules = null)
        {
            // 校验工作表与锚点有效性
            if (ws == null || anchor == null || anchor.Det == null || anchor.Subsum == null || anchor.Tolsum == null) return null;

            try
            {
                // 提取Det/Sum/Subsum/Tolsum各个锚点行号
                int detRow = Convert.ToInt32(anchor.Det.Row);
                int sumRow = anchor.Sum != null ? Convert.ToInt32(anchor.Sum.Row) : 0;
                int subsumRow = Convert.ToInt32(anchor.Subsum.Row);
                int tolsumRow = Convert.ToInt32(anchor.Tolsum.Row);

                // 计算元器件有效起始行与终止行 (规则: detRow+2 到 subsumRow-1)
                int compStartRow = detRow + 2;
                int compEndRow = subsumRow - 1;

                // 初始化扫描实体
                var scanData = new CabinetScanData
                {
                    SheetName = ws.Name,
                    CabinetIndex = cabIndex,
                    SumRow = sumRow,
                    DetRow = detRow,
                    CompStartRow = compStartRow,
                    CompEndRow = compEndRow,
                    SubsumRow = subsumRow,
                    TolsumRow = tolsumRow,
                    CabinetName = ws.Range[$"A{detRow}"].Value?.ToString() ?? $"箱柜{cabIndex}",
                    Quantity = 1
                };

                // 提取用户在配置中指定的壳体匹配名称，若未传入则自动读取规则配置
                if (rules == null) rules = LoadQuotationRules();
                string shellMatchName = rules?.ShellRules?.ShellMatchName?.Trim() ?? "箱体";
                if (string.IsNullOrWhiteSpace(shellMatchName)) shellMatchName = "箱体";

                // -------------------------------------------------------------
                // 探测箱体行 C 列既有尺寸 (先计费区 B 列查找，未命中再在元器件区 B 列查找，不读 Cab_Det 行)
                // -------------------------------------------------------------
                int feeScanStart = subsumRow;
                int feeScanEnd = tolsumRow - 1;
                bool shellFoundInFee = false;
                bool shellFoundInComp = false;

                // 1. 优先检测计费区域 (Subsum 到 Tolsum-1)
                if (feeScanEnd >= feeScanStart)
                {
                    // 规则 7: 二维数组一次性读取计费区 B 列至 C 列 (物料名与型号规格)
                    Range feeCheckRange = ws.Range[$"B{feeScanStart}:C{feeScanEnd}"];
                    object[,] feeCheckMatrix = feeCheckRange.Value2 as object[,];
                    if (feeCheckMatrix != null)
                    {
                        int feeRowCount = feeCheckMatrix.GetLength(0);
                        // 遍历计费区各行，严格按配置中的壳体名称查找，不进行枚举盲猜
                        for (int r = 1; r <= feeRowCount; r++)
                        {
                            string bName = feeCheckMatrix[r, 1]?.ToString()?.Trim() ?? string.Empty;
                            // 严格匹配配置中已指定的壳体名称 (shellMatchName)
                            if (string.Equals(bName, shellMatchName, StringComparison.OrdinalIgnoreCase))
                            {
                                // 标记计费区已命中壳体行，避免后续再跨区读取元器件区
                                shellFoundInFee = true;
                                string cModel = feeCheckMatrix[r, 2]?.ToString()?.Trim() ?? string.Empty;
                                // 统一解析既有 PZ30 模数或三维外形尺寸
                                TryApplyExistingShellModel(scanData, cModel, feeScanStart + r - 1, isInFeeArea: true);
                                break;
                            }
                        }
                    }
                }

                // 若元器件区域行数有效，采用 2D 数组一次性批量读入内存 (覆盖 A 到 AF 列即第 32 列)
                if (compEndRow >= compStartRow)
                {
                    // 获取元器件区域的 Range 引用 (覆盖至 AF 列第 32 列以提取二次方案绑定图号)
                    Range compRange = ws.Range[$"A{compStartRow}:AF{compEndRow}"];
                    // 一次性读取为二维对象数组
                    object[,] compMatrix = compRange.Value2 as object[,];

                    if (compMatrix != null)
                    {
                        // 获取二维数组行数
                        int rowCount = compMatrix.GetLength(0);
                        // 获取二维数组列数
                        int colCount = compMatrix.GetLength(1);
                        // 遍历每一行元器件数据
                        for (int r = 1; r <= rowCount; r++)
                        {
                            // 物理行号
                            int currentRow = compStartRow + r - 1;
                            // 提取 B 列名称 (第 2 列)
                            string name = compMatrix[r, 2]?.ToString()?.Trim() ?? string.Empty;
                            // 提取 C 列型号 (第 3 列)
                            string model = compMatrix[r, 3]?.ToString()?.Trim() ?? string.Empty;

                            // 排除空行或表头无效行
                            if (string.IsNullOrWhiteSpace(name) && string.IsNullOrWhiteSpace(model)) continue;
                            // 2. 若计费区未命中壳体行，二级查找元器件区 B 列匹配壳体名称 (与计费区同源逻辑)
                            if (!shellFoundInFee && !shellFoundInComp &&
                                string.Equals(name, shellMatchName, StringComparison.OrdinalIgnoreCase))
                            {
                                // 标记元器件区已命中壳体行并解析既有尺寸
                                shellFoundInComp = true;
                                TryApplyExistingShellModel(scanData, model, currentRow, isInFeeArea: false);
                                // 壳体行不纳入电气元器件列表参与面积与电流统计
                                continue;
                            }
                            // 过滤表头与壳体匹配行（兼顾默认“箱体”与自定义壳体名称）
                            if (name == "名称" || name == "配电箱" || name == "箱体" ||
                                string.Equals(name, shellMatchName, StringComparison.OrdinalIgnoreCase)) continue;

                            // 提取 F 列数量 (第 6 列)
                            int qty = 1;
                            if (compMatrix[r, 6] != null)
                            {
                                int.TryParse(compMatrix[r, 6].ToString(), out qty);
                                if (qty <= 0) qty = 1;
                            }

                            // 提取 W 列电流 (第 23 列，若为空则保持 0，不做自动提取，由后续计算引擎统一做告警提醒)
                            int current = 0;
                            if (colCount >= 23 && compMatrix[r, 23] != null)
                            {
                                // 尝试将 W 列读取为整数电流
                                int.TryParse(compMatrix[r, 23].ToString(), out current);
                            }
                            // 规则约束：电流列为空时不调用自动正则提取，保持 current 为 0，避免误将型号代号当成电流值

                            // 提取 X 列极数 (第 24 列)
                            string poles = (colCount >= 24 ? compMatrix[r, 24]?.ToString()?.Trim() : null) ?? "3";
                            if (string.IsNullOrWhiteSpace(poles))
                            {
                                poles = ParsePolesFromModel(model);
                            }
                            int poleCount = ParsePoleNumber(poles);

                            // 提取 Y 列脱扣类型/脱扣方式 (第 25 列)
                            string trip = colCount >= 25 ? compMatrix[r, 25]?.ToString()?.Trim() ?? string.Empty : string.Empty;

                            // 提取 Z 列附件描述 (第 26 列)
                            string accessory = colCount >= 26 ? compMatrix[r, 26]?.ToString()?.Trim() ?? string.Empty : string.Empty;

                            // 提取 AA 列图块名称 (第 27 列)
                            string blockName = colCount >= 27 ? compMatrix[r, 27]?.ToString()?.Trim() ?? string.Empty : string.Empty;

                            // 提取 AB 列图块类别 (第 28 列)
                            string blockCategory = colCount >= 28 ? compMatrix[r, 28]?.ToString()?.Trim() ?? string.Empty : string.Empty;

                            // 提取 AF 列绑定的二次回路代号或图号 (第 32 列)
                            string boundDwgCode = colCount >= 32 ? compMatrix[r, 32]?.ToString()?.Trim() ?? string.Empty : string.Empty;

                            // 判别是否为二次元件组：B列='元件组' 或 C列以'*'开头，或第32列存在绑定图号
                            bool isCategoryGroup = string.Equals(name, "元件组", StringComparison.OrdinalIgnoreCase);
                            // 型号以 * 开头
                            bool isModelStar = string.IsNullOrWhiteSpace(name) && model.StartsWith("*");
                            // 综合二次元件组判定
                            bool isComponentGroup = isCategoryGroup || isModelStar || !string.IsNullOrWhiteSpace(boundDwgCode);

                            // 提取元器件绑定的 DWG 图纸名称与所属目录 (严格锁定 AA 列图纸名与 AB 列目录名)
                            // 分类表中图纸名称位于 AA 列 (第 27 列 blockName)
                            string dwgName = blockName;
                            // 分类表中所属目录位于 AB 列 (第 28 列 blockCategory)
                            string dwgDir = blockCategory;

                            // 构造元器件条目实体
                            var compItem = new CabinetComponentItem
                            {
                                RowIndex = currentRow,
                                Name = name,
                                Model = model,
                                Quantity = qty,
                                Current = current,
                                Poles = poles,
                                PoleCount = poleCount,
                                Trip = trip,
                                Accessory = accessory,
                                BlockName = blockName,
                                BlockCategory = blockCategory,
                                BoundDwgCode = boundDwgCode,
                                DwgDir = dwgDir,
                                DwgName = dwgName,
                                IsComponentGroup = isComponentGroup,
                                IsAts = name.Contains("双电源") || model.Contains("双电源") || model.Contains("ATS") || model.Contains("NZ7") || model.Contains("WATSN"),
                                IsFireTransformer = name.Contains("火灾") || model.Contains("火灾") || name.Contains("漏电互感器"),
                                IsCurrentTransformer = (name.Contains("互感器") || model.Contains("互感器")) && !name.Contains("火灾"),
                                IsReserved = name.Contains("预留") || model.Contains("预留") || name.Contains("备用")
                            };

                            // 加入元器件列表
                            scanData.Components.Add(compItem);
                        }
                    }
                }

                // 返回完整扫描结果
                return scanData;
            }
            catch (Exception ex)
            {
                // 记录扫描异常信息
                System.Diagnostics.Debug.WriteLine($"扫描箱柜发生异常: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 从当前工作表中根据 Det 定义名称扫描目标箱柜的元器件数据
        /// </summary>
        /// <param name="ws">目标工作表</param>
        /// <param name="cabDetName">箱柜 Det 锚点定义名称 (例如 Cab_Det_1)</param>
        /// <param name="rules">规则实体 (可选)</param>
        /// <returns>箱柜扫描实体</returns>
        public static CabinetScanData? ScanCabinetData(Worksheet ws, string cabDetName, QuotationRules? rules = null)
        {
            // 校验工作表与名称有效性
            if (ws == null || string.IsNullOrWhiteSpace(cabDetName)) return null;

            try
            {
                // 从工作表中收集并获取所有有效箱柜锚点
                var validCabinets = Tool.GetSheetValidCabinets(ws);
                CabinetAnchorModel? anchor = null;
                int cabIndex = 0;

                // 遍历寻找匹配的目标箱柜
                foreach (var kvp in validCabinets)
                {
                    if (string.Equals($"Cab_Det_{kvp.Key}", cabDetName, StringComparison.OrdinalIgnoreCase))
                    {
                        cabIndex = kvp.Key;
                        anchor = kvp.Value;
                        break;
                    }
                }

                // 校验关键行号的合法性
                if (anchor == null) return null;

                // 转调轻量高效重载方法并透传 rules
                return ScanCabinetData(ws, cabIndex, anchor, rules);
            }
            catch (Exception ex)
            {
                // 记录扫描异常信息
                System.Diagnostics.Debug.WriteLine($"扫描箱柜发生异常: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 将计算得出的总模数位数向上靠拢至最近的标准 PZ30 模数箱体规格
        /// </summary>
        /// <param name="totalModules">包含预留后的总模数位数</param>
        /// <param name="standardSizes">标准 PZ30 模数阶梯列表</param>
        /// <returns>最接近的标准 PZ30 模数规格</returns>
        public static int MatchNearestPz30Digit(int totalModules, List<int>? standardSizes)
        {
            // 兜底规格阶梯 (若用户配置为空则使用国标常规阶梯) --硬编码: 兜底阶梯--
            var sizes = (standardSizes != null && standardSizes.Count > 0)
                ? standardSizes
                : new List<int> { 8, 12, 15, 18, 20, 24, 30, 36, 40, 45, 54, 60 };

            // 升序遍历标准模数规格阶梯
            foreach (int s in sizes.OrderBy(x => x))
            {
                // 寻找大于等于总模数的最小标称规格
                if (s >= totalModules) return s;
            }

            // 超出最大档位返回阶梯最大值
            return sizes.Max();
        }

        /// <summary>
        /// 格式化子图纸展示标签（带目录时拼接为 目录/图纸名，便于精确告警定位）
        /// </summary>
        /// <param name="dir">子图所属目录</param>
        /// <param name="name">子图名称</param>
        /// <returns>格式化后的展示标签</returns>
        private static string FormatDwgEntryLabel(string dir, string name)
        {
            // 清洗目录与图纸名空白
            string cleanDir = dir?.Trim() ?? string.Empty;
            string cleanName = name?.Trim() ?? string.Empty;
            // 若目录非空则返回带目录格式，否则返回纯图纸名
            return !string.IsNullOrWhiteSpace(cleanDir) ? $"{cleanDir}/{cleanName}" : cleanName;
        }

        /// <summary>
        /// 尝试将 AA 列图纸名与 AB 列目录按 '+' 拆分为一一对应的子图清单
        /// 规则约束：存在 '+' 时要求 AA/AB 段数严格一致且不允许空段，不合规则直接返回错误信息
        /// </summary>
        /// <param name="rawDwgName">AA 列原始图纸名</param>
        /// <param name="rawDwgDir">AB 列原始目录名</param>
        /// <param name="entries">拆分后的 (目录, 图纸名) 有序列表</param>
        /// <param name="errorMessage">校验失败时的错误说明</param>
        /// <returns>是否拆分及校验成功</returns>
        private static bool TrySplitComponentDwgEntries(
            string? rawDwgName,
            string? rawDwgDir,
            out List<(string Dir, string Name)> entries,
            out string? errorMessage)
        {
            // 初始化输出参数
            entries = new List<(string Dir, string Name)>();
            errorMessage = null;

            // 若 AA 列未配置图纸名，保持空列表直接放行（由调用方按空图纸规则处理）
            if (string.IsNullOrWhiteSpace(rawDwgName))
            {
                return true;
            }

            // 去除 AA/AB 列首尾空白字符
            string trimmedName = rawDwgName.Trim();
            string trimmedDir = rawDwgDir?.Trim() ?? string.Empty;

            // 单图模式：AA 与 AB 均不含 '+' 时直接作为单条记录返回
            if (!trimmedName.Contains("+") && !trimmedDir.Contains("+"))
            {
                entries.Add((trimmedDir, trimmedName));
                return true;
            }

            // 组合模式：保留空段拆分，严禁自动忽略空段以防止静默错位
            string[] nameParts = trimmedName.Split(new[] { '+' }, StringSplitOptions.None);
            string[] dirParts = string.IsNullOrWhiteSpace(trimmedDir)
                ? Array.Empty<string>()
                : trimmedDir.Split(new[] { '+' }, StringSplitOptions.None);

            // 校验 1：AA 列拆分后不允许存在空图纸名段
            if (nameParts.Any(p => string.IsNullOrWhiteSpace(p)))
            {
                errorMessage = $"AA列组合图纸【{trimmedName}】按 '+' 拆分后存在空图纸名，请修正后重试！";
                return false;
            }

            // 校验 2：AA 列为组合图纸但 AB 列目录为空，直接拒绝推算
            if (dirParts.Length == 0)
            {
                errorMessage = $"AA列组合图纸【{trimmedName}】包含 {nameParts.Length} 个子图，但AB列目录为空，无法一一对应，请补充以 '+' 分隔的目录！";
                return false;
            }

            // 校验 3：AB 列拆分后不允许存在空目录段
            if (dirParts.Any(p => string.IsNullOrWhiteSpace(p)))
            {
                errorMessage = $"AB列组合目录【{trimmedDir}】按 '+' 拆分后存在空目录段，请修正后重试！";
                return false;
            }

            // 校验 4：AA 列图纸段数与 AB 列目录段数必须严格一致
            if (nameParts.Length != dirParts.Length)
            {
                errorMessage = $"AA列图纸【{trimmedName}】({nameParts.Length} 项) 与AB列目录【{trimmedDir}】({dirParts.Length} 项) 数量不一致，已拒绝推算！";
                return false;
            }

            // 全部校验通过，按索引一一配对组装子图列表
            for (int k = 0; k < nameParts.Length; k++)
            {
                entries.Add((dirParts[k].Trim(), nameParts[k].Trim()));
            }
            return true;
        }

        /// <summary>
        /// 仅从内存尺寸字典中按多通道键匹配单张子图的 DWG 尺寸（不触发 SQLite 单条查询）
        /// </summary>
        /// <param name="dwgDir">子图目录</param>
        /// <param name="dwgName">子图名称</param>
        /// <param name="dwgDimMap">内存尺寸字典</param>
        /// <param name="dimItem">命中的尺寸实体</param>
        /// <returns>是否命中字典</returns>
        private static bool TryGetDwgDimensionFromMap(
            string dwgDir,
            string dwgName,
            Dictionary<string, DwgDimensionItem> dwgDimMap,
            out DwgDimensionItem? dimItem)
        {
            // 初始化输出变量
            dimItem = null;
            if (string.IsNullOrWhiteSpace(dwgName) || dwgDimMap == null) return false;

            // 规范化图纸名及有/无 .dwg 扩展名双重形式
            string cleanDwg = dwgName.Trim();
            string dwgWithExt = cleanDwg.EndsWith(".dwg", StringComparison.OrdinalIgnoreCase) ? cleanDwg : cleanDwg + ".dwg";
            string dwgWithoutExt = Path.GetFileNameWithoutExtension(cleanDwg);

            // 构造带目录的相对路径双重形式
            string dir = dwgDir?.Trim() ?? string.Empty;
            string relWithExt = !string.IsNullOrWhiteSpace(dir) ? $"{dir}/{dwgWithExt}" : dwgWithExt;
            string relWithoutExt = !string.IsNullOrWhiteSpace(dir) ? $"{dir}/{dwgWithoutExt}" : dwgWithoutExt;

            // 多维 Key 依次在内存字典中检索（带目录全名 -> 带目录无后缀 -> 纯图名带后缀 -> 纯图名无后缀）
            return dwgDimMap.TryGetValue(PersonalComponentDbService.NormalizeDwgKey(relWithExt), out dimItem)
                || dwgDimMap.TryGetValue(PersonalComponentDbService.NormalizeDwgKey(relWithoutExt), out dimItem)
                || dwgDimMap.TryGetValue(dwgWithExt, out dimItem)
                || dwgDimMap.TryGetValue(dwgWithoutExt, out dimItem);
        }

        /// <summary>
        /// 检索单张子图的 DWG 三维尺寸（优先查内存字典，未命中时兜底查 SQLite）
        /// </summary>
        /// <param name="dwgDir">子图目录</param>
        /// <param name="dwgName">子图名称</param>
        /// <param name="dwgDimMap">内存尺寸字典</param>
        /// <returns>命中的尺寸实体或 null</returns>
        private static DwgDimensionItem? LookupDwgDimension(
            string dwgDir,
            string dwgName,
            Dictionary<string, DwgDimensionItem> dwgDimMap)
        {
            // 先查内存预加载字典
            if (TryGetDwgDimensionFromMap(dwgDir, dwgName, dwgDimMap, out var dimItem) && dimItem != null)
            {
                return dimItem;
            }

            // 校验图纸名有效性
            if (string.IsNullOrWhiteSpace(dwgName)) return null;

            // 构造带目录与不带目录的查询路径用于 SQLite 单条查库
            string cleanDwg = dwgName.Trim();
            string dwgWithExt = cleanDwg.EndsWith(".dwg", StringComparison.OrdinalIgnoreCase) ? cleanDwg : cleanDwg + ".dwg";
            string dwgWithoutExt = Path.GetFileNameWithoutExtension(cleanDwg);
            string dir = dwgDir?.Trim() ?? string.Empty;
            string relWithExt = !string.IsNullOrWhiteSpace(dir) ? $"{dir}/{dwgWithExt}" : dwgWithExt;
            string relWithoutExt = !string.IsNullOrWhiteSpace(dir) ? $"{dir}/{dwgWithoutExt}" : dwgWithoutExt;

            // 从 SQLite 按带目录路径双重形式检索
            return PersonalComponentDbService.GetDwgDimension(relWithExt)
                ?? PersonalComponentDbService.GetDwgDimension(relWithoutExt);
        }

        /// <summary>
        /// 纯 CAD 图块真实宽度驱动的模数计算方法：
        /// 判定整柜元器件是否 100% 全为模数化元器件；
        /// 依次提取 AA/AB 列对应图纸在 AutoCAD/SQLite 中的真实物理宽度，除以 18 得到模数位数并累加；
        /// 累加后叠加最小预留模数 N，最终向上靠拢匹配最接近的标准 PZ30 规格。
        /// 遵循规则 9：若图纸缺失或 CAD 未测出宽度，记录明确告警，严禁私下猜尺寸兜底。
        /// </summary>
        public static bool TryCalculateModularCabinetDigitsFromCad(
            CabinetScanData scanData,
            Pz30Config pzConfig,
            Dictionary<string, DwgDimensionItem> dwgDimMap,
            List<string> calcWarnings,
            out int matchedPzDigits,
            out int rawSumDigits,
            out int reservedModules)
        {
            // 初始化返回变量
            matchedPzDigits = 0;
            // 原始模数和初始化
            rawSumDigits = 0;
            // 提取最小预留模数配置
            reservedModules = pzConfig?.MinReservedModules ?? 0;

            // 基础空值排查
            if (scanData?.Components == null || scanData.Components.Count == 0) return false;

            // 提取约定模数化元器件名称库 --硬编码: 默认列表--
            var validNames = (pzConfig?.ModularComponentNames != null && pzConfig.ModularComponentNames.Count > 0)
                ? pzConfig.ModularComponentNames
                : new List<string> { "微断", "微型断路器", "小型断路器", "微型漏电断路器", "微型漏电", "微漏", "小型漏电断路器", "浪涌保护器", "电涌保护器", "避雷器", "导轨式电表" };

            // 1. 第一阶段：严格排查整柜元器件，检查是否“100% 全为约定模数化元器件”
            foreach (var comp in scanData.Components)
            {
                // 跳过纯预留行
                if (comp.IsReserved && string.IsNullOrWhiteSpace(comp.Model)) continue;
                // 清洗提取元件 B 列名称
                string cName = comp.Name?.Trim() ?? string.Empty;

                // 检查名称是否匹配约定的模数元件库 (.NET Framework 4.8 兼容 IndexOf)
                bool isModular = validNames.Any(vn => !string.IsNullOrWhiteSpace(vn) && cName.IndexOf(vn, StringComparison.OrdinalIgnoreCase) >= 0);
                // 存在非模数元器件时一票否决
                if (!isModular)
                {
                    // 存在非模数元器件 (如塑壳、刀熔、双电源等)，一票否决纯模数箱特征，退出推导
                    return false;
                }
            }

            // 2. 第二阶段：所有元器件均属于模数元件，严格通过 CAD 测算的图块真实宽度计算模数
            int accumulatedDigits = 0;
            // 标记是否存在尺寸缺失异常
            bool hasMissingDimension = false;

            // 遍历所有元件提取物理宽度
            foreach (var comp in scanData.Components)
            {
                // 跳过纯预留行
                if (comp.IsReserved && string.IsNullOrWhiteSpace(comp.Model)) continue;

                // 规则 9 约束：检查 AA 列图纸名称
                if (string.IsNullOrWhiteSpace(comp.DwgName))
                {
                    // 记录阻断告警：图纸名为空，拒绝估算
                    calcWarnings.Add($"【PZ30优先阻断】第 {comp.RowIndex} 行【{comp.Name} {comp.Model}】AA列未配置CAD图纸，无法精确提取模数！");
                    // 标记尺寸缺失
                    hasMissingDimension = true;
                    continue;
                }

                // 尝试按 '+' 拆分组合图纸与目录，不合规则直接报错
                if (!TrySplitComponentDwgEntries(comp.DwgName, comp.DwgDir, out var dwgEntries, out string? splitErr))
                {
                    // 记录组合图纸/目录格式阻断告警
                    calcWarnings.Add($"【PZ30优先阻断】第 {comp.RowIndex} 行【{comp.Name} {comp.Model}】{splitErr}");
                    hasMissingDimension = true;
                    continue;
                }

                // 记录当前元件缺失确定宽度的子图展示名集合
                var missingSubLabels = new List<string>();
                int qty = comp.Quantity > 0 ? comp.Quantity : 1;

                // 逐个子图独立查库计算模数并累加
                foreach (var entry in dwgEntries)
                {
                    // 从字典或 SQLite 检索该子图物理尺寸
                    DwgDimensionItem? dimItem = LookupDwgDimension(entry.Dir, entry.Name, dwgDimMap);

                    // 校验 CAD 测算的物理宽度有效性
                    if (dimItem == null || dimItem.Width <= 0)
                    {
                        // 登记缺失宽度的具体子图纸名
                        missingSubLabels.Add(FormatDwgEntryLabel(entry.Dir, entry.Name));
                        hasMissingDimension = true;
                        continue;
                    }

                    // 核心换算：单张子图 CAD 真实物理宽度除以 18mm 四舍五入取整得出模数位
                    int singleMod = (int)Math.Round(dimItem.Width / 18.0);
                    // 保底单子图至少为 1 位
                    if (singleMod <= 0) singleMod = 1;
                    // 累加该子图模数（模数位 * 数量）
                    accumulatedDigits += singleMod * qty;
                }

                // 若存在未获取宽度的子图，按单图或组合图分别输出精准告警
                if (missingSubLabels.Count > 0)
                {
                    if (dwgEntries.Count == 1)
                    {
                        calcWarnings.Add($"【PZ30优先阻断】第 {comp.RowIndex} 行【{comp.Name} {comp.Model}】AA列图纸【{missingSubLabels[0]}】未能从CAD提取到确定宽度，无法计算模数！");
                    }
                    else
                    {
                        calcWarnings.Add($"【PZ30优先阻断】第 {comp.RowIndex} 行【{comp.Name} {comp.Model}】AA列组合图纸【{comp.DwgName}】中子图【{string.Join("、", missingSubLabels)}】未能从CAD提取到确定宽度，无法计算模数！");
                    }
                }
            }

            // 若存在未获取尺寸的图纸，按规则 9 拒绝兜底，推导失败
            if (hasMissingDimension) return false;

            // 记录元件原始模数和
            rawSumDigits = accumulatedDigits;

            // 3. 第三阶段：叠加最小预留模数 N (若配置 N > 0)
            int finalTargetDigits = accumulatedDigits;
            // 校验预留模数有效性
            if (reservedModules > 0)
            {
                // 叠加最小预留模数
                finalTargetDigits += reservedModules;
            }

            // 4. 第四阶段：向上靠拢最接近的标准 PZ30 箱体规格
            matchedPzDigits = MatchNearestPz30Digit(finalTargetDigits, pzConfig?.StandardModSizes);
            // 成功返回
            return true;
        }

        /// <summary>
        /// 当箱体型号为纯数字 (如 15, 20) 时执行 PZ30 模数箱专属计费推导计算
        /// 壳体单价 = 数字 * 壳体系数 (默认 4.0)
        /// 辅材费用 = 数字 * 辅材系数 (默认 1.2)
        /// 人工费用 = 数字 * 人工系数 (默认 1.4)
        /// 铜排免计 (0)
        /// </summary>
        /// <param name="scanData">箱柜扫描数据</param>
        /// <param name="rules">定额与规则配置</param>
        /// <param name="warnings">警告与阻断提醒列表</param>
        /// <returns>CabinetCalcResult 计算结果实体</returns>
        public static CabinetCalcResult CalculatePz30CabinetAuxAndShell(CabinetScanData scanData, QuotationRules rules, List<string>? warnings = null)
        {
            // 基础空值保护
            if (scanData == null) return new CabinetCalcResult();
            // 加载或兜底规则
            if (rules == null) rules = LoadQuotationRules();

            // 重置各元器件行导线价格，避免复用扫描对象时残留历史数值
            if (scanData.Components != null)
            {
                // PZ30 模数箱不单独计线，全部清零以便写入时同步清空 T 列
                foreach (var comp in scanData.Components)
                {
                    comp.RowWireCost = 0.0;
                }
            }

            // 提取通用加点与税率综合系数
            double xishu = rules.General.ElementMarkupRatio;
            // 综合税费乘数
            double taxRatio = rules.General.TaxAndManageRatio;

            // 提取 PZ30 配置参数 (带默认值兜底 4.0, 1.2, 1.4)
            double pzShellRate = rules.Pz30Rules != null && rules.Pz30Rules.ShellRate > 0 ? rules.Pz30Rules.ShellRate : 4.0;
            // 辅材系数
            double pzAuxRate = rules.Pz30Rules != null && rules.Pz30Rules.AuxRate > 0 ? rules.Pz30Rules.AuxRate : 1.2;
            // 人工系数
            double pzLaborRate = rules.Pz30Rules != null && rules.Pz30Rules.LaborRate > 0 ? rules.Pz30Rules.LaborRate : 1.4;

            // 提取纯数字模数位数 (如 15, 20)
            int digit = scanData.Pz30Digits;

            // 1. 壳体计算: 壳体单价 = 数字 * 壳体系数 (默认 4.0)
            double shellUnitPrice = Math.Round(digit * pzShellRate, 2);
            // 保持纯数字型号或原有规格
            string shellModel = !string.IsNullOrWhiteSpace(scanData.ExistingShellModel) ? scanData.ExistingShellModel : digit.ToString();
            // 推荐尺寸描述文本
            string shellDisplaySize = $"{digit}位 (PZ30模数箱)";

            // 2. 辅材计算: 辅材 = 数字 * 辅材系数 (默认 1.2)
            double rawAuxCost = Math.Round(digit * pzAuxRate, 1);
            // 综合加点辅材费
            double auxCost = Math.Round(rawAuxCost * xishu, 1);
            // 辅材动态算式字符串
            string auxFormula = $"=ROUND({digit}*{pzAuxRate:F1}*{xishu}*1,1)";
            // 计费区固定补贴公式
            string fixedAuxFormula = $"=ROUND({digit}*{pzAuxRate:F1}*{xishu}*1,1)";

            // 3. 人工费计算: 人工 = 数字 * 人工系数 (默认 1.4)
            string areaLaborFormula = $"{digit}*{pzLaborRate:F1}";
            // 综合税费人工费公式字符串
            string laborFormula = $"=ROUND(({areaLaborFormula})*{xishu}*{taxRatio},1)";
            // 人工综合总额
            double laborCost = Math.Round(digit * pzLaborRate * xishu * taxRatio, 1);
            // 箱体制作 S 列动态人工算式
            string shellLaborFormula = $"=ROUND({digit}*{pzLaborRate:F1},1)";
            // 箱体制作单套工费
            double shellLaborCost = Math.Round(digit * pzLaborRate, 1);

            // 4. 铜排计算: PZ30 模数小箱免计任何铜排
            double copperWeight = 0.0;
            // 免铜排公式描述
            string copperQtyFormula = "0 (PZ30模数箱免铜排)";
            // 明细描述
            var copperFormulaDetails = new List<string>
            {
                $"PZ30模数箱 (纯数字 {digit} 位)，自动免计任何铜排"
            };

            // 综合推导描述
            string desc = $"PZ30模数箱识别完成: {digit} 位 | 壳体单价={digit}*{pzShellRate:F1}={shellUnitPrice}元, 辅材={digit}*{pzAuxRate:F1}={rawAuxCost}元, 人工={digit}*{pzLaborRate:F1}={shellLaborCost}元 (免铜排)";
            // 若存在警示信息则追加说明
            if (warnings != null && warnings.Count > 0)
            {
                // 追加警告计数提示
                desc += $" | ⚠️ 存在 {warnings.Count} 项警示";
            }

            // 构造推导结果对象
            return new CabinetCalcResult
            {
                CabinetName = scanData.CabinetName,
                DetRow = scanData.DetRow,
                SubsumRow = scanData.SubsumRow,
                TolsumRow = scanData.TolsumRow,
                ComponentArea = 0,
                MaxCurrent = 0,
                IsCabinet = false,
                IsPz30DigitModel = true,
                Pz30Digits = digit,
                RecommendedShellSize = shellDisplaySize,
                RecommendedShellDepth = 120,
                RecommendedShellSizeFull = shellDisplaySize,
                RecommendedShellModel = shellModel,
                RecommendedShellUnitPrice = shellUnitPrice,
                RecommendedShellExpandedArea = 0,
                ShellLaborFormula = shellLaborFormula,
                ShellLaborCost = shellLaborCost,
                IsUsingExistingShellSize = true,
                CopperWeight = copperWeight,
                CopperQtyFormula = copperQtyFormula,
                CopperFormulaDetails = copperFormulaDetails,
                AuxiliaryCost = auxCost,
                AuxiliaryFormula = auxFormula,
                FixedAuxiliaryCost = rawAuxCost,
                FixedAuxiliaryFormula = fixedAuxFormula,
                LaborCost = laborCost,
                LaborFormula = laborFormula,
                PrimaryWireDetails = new List<PrimaryWireUsageItem>(),
                SecondarySchemeDetails = new List<SecondarySchemeCalcItem>(),
                Warnings = warnings ?? new List<string>()
            };
        }

        /// <summary>
        /// 批量预热多个箱柜缺失的元器件 DWG 图纸尺寸：
        /// 统一去重汇总所有未收录的物理图纸，单次调用运行中的 AutoCAD 管道或 accoreconsole.exe 静默测算并写入 SQLite，
        /// 彻底避免逐柜循环时反复冷启动 accoreconsole.exe
        /// </summary>
        private static void PrewarmMissingDwgDimensionsForCabinets(
            IEnumerable<CabinetScanData>? scanList,
            Action<int, string>? onProgress = null)
        {
            if (scanList == null) return;

            var validScans = scanList.Where(s => s?.Components != null && s.Components.Count > 0).ToList();
            if (validScans.Count == 0) return;

            string baseDwgDir = Tool.ResolveComponentDwgBaseDirectory();
            if (string.IsNullOrWhiteSpace(baseDwgDir) || !Directory.Exists(baseDwgDir)) return;

            // 1. 收集所有箱柜元器件的子图查询键
            var dwgKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var allEntries = new List<(string Dir, string Name)>();
            foreach (var scan in validScans)
            {
                foreach (var c in scan.Components)
                {
                    if (!TrySplitComponentDwgEntries(c.DwgName, c.DwgDir, out var entries, out _) || entries.Count == 0) continue;
                    foreach (var entry in entries)
                    {
                        allEntries.Add((entry.Dir, entry.Name));
                        string subWithExt = entry.Name.EndsWith(".dwg", StringComparison.OrdinalIgnoreCase) ? entry.Name : entry.Name + ".dwg";
                        string subWithoutExt = Path.GetFileNameWithoutExtension(subWithExt);
                        if (!string.IsNullOrWhiteSpace(entry.Dir))
                        {
                            dwgKeys.Add($"{entry.Dir}/{subWithExt}");
                            dwgKeys.Add($"{entry.Dir}/{subWithoutExt}");
                        }
                        dwgKeys.Add(subWithExt);
                        dwgKeys.Add(subWithoutExt);
                    }
                }
            }

            if (dwgKeys.Count == 0) return;

            // 2. 一次性查 SQLite，筛选未收录且磁盘物理存在的唯一 DWG 绝对路径
            var dwgDimMap = PersonalComponentDbService.BatchGetDwgDimensions(dwgKeys);
            var missingDwgPaths = new List<string>();
            var checkedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var entry in allEntries)
            {
                bool hasDim = TryGetDwgDimensionFromMap(entry.Dir, entry.Name, dwgDimMap, out var existingItem)
                           && existingItem != null && existingItem.Width > 0 && existingItem.Height > 0;
                if (hasDim) continue;

                string fileName = entry.Name.EndsWith(".dwg", StringComparison.OrdinalIgnoreCase) ? entry.Name : entry.Name + ".dwg";
                string normalizedSubDir = entry.Dir.Replace('/', Path.DirectorySeparatorChar).Replace('\\', Path.DirectorySeparatorChar);
                string fullPath = !string.IsNullOrWhiteSpace(normalizedSubDir)
                    ? Path.Combine(baseDwgDir, normalizedSubDir, fileName)
                    : Path.Combine(baseDwgDir, fileName);

                bool isFileExists = _existingDwgFileCache.GetOrAdd(fullPath, p => File.Exists(p));
                if (isFileExists && checkedPaths.Add(fullPath))
                {
                    missingDwgPaths.Add(fullPath);
                }
            }

            if (missingDwgPaths.Count == 0) return;

            // 3. 优先走运行中的 AutoCAD 管道；未启动 CAD 时自动通过 accoreconsole.exe 单进程一次性批量测算
            bool isCadRunning = CadSyncClient.IsAutoCadRunning();
            bool canUseAccore = !isCadRunning && CadSyncClient.IsAccoreConsoleAvailable();
            if (!isCadRunning && !canUseAccore) return;

            if (isCadRunning)
            {
                onProgress?.Invoke(3, $"正在通过 AutoCAD 批量测算 {missingDwgPaths.Count} 张元器件图纸尺寸...");
                CadSyncClient.RequestExtractDwgDimensions(
                    missingDwgPaths,
                    timeoutMs: Math.Max(3000, missingDwgPaths.Count * 800),
                    allowAccoreFallback: true);
            }
            else
            {
                onProgress?.Invoke(3, $"未检测到运行中的 AutoCAD，正在调用 accoreconsole.exe 静默测算 {missingDwgPaths.Count} 张元器件图纸尺寸...");
                CadSyncClient.RequestExtractDwgDimensions(
                    missingDwgPaths,
                    timeoutMs: 0,
                    allowAccoreFallback: true);
            }
        }

        /// <summary>
        /// 执行箱柜智能推导计算：推导壳体选型、铜排用量、一次/二次辅材与装配人工费
        /// </summary>
        /// <param name="scanData">箱柜扫描数据</param>
        /// <param name="rules">计算规则配置</param>
        /// <returns>CabinetCalcResult 计算结果</returns>
        public static CabinetCalcResult CalculateCabinetAuxAndShell(CabinetScanData scanData, QuotationRules rules)
        {
            // 校验入参
            if (scanData == null) return new CabinetCalcResult();
            // 确保加载有效规则
            if (rules == null) rules = LoadQuotationRules();

            // 重置各元器件行导线价格，避免复用扫描对象时残留历史数值
            if (scanData.Components != null)
            {
                // 遍历元器件行清零导线费用字段
                foreach (var comp in scanData.Components)
                {
                    comp.RowWireCost = 0.0;
                }
            }

            // 优先检查是否为 PZ30 纯数字箱体型号 (如 15, 20)
            // 若开启了 PZ30 优先，则不在此处提前返回，后移至提取 CAD 真实图纸尺寸后重新测算模数并靠拢
            if (scanData.IsPz30DigitModel && scanData.Pz30Digits > 0 && !(rules?.Pz30Rules?.Pz30Priority == true))
            {
                // 直接调度 PZ30 模数箱专属计费推导并立即返回
                return CalculatePz30CabinetAuxAndShell(scanData, rules);
            }

            // 提取通用系数
            double xishu = rules.General.ElementMarkupRatio;
            double taxRatio = rules.General.TaxAndManageRatio;
            double copperPrice = rules.General.CopperPricePerKg;

            // 记录最大电流、塑壳开关数、总面积等
            int maxCurrent = 0;
            int plasticCaseCount = 0;
            int totalShuntBreakers = 0;
            int transformerSets = 0;
            bool hasAts = false;
            bool hasFireTransformer = false;
            bool hasReserved = false;
            double totalComponentArea = 0.0;
            int mainSwitchHeight = 0;

            // 电流 -> 线头数汇总字典 (key: 电流, value: 线头数)
            Dictionary<int, int> currentWireMap = new Dictionary<int, int>();
            // 元件名称 -> 数量汇总字典
            Dictionary<string, int> componentNameCountMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            // 批量提取整柜关联的 DWG 检索 Key (按 '+' 拆分组合图纸与目录，同时覆盖带目录与纯图名、带/不带.dwg后缀)
            var dwgKeys = new List<string>();
            foreach (var c in scanData.Components)
            {
                // 跳过拆分失败或未配置图纸的条目（后续遍历阶段统一输出阻断告警）
                if (!TrySplitComponentDwgEntries(c.DwgName, c.DwgDir, out var entries, out _)) continue;
                foreach (var entry in entries)
                {
                    // 规范化子图纸名及有无 .dwg 后缀形式
                    string cleanSub = entry.Name.Trim();
                    string subWithExt = cleanSub.EndsWith(".dwg", StringComparison.OrdinalIgnoreCase) ? cleanSub : cleanSub + ".dwg";
                    string subWithoutExt = Path.GetFileNameWithoutExtension(cleanSub);

                    // 登记带目录相对路径与纯图纸名候选键
                    if (!string.IsNullOrWhiteSpace(entry.Dir))
                    {
                        dwgKeys.Add($"{entry.Dir}/{subWithExt}");
                        dwgKeys.Add($"{entry.Dir}/{subWithoutExt}");
                    }
                    dwgKeys.Add(subWithExt);
                    dwgKeys.Add(subWithoutExt);
                }
            }
            // 批量从 SQLite 数据库获取已收录的 DWG 三维尺寸字典 (毫秒级零延迟查库)
            var dwgDimMap = PersonalComponentDbService.BatchGetDwgDimensions(dwgKeys);

            // 智能自适应解析元器件图纸库基准根目录（多级探测：用户配置 -> 工作簿 -> 插件 -> 全盘自愈，杜绝硬编码）
            string baseDwgDir = Tool.ResolveComponentDwgBaseDirectory();
            // 判断图纸库物理目录是否有效可用
            bool isDwgDirValid = !string.IsNullOrWhiteSpace(baseDwgDir) && Directory.Exists(baseDwgDir);

            // 收集本地 SQLite 未收录但磁盘物理存在的 DWG 图纸文件绝对路径集合
            var missingDwgPaths = new List<string>();
            var checkedPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // 遍历当前箱柜元器件（按 '+' 拆分子图后）排查缺失尺寸的物理图纸
            foreach (var c in scanData.Components)
            {
                // 尝试拆分子图，若拆分失败或为空则跳过物理探测
                if (!TrySplitComponentDwgEntries(c.DwgName, c.DwgDir, out var entries, out _) || entries.Count == 0) continue;

                // 逐个子图检查 SQLite 缓存命中情况
                foreach (var entry in entries)
                {
                    // 检查是否已经在 SQLite 缓存字典中存在有效长宽尺寸
                    bool hasDim = TryGetDwgDimensionFromMap(entry.Dir, entry.Name, dwgDimMap, out var existingItem)
                               && existingItem != null && existingItem.Width > 0 && existingItem.Height > 0;

                    // 若未收录有效尺寸且图纸库根物理目录存在，探测磁盘物理文件是否存在
                    if (!hasDim && isDwgDirValid)
                    {
                        // 保证图纸文件名具备 .dwg 后缀并统一子目录路径分隔符
                        string fileName = entry.Name.EndsWith(".dwg", StringComparison.OrdinalIgnoreCase) ? entry.Name : entry.Name + ".dwg";
                        string normalizedSubDir = entry.Dir.Replace('/', Path.DirectorySeparatorChar).Replace('\\', Path.DirectorySeparatorChar);
                        // 拼接物理磁盘完整路径：baseDir / subDir / fileName.dwg
                        string fullPath = !string.IsNullOrWhiteSpace(normalizedSubDir)
                            ? Path.Combine(baseDwgDir, normalizedSubDir, fileName)
                            : Path.Combine(baseDwgDir, fileName);

                        // 校验磁盘物理文件真实存在且未被重复记录 (优先从内存字典命中，杜绝网盘同步锁卡顿)
                        bool isFileExists = _existingDwgFileCache.GetOrAdd(fullPath, p => File.Exists(p));
                        if (isFileExists && checkedPaths.Add(fullPath))
                        {
                            // 记录待向 AutoCAD 索取尺寸测算的物理路径
                            missingDwgPaths.Add(fullPath);
                        }
                    }
                }
            }

            // 若存在未收录且物理存在的图纸，优先通过运行中的 AutoCAD 管道测算；若未启动 CAD 但已安装，则通过 accoreconsole.exe 静默测算
            if (missingDwgPaths.Count > 0)
            {
                bool isCadRunning = CadSyncClient.IsAutoCadRunning();
                bool canUseAccore = !isCadRunning && CadSyncClient.IsAccoreConsoleAvailable();

                if (isCadRunning || canUseAccore)
                {
                    // 管道实时探测仍按 5 张上限避免单次卡顿；accoreconsole.exe 单次冷启动成本固定，允许单柜一次性带走最多 30 张
                    int maxBatch = isCadRunning ? 5 : 30;
                    if (missingDwgPaths.Count > maxBatch)
                    {
                        missingDwgPaths = missingDwgPaths.Take(maxBatch).ToList();
                    }

                    // 跨进程调用 CAD 端或 accoreconsole.exe 静默 Database 测算并接收回传尺寸（同时自动持久化至 SQLite）
                    var extractedCadDims = CadSyncClient.RequestExtractDwgDimensions(
                        missingDwgPaths,
                        timeoutMs: isCadRunning ? 80 : 0,
                        allowAccoreFallback: true);
                    if (extractedCadDims != null && extractedCadDims.Count > 0)
                    {
                        // 将 CAD 实时回传的尺寸直接注入内存字典 dwgDimMap，使当前箱柜计算直接享用真实尺寸
                        foreach (var dim in extractedCadDims)
                        {
                            // 过滤无效尺寸
                            if (dim == null || (dim.Width <= 0 && dim.Height <= 0)) continue;

                            // 1. 以规范化相对路径为键注入内存字典（同时支持带.dwg与不带.dwg）
                            if (!string.IsNullOrWhiteSpace(dim.RelPath))
                            {
                                string normRelKey = PersonalComponentDbService.NormalizeDwgKey(dim.RelPath);
                                dwgDimMap[normRelKey] = dim;
                                // 兼容不带 .dwg 扩展名的相对路径键注入
                                if (normRelKey.EndsWith(".dwg"))
                                {
                                    dwgDimMap[normRelKey.Substring(0, normRelKey.Length - 4)] = dim;
                                }
                            }

                            // 2. 同时以纯图纸名为键注入内存字典（同时支持带.dwg与不带.dwg）
                            if (!string.IsNullOrWhiteSpace(dim.DwgName))
                            {
                                dwgDimMap[dim.DwgName] = dim;
                                // 兼容不带 .dwg 扩展名的纯图纸名注入
                                string pureName = Path.GetFileNameWithoutExtension(dim.DwgName);
                                if (!string.IsNullOrWhiteSpace(pureName))
                                {
                                    dwgDimMap[pureName] = dim;
                                }
                            }
                        }
                    }
                }
            }

            // 记录成功采用 CAD 真实尺寸的元器件总项数
            int realDimsCount = 0;

            // 记录计算过程中的警告与未填电流提醒列表
            var calcWarnings = new List<string>();

            // -------------------------------------------------------------
            // 优先判定：若开启【PZ30优先】且未被锁定既有外形尺寸，尝试通过 CAD 图块真实宽度推导 PZ30 模数
            // -------------------------------------------------------------
            if (rules?.Pz30Rules?.Pz30Priority == true && !scanData.HasExistingShellSize)
            {
                // 检查整柜是否全为模数化元器件，提取 CAD 真实宽度除以 18 累加，叠加最小预留模数 N，靠拢最近 PZ30 规格
                if (TryCalculateModularCabinetDigitsFromCad(scanData, rules.Pz30Rules, dwgDimMap, calcWarnings, out int matchedDigits, out int rawSumDigits, out int reservedN))
                {
                    // 标记当前箱柜为 PZ30 纯数字模数箱
                    scanData.IsPz30DigitModel = true;
                    // 更新为靠拢后的标准模数位数
                    scanData.Pz30Digits = matchedDigits;
                    // 规格描述为模数位数
                    scanData.ExistingShellModel = $"{matchedDigits}位";

                    // 直接调度 PZ30 模数箱专属计费推导并立即返回 (携带当前警告列表)
                    return CalculatePz30CabinetAuxAndShell(scanData, rules, calcWarnings);
                }
            }

            // 若原本已被识别为纯数字箱体模型，回退调度 PZ30 计算
            if (scanData.IsPz30DigitModel && scanData.Pz30Digits > 0)
            {
                // 直接调度 PZ30 模数箱专属计费推导并立即返回
                return CalculatePz30CabinetAuxAndShell(scanData, rules, calcWarnings);
            }

            // 遍历所有元器件统计基础特征
            for (int i = 0; i < scanData.Components.Count; i++)
            {
                var comp = scanData.Components[i];
                // 判断当前元器件是否属于一次导线与铜排计算自定义集合
                bool inPrimarySet = IsComponentInPrimaryCalcSet(comp, rules.General?.PrimaryCalcComponents);

                // 若在集合内但电流列为空 (<= 0)，按用户需求记录警告提醒，不做自动提取
                if (inPrimarySet && comp.Current <= 0)
                {
                    // 记录提醒文本 (包含行号、名称和型号)
                    calcWarnings.Add($"第 {comp.RowIndex} 行【{comp.Name} {comp.Model}】W列电流为空，不做自动提取，已跳过一次线与分支铜排计算！");
                }

                // 更新最大电流 (必须属于一次计算集合且具有有效正电流)
                if (inPrimarySet && comp.Current > maxCurrent) maxCurrent = comp.Current;

                // 统计特征标记
                if (comp.IsAts) hasAts = true;
                if (comp.IsFireTransformer) hasFireTransformer = true;
                if (comp.IsReserved) hasReserved = true;
                if (comp.IsCurrentTransformer) transformerSets += Math.Max(1, comp.Quantity / 3);

                // 统计塑壳断路器数量 (必须属于一次计算集合)
                if (inPrimarySet && (comp.Name.Contains("塑壳") || comp.Model.Contains("塑壳") || (comp.Current >= 100 && !comp.Name.Contains("微断"))))
                {
                    plasticCaseCount += comp.Quantity;
                }
                // 统计整柜有效分路断路器总台数 (包含断路器、微断、微型漏电、漏电开关等)
                string compName = comp.Name ?? string.Empty;
                string compModel = comp.Model ?? string.Empty;
                if (compName.Contains("断路器") || compName.Contains("漏电") || compName.Contains("微断") ||
                    compModel.Contains("断路器") || compModel.Contains("漏电") || compModel.Contains("微断"))
                {
                    totalShuntBreakers += comp.Quantity;
                }

                // 汇总元件名称数量
                if (componentNameCountMap.ContainsKey(comp.Name))
                    componentNameCountMap[comp.Name] += comp.Quantity;
                else
                    componentNameCountMap[comp.Name] = comp.Quantity;

                // 若存在断路器附件，单独累加附件数量
                if (!string.IsNullOrWhiteSpace(comp.Accessory))
                {
                    string accName = "断路器附件";
                    if (componentNameCountMap.ContainsKey(accName))
                        componentNameCountMap[accName] += comp.Quantity;
                    else
                        componentNameCountMap[accName] = comp.Quantity;
                }

                // 提取并校验有效额定电流 (用于接线空间高度估算)
                int effectiveCurrent = comp.Current > 0 ? comp.Current : 25;
                // 保障最小电流基数不低于 25A
                if (effectiveCurrent < 25) effectiveCurrent = 25;

                // 电流线头数统计 (核心约束：首个主元器件 i == 0 不统计导线，仅出线分路 i > 0 且必须在一次计算集合内、电流有效才统计导线)
                if (i > 0 && inPrimarySet && comp.Current > 0 && !comp.IsFireTransformer && !comp.IsCurrentTransformer)
                {
                    // 计算出线分路导线线头数 (极数 * 数量)
                    int wireJointCount = comp.PoleCount * comp.Quantity;

                    // 累加对应电流档位的出线线头数 (以真实填写的电流为准)
                    if (currentWireMap.ContainsKey(comp.Current))
                        currentWireMap[comp.Current] += wireJointCount;
                    else
                        currentWireMap[comp.Current] = wireJointCount;
                }

                // 计算元件占用面积与接线空间 (依据电流门限与规则梯度)
                int wireSpace = GetWiringSpace(effectiveCurrent, comp.Name, rules.ShellRules.WiringSpaceGradients);

                // 尝试按 '+' 拆分 AA 列图纸与 AB 列目录，严格校验一一对应
                bool splitOk = TrySplitComponentDwgEntries(comp.DwgName, comp.DwgDir, out var dwgEntries, out string? splitErr);

                // 初始化单元件各子图聚合指标（总宽、最大高、最大深、独立面积累加和）
                double sumSubWidth = 0.0;
                double maxSubHeight = 0.0;
                double maxSubDepth = 0.0;
                double compSubAreaSum = 0.0;
                int matchedSubCount = 0;
                var missingSubLabels = new List<string>();

                // 分支 1：组合图纸或目录拆分格式不合规，直接报错阻断
                if (!splitOk)
                {
                    // 标记尺寸无效并记录拆分错误提示
                    comp.HasRealDimensions = false;
                    calcWarnings.Add($"第 {comp.RowIndex} 行【{comp.Name} {comp.Model}】{splitErr}");
                }
                // 分支 2：未配置图纸（AA 列为空），保持原有约定静默跳过不报错
                else if (dwgEntries.Count == 0)
                {
                    comp.HasRealDimensions = false;
                }
                // 分支 3：存在 1 个或多个子图，逐个独立查库提取三维尺寸并单独计算面积
                else
                {
                    foreach (var entry in dwgEntries)
                    {
                        // 检索当前子图的 CAD 真实外形尺寸
                        var subDim = LookupDwgDimension(entry.Dir, entry.Name, dwgDimMap);
                        if (subDim != null && subDim.Width > 0 && subDim.Height > 0)
                        {
                            // 各子图独立取整并单独累加占用面积
                            int subW = (int)Math.Round(subDim.Width);
                            int subH = (int)Math.Round(subDim.Height);
                            compSubAreaSum += subW * (subH + wireSpace) * comp.Quantity;

                            // 累加有效宽度并更新最大高度与最大进深
                            sumSubWidth += subDim.Width;
                            if (subDim.Height > maxSubHeight) maxSubHeight = subDim.Height;
                            if (subDim.Depth > maxSubDepth) maxSubDepth = subDim.Depth;
                            matchedSubCount++;
                        }
                        else
                        {
                            // 记录缺失确定尺寸的具体子图纸名
                            missingSubLabels.Add(FormatDwgEntryLabel(entry.Dir, entry.Name));
                        }
                    }

                    // 将已提取到的子图尺寸汇总回填至元器件模型（用于最大进深安全校验）
                    if (matchedSubCount > 0)
                    {
                        comp.RealWidth = sumSubWidth;
                        comp.RealHeight = maxSubHeight;
                        comp.RealDepth = maxSubDepth;
                    }

                    // 仅当全部子图均成功提取到确定尺寸时才计入完整有效项
                    if (missingSubLabels.Count == 0 && matchedSubCount > 0)
                    {
                        comp.HasRealDimensions = true;
                        realDimsCount++;
                    }
                    else
                    {
                        // 存在任意缺失尺寸的子图，标记不完整并指明具体缺失的子图纸名
                        comp.HasRealDimensions = false;
                        if (dwgEntries.Count == 1)
                        {
                            calcWarnings.Add($"第 {comp.RowIndex} 行【{comp.Name} {comp.Model}】AA列图纸【{missingSubLabels[0]}】未能从 CAD 提取到确定的外形尺寸，需打开AUTOCAD！");
                        }
                        else
                        {
                            calcWarnings.Add($"第 {comp.RowIndex} 行【{comp.Name} {comp.Model}】AA列组合图纸【{comp.DwgName}】中子图【{string.Join("、", missingSubLabels)}】未能从 CAD 提取到确定的外形尺寸，需打开AUTOCAD！");
                        }
                    }
                }

                // 首个总开关特殊处理（取各子图最大高度叠加接线空间）
                if (i == 0 && mainSwitchHeight == 0)
                {
                    mainSwitchHeight = (int)Math.Round(maxSubHeight) + wireSpace;
                }
                else if (!comp.IsFireTransformer && !comp.IsCurrentTransformer)
                {
                    // 分支元件面积累加（已按各子图独立尺寸与接线空间求和）
                    totalComponentArea += compSubAreaSum;
                }
            }

            // 互感器对总开关高度加成
            if (hasFireTransformer)
            {
                mainSwitchHeight += rules.ShellRules.TransformerSpacing.FireTransformer;
            }
            if (transformerSets == 1)
            {
                mainSwitchHeight += rules.ShellRules.TransformerSpacing.OneSet;
            }
            else if (transformerSets >= 2 && transformerSets <= 5)
            {
                mainSwitchHeight += rules.ShellRules.TransformerSpacing.TwoToFiveSets;
            }
            else if (transformerSets > 5)
            {
                mainSwitchHeight += rules.ShellRules.TransformerSpacing.OverFiveSets;
            }

            // 判定是否为落地柜体
            bool isCabinet = false;
            if (maxCurrent >= rules.ShellRules.CabinetCurrentThreshold) isCabinet = true;
            if (plasticCaseCount >= 6 && maxCurrent >= 160) isCabinet = true;
            if (plasticCaseCount >= 8 && maxCurrent >= 125) isCabinet = true;

            int shellWidth = 600;
            int shellHeight = 800;
            int shellDepth = 300;
            string recommendedSize;

            // 统计整柜元器件从 DWG 文字中提取出的最大安装进深/厚度 (单位: mm)
            double maxCompDepth = scanData.Components.Where(c => c.RealDepth > 0)
                                                    .Select(c => c.RealDepth)
                                                    .DefaultIfEmpty(0.0)
                                                    .Max();
            double minRequiredDepth = 0.0;

            // 门控判定: 若箱体行 C 列已经有有效尺寸，直接锁定现有尺寸，坚决不重新计算尺寸推导
            if (scanData.HasExistingShellSize && scanData.ExistingShellWidth > 0 && scanData.ExistingShellHeight > 0)
            {
                // 直接利用现有尺寸的长与宽
                shellWidth = scanData.ExistingShellWidth;
                shellHeight = scanData.ExistingShellHeight;
                // 若现有尺寸包含深度则使用现有深度，否则按高度规则推导深度
                if (scanData.ExistingShellDepth > 0)
                {
                    shellDepth = scanData.ExistingShellDepth;
                }
                else
                {
                    shellDepth = DeriveDepthFromHeight(shellHeight, rules.ShellRules);
                }

                // 高度大于 1000mm 判定为落地柜
                if (shellHeight > 1000) isCabinet = true;
                recommendedSize = scanData.ExistingShellDepth > 0
                    ? $"{shellWidth}*{shellHeight}*{shellDepth}"
                    : $"{shellWidth}*{shellHeight}";
            }
            else
            {
                // 智能推导匹配壳体尺寸
                recommendedSize = MatchOptimalShellSize(
                    totalComponentArea,
                    isCabinet,
                    maxCurrent,
                    mainSwitchHeight,
                    rules.ShellRules
                );

                // 解析推荐壳体的宽高 (mm)
                if (recommendedSize.Contains("*"))
                {
                    var parts = recommendedSize.Split('*');
                    if (parts.Length >= 2)
                    {
                        int.TryParse(parts[0].Trim(), out shellWidth);
                        int.TryParse(parts[1].Trim(), out shellHeight);
                    }
                }
                if (shellHeight > 1000) isCabinet = true;

                // 纯高度推导箱柜基础推荐深度 (与电流彻底解耦，依据纯高度阶梯规则)
                shellDepth = DeriveDepthFromHeight(shellHeight, rules.ShellRules);

                // 核心规则联动：默认箱体深度至少要大于元器件最大高度(进深) + 60mm (防门板与导轨干涉) --硬编码--
                if (maxCompDepth > 0)
                {
                    // 计算最低安全深度门限 (元件最大深度 + 60mm 安全裕量) --硬编码--
                    minRequiredDepth = maxCompDepth + 60.0;
                    if (minRequiredDepth > shellDepth)
                    {
                        // 深度不足以关门，提升深度并靠拢到标准箱体深度阶梯库 (如 160, 180, 200, 250, 300...)
                        shellDepth = AlignToStandardDepth((int)Math.Ceiling(minRequiredDepth), rules.ShellRules);
                    }
                }
            }

            // -------------------------------------------------------------
            // 2. 铜排 (TMY) 基于 tmy.DrawIO 全新制作规则与定额计算
            // -------------------------------------------------------------
            double copperWeight = 0.0;
            // 记录铜排各分项计算公式明细列表 (主母排、垂直N排、零地排、出线分支排)
            var copperFormulaDetails = new List<string>();
            // 记录铜排各分项结构化用量明细列表 (供直接写入元器件明细区域)
            var copperDetails = new List<CopperUsageDetailItem>();

            // 提取主进线开关 (约定第一行元器件为主进线开关)
            CabinetComponentItem? mainSwitchComp = scanData.Components.Count > 0 ? scanData.Components[0] : null;
            // 主进线额定电流 (若第一行存在则取其电流，否则取整柜最大电流)
            int mainSwitchCurrent = (mainSwitchComp != null && mainSwitchComp.Current > 0) ? mainSwitchComp.Current : maxCurrent;
            // 主进线开关极数 (3P 或 4P，默认 3P)
            int mainSwitchPoleCount = mainSwitchComp != null ? mainSwitchComp.PoleCount : (mainSwitchComp?.Poles?.Contains("4") == true ? 4 : 3);

            // 统计出线/分路元器件特征 (从第 2 行开始，排除主开关)
            int branchMccbCount = 0;              // 出线塑壳断路器数量
            int branchMccbCurrentSum = 0;         // 出线塑壳断路器电流之和
            int branch4PoleMccbCount = 0;         // 出线 4 极塑壳断路器数量
            int branchTotalCurrentSum = 0;        // 出线全部元件电流之和
            // 记录大电流出线分支排按规格分组统计的字典 (Key: 规格名称, Value: (规格条目, 累计台数, 电流档位列表))
            var branchBusGroupMap = new Dictionary<string, (MainBusSpecItem SpecItem, int TotalCount, List<int> Currents)>(StringComparer.OrdinalIgnoreCase);

            // 特殊元器件匹配判定 (满足配置的特殊关键字或原有 ATS/火灾互感器标记)
            bool hasSpecialComponents = false;

            // 遍历箱柜所有元器件检查特殊元器件关键字 (双电源、ATS、火灾探测器等)
            foreach (var comp in scanData.Components)
            {
                // 检查是否命中特殊关键字列表
                if (rules.CopperRules.SpecialComponentKeywords != null)
                {
                    // 遍历配置中的每个特殊元器件关键字
                    foreach (var kw in rules.CopperRules.SpecialComponentKeywords)
                    {
                        if (string.IsNullOrWhiteSpace(kw)) continue;
                        // 匹配元件名称、型号规格、图块类别或图块名称
                        if ((!string.IsNullOrEmpty(comp.Name) && comp.Name.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0) ||
                            (!string.IsNullOrEmpty(comp.Model) && comp.Model.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0) ||
                            (!string.IsNullOrEmpty(comp.BlockCategory) && comp.BlockCategory.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0) ||
                            (!string.IsNullOrEmpty(comp.BlockName) && comp.BlockName.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0))
                        {
                            hasSpecialComponents = true;
                            break;
                        }
                    }
                }
                // 结合内建布尔标志
                if (comp.IsAts || comp.IsFireTransformer) hasSpecialComponents = true;
            }

            // 遍历出线分路元件 (从索引 1 开始，排除第 0 项主进线开关)
            for (int i = 1; i < scanData.Components.Count; i++)
            {
                var comp = scanData.Components[i];
                // 门禁过滤：只有在自定义集合内的元器件，才计算分支排与出线电流
                if (!IsComponentInPrimaryCalcSet(comp, rules.General?.PrimaryCalcComponents))
                {
                    // 非一次计算集合内的元件 (如热继电器、接触器、电涌保护器等) 直接跳过
                    continue;
                }

                // 提取单只额定电流 (电流列为空时跳过分支铜排计算)
                int compCur = comp.Current > 0 ? comp.Current : 0;
                if (compCur <= 0) continue;

                // 累加分路总电流 (额定电流 × 数量)
                branchTotalCurrentSum += compCur * Math.Max(1, comp.Quantity);

                // 判断是否为塑壳断路器 (名称或型号含塑壳，或回路电流 >= 100A 且非微断)
                bool isMccb = comp.Name.Contains("塑壳") || comp.Model.Contains("塑壳") ||
                             (!comp.Name.Contains("微断") && compCur >= 100);

                if (isMccb)
                {
                    // 累加出线塑壳台数
                    branchMccbCount += comp.Quantity;
                    // 累加出线塑壳电流总和
                    branchMccbCurrentSum += compCur * comp.Quantity;

                    // 统计极数为 4 的塑壳断路器数量
                    if (comp.PoleCount >= 4 || comp.Poles.Contains("4"))
                    {
                        branch4PoleMccbCount += comp.Quantity;
                    }

                    // 统计大电流出线分支排 (出线电流 > 设定起算门限)
                    if (compCur > rules.CopperRules.BranchMinCurrent)
                    {
                        // 核心重构：出线分支排不能按主排来，根据回路自身额定电流独立匹配母排规则表
                        var branchSpecItem = GetBusbarSpecItem(compCur, rules.CopperRules.MainBusSpecTable);
                        // 检查当前规格是否已存在于分组字典中
                        if (branchBusGroupMap.ContainsKey(branchSpecItem.Spec))
                        {
                            // 提取已有规格分组信息
                            var existing = branchBusGroupMap[branchSpecItem.Spec];
                            // 记录新出现的回路电流档位
                            if (!existing.Currents.Contains(compCur)) existing.Currents.Add(compCur);
                            // 累加该规格断路器数量
                            branchBusGroupMap[branchSpecItem.Spec] = (existing.SpecItem, existing.TotalCount + comp.Quantity, existing.Currents);
                        }
                        else
                        {
                            // 初始化并记录新规格分组
                            branchBusGroupMap[branchSpecItem.Spec] = (branchSpecItem, comp.Quantity, new List<int> { compCur });
                        }
                    }
                }
            }

            // 获取主母排规格条目与理论单重 (kg/m)
            var mainBusSpecItem = GetBusbarSpecItem(mainSwitchCurrent > 0 ? mainSwitchCurrent : maxCurrent, rules.CopperRules.MainBusSpecTable);
            // 提取主母排每米理论单重
            double mainBusWeightPerMeter = mainBusSpecItem.WeightPerMeter;

            // 计算扣除余量后的有效柜宽与有效柜高 (单位: mm)
            int effectiveWidth = Math.Max(0, shellWidth - rules.CopperRules.WidthDeduction);
            // 计算扣除余量后的有效柜高 (单位: mm)
            int effectiveHeight = Math.Max(0, shellHeight - rules.CopperRules.HeightDeduction);

            // 提取小箱零地排电流门限 (若整柜最大电流 < 该门限，判定为小箱，免计任何铜排，自动享受零地排补贴)
            int smallBoxCurrentThreshold = rules.CopperRules != null && rules.CopperRules.IStructureCurrent > 0
                ? rules.CopperRules.IStructureCurrent
                : 140; // --硬编码-- 兜底默认 140A

            // 判定是否为小箱免铜排
            bool isSmallBox = maxCurrent < smallBoxCurrentThreshold;

            // 水平母排命中标志 (作用域提升至小箱判定前供后续导线逻辑判断)
            bool hasHorizontalBus = false;
            // 垂直母排命中标志
            bool hasVerticalBus = false;

            if (isSmallBox)
            {
                // 小箱免计任何铜排 (零大母排、零垂直排、零零地排、零分支排)
                copperWeight = 0.0;
                // 记录清晰透明的小箱免排原因
                copperFormulaDetails.Add($"小箱免铜排 (整柜最大电流 {maxCurrent}A < 门限 {smallBoxCurrentThreshold}A，自动计入小箱零地排固定补贴，不计任何大铜排)");
            }
            else
            {
                // ==========================================
                // 分支一：主母排形态判定 (水平排 vs 垂直母排)
                // 依据 tmy.DrawIO 最新流程图严格执行
                // ==========================================

                // 1.1 判定是否满足水平排 (节点 5 塑壳数量 >= 门限 且 节点 6 塑壳电流和 >= 门限)
                if (branchMccbCount >= rules.CopperRules.MccbCountThreshold &&
                    branchMccbCurrentSum >= rules.CopperRules.MccbCurrentSumThreshold)
                {
                    // 满足水平排触发条件 (节点 12)
                    hasHorizontalBus = true;
                    // 判断 4 极塑壳数量是否达到门限 (节点 42: true 采用 4 根水平排，false 采用 3 根)
                    int horizontalPoleCount = (branch4PoleMccbCount >= rules.CopperRules.FourPoleMccbThreshold) ? 4 : 3;

                    // 判断当前箱柜内是否含有双电源 (ATS) 切换开关
                    bool hasDualPower = hasAts || scanData.Components.Any(c => c.IsAts ||
                        (!string.IsNullOrEmpty(c.Name) && c.Name.Contains("双电源")) ||
                        (!string.IsNullOrEmpty(c.Model) && (c.Model.Contains("双电源") || c.Model.IndexOf("ATS", StringComparison.OrdinalIgnoreCase) >= 0)));

                    // 确定单根水平主排预留加长量 (无双电源每根加 0.4 米，有双电源每根加 0.8 米)
                    // --硬编码: 默认常规加长 0.4m，双电源加长 0.8m--
                    double extraMeters = hasDualPower
                        ? (rules.CopperRules.HorizontalDualPowerExtraLength > 0 ? rules.CopperRules.HorizontalDualPowerExtraLength : 0.8)
                        : (rules.CopperRules.HorizontalExtraLength > 0 ? rules.CopperRules.HorizontalExtraLength : 0.4);
                    int extraMm = (int)Math.Round(extraMeters * 1000.0);

                    // 单根水平排展开长 (mm) = 柜宽 - 边距 + 单根预留加长量
                    int singleHorizontalBusLenMm = effectiveWidth + extraMm;
                    // 水平排总展开长度 (mm) = 单根展开长 × 排数
                    int horizontalBusLen = singleHorizontalBusLenMm * horizontalPoleCount;
                    // 计算水平排理论重量 (kg)
                    double horizWeight = (mainBusWeightPerMeter * horizontalBusLen) / 1000.0;
                    // 累加铜排总重量
                    copperWeight += horizWeight;

                    // 组装透明描述文字 (区分常规加长 0.4m 或双电源加长 0.8m)
                    string extraDesc = hasDualPower ? $"含双电源加长{extraMeters:0.##}m" : $"含常规加长{extraMeters:0.##}m";
                    // 记录透明的水平主排计算明细
                    copperFormulaDetails.Add($"水平主排 ({horizontalPoleCount}根 | {mainBusSpecItem.Spec} | {mainBusWeightPerMeter:F3}kg/m): {mainBusWeightPerMeter:F3} × [({shellWidth}-{rules.CopperRules.WidthDeduction} + {extraMm}) × {horizontalPoleCount}] / 1000 = {horizWeight:F2} KG ({extraDesc})");
                    // 水平主排单根展开长度 (单位: 米)
                    double horizSingleLenMeters = Math.Round(singleHorizontalBusLenMm / 1000.0, 2);
                    // 记录结构化水平主排明细供回写元器件明细区 (用户指示: 加上长度，如 水平主排1.08m)
                    copperDetails.Add(new CopperUsageDetailItem
                    {
                        PartName = "水平主排",
                        Spec = mainBusSpecItem.Spec,
                        Weight = Math.Round(horizWeight, 2),
                        UnitPrice = copperPrice,
                        LengthMeters = horizSingleLenMeters,
                        Remark = $"水平主排{horizSingleLenMeters:0.##}m"
                    });
                }
                // 1.2 塑壳台数不足(节点 5 false) 或 塑壳电流和不足(节点 6 false)，均流转至垂直母排判定 (节点 16)
                else if (branchTotalCurrentSum >= rules.CopperRules.BranchTotalCurrentThreshold &&
                         mainSwitchCurrent > rules.CopperRules.MainSwitchCurrentThreshold)
                {
                    // 满足垂直母排触发条件 (节点 24)
                    hasVerticalBus = true;
                    // 判断主开关极数是否为 4 极 (节点 64)
                    int vertPoleCount = (mainSwitchPoleCount >= 4) ? 4 : 3;
                    // 垂直母排单根展开长 (米) = [基准长 + 延伸系数 × (分路电流和 / 步长基数)]
                    double stepBase = rules.CopperRules.LoadExtensionStepCurrent > 0 ? (double)branchTotalCurrentSum / rules.CopperRules.LoadExtensionStepCurrent : 0;
                    // 计算垂直母排单根米数
                    double vertSingleLenMeters = rules.CopperRules.VerticalBaseLength + (rules.CopperRules.LoadExtensionRatio * stepBase);
                    // 垂直母排总长度 (米) = 单根长 × 极数
                    double vertTotalLenMeters = vertSingleLenMeters * vertPoleCount;
                    // 计算垂直母排理论重量 (kg)
                    double vertWeight = mainBusWeightPerMeter * vertTotalLenMeters;
                    // 累加铜排总重量
                    copperWeight += vertWeight;
                    // 记录垂直母排计算明细
                    copperFormulaDetails.Add($"垂直母排 ({vertPoleCount}根 | {mainBusSpecItem.Spec} | {mainBusWeightPerMeter:F3}kg/m): {mainBusWeightPerMeter:F3} × [{rules.CopperRules.VerticalBaseLength:F1} + {rules.CopperRules.LoadExtensionRatio:F2}×({branchTotalCurrentSum}/{rules.CopperRules.LoadExtensionStepCurrent})] × {vertPoleCount} = {vertWeight:F2} KG");
                    // 垂直母排单根展开长度 (单位: 米)
                    double vertSingleMeters = Math.Round(vertSingleLenMeters, 2);
                    // 记录结构化垂直母排明细供回写元器件明细区 (用户指示: 加上长度，如 垂直母排1.2m)
                    copperDetails.Add(new CopperUsageDetailItem
                    {
                        PartName = "垂直母排",
                        Spec = mainBusSpecItem.Spec,
                        Weight = Math.Round(vertWeight, 2),
                        UnitPrice = copperPrice,
                        LengthMeters = vertSingleMeters,
                        Remark = $"垂直母排{vertSingleMeters:0.##}m"
                    });
                }

                // ==========================================
                // 分支二：垂直 N 排计算 (满足特殊元件或主开关4极)
                // ==========================================
                if (hasSpecialComponents || mainSwitchPoleCount >= 4)
                {
                    // 垂直 N 排展开长度 (mm) = 柜高 - 柜高上下边距
                    int vertNBusLen = effectiveHeight;
                    // 垂直 N 排理论重量 (kg)
                    double vertNWeight = (mainBusWeightPerMeter * vertNBusLen) / 1000.0;
                    // 累加铜排重量
                    copperWeight += vertNWeight;
                    // 记录触发原因
                    string reason = hasSpecialComponents ? "包含特殊元器件" : "主开关为4极";
                    // 记录垂直 N 排计算明细
                    copperFormulaDetails.Add($"垂直N排 ({reason} | {mainBusSpecItem.Spec}): {mainBusWeightPerMeter:F3} × ({shellHeight}-{rules.CopperRules.HeightDeduction}) / 1000 = {vertNWeight:F2} KG");
                    // 垂直N排单根展开长度 (单位: 米)
                    double vertNSingleLenMeters = Math.Round(vertNBusLen / 1000.0, 2);
                    // 记录结构化垂直N排明细供回写元器件明细区 (用户指示: 加上长度，如 垂直N排2m)
                    copperDetails.Add(new CopperUsageDetailItem
                    {
                        PartName = "垂直N排",
                        Spec = mainBusSpecItem.Spec,
                        Weight = Math.Round(vertNWeight, 2),
                        UnitPrice = copperPrice,
                        LengthMeters = vertNSingleLenMeters,
                        Remark = $"垂直N排{vertNSingleLenMeters:0.##}m"
                    });
                }

                // ==========================================
                // 分支三：零地排计算 (标配 1 根宽边距排)
                // ==========================================
                if (effectiveWidth > 0)
                {
                    // 零地排展开长度 (mm) = 柜宽 - 柜宽边距
                    int groundBusLen = effectiveWidth;
                    // 零地排理论重量 (kg)
                    double groundWeight = (mainBusWeightPerMeter * groundBusLen) / 1000.0;
                    // 累加铜排重量
                    copperWeight += groundWeight;
                    // 记录零地排计算明细
                    copperFormulaDetails.Add($"零地排 (标配 | {mainBusSpecItem.Spec}): {mainBusWeightPerMeter:F3} × ({shellWidth}-{rules.CopperRules.WidthDeduction}) / 1000 = {groundWeight:F2} KG");
                    // 零地排单根展开长度 (单位: 米)
                    double groundSingleLenMeters = Math.Round(groundBusLen / 1000.0, 2);
                    // 记录结构化零地排明细供回写元器件明细区 (用户指示: 加上长度，如 零地排0.65m)
                    copperDetails.Add(new CopperUsageDetailItem
                    {
                        PartName = "零地排",
                        Spec = mainBusSpecItem.Spec,
                        Weight = Math.Round(groundWeight, 2),
                        UnitPrice = copperPrice,
                        LengthMeters = groundSingleLenMeters,
                        Remark = $"零地排{groundSingleLenMeters:0.##}m"
                    });
                }

                // ==========================================
                // 分支四：出线分支铜排计算 (根据各出线回路额定电流独立选型)
                // 规则约束：只有存在水平排时才做出线分支排；若无水平排，出线分支不做排，只能做线
                // ==========================================
                if (hasHorizontalBus && branchBusGroupMap.Count > 0)
                {
                    // 获取单台出线分支排基准展开长 (单位: 米，配置默认 1.0m)
                    double branchUnitLen = rules.CopperRules.BranchBusUnitLength > 0 ? rules.CopperRules.BranchBusUnitLength : 1.0;

                    // 遍历每个规格分组分别计算理论重量并生成透明算式
                    foreach (var kvp in branchBusGroupMap)
                    {
                        var group = kvp.Value;
                        // 分项理论重量 (kg) = 台数 × 单台基准长 × 对应规格理论每米单重
                        double groupWeight = group.TotalCount * branchUnitLen * group.SpecItem.WeightPerMeter;
                        // 累加铜排总重量
                        copperWeight += groupWeight;
                        // 汇总涉及的回路额定电流描述 (如 "160" 或 "125/160")
                        string currentDesc = string.Join("/", group.Currents);
                        // 记录该规格出线分支排的透明推导算式
                        copperFormulaDetails.Add($"出线分支排 (出线{currentDesc}A共{group.TotalCount}台 | {group.SpecItem.Spec} | {group.SpecItem.WeightPerMeter:F3}kg/m): {group.TotalCount}台 × {branchUnitLen:F1}m × {group.SpecItem.WeightPerMeter:F3}kg/m = {groupWeight:F2} KG");
                        // 出线分支排单台基准长 (单位: 米)
                        double branchSingleLenMeters = Math.Round(branchUnitLen, 2);
                        // 记录结构化分支排明细供回写元器件明细区 (用户指示: 加上长度，如 分支排1m)
                        copperDetails.Add(new CopperUsageDetailItem
                        {
                            PartName = "分支排",
                            Spec = group.SpecItem.Spec,
                            Weight = Math.Round(groupWeight, 2),
                            UnitPrice = copperPrice,
                            LengthMeters = branchSingleLenMeters,
                            Remark = $"分支排{branchSingleLenMeters:0.##}m"
                        });
                    }
                }
            }

            // 铜排重量四舍五入保留 1 位小数
            copperWeight = Math.Round(copperWeight, 1);
            // 构造铜排写入单元格的数量公式
            string copperQtyFormula = copperWeight > 0 ? $"=ROUND({copperWeight}*{xishu}*1,1)" : string.Empty;

            // -------------------------------------------------------------
            // 3. 辅材计算 (一次连接导线 + 二次元件接线辅材 + 结构补贴)
            // -------------------------------------------------------------
            double auxiliaryCost = rules.AuxRules.BaseFee;

            // 记录一次导线用量明细字典 (规格名称 -> 用量明细实体)
            var primaryWireMap = new Dictionary<string, PrimaryWireUsageItem>(StringComparer.OrdinalIgnoreCase);

            // 获取一次导线长度计算配置对象
            var wireLenCfg = rules.AuxRules.WireLengthConfig ?? new PrimaryWireLengthConfig();

            // 一次连接导线垂直基准高度计算 (基础垂直预留 + 元器件映射表规则加成，单柜每类去重只加一次)
            int verticalLength = wireLenCfg.BaseVerticalHeight;
            // 校验配置中的映射规则列表有效性
            if (wireLenCfg.ExtraHeightRules != null && wireLenCfg.ExtraHeightRules.Count > 0)
            {
                // 遍历每条垂直高度加成规则条目
                foreach (var rule in wireLenCfg.ExtraHeightRules)
                {
                    // 忽略空关键字或无效高度增量
                    if (string.IsNullOrWhiteSpace(rule.Keyword) || rule.ExtraHeight <= 0) continue;
                    // 检查当前箱柜中是否包含匹配该关键字的元器件 (单柜同类元件去重，无论多少只/套仅累加一次)
                    bool isHit = scanData.Components.Any(c =>
                        (!string.IsNullOrEmpty(c.Name) && c.Name.IndexOf(rule.Keyword, StringComparison.OrdinalIgnoreCase) >= 0) ||
                        (!string.IsNullOrEmpty(c.Model) && c.Model.IndexOf(rule.Keyword, StringComparison.OrdinalIgnoreCase) >= 0));
                    // 若命中规则项，单柜叠加一次加成高度
                    if (isHit)
                    {
                        verticalLength += rule.ExtraHeight;
                    }
                }
            }
            else
            {
                // 兼容历史老版本配置兜底
                if (hasFireTransformer) verticalLength += wireLenCfg.FireTransformerExtraHeight;
                if (transformerSets > 0) verticalLength += wireLenCfg.NormalTransformerExtraHeight;
            }

            // 提取柜高比例参数 (落地柜与配电箱柜高折算系数)
            double cabHeightFactor = wireLenCfg.CabinetHeightFactor > 0 ? wireLenCfg.CabinetHeightFactor : 0.4;
            // 配电箱柜高比例系数
            double boxHeightFactor = wireLenCfg.BoxHeightFactor > 0 ? wireLenCfg.BoxHeightFactor : 0.3;
            // 配电箱导线裕量放大系数
            double boxMargin = wireLenCfg.BoxLengthMargin > 0 ? wireLenCfg.BoxLengthMargin : 1.05;
            // 预计算单根一次导线推导长度 (米)，确保总量汇总与逐行 T 列分摊口径严格一致
            double singlePrimaryWireMeters = shellHeight >= wireLenCfg.CabinetMinHeight
                ? (shellWidth * wireLenCfg.CabinetWidthFactor + shellHeight * cabHeightFactor + verticalLength) * wireLenCfg.CabinetLengthMargin / 1000.0
                : (shellWidth * wireLenCfg.BoxWidthFactor + shellHeight * boxHeightFactor + verticalLength) * boxMargin / 1000.0;

            // 遍历各电流回路计算一次配线用量
            foreach (var kvp in currentWireMap)
            {
                int cur = kvp.Key;
                int wireCount = kvp.Value;
                // 核心规则联动：若有水平排，电流小于分支门限计算一次导线 (大电流走分支铜排)；
                // 若无水平排，出线分支不做排只能做线，因此所有电流回路全部走一次导线！
                if (!hasHorizontalBus || cur < rules.CopperRules.BranchMinCurrent)
                {
                    // 匹配对应电流的一次线规格与单价
                    var specItem = FindPrimaryWireSpec(cur, rules.AuxRules.PrimaryWireSpecTable);
                    string specName = specItem.Spec;
                    double pricePerMeter = specItem.PricePerMeter;
                    double crossSection = specItem.CrossSection;

                    // 根据线头数与单根折算长度计算一次导线消耗米数
                    double wireLenMeters = wireCount * singlePrimaryWireMeters;

                    // 累加该规格导线的消耗米数
                    if (primaryWireMap.ContainsKey(specName))
                    {
                        primaryWireMap[specName].LengthMeters += wireLenMeters;
                    }
                    else
                    {
                        primaryWireMap[specName] = new PrimaryWireUsageItem
                        {
                            Spec = specName,
                            CrossSection = crossSection,
                            LengthMeters = wireLenMeters,
                            PricePerMeter = pricePerMeter,
                            SubtotalCost = 0
                        };
                    }
                }
            }

            // 按出线元器件行逐行计算一次导线价格（用于写入元器件区 T 列）
            for (int i = 1; i < scanData.Components.Count; i++)
            {
                var comp = scanData.Components[i];
                // 校验该元件是否属于一次导线计算集合且需要走线（未走分支铜排）
                bool inPrimarySet = IsComponentInPrimaryCalcSet(comp, rules.General?.PrimaryCalcComponents);
                if (inPrimarySet && comp.Current > 0 && !comp.IsFireTransformer && !comp.IsCurrentTransformer &&
                    (!hasHorizontalBus || comp.Current < rules.CopperRules.BranchMinCurrent))
                {
                    // 按所在行极数 × 数量统计线头数
                    int rowWireCount = comp.PoleCount * comp.Quantity;
                    if (rowWireCount > 0)
                    {
                        // 依据该行额定电流匹配线规单价并累加该行合计导线费用
                        double rowWireMeters = rowWireCount * singlePrimaryWireMeters;
                        var rowSpecItem = FindPrimaryWireSpec(comp.Current, rules.AuxRules.PrimaryWireSpecTable);
                        comp.RowWireCost += rowWireMeters * rowSpecItem.PricePerMeter;
                    }
                }
            }

            // -------------------------------------------------------------
            // 固定长度元器件接线导线计算 (短跳线免计算箱体宽高，如接触器 300mm)
            // -------------------------------------------------------------
            if (rules.AuxRules.FixedLengthRules != null && rules.AuxRules.FixedLengthRules.Count > 0)
            {
                // 遍历箱柜所有出线分路元件 (排除主进线总开关)
                for (int i = 1; i < scanData.Components.Count; i++)
                {
                    var comp = scanData.Components[i];
                    // 检查是否命中固定长度映射规则列表
                    var hitRule = rules.AuxRules.FixedLengthRules.FirstOrDefault(r =>
                        !string.IsNullOrWhiteSpace(r.Keyword) && (
                            (!string.IsNullOrEmpty(comp.Name) && comp.Name.IndexOf(r.Keyword, StringComparison.OrdinalIgnoreCase) >= 0) ||
                            (!string.IsNullOrEmpty(comp.Model) && comp.Model.IndexOf(r.Keyword, StringComparison.OrdinalIgnoreCase) >= 0)
                        ));

                    // 若命中规则条目且长度有效
                    if (hitRule != null && hitRule.FixedLengthMm > 0)
                    {
                        // 提取该元件的有效额定电流 (用于匹配导线规格截面)
                        int compCurrent = comp.Current > 0 ? comp.Current : 25;
                        // 匹配对应电流档位的一次导线规格
                        var specItem = FindPrimaryWireSpec(compCurrent, rules.AuxRules.PrimaryWireSpecTable);
                        // 获取元件极数 (默认 3 极)
                        int poleCount = comp.PoleCount > 0 ? comp.PoleCount : 3;
                        // 获取元件数量
                        int qty = Math.Max(1, comp.Quantity);
                        // 计算短跳线总长度 (米) = 数量 × 极数 × (固定毫米数 / 1000)
                        double fixedWireMeters = qty * poleCount * (hitRule.FixedLengthMm / 1000.0);
                        // 同步累加至该元器件行的合计导线费用（用于 T 列回写）
                        comp.RowWireCost += fixedWireMeters * specItem.PricePerMeter;

                        // 累加到对应线径规格的一次导线用量明细中
                        if (primaryWireMap.ContainsKey(specItem.Spec))
                        {
                            primaryWireMap[specItem.Spec].LengthMeters += fixedWireMeters;
                        }
                        else
                        {
                            primaryWireMap[specItem.Spec] = new PrimaryWireUsageItem
                            {
                                Spec = specItem.Spec,
                                CrossSection = specItem.CrossSection,
                                LengthMeters = fixedWireMeters,
                                PricePerMeter = specItem.PricePerMeter,
                                SubtotalCost = 0
                            };
                        }
                    }
                }
            }

            // 汇总一次导线总费用并生成用量明细列表
            var primaryWireDetails = new List<PrimaryWireUsageItem>();
            foreach (var kvp in primaryWireMap)
            {
                var item = kvp.Value;
                // 保留 1 位小数
                item.LengthMeters = Math.Round(item.LengthMeters, 1);
                // 计算该线规金额小计
                item.SubtotalCost = Math.Round(item.LengthMeters * item.PricePerMeter, 1);
                // 累加到辅材总费用
                auxiliaryCost += item.SubtotalCost;
                primaryWireDetails.Add(item);
            }

            // 固定基础补贴费用核算 (仅包含保留在计费区的固定基础补贴部分)
            double fixedAuxCost = rules.AuxRules.BaseFee;
            // 小箱小零地排补贴 (最大电流 < 设定门限时补贴，且不计大铜排)
            if (maxCurrent < smallBoxCurrentThreshold)
            {
                // 计入辅材总费用
                auxiliaryCost += rules.AuxRules.SmallBoxGroundBarFee;
                // 计入固定补贴保留费用
                fixedAuxCost += rules.AuxRules.SmallBoxGroundBarFee;
            }
            // 高柜辅材补贴 (高度 > 1500mm)
            if (shellHeight > 1500)
            {
                // 计入辅材总费用
                auxiliaryCost += rules.AuxRules.HighCabinetExtraFee;
                // 计入固定补贴保留费用
                fixedAuxCost += rules.AuxRules.HighCabinetExtraFee;
            }

            // -------------------------------------------------------------
            // 二次方案参数对接：从本地数据库查询二次方案并计算二次配线与装配工价
            // -------------------------------------------------------------
            List<SecondarySchemeEntity> allSchemes;
            try
            {
                // 一次性加载本地全量二次方案以供快速匹配
                allSchemes = PersonalComponentDbService.GetAllSecondarySchemes() ?? new List<SecondarySchemeEntity>();
            }
            catch (Exception exScheme)
            {
                // 异常安全兜底防崩溃
                LogHelper.WriteLog($"[CabinetAuxCalc] 获取二次方案列表异常: {exScheme.Message}");
                allSchemes = new List<SecondarySchemeEntity>();
            }

            // 记录命中的二次方案计算明细列表
            var secondarySchemeDetails = new List<SecondarySchemeCalcItem>();
            // 记录未绑定的二次元件组提示
            var unboundGroupWarnings = new List<string>();

            // 二次配线每米单价 (单位: 元/米，配置优先，默认 0.8) --硬编码--
            double secWirePrice = rules.AuxRules.SecondaryWirePrice > 0 ? rules.AuxRules.SecondaryWirePrice : 0.8;
            // 二次跨门柜宽折算系数 (默认 0.8) --硬编码--
            double secWidthFactor = rules.AuxRules.SecondaryWidthFactor > 0 ? rules.AuxRules.SecondaryWidthFactor : 0.8;
            // 二次跨门柜高比例折算系数 (默认 0.3) --硬编码--
            double secHeightFactor = rules.AuxRules.SecondaryHeightFactor > 0 ? rules.AuxRules.SecondaryHeightFactor : 0.3;
            // 二次端头走向预留裕量 (单位: mm，默认 300) --硬编码--
            int secMarginLen = rules.AuxRules.SecondaryMarginLength > 0 ? rules.AuxRules.SecondaryMarginLength : 300;

            // 单根跨门二次线基准推导长度 (单位: 米，综合柜宽与柜高比例以及端头走向余量)
            double secSingleWireLen = Math.Round((shellWidth * secWidthFactor + shellHeight * secHeightFactor + secMarginLen) / 1000.0, 2);
            if (secSingleWireLen <= 0) secSingleWireLen = 1.0;

            // 遍历箱柜元器件行，优先识别第 32 列绑定方案或二次元件组
            foreach (var comp in scanData.Components)
            {
                // 若既非元件组且未绑定回路代号，则跳过二次方案匹配
                if (!comp.IsComponentGroup && string.IsNullOrWhiteSpace(comp.BoundDwgCode))
                {
                    continue;
                }

                // 执行二次方案匹配：优先回路代号、次选CAD图名、再选方案名/型号
                SecondarySchemeEntity? matchedScheme = null;
                if (!string.IsNullOrWhiteSpace(comp.BoundDwgCode) && allSchemes.Count > 0)
                {
                    string bound = comp.BoundDwgCode.Trim();
                    // 1. 匹配适用回路代号
                    matchedScheme = allSchemes.FirstOrDefault(s => s.ApplicableCodes != null &&
                        s.ApplicableCodes.Any(c => string.Equals(c, bound, StringComparison.OrdinalIgnoreCase)));

                    // 2. 匹配 CAD 图纸名称 (去除后缀对比)
                    if (matchedScheme == null)
                    {
                        string pureBound = Path.GetFileNameWithoutExtension(bound);
                        matchedScheme = allSchemes.FirstOrDefault(s =>
                            string.Equals(Path.GetFileNameWithoutExtension(s.CadDrawingName), pureBound, StringComparison.OrdinalIgnoreCase));
                    }

                    // 3. 匹配方案名称
                    if (matchedScheme == null)
                    {
                        matchedScheme = allSchemes.FirstOrDefault(s =>
                            string.Equals(s.SchemeName, bound, StringComparison.OrdinalIgnoreCase) || s.SchemeName.Contains(bound));
                    }
                }

                // 4. 若第 32 列为空，但标记为元件组，尝试用型号去*号模糊匹配
                if (matchedScheme == null && comp.IsComponentGroup && !string.IsNullOrWhiteSpace(comp.Model) && allSchemes.Count > 0)
                {
                    string cleanModel = comp.Model.TrimStart('*').Trim();
                    if (!string.IsNullOrWhiteSpace(cleanModel))
                    {
                        matchedScheme = allSchemes.FirstOrDefault(s =>
                            (s.ApplicableCodes != null && s.ApplicableCodes.Any(c => c.IndexOf(cleanModel, StringComparison.OrdinalIgnoreCase) >= 0)) ||
                            s.SchemeName.IndexOf(cleanModel, StringComparison.OrdinalIgnoreCase) >= 0);
                    }
                }

                // 若命中二次方案，计算该方案对应的二次配线与人工费
                if (matchedScheme != null)
                {
                    // 元件行 F 列套数（人工费仍按 F 列数量乘算）
                    int qty = Math.Max(1, comp.Quantity);
                    // 二次导线有效套数：若方案勾选“只调一次”则强制按 1 计，不乘 F 列数量
                    int wireQty = matchedScheme.OnlyOnce ? 1 : qty;

                    // 单套回路二次导线推导长度 (米) = 方案跨门根数 × 单根米数
                    double singleCircuitWireLen = Math.Round(matchedScheme.CrossDoorCount * secSingleWireLen, 1);
                    // 该回路二次导线累计推导总长度 (米) = 单套米数 × 导线有效套数
                    double totalCircuitWireLen = Math.Round(singleCircuitWireLen * wireQty, 1);

                    // 计算方案级二次跨门线辅材费 (元) = 累计总米数 × 线单价
                    double circuitWireCost = Math.Round(totalCircuitWireLen * secWirePrice, 1);
                    auxiliaryCost += circuitWireCost;
                    // 同步累加至该二次元件组行的合计导线费用（用于 T 列回写）
                    comp.RowWireCost += circuitWireCost;

                    // 计算方案级二次装配与接线人工工费 (元) = 单套工价 × 套数
                    double circuitLaborCost = Math.Round(matchedScheme.LaborCost * qty, 1);

                    // 记录计算明细项供前端展示与核对
                    secondarySchemeDetails.Add(new SecondarySchemeCalcItem
                    {
                        SchemeId = matchedScheme.Id,
                        SchemeName = matchedScheme.SchemeName,
                        CircuitCode = !string.IsNullOrWhiteSpace(comp.BoundDwgCode) ? comp.BoundDwgCode : comp.Model,
                        Quantity = qty,
                        CrossDoorCount = matchedScheme.CrossDoorCount,
                        SingleWireLength = singleCircuitWireLen,
                        TotalWireLength = totalCircuitWireLen,
                        WireCost = circuitWireCost,
                        UnitLaborCost = matchedScheme.LaborCost,
                        LaborCost = circuitLaborCost,
                        // 传递“只调一次”标记供前端展示与跨门根数汇总口径统一
                        OnlyOnce = matchedScheme.OnlyOnce,
                        // 传递方案单套元器件总价格供前端卡片与明细表展示
                        SingleMaterialCost = Math.Round(matchedScheme.TotalMaterialCost, 2)
                    });

                    // 记录二次元件组 Excel 回填参数 (仅对通过 AF 列第 32 列绑定了图号的行执行精准回写)
                    if (!string.IsNullOrWhiteSpace(comp.BoundDwgCode))
                    {
                        // 标记已命中二次方案
                        comp.HasMatchedSecondaryScheme = true;
                        // G 列写入单套二次材料单价 (如 8.1)
                        comp.SecondaryPrice = Math.Round(matchedScheme.TotalMaterialCost, 2);
                        // S 列写入各元件组单套人工工价单价 (不再乘以数量，单价化)
                        comp.SecondaryLaborUnitPrice = Math.Round(matchedScheme.LaborCost, 2);
                        // 记录方案装配工费小计供总人工费累加
                        comp.SecondaryLaborCost = circuitLaborCost;
                        // AA 列写入二次排布图名称 (取自方案 groupName)
                        comp.SecondaryLayoutName = matchedScheme.GroupName ?? string.Empty;
                    }
                }
                else
                {
                    // 记录未绑定方案的提示警告
                    string codeDesc = !string.IsNullOrWhiteSpace(comp.BoundDwgCode) ? comp.BoundDwgCode : comp.Model;
                    if (!string.IsNullOrWhiteSpace(codeDesc) && !unboundGroupWarnings.Contains(codeDesc))
                    {
                        unboundGroupWarnings.Add(codeDesc);
                    }
                }
            }

            // 统一将各元器件行累计导线费用四舍五入保留 2 位小数
            foreach (var comp in scanData.Components)
            {
                // 仅对存在导线费用的行执行保留 2 位小数处理
                if (comp.RowWireCost > 0)
                {
                    comp.RowWireCost = Math.Round(comp.RowWireCost, 2);
                }
            }

            auxiliaryCost = Math.Round(auxiliaryCost, 1);
            string auxFormula = $"=ROUND({auxiliaryCost}*{xishu}*1,1)";
            // 核算固定基础补贴保留公式 (若有固定补贴则生成算式，否则为空)
            fixedAuxCost = Math.Round(fixedAuxCost, 1);
            // 生成固定补贴保留公式字符串
            string fixedAuxFormula = fixedAuxCost > 0 ? $"=ROUND({fixedAuxCost}*{xishu}*1,1)" : string.Empty;

            // -------------------------------------------------------------
            // 4. 人工费计算 (箱体平铺面积制作工价 + 绑定的二次方案装配工费)
            // -------------------------------------------------------------
            double widthDm = shellWidth / 100.0;
            double heightDm = shellHeight / 100.0;
            string areaLaborFormula;

            // 预留回路打折判定的断路器台数上限门限 (从配置中动态获取，默认 3 台)
            int maxBreakersThreshold = rules.LaborRules != null && rules.LaborRules.ReservedMaxBreakersThreshold > 0
                ? rules.LaborRules.ReservedMaxBreakersThreshold
                : 3; // --硬编码-- 兜底默认 3 台
            // 判定是否同时满足含预留回路且整柜断路器数量未超门限
            bool isReservedDiscounted = hasReserved && totalShuntBreakers <= maxBreakersThreshold;

            if (isReservedDiscounted)
            {
                areaLaborFormula = $"{widthDm:F1}*{heightDm:F1}*{rules.LaborRules.AreaBaseRate:F2}*{rules.LaborRules.ReservedCircuitDiscount:F1}";
            }
            else
            {
                areaLaborFormula = $"{widthDm:F1}*{heightDm:F1}*{rules.LaborRules.AreaBaseRate:F2}";
            }

            // 基础壳体制作工价
            double totalLaborCost = (widthDm * heightDm * rules.LaborRules.AreaBaseRate) * (isReservedDiscounted ? rules.LaborRules.ReservedCircuitDiscount : 1.0);
            List<string> laborTerms = new List<string> { areaLaborFormula };

            // 累加命中的二次方案装配工价
            foreach (var secItem in secondarySchemeDetails)
            {
                if (secItem.UnitLaborCost > 0)
                {
                    // 追加至算式表达式 (若套数大于1则展示 乘套数)
                    if (secItem.Quantity > 1)
                    {
                        laborTerms.Add($"{secItem.UnitLaborCost:F1}*{secItem.Quantity}");
                    }
                    else
                    {
                        laborTerms.Add($"{secItem.UnitLaborCost:F1}");
                    }
                    // 累加人工总额
                    totalLaborCost += secItem.LaborCost;
                }
            }

            string combinedLaborExpr = string.Join("+", laborTerms);
            string laborFormula = $"=ROUND(({combinedLaborExpr})*{xishu}*{taxRatio},1)";
            totalLaborCost = Math.Round(totalLaborCost * xishu * taxRatio, 1);

            // 计算箱体所在行 S 列动态人工算式: 长度*宽度*2.95/10000 (如 =ROUND(1000*2200*2.95/10000, 1))
            double shellLaborRate = rules.LaborRules != null ? rules.LaborRules.AreaBaseRate : 2.95;
            string shellLaborFormula = $"=ROUND({shellWidth}*{shellHeight}*{shellLaborRate:F2}/10000,1)";
            double shellLaborCost = Math.Round((shellWidth * shellHeight * shellLaborRate) / 10000.0, 1);

            // 汇总二次导线全局统计指标（“只调一次”方案跨门总根数同步按 1 计）
            double totalCrossDoor = secondarySchemeDetails.Sum(s => s.CrossDoorCount * (s.OnlyOnce ? 1 : s.Quantity));
            double totalSecWireLength = Math.Round(secondarySchemeDetails.Sum(s => s.TotalWireLength), 1);

            // 组合推导说明描述
            string sizeDescTag = scanData.HasExistingShellSize ? " [已锁定现有尺寸]" : "";
            string desc = $"推导完成: 最大电流 {maxCurrent}A, 判定为{(isCabinet ? "落地柜" : "配电箱")},{sizeDescTag} 尺寸 {recommendedSize}";
            // 若成功匹配到 CAD 真实尺寸，在描述中显式标明
            if (realDimsCount > 0)
            {
                desc += $" | 已采用 {realDimsCount} 项元件 CAD 真实尺寸";
            }
            // 若存在文字提取的安装深度，标明安全裕量约束
            if (maxCompDepth > 0)
            {
                desc += $" (元件最大进深: {maxCompDepth:F0}mm, 安全深度门限(+60mm): {minRequiredDepth:F0}mm, 匹配推荐深度: {shellDepth}mm)";
            }
            if (secondarySchemeDetails.Count > 0)
            {
                double totalSecLabor = secondarySchemeDetails.Sum(s => s.LaborCost);
                desc += $" | 已命中 {secondarySchemeDetails.Count} 项二次方案(跨门线共{totalCrossDoor:F0}根, 推导总长{totalSecWireLength:F1}米, 二次工价{totalSecLabor:F1}元)";
            }
            if (unboundGroupWarnings.Count > 0)
            {
                desc += $" | 提示: [{string.Join(", ", unboundGroupWarnings)}] 未绑定二次方案";
            }
            if (calcWarnings.Count > 0)
            {
                desc += $" | ⚠️ 存在 {calcWarnings.Count} 项警示(未填电流或未获取确定CAD尺寸，严禁经验估算)";
            }

            // -------------------------------------------------------------
            // 5. 批量壳体价格与规格智能核算 (基于面数与高度阶梯决策法，解耦纯尺寸推导)
            // -------------------------------------------------------------
            // 依据箱柜名称关键词/默认基准材质、高度阶梯板厚及封闭箱体面数核算钣金单价
            var shellPriceRes = CalculateShellPrice(scanData.CabinetName, shellWidth, shellHeight, shellDepth, isCabinet, rules);

            // 构造并返回结果模型
            return new CabinetCalcResult
            {
                CabinetName = scanData.CabinetName,
                DetRow = scanData.DetRow,
                SubsumRow = scanData.SubsumRow,
                TolsumRow = scanData.TolsumRow,
                ComponentArea = Math.Round(totalComponentArea, 0),
                MaxCurrent = maxCurrent,
                IsCabinet = isCabinet,
                RecommendedShellSize = recommendedSize,
                RecommendedShellDepth = shellDepth,
                RecommendedShellSizeFull = $"{shellWidth}*{shellHeight}*{shellDepth}",
                RecommendedShellModel = shellPriceRes.Model,
                RecommendedShellUnitPrice = shellPriceRes.UnitPrice,
                RecommendedShellExpandedArea = shellPriceRes.Area,
                RecommendedShellMaterial = shellPriceRes.Material,
                RecommendedShellThickness = shellPriceRes.Thickness,
                CopperWeight = copperWeight,
                CopperQtyFormula = copperQtyFormula,
                AuxiliaryCost = auxiliaryCost,
                AuxiliaryFormula = auxFormula,
                LaborCost = totalLaborCost,
                LaborFormula = laborFormula,
                ShellLaborFormula = shellLaborFormula,
                ShellLaborCost = shellLaborCost,
                IsUsingExistingShellSize = scanData.HasExistingShellSize,
                PrimaryWireDetails = primaryWireDetails,
                SecondarySchemeDetails = secondarySchemeDetails,
                SecondarySingleWireLength = secSingleWireLen,
                SecondaryTotalWireCount = totalCrossDoor,
                SecondaryTotalWireLength = totalSecWireLength,
                CopperFormulaDetails = copperFormulaDetails,
                // 铜排各分项结构化明细列表
                CopperDetails = copperDetails,
                // 固定基础辅材补贴金额 (保留在计费区)
                FixedAuxiliaryCost = fixedAuxCost,
                // 固定基础辅材补贴金额公式
                FixedAuxiliaryFormula = fixedAuxFormula,
                Description = desc,
                Warnings = calcWarnings,
                MaxComponentDepth = maxCompDepth,
                MinRequiredDepth = minRequiredDepth,
                RealDimensionsCount = realDimsCount
            };
        }

        /// <summary>
        /// 将最低要求深度向上靠拢对齐到标准箱体常用深度阶梯库 (如 160, 180, 200, 250, 300, 350, 400...)
        /// </summary>
        /// <param name="minDepth">最低安全深度要求 (mm)</param>
        /// <param name="shellRules">壳体规则配置</param>
        /// <returns>对齐后的标准深度数值 (mm)</returns>
        private static int AlignToStandardDepth(int minDepth, ShellConfig shellRules)
        {
            // 默认常用工业标准深度候选集合 (从小到大排序) --硬编码: 常用深度阶梯--
            var candidates = new SortedSet<int> { 120, 140, 160, 180, 200, 220, 250, 300, 350, 400, 500, 600, 800, 1000, 1200 };

            // 若配置中定义了纯高度深度推荐规则，合并其设定的深度候选
            if (shellRules?.HeightDepthGradients != null)
            {
                foreach (var g in shellRules.HeightDepthGradients)
                {
                    if (g.Depth > 0) candidates.Add(g.Depth);
                    if (g.CandidateDepths != null)
                    {
                        foreach (var cd in g.CandidateDepths) if (cd > 0) candidates.Add(cd);
                    }
                }
            }

            // 遍历寻找首个能够满足最小安全深度要求的标准阶梯
            foreach (var d in candidates)
            {
                if (d >= minDepth)
                {
                    return d;
                }
            }
            // 若超出已知最大阶梯，则返回自身
            return minDepth;
        }

        /// <summary>
        /// 判定元器件是否属于参与一次导线与铜排计算的自定义集合
        /// </summary>
        /// <param name="comp">元器件条目</param>
        /// <param name="allowedKeywords">允许的关键字列表</param>
        /// <returns>是否命中集合</returns>
        public static bool IsComponentInPrimaryCalcSet(CabinetComponentItem comp, List<string>? allowedKeywords)
        {
            // 校验元件有效性
            if (comp == null) return false;
            // 若未配置或列表为空，使用默认一次元件关键字列表兜底 --硬编码--
            if (allowedKeywords == null || allowedKeywords.Count == 0)
            {
                // 默认包含主流断路器与开关关键字
                allowedKeywords = new List<string> { "塑壳断路器", "塑壳", "微断", "小型断路器", "断路器", "隔离开关", "负荷开关", "框架断路器", "双电源", "ATS" };
            }
            // 遍历配置中的每个有效关键字
            foreach (var kw in allowedKeywords)
            {
                // 忽略空白关键字
                if (string.IsNullOrWhiteSpace(kw)) continue;
                // 逐项匹配元件名称、型号规格、图块类别或图块名称
                if ((!string.IsNullOrEmpty(comp.Name) && comp.Name.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0) ||
                    (!string.IsNullOrEmpty(comp.Model) && comp.Model.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0) ||
                    (!string.IsNullOrEmpty(comp.BlockCategory) && comp.BlockCategory.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0) ||
                    (!string.IsNullOrEmpty(comp.BlockName) && comp.BlockName.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    // 命中一次计算集合
                    return true;
                }
            }
            // 未匹配任何一次元件关键字
            return false;
        }

        /// <summary>
        /// 统一执行壳体行回写（计费区与元器件区共享完全一致的列写入与公式联动逻辑）
        /// </summary>
        /// <param name="matrix">区域二维公式矩阵 (至少覆盖 A 至 S 列)</param>
        /// <param name="r">矩阵行索引 (1-based)</param>
        /// <param name="currentPhysRow">工作表真实物理行号</param>
        /// <param name="scanData">箱柜扫描定位数据</param>
        /// <param name="result">推导计算结果</param>
        private static void ApplyShellRowWriteBack(object[,] matrix, int r, int currentPhysRow, CabinetScanData scanData, CabinetCalcResult result)
        {
            // 若没有既有尺寸才写入推荐型号；若已有尺寸则保护原有规格不覆盖 (PZ30模数箱更新不受此限)
            if (!scanData.HasExistingShellSize || result.IsPz30DigitModel || string.IsNullOrWhiteSpace(matrix[r, 3]?.ToString()))
            {
                // 优先取推荐全型号，其次取完整尺寸或基础尺寸
                string shellModel = !string.IsNullOrWhiteSpace(result.RecommendedShellModel)
                    ? result.RecommendedShellModel
                    : (!string.IsNullOrWhiteSpace(result.RecommendedShellSizeFull) ? result.RecommendedShellSizeFull : result.RecommendedShellSize);
                // C 列写入规格型号
                matrix[r, 3] = shellModel;
            }
            // E 列写入单位 (默认 "台") --硬编码--
            matrix[r, 5] = "台";
            // F 列检查数量 (若原数量为空或为0，则默认补 1) --硬编码--
            if (matrix[r, 6] == null || string.IsNullOrWhiteSpace(matrix[r, 6].ToString()) || Convert.ToString(matrix[r, 6]) == "0")
            {
                matrix[r, 6] = 1;
            }
            // 用户指示: 壳体价格统一填在 M 列，并通过标准公式联动单价与总价
            if (result.RecommendedShellUnitPrice > 0)
            {
                // M 列 (第 13 列): 统一填入壳体核算单价/表价 (价格统一填在 M 列)
                matrix[r, 13] = Math.Round(result.RecommendedShellUnitPrice, 2);
                // L 列 (第 12 列): 加价系数若为空则默认补 1 --硬编码: 默认系数--
                if (matrix[r, 12] == null || string.IsNullOrWhiteSpace(matrix[r, 12].ToString()))
                {
                    matrix[r, 12] = 1;
                }
                // N 列 (第 14 列): 采购折扣系数若为空则默认补 1 --硬编码: 默认折扣--
                if (matrix[r, 14] == null || string.IsNullOrWhiteSpace(matrix[r, 14].ToString()))
                {
                    matrix[r, 14] = 1;
                }
                // G 列 (第 7 列): 销售单价联动标准公式 =IF(AND(B="",C=""),"",ROUND(M*L*N,2))
                matrix[r, 7] = $"=IF(AND(B{currentPhysRow}=\"\",C{currentPhysRow}=\"\"),\"\",ROUND(M{currentPhysRow}*L{currentPhysRow}*N{currentPhysRow},2))";
                // H 列 (第 8 列): 销售总价联动标准公式 =ROUND(F*G, 2)
                matrix[r, 8] = $"=ROUND(F{currentPhysRow}*G{currentPhysRow}, 2)";
                // J 列 (第 10 列): 成本单价联动公式 =IF(AND(B="",C=""),"",ROUND(M*N,2))
                matrix[r, 10] = $"=IF(AND(B{currentPhysRow}=\"\",C{currentPhysRow}=\"\"),\"\",ROUND(M{currentPhysRow}*N{currentPhysRow},2))";
                // K 列 (第 11 列): 成本总价联动公式 =ROUND(F*J, 2)
                matrix[r, 11] = $"=ROUND(F{currentPhysRow}*J{currentPhysRow}, 2)";
            }
            // S 列写入箱体制作人工动态算式 (长度*宽度*2.95/10000)
            if (!string.IsNullOrWhiteSpace(result.ShellLaborFormula))
            {
                matrix[r, 19] = result.ShellLaborFormula;
            }
        }

        /// <summary>
        /// 将智能推导结果回写至当前分类工作表 (壳体、辅材、人工双区查找，铜排填入元器件最末行)
        /// </summary>
        /// <param name="ws">目标工作表</param>
        /// <param name="scanData">箱柜扫描定位数据</param>
        /// <param name="result">推导计算结果</param>
        /// <param name="rules">规则配置</param>
        /// <returns>操作是否成功</returns>
        public static bool WriteCabinetCalcResultToSheet(Worksheet ws, CabinetScanData scanData, CabinetCalcResult result, QuotationRules rules)
        {
            // 校验基础对象有效性
            if (ws == null || scanData == null || result == null) return false;
            // 若规则为空，加载默认规则配置
            if (rules == null) rules = LoadQuotationRules();

            try
            {
                // 获取箱柜基本物理行号
                int detRow = scanData.DetRow;
                int subsumRow = scanData.SubsumRow;
                int tolsumRow = scanData.TolsumRow;
                int compStartRow = scanData.CompStartRow;

                // 提取用户配置的各项回写匹配名称 (为空时默认兜底) --硬编码--
                string shellMatchName = rules.ShellRules.ShellMatchName?.Trim() ?? "箱体";
                if (string.IsNullOrWhiteSpace(shellMatchName)) shellMatchName = "箱体";
                string auxMatchName = rules.AuxRules.AuxMatchName?.Trim() ?? "辅材";
                // 若辅材匹配名称为空则兜底默认名称 --硬编码--
                if (string.IsNullOrWhiteSpace(auxMatchName)) auxMatchName = "辅材";
                string laborMatchName = rules.LaborRules.LaborMatchName?.Trim() ?? "人工费";
                // 提取是否开启「导线直接到辅材」与「铜排合并」全局开关
                bool wireDirectToAux = rules.General?.WireDirectToAux ?? false;
                bool mergeCopperBusbar = rules.General?.MergeCopperBusbar ?? false;

                // ---------------------------------------------------------
                // 1. 优先扫描并回写计费区域 (涵盖壳体、辅材、人工匹配)
                // 计费区域定义: subsumRow (小计行) 至 tolsumRow - 1 (单台合计前一行)
                // ---------------------------------------------------------
                bool matchedShellInFeeArea = false;
                bool matchedAuxInFeeArea = false;
                bool matchedLaborInFeeArea = false;

                int feeStartRow = subsumRow;
                int feeEndRow = tolsumRow - 1;

                if (feeEndRow >= feeStartRow)
                {
                    // 规则 7: 采用 2D 数组一次性批量读取计费区域 (A 到 S 列覆盖至人工列第 19 列)
                    Range feeRange = ws.Range[$"A{feeStartRow}:S{feeEndRow}"];
                    object[,] feeMatrix = feeRange.Formula as object[,];

                    if (feeMatrix != null)
                    {
                        int feeRowCount = feeMatrix.GetLength(0);
                        bool feeMatrixModified = false;

                        // 遍历计费区域的每一行检查匹配项
                        for (int r = 1; r <= feeRowCount; r++)
                        {
                            // 提取 B 列 (第 2 列) 名称
                            string bName = feeMatrix[r, 2]?.ToString()?.Trim() ?? string.Empty;
                            int currentPhysRow = feeStartRow + r - 1;

                            // 1.1 壳体匹配: 在计费区 B 列严格查找配置同名项 (shellMatchName)，不进行枚举盲猜
                            bool isShellRow = string.Equals(bName, shellMatchName, StringComparison.OrdinalIgnoreCase);

                            if (!matchedShellInFeeArea && isShellRow)
                            {
                                // 调用统一壳体回写逻辑（写入 C/E/F/M/L/N/G/H/J/K/S 列）
                                ApplyShellRowWriteBack(feeMatrix, r, currentPhysRow, scanData, result);
                                // 标记已命中壳体并记录计费区定位信息
                                matchedShellInFeeArea = true;
                                feeMatrixModified = true;
                                result.ShellMatchedInFeeArea = true;
                                result.ShellTargetLocation = $"计费区域第 {currentPhysRow} 行 (B列: {bName})";
                            }

                            // 1.2 辅材匹配: 勾选「导线直接到辅材」时写全量辅材(含一次/二次导线)，否则仅写固定基础补贴
                            if (!matchedAuxInFeeArea && string.Equals(bName, auxMatchName, StringComparison.OrdinalIgnoreCase))
                            {
                                // 根据「导线直接到辅材」开关决定计费区写入全量辅材还是仅固定补贴
                                double targetAuxCost = wireDirectToAux ? result.AuxiliaryCost : result.FixedAuxiliaryCost;
                                string targetAuxFormula = wireDirectToAux ? result.AuxiliaryFormula : result.FixedAuxiliaryFormula;

                                // 判定目标辅材费用是否大于 0
                                if (targetAuxCost > 0)
                                {
                                    // E 列 (第 5 列): 计量单位若为空默认补台 --硬编码: 默认计量单位--
                                    if (feeMatrix[r, 5] == null || string.IsNullOrWhiteSpace(feeMatrix[r, 5].ToString()))
                                    {
                                        feeMatrix[r, 5] = "台";
                                    }
                                    // F 列 (第 6 列): 数量补 1 --硬编码: 默认数量--
                                    feeMatrix[r, 6] = 1;
                                    // M 列 (第 13 列): 填入全量辅材公式或固定补贴公式
                                    feeMatrix[r, 13] = !string.IsNullOrWhiteSpace(targetAuxFormula)
                                        ? (object)targetAuxFormula
                                        : targetAuxCost;
                                    // L 列 (第 12 列): 系数若为空默认补 1 --硬编码: 默认系数--
                                    if (feeMatrix[r, 12] == null || string.IsNullOrWhiteSpace(feeMatrix[r, 12].ToString()))
                                    {
                                        feeMatrix[r, 12] = 1;
                                    }
                                    // N 列 (第 14 列): 折扣若为空默认补 1 --硬编码: 默认折扣--
                                    if (feeMatrix[r, 14] == null || string.IsNullOrWhiteSpace(feeMatrix[r, 14].ToString()))
                                    {
                                        feeMatrix[r, 14] = 1;
                                    }
                                    // G 列 (第 7 列): 销售单价联动标准公式
                                    feeMatrix[r, 7] = $"=IF(AND(B{currentPhysRow}=\"\",C{currentPhysRow}=\"\"),\"\",ROUND(M{currentPhysRow}*L{currentPhysRow}*N{currentPhysRow},2))";
                                    // H 列 (第 8 列): 销售总价联动标准公式
                                    feeMatrix[r, 8] = $"=ROUND(F{currentPhysRow}*G{currentPhysRow}, 2)";
                                    // J 列 (第 10 列): 成本单价联动公式
                                    feeMatrix[r, 10] = $"=IF(AND(B{currentPhysRow}=\"\",C{currentPhysRow}=\"\"),\"\",ROUND(M{currentPhysRow}*N{currentPhysRow},2))";
                                    // K 列 (第 11 列): 成本总价联动公式
                                    feeMatrix[r, 11] = $"=ROUND(F{currentPhysRow}*J{currentPhysRow}, 2)";

                                    // 标记计费区辅材已匹配回填，并按模式生成定位说明
                                    matchedAuxInFeeArea = true;
                                    feeMatrixModified = true;
                                    result.AuxTargetLocation = wireDirectToAux
                                        ? $"计费区域第 {currentPhysRow} 行 (含导线合计: {targetAuxCost}元)"
                                        : $"计费区域第 {currentPhysRow} 行 (固定补贴: {targetAuxCost}元)";
                                }
                                else
                                {
                                    // 若无有效辅材费用，清空计费区数量与单价避免与元器件区导线双重计费
                                    feeMatrix[r, 6] = string.Empty;
                                    feeMatrix[r, 13] = string.Empty;
                                    // 保持销售单价联动公式有效
                                    feeMatrix[r, 7] = $"=IF(AND(B{currentPhysRow}=\"\",C{currentPhysRow}=\"\"),\"\",ROUND(M{currentPhysRow}*L{currentPhysRow}*N{currentPhysRow},2))";
                                    // 保持销售总价联动公式有效
                                    feeMatrix[r, 8] = $"=ROUND(F{currentPhysRow}*G{currentPhysRow}, 2)";
                                    // 标记已处理并记录说明
                                    matchedAuxInFeeArea = true;
                                    feeMatrixModified = true;
                                    result.AuxTargetLocation = $"计费区域第 {currentPhysRow} 行 (无有效辅材费，已清空数量)";
                                }
                            }

                            // 1.3 人工匹配: 优先在计费区严格查找用户配置的匹配名称，人工价格统一填在 M 列
                            if (!matchedLaborInFeeArea && string.Equals(bName, laborMatchName, StringComparison.OrdinalIgnoreCase))
                            {
                                if (!string.IsNullOrWhiteSpace(result.LaborFormula))
                                {
                                    // E 列 (第 5 列): 计量单位若为空默认补台 --硬编码--
                                    if (feeMatrix[r, 5] == null || string.IsNullOrWhiteSpace(feeMatrix[r, 5].ToString()))
                                    {
                                        feeMatrix[r, 5] = "台";
                                    }
                                    // F 列 (第 6 列): 数量若为空或0默认补 1 --硬编码--
                                    if (feeMatrix[r, 6] == null || string.IsNullOrWhiteSpace(feeMatrix[r, 6].ToString()) || Convert.ToString(feeMatrix[r, 6]) == "0")
                                    {
                                        feeMatrix[r, 6] = 1;
                                    }
                                    // 用户指示: 人工费算式价格统一填在 M 列 (第 13 列)
                                    feeMatrix[r, 13] = result.LaborFormula;
                                    // L 列 (第 12 列): 系数若为空默认补 1 --硬编码--
                                    if (feeMatrix[r, 12] == null || string.IsNullOrWhiteSpace(feeMatrix[r, 12].ToString()))
                                    {
                                        feeMatrix[r, 12] = 1;
                                    }
                                    // N 列 (第 14 列): 折扣若为空默认补 1 --硬编码--
                                    if (feeMatrix[r, 14] == null || string.IsNullOrWhiteSpace(feeMatrix[r, 14].ToString()))
                                    {
                                        feeMatrix[r, 14] = 1;
                                    }
                                    // G 列 (第 7 列): 销售单价联动标准公式
                                    feeMatrix[r, 7] = $"=IF(AND(B{currentPhysRow}=\"\",C{currentPhysRow}=\"\"),\"\",ROUND(M{currentPhysRow}*L{currentPhysRow}*N{currentPhysRow},2))";
                                    // H 列 (第 8 列): 销售总价联动标准公式
                                    feeMatrix[r, 8] = $"=ROUND(F{currentPhysRow}*G{currentPhysRow}, 2)";
                                    // J 列 (第 10 列): 成本单价联动公式
                                    feeMatrix[r, 10] = $"=IF(AND(B{currentPhysRow}=\"\",C{currentPhysRow}=\"\"),\"\",ROUND(M{currentPhysRow}*N{currentPhysRow},2))";
                                    // K 列 (第 11 列): 成本总价联动公式
                                    feeMatrix[r, 11] = $"=ROUND(F{currentPhysRow}*J{currentPhysRow}, 2)";

                                    matchedLaborInFeeArea = true;
                                    feeMatrixModified = true;
                                    result.LaborTargetLocation = $"计费区域第 {currentPhysRow} 行 (B列: {bName})";
                                }
                            }

                            // 1.4 清理历史遗留在计费区的铜排行，避免与元器件区域铜排重复计费
                            if (bName == "铜排")
                            {
                                // 清空历史铜排行的数量与单价合价
                                feeMatrix[r, 4] = string.Empty;
                                feeMatrix[r, 6] = string.Empty;
                                feeMatrix[r, 7] = string.Empty;
                                feeMatrix[r, 8] = string.Empty;
                                feeMatrixModified = true;
                            }
                        }

                        // 若计费区域有更新，一次性批量写回
                        if (feeMatrixModified)
                        {
                            feeRange.Formula = feeMatrix;
                        }
                    }
                }

                // ---------------------------------------------------------
                // 3. 壳体、辅材与人工二级查找: 若计费区未找到，到元器件区域查找
                // 元器件区域定义: compStartRow (detRow + 2) 至 subsumRow - 1
                // ---------------------------------------------------------
                int compEndRow = subsumRow - 1;
                if ((!matchedShellInFeeArea || !matchedAuxInFeeArea || !matchedLaborInFeeArea) && compEndRow >= compStartRow)
                {
                    // 规则 7: 2D 数组读取元器件区域 A 到 S 列 (覆盖至第 19 列以支持壳体 S 列制作人工与 M 列联动公式)
                    Range compRange = ws.Range[$"A{compStartRow}:S{compEndRow}"];
                    object[,] compMatrix = compRange.Formula as object[,];

                    if (compMatrix != null)
                    {
                        int compRowCount = compMatrix.GetLength(0);
                        bool compMatrixModified = false;

                        for (int r = 1; r <= compRowCount; r++)
                        {
                            string bName = compMatrix[r, 2]?.ToString()?.Trim() ?? string.Empty;
                            int currentPhysRow = compStartRow + r - 1;

                            // 壳体在元器件区域严格匹配用户配置的名称，回写列与计费区完全一致
                            if (!matchedShellInFeeArea && string.Equals(bName, shellMatchName, StringComparison.OrdinalIgnoreCase))
                            {
                                // 复用同一套壳体回写逻辑（含 C/E/F/M/L/N/G/H/J/K/S 列）
                                ApplyShellRowWriteBack(compMatrix, r, currentPhysRow, scanData, result);
                                // 标记已命中并记录元器件区域定位（ShellMatchedInFeeArea 保持 false）
                                matchedShellInFeeArea = true;
                                compMatrixModified = true;
                                result.ShellMatchedInFeeArea = false;
                                result.ShellTargetLocation = $"元器件区域第 {currentPhysRow} 行 (B列: {bName})";
                            }

                            // 辅材在元器件区域严格匹配用户配置的名称
                            if (!matchedAuxInFeeArea && string.Equals(bName, auxMatchName, StringComparison.OrdinalIgnoreCase))
                            {
                                if (result.AuxiliaryCost > 0 || !string.IsNullOrWhiteSpace(result.AuxiliaryFormula))
                                {
                                    // E 列 (第 5 列): 计量单位若为空默认补台 --硬编码: 默认计量单位--
                                    if (compMatrix[r, 5] == null || string.IsNullOrWhiteSpace(compMatrix[r, 5].ToString()))
                                    {
                                        compMatrix[r, 5] = "台";
                                    }
                                    // F 列 (第 6 列) 数量置为 1
                                    compMatrix[r, 6] = 1;
                                    // 用户指示: 辅材价格统一填在 M 列 (第 13 列)
                                    compMatrix[r, 13] = !string.IsNullOrWhiteSpace(result.AuxiliaryFormula)
                                        ? (object)result.AuxiliaryFormula
                                        : result.AuxiliaryCost;
                                    // L 列 (第 12 列) 系数若为空默认补 1 --硬编码--
                                    if (compMatrix[r, 12] == null || string.IsNullOrWhiteSpace(compMatrix[r, 12].ToString()))
                                    {
                                        compMatrix[r, 12] = 1;
                                    }
                                    // N 列 (第 14 列) 折扣若为空默认补 1 --硬编码--
                                    if (compMatrix[r, 14] == null || string.IsNullOrWhiteSpace(compMatrix[r, 14].ToString()))
                                    {
                                        compMatrix[r, 14] = 1;
                                    }
                                    // G 列 (第 7 列) 销售单价联动标准公式
                                    compMatrix[r, 7] = $"=IF(AND(B{currentPhysRow}=\"\",C{currentPhysRow}=\"\"),\"\",ROUND(M{currentPhysRow}*L{currentPhysRow}*N{currentPhysRow},2))";
                                    // H 列 (第 8 列) 销售总价联动标准公式
                                    compMatrix[r, 8] = $"=ROUND(F{currentPhysRow}*G{currentPhysRow}, 2)";
                                    // J 列 (第 10 列) 成本单价联动公式
                                    compMatrix[r, 10] = $"=IF(AND(B{currentPhysRow}=\"\",C{currentPhysRow}=\"\"),\"\",ROUND(M{currentPhysRow}*N{currentPhysRow},2))";
                                    // K 列 (第 11 列) 成本总价联动公式
                                    compMatrix[r, 11] = $"=ROUND(F{currentPhysRow}*J{currentPhysRow}, 2)";

                                    matchedAuxInFeeArea = true;
                                    compMatrixModified = true;
                                    result.AuxTargetLocation = wireDirectToAux
                                        ? $"元器件区域第 {currentPhysRow} 行 (B列: {bName}, 含导线合计: {result.AuxiliaryCost}元)"
                                        : $"元器件区域第 {currentPhysRow} 行 (B列: {bName})";
                                }
                            }

                            // 人工在元器件区域严格匹配用户配置的名称
                            if (!matchedLaborInFeeArea && string.Equals(bName, laborMatchName, StringComparison.OrdinalIgnoreCase))
                            {
                                if (!string.IsNullOrWhiteSpace(result.LaborFormula))
                                {
                                    // F 列 (第 6 列) 数量置为 1
                                    compMatrix[r, 6] = 1;
                                    // 用户指示: 人工价格统一填在 M 列 (第 13 列)
                                    compMatrix[r, 13] = result.LaborFormula;
                                    // L 列 (第 12 列) 系数若为空默认补 1 --硬编码--
                                    if (compMatrix[r, 12] == null || string.IsNullOrWhiteSpace(compMatrix[r, 12].ToString()))
                                    {
                                        compMatrix[r, 12] = 1;
                                    }
                                    // N 列 (第 14 列) 折扣若为空默认补 1 --硬编码--
                                    if (compMatrix[r, 14] == null || string.IsNullOrWhiteSpace(compMatrix[r, 14].ToString()))
                                    {
                                        compMatrix[r, 14] = 1;
                                    }
                                    // G 列 (第 7 列) 销售单价联动标准公式
                                    compMatrix[r, 7] = $"=IF(AND(B{currentPhysRow}=\"\",C{currentPhysRow}=\"\"),\"\",ROUND(M{currentPhysRow}*L{currentPhysRow}*N{currentPhysRow},2))";
                                    // H 列 (第 8 列) 销售总价联动标准公式
                                    compMatrix[r, 8] = $"=ROUND(F{currentPhysRow}*G{currentPhysRow}, 2)";
                                    // J 列 (第 10 列) 成本单价联动公式
                                    compMatrix[r, 10] = $"=IF(AND(B{currentPhysRow}=\"\",C{currentPhysRow}=\"\"),\"\",ROUND(M{currentPhysRow}*N{currentPhysRow},2))";
                                    // K 列 (第 11 列) 成本总价联动公式
                                    compMatrix[r, 11] = $"=ROUND(F{currentPhysRow}*J{currentPhysRow}, 2)";

                                    matchedLaborInFeeArea = true;
                                    compMatrixModified = true;
                                    result.LaborTargetLocation = $"元器件区域第 {currentPhysRow} 行 (B列: {bName})";
                                }
                            }
                        }

                        // 若元器件区域有命中修改，批量写回
                        if (compMatrixModified)
                        {
                            compRange.Formula = compMatrix;
                        }
                    }
                }

                // ---------------------------------------------------------
                // 3.1 壳体、辅材与人工未匹配状态标记: 若双区均未找到则不插行、不填写
                // ---------------------------------------------------------
                if (!matchedShellInFeeArea)
                {
                    // 标记未在计费区命中壳体，并记录双区均未找到的跳过说明
                    result.ShellMatchedInFeeArea = false;
                    result.ShellTargetLocation = "计费区与元器件区均未找到匹配名称，已跳过填写";
                }
                if (!matchedAuxInFeeArea)
                {
                    // 记录辅材未匹配跳过状态（若开启导线直接到辅材且存在导线费用，同步追加告警提醒）
                    if (wireDirectToAux)
                    {
                        result.AuxTargetLocation = $"未找到辅材匹配名称【{auxMatchName}】，导线无法合并至辅材行";
                        bool hasWireCost = (result.PrimaryWireDetails != null && result.PrimaryWireDetails.Any(w => w.SubtotalCost > 0)) ||
                                           result.SecondaryTotalWireLength > 0;
                        // 仅当存在导线费用且未重复记录时追加警告
                        string auxWarn = $"勾选了「导线直接到辅材」，但未在计费区或元器件区找到【{auxMatchName}】行，已跳过导线并入辅材！";
                        if (hasWireCost && result.Warnings != null && !result.Warnings.Contains(auxWarn))
                        {
                            result.Warnings.Add(auxWarn);
                        }
                    }
                    else
                    {
                        result.AuxTargetLocation = "未找到辅材匹配名称，已跳过填写";
                    }
                }
                if (!matchedLaborInFeeArea)
                {
                    // 记录人工费未匹配跳过状态
                    result.LaborTargetLocation = "未找到人工匹配名称，已跳过填写";
                }

                // ---------------------------------------------------------
                // 3.5 二次元件组参数回写 (根据 AF 列匹配二次方案，回填 G/H/S/AA/AB 列)
                // 业务规范: 人工填入 S 列，二次价格填入 G 列，H 列写公式 =ROUND(F*G, 2)，
                // 二次排布图填入 AA 列，AB 列写死 "二次组" --硬编码--；仅做匹配回填，绝不插入空行。
                // ---------------------------------------------------------
                // 筛选出当前箱柜元器件区中通过 AF 列成功匹配二次方案的所有组件
                var matchedSecComps = scanData.Components
                    .Where(c => c.HasMatchedSecondaryScheme && c.RowIndex >= compStartRow && c.RowIndex <= compEndRow)
                    .ToList();

                // 若存在命中的二次元件组行且元器件区域有效
                if (matchedSecComps.Count > 0 && compEndRow >= compStartRow)
                {
                    // 规则 7: 采用 2D 数组一次性批量读写元器件区域 G 列 (第 7 列) 至 AB 列 (第 28 列)
                    // 列索引对应关系: G(相对列1), H(相对列2), S(相对列13), AA(相对列21), AB(相对列22)
                    Range secCompRange = ws.Range[$"G{compStartRow}:AB{compEndRow}"];
                    // 读取二维公式/数值矩阵
                    object[,] secCompMatrix = secCompRange.Formula as object[,];

                    // 校验是否成功获取二维数组
                    if (secCompMatrix != null)
                    {
                        // 标记二维数组是否被二次参数修改
                        bool secMatrixModified = false;
                        // 建立行号到元件实体的哈希映射以保障 O(1) 查询吞吐
                        var secCompMap = matchedSecComps.ToDictionary(c => c.RowIndex, c => c);
                        // 获取区域实际总行数
                        int secRowCount = secCompMatrix.GetLength(0);

                        // 循环扫描元器件区域每一行
                        for (int r = 1; r <= secRowCount; r++)
                        {
                            // 计算该行对应的 Excel 实际物理行号
                            int currentPhysRow = compStartRow + r - 1;
                            // 判断该行是否为命中的二次元件行
                            if (secCompMap.TryGetValue(currentPhysRow, out var targetComp))
                            {
                                // M列 (相对列 7): 填入方案单套二次价格 (如 8.1)
                                secCompMatrix[r, 7] = targetComp.SecondaryPrice;
                                // S 列 (相对列 13): 填入各元件组单套人工单价 (由单总价修改为单套人工单价)
                                double laborUnitPrice = targetComp.SecondaryLaborUnitPrice > 0
                                    ? targetComp.SecondaryLaborUnitPrice
                                    : targetComp.SecondaryLaborCost;
                                secCompMatrix[r, 13] = laborUnitPrice;
                                // AA 列 (相对列 21): 填入方案二次排布图名称 (取自方案 groupName)
                                secCompMatrix[r, 21] = targetComp.SecondaryLayoutName ?? string.Empty;
                                // AB 列 (相对列 22): 写死为 "二次组" --硬编码--
                                secCompMatrix[r, 22] = "二次组";
                                // 标记已修改待写回
                                secMatrixModified = true;
                            }
                        }

                        // 若存在修改项，通过单次 COM 调用批量写回 Excel
                        if (secMatrixModified)
                        {
                            // 一次性写回二维矩阵
                            secCompRange.Formula = secCompMatrix;
                        }
                    }
                }

                // ---------------------------------------------------------
                // 3.6 批量回写元器件区 T 列（「辅料」）：填写根据所在行极数、电流计算出的合计导线价格
                // 必须在删除夹杂旧行之前执行，确保 comp.RowIndex 与 Excel 物理行号严格一致
                // ---------------------------------------------------------
                compEndRow = subsumRow - 1;
                if (compEndRow >= compStartRow)
                {
                    // 汇总每个有效元器件物理行对应的合计导线价格
                    var rowWireCostMap = new Dictionary<int, double>();
                    if (scanData.Components != null)
                    {
                        foreach (var comp in scanData.Components)
                        {
                            // 仅处理落在当前元器件区域内且导线价格大于 0 的行
                            if (comp.RowIndex >= compStartRow && comp.RowIndex <= compEndRow && comp.RowWireCost > 0)
                            {
                                rowWireCostMap[comp.RowIndex] = Math.Round(
                                    (rowWireCostMap.TryGetValue(comp.RowIndex, out double prevCost) ? prevCost : 0.0) + comp.RowWireCost, 2);
                            }
                        }
                    }

                    // 构造单列二维数组一次性覆盖整块元器件区 T 列（无导线行及空行同步清空）
                    int tRowCount = compEndRow - compStartRow + 1;
                    object[,] tMatrix = new object[tRowCount, 1];
                    for (int r = 0; r < tRowCount; r++)
                    {
                        // 计算当前数组索引对应的物理行号
                        int physRow = compStartRow + r;
                        // 命中导线价格则写入数值，否则清空（含主开关、铜排回路、PZ30及空行）
                        tMatrix[r, 0] = rowWireCostMap.TryGetValue(physRow, out double wireCost) && wireCost > 0
                            ? (object)wireCost
                            : string.Empty;
                    }

                    // 规则 7: 采用 2D 数组一次性批量写回元器件区 T 列
                    ws.Range[$"T{compStartRow}:T{compEndRow}"].Value2 = tMatrix;
                }

                // ---------------------------------------------------------
                // 4. 将辅材电线与铜排各分项明细批量写入元器件区域底部
                // ---------------------------------------------------------
                // 重新获取最新的元器件终止行 (subsumRow - 1)
                compEndRow = subsumRow - 1;

                // 结构化组织待写入元器件区的物料明细项集合
                var itemsToWrite = new List<(string Name, string Spec, string Unit, object Qty, string Remark, double UnitPrice, string Category)>();

                // 若未勾选「导线直接到辅材」，才将一次与二次导线作为独立电线行写入元器件区底部
                if (!wireDirectToAux)
                {
                    // 4.1 汇总辅材一次导线明细 (用户规则 3: B列=电线, C列=线规, E列=米, I列=一次配线, Q列统一为电线)
                    if (result.PrimaryWireDetails != null && result.PrimaryWireDetails.Count > 0)
                    {
                        // 遍历一次配线各线规明细
                        foreach (var wire in result.PrimaryWireDetails)
                        {
                            // 过滤长度大于 0 的有效规格
                            if (wire.LengthMeters > 0)
                            {
                                // 添加一次配线明细行 (单价填在 M 列，Q 列统一为电线)
                                itemsToWrite.Add((
                                    Name: "电线",
                                    Spec: wire.Spec,
                                    Unit: "米",
                                    Qty: wire.LengthMeters,
                                    Remark: "一次配线",
                                    UnitPrice: wire.PricePerMeter,
                                    Category: "电线"
                                ));
                            }
                        }
                    }

                    // 4.2 汇总辅材二次导线明细 (用户规则 3: B列=电线, C列=BVR-1.0, E列=米, I列=二次配线, Q列统一为电线)
                    if (result.SecondaryTotalWireLength > 0)
                    {
                        // 获取二次配线单价 (配置优先，默认 0.8) --硬编码: 默认二次导线单价--
                        double secWirePrice = rules.AuxRules.SecondaryWirePrice > 0 ? rules.AuxRules.SecondaryWirePrice : 0.8;
                        // 添加二次配线明细行
                        itemsToWrite.Add((
                            Name: "电线",
                            Spec: "BVR-1.0", // --硬编码: 二次线规--
                            Unit: "米",
                            Qty: result.SecondaryTotalWireLength,
                            Remark: "二次配线",
                            UnitPrice: secWirePrice,
                            Category: "电线"
                        ));
                    }
                }

                // 4.3 汇总铜排明细：勾选「铜排合并」时所有铜排合并为 1 行 (型号=TMY，单位=kg，数量=总重量)
                if (mergeCopperBusbar)
                {
                    // 优先采用整柜铜排总重量（保留 1 位小数），若未汇总则累加有效分项重量
                    double mergedWeight = result.CopperWeight > 0
                        ? Math.Round(result.CopperWeight, 1)
                        : (result.CopperDetails != null
                            ? Math.Round(result.CopperDetails.Where(c => c.Weight > 0).Sum(c => c.Weight), 1)
                            : 0.0);

                    // 仅当合并总重量大于 0 时写入单行合并铜排
                    if (mergedWeight > 0)
                    {
                        itemsToWrite.Add((
                            Name: "铜排",
                            Spec: "TMY",
                            Unit: "kg",
                            Qty: mergedWeight,
                            Remark: string.Empty,
                            UnitPrice: rules.General.CopperPricePerKg,
                            Category: "材料"
                        ));
                    }
                }
                else if (result.CopperDetails != null && result.CopperDetails.Count > 0)
                {
                    // 未合并模式：遍历收集到的各部位铜排明细 (水平主排/垂直母排/垂直N排/零地排/分支排)
                    foreach (var cItem in result.CopperDetails)
                    {
                        // 过滤有效重量大于 0 的铜排项
                        if (cItem.Weight > 0)
                        {
                            // 确定单价 (优先使用项单价，否则取铜排基准单价)
                            double cPrice = cItem.UnitPrice > 0 ? cItem.UnitPrice : rules.General.CopperPricePerKg;
                            // 添加铜排分项明细行
                            itemsToWrite.Add((
                                Name: "铜排",
                                Spec: cItem.Spec,
                                Unit: "KG",
                                Qty: cItem.Weight,
                                Remark: cItem.Remark,
                                UnitPrice: cPrice,
                                Category: "材料"
                            ));
                        }
                    }
                }
                else if (result.CopperWeight > 0)
                {
                    // 兜底分支：若未生成明细但有总重量，按基础总重量写入单行铜排
                    object qtyVal = !string.IsNullOrWhiteSpace(result.CopperQtyFormula) ? (object)result.CopperQtyFormula : result.CopperWeight;
                    // 添加单行铜排
                    itemsToWrite.Add((
                        Name: "铜排",
                        Spec: "TMY",
                        Unit: "KG",
                        Qty: qtyVal,
                        Remark: string.Empty,
                        UnitPrice: rules.General.CopperPricePerKg,
                        Category: "材料"
                    ));
                }

                // 4.4 扫描元器件区域：识别已有真实元器件与此前自动生成的物料行
                int lastRealCompRow = detRow + 1; // 真实元件最大行号，初始为表头行
                var oldGeneratedRows = new List<int>(); // 记录旧生成的电线/铜排行物理行号

                if (compEndRow >= compStartRow)
                {
                    // 规则 7: 2D 数组读取 B 列至 Q 列进行多列特征识别 (B:相对1, C:相对2, I:相对8, Q:相对16)
                    Range scanRange = ws.Range[$"B{compStartRow}:Q{compEndRow}"];
                    object[,] scanMatrix = scanRange.Value2 as object[,];
                    if (scanMatrix != null)
                    {
                        // 获取元器件区扫描行数
                        int rowCount = scanMatrix.GetLength(0);
                        // 遍历元器件区域各行
                        for (int r = 1; r <= rowCount; r++)
                        {
                            // 计算对应的物理行号
                            int physRow = compStartRow + r - 1;
                            // 提取 B 列名称、C 列型号、I 列备注、Q 列类别
                            string bVal = scanMatrix[r, 1]?.ToString()?.Trim() ?? string.Empty;
                            string cVal = scanMatrix[r, 2]?.ToString()?.Trim() ?? string.Empty;
                            string iVal = scanMatrix[r, 8]?.ToString()?.Trim() ?? string.Empty;
                            string qVal = scanMatrix[r, 16]?.ToString()?.Trim() ?? string.Empty;

                            // 判定是否为自动生成的物料行 (铜排 或 标记为配线的电线)
                            bool isAutoGenerated = string.Equals(bVal, "铜排", StringComparison.OrdinalIgnoreCase) ||
                                (string.Equals(bVal, "电线", StringComparison.OrdinalIgnoreCase) &&
                                 (qVal == "电线" || qVal == "材料" || iVal.Contains("配线") || iVal.Contains("一次") || iVal.Contains("二次")));

                            if (isAutoGenerated)
                            {
                                // 记录此前自动生成的物料行号
                                oldGeneratedRows.Add(physRow);
                            }
                            else if (!string.IsNullOrWhiteSpace(bVal) || !string.IsNullOrWhiteSpace(cVal))
                            {
                                // 记录真实元器件的最大物理行号
                                if (physRow > lastRealCompRow)
                                {
                                    lastRealCompRow = physRow;
                                }
                            }
                        }
                    }
                }

                // 4.5 计算物料明细的目标起始写入行 (紧挨最后一个真实元器件下一行，消除空行断层)
                int targetStartRow = lastRealCompRow + 1;
                // 需要写入的总明细行数
                int needCount = itemsToWrite.Count;

                // 若此前有旧自动生成行误插入在真实元件之间 (小于 targetStartRow)，物理删除以消除断层
                for (int i = oldGeneratedRows.Count - 1; i >= 0; i--)
                {
                    int oldRow = oldGeneratedRows[i];
                    if (oldRow < targetStartRow)
                    {
                        // 物理删除卡在真实元件中的旧行
                        ((Range)ws.Rows[oldRow]).Delete(XlDeleteShiftDirection.xlShiftUp);
                        // 小计行与总计行同步上移
                        subsumRow--;
                        tolsumRow--;
                        compEndRow--;
                        targetStartRow--;
                        // 同步下调剩余旧生成行记录中位于其下方的行号，确保后续 4.8 步清理精确无遗漏
                        for (int j = i + 1; j < oldGeneratedRows.Count; j++)
                        {
                            if (oldGeneratedRows[j] > oldRow)
                            {
                                oldGeneratedRows[j]--;
                            }
                        }
                    }
                }

                // 目标写入终止行
                int targetEndRow = targetStartRow + needCount - 1;

                // 4.6 空间保障: 遵循规则 6，如果元器件数量多于区域行数，先要在小计行处一次性整块插入新行
                if (needCount > 0 && targetEndRow > compEndRow)
                {
                    // 计算需要补充插入的空行数并整块向下推移插入，避免逐行 COM 往返
                    int insertCount = targetEndRow - compEndRow;
                    dynamic insertRange = ws.Rows[$"{subsumRow}:{subsumRow + insertCount - 1}"];
                    insertRange.Insert(XlInsertShiftDirection.xlShiftDown);
                    // 同步递增小计、总计与元器件终止行号
                    subsumRow += insertCount;
                    tolsumRow += insertCount;
                    compEndRow += insertCount;
                }

                // 同步更新 scanData 行号
                scanData.SubsumRow = subsumRow;
                scanData.TolsumRow = tolsumRow;
                scanData.CompEndRow = compEndRow;

                // 4.7 批量写入物料明细数据 (规则 7: 采用 2D 数组一次性写入 A 到 Q 列)
                if (needCount > 0)
                {
                    // 构造 needCount 行 17 列公式/数值二维矩阵
                    object[,] matrix = new object[needCount, 17];
                    // 遍历填充每个物料条目
                    for (int i = 0; i < needCount; i++)
                    {
                        var item = itemsToWrite[i];
                        int r = targetStartRow + i;

                        // A 列 (索引 0): 动态序号公式
                        matrix[i, 0] = $"=ROW()-ROW(A${detRow + 1})";
                        // B 列 (索引 1): 元件名称 (电线 或 铜排)
                        matrix[i, 1] = item.Name;
                        // C 列 (索引 2): 规格型号 (TMY-30*4 或 BV-10 等)
                        matrix[i, 2] = item.Spec;
                        // D 列 (索引 3): 生产厂家
                        matrix[i, 3] = string.Empty;
                        // E 列 (索引 4): 计量单位 (米 或 KG)
                        matrix[i, 4] = item.Unit;
                        // F 列 (索引 5): 数量公式或数值
                        matrix[i, 5] = item.Qty;
                        // G 列 (索引 6): 销售单价联动标准公式
                        matrix[i, 6] = $"=IF(AND(B{r}=\"\",C{r}=\"\"),\"\",ROUND(M{r}*L{r}*N{r},2))";
                        // H 列 (索引 7): 销售总价联动公式
                        matrix[i, 7] = $"=ROUND(F{r}*G{r},2)";
                        // I 列 (索引 8): 备注 (部位或配线说明: 水平主排/垂直N排/零地排/分支排/一次配线/二次配线)
                        matrix[i, 8] = item.Remark;
                        // J 列 (索引 9): 成本单价联动公式
                        matrix[i, 9] = $"=IF(AND(B{r}=\"\",C{r}=\"\"),\"\",ROUND(M{r}*N{r},2))";
                        // K 列 (索引 10): 成本总价联动公式
                        matrix[i, 10] = $"=ROUND(F{r}*J{r},2)";
                        // L 列 (索引 11): 加价系数若无特殊要求默认为 1 --硬编码: 默认加价系数--
                        matrix[i, 11] = 1;
                        // M 列 (索引 12): 表价/单价统一填在 M 列
                        matrix[i, 12] = item.UnitPrice;
                        // N 列 (索引 13): 采购折扣系数若无特殊要求默认为 1 --硬编码: 默认折扣--
                        matrix[i, 13] = 1;
                        // O 列 (索引 14): 预留
                        matrix[i, 14] = string.Empty;
                        // P 列 (索引 15): 预留
                        matrix[i, 15] = string.Empty;
                        // Q 列 (索引 16): 类别 (电线统一写 "电线", 铜排写 "材料")
                        matrix[i, 16] = item.Category;
                    }

                    // 一次性批量写回元器件区域 A 到 Q 列
                    Range writeRange = ws.Range[$"A{targetStartRow}:Q{targetEndRow}"];
                    writeRange.Formula = matrix;
                }

                // 4.8 清理 targetEndRow 之后遗留的多余旧物料行 (规则 6: 保留为正常预留空行，仅清空内容)
                int clearFromRow = targetEndRow + 1;
                if (clearFromRow <= compEndRow)
                {
                    // 遍历检查是否有超出本次明细行范围的历史残留旧行
                    for (int r = clearFromRow; r <= compEndRow; r++)
                    {
                        if (oldGeneratedRows.Contains(r))
                        {
                            // 清空 B 到 Q 列内容，保留为合法空行
                            ws.Range[$"B{r}:Q{r}"].ClearContents();
                        }
                    }
                }

                // 记录回写定位说明 (用户指示：小计行已有公式完全不作改动与维护)
                result.CopperTargetLocation = needCount > 0
                    ? $"元器件区域第 {targetStartRow} 至 {targetEndRow} 行 (共 {needCount} 项明细)"
                    : "元器件区域无需写入电线/铜排明细";

                return true;
            }
            catch (Exception ex)
            {
                // 记录回写异常日志
                System.Diagnostics.Debug.WriteLine($"回写箱柜计算结果发生异常: {ex.Message}");
                return false;
            }
        }

        // =========================================================
        // 私有辅助推导算法
        // =========================================================

        /// <summary>
        /// 匹配最优标准壳体尺寸
        /// </summary>
        private static string MatchOptimalShellSize(
            double compArea,
            bool isCabinet,
            int maxCurrent,
            int mainSwitchReserveHeight,
            ShellConfig shellConfig)
        {
            if (shellConfig.StandardSizes == null || shellConfig.StandardSizes.Count == 0)
            {
                return isCabinet ? "800*1800" : "600*800";
            }

            foreach (string sizeStr in shellConfig.StandardSizes)
            {
                if (!sizeStr.Contains("*")) continue;
                var parts = sizeStr.Split('*');
                if (parts.Length < 2) continue;

                if (!int.TryParse(parts[0].Trim(), out int w) || !int.TryParse(parts[1].Trim(), out int h)) continue;

                bool isCandidateCabinet = isCabinet || h > 1000;

                if (isCandidateCabinet)
                {
                    // 落地柜必须首先满足配置中的最小高度门限，避免无分支元件时误选小箱体
                    if (h < shellConfig.CabinetMinHeight) continue;

                    // 计算扣除左右边距后的落地柜有效净宽
                    int remainWidth = w - 120;
                    // 计算扣除上下边距与总开关预留高度后的落地柜有效净高
                    int remainHeight = h - 250 - mainSwitchReserveHeight;
                    // 若净宽或净高不足以容纳总开关与基本边距，跳过当前规格
                    if (remainWidth <= 0 || remainHeight < 0) continue;

                    // 计算落地柜实际可用安装面积 (扣除固定预留区 20000 mm²)
                    double availableArea = (double)remainWidth * remainHeight - 20000;
                    // 无分支元件面积时，仅在可用面积非负时命中
                    if (compArea <= 0)
                    {
                        if (availableArea >= 0) return sizeStr;
                        continue;
                    }
                    // 存在分支元件时，校验可用面积与元件面积的安全容积率
                    if (availableArea > 0 && availableArea / compArea >= shellConfig.CabinetAreaSafetyFactor)
                    {
                        return sizeStr;
                    }
                }
                else
                {
                    // 计算扣除左右边距后的配电箱有效净宽
                    int remainWidth = w - 100;
                    // 计算扣除上下边距与总开关预留高度后的配电箱有效净高
                    int remainHeight = h - 80 - mainSwitchReserveHeight;
                    // 若净宽或净高不足以容纳总开关与基本边距，跳过当前规格
                    if (remainWidth <= 0 || remainHeight < 0) continue;

                    // 计算配电箱实际可用安装面积
                    double availableArea = (double)remainWidth * remainHeight;
                    // 无分支元件面积时，已确保净宽净高有效即可直接命中
                    if (compArea <= 0) return sizeStr;
                    // 存在分支元件时，校验可用面积与元件面积的安全容积率
                    if (availableArea > 0 && availableArea / compArea >= shellConfig.BoxAreaSafetyFactor)
                    {
                        return sizeStr;
                    }
                }
            }

            // 兜底返回列表中的最后一项或标准尺寸
            return shellConfig.StandardSizes[shellConfig.StandardSizes.Count - 1];
        }

        /// <summary>
        /// 根据电流大小获取接线空间预留高度
        /// </summary>
        private static int GetWiringSpace(int current, string compName, List<WiringSpaceItem> gradients)
        {
            if (compName == "多功能表" || compName == "电度表") return 0;
            if (gradients == null || gradients.Count == 0) return 110;

            foreach (var item in gradients)
            {
                if (current <= item.MaxCurrent)
                {
                    int space = item.Space;
                    if (compName.Contains("塑壳") && space < 150) space = 150;
                    return space;
                }
            }
            return 370;
        }

        /// <summary>
        /// 获取电流对应的母排规格条目与每米单重
        /// </summary>
        private static MainBusSpecItem GetBusbarSpecItem(int current, List<MainBusSpecItem> specTable)
        {
            // 默认兜底规格为 TMY-30*4 单重 1.068 kg/m --硬编码--
            if (specTable == null || specTable.Count == 0) return new MainBusSpecItem { Spec = "TMY-30*4", WeightPerMeter = 1.068, MaxCurrent = 250 };

            // 遍历规格表阶梯逐级比对电流上限
            foreach (var item in specTable)
            {
                // 若回路电流小于等于该档电流上限则命中
                if (current <= item.MaxCurrent)
                {
                    return item;
                }
            }
            // 超出上限时返回最大档位规格
            return specTable[specTable.Count - 1];
        }

        /// <summary>
        /// 获取电流对应的母排理论每米单重
        /// </summary>
        private static double GetBusbarWeightPerMeter(int current, List<MainBusSpecItem> specTable)
        {
            // 调用 GetBusbarSpecItem 获取条目并提取单重
            var item = GetBusbarSpecItem(current, specTable);
            // 返回理论每米单重
            return item != null ? item.WeightPerMeter : 1.068;
        }

        /// <summary>
        /// 估算元器件外形尺寸 (宽*高，单位 mm)
        /// </summary>
        private static (int Width, int Height) EstimateComponentDimensions(CabinetComponentItem comp)
        {
            // 若为塑壳断路器
            if (comp.Name.Contains("塑壳") || comp.Current >= 100)
            {
                if (comp.Current <= 125) return (90, 150);
                if (comp.Current <= 250) return (105, 165);
                if (comp.Current <= 400) return (140, 255);
                if (comp.Current <= 630) return (185, 270);
                return (210, 300);
            }
            // 若为双电源 ATS
            if (comp.IsAts)
            {
                if (comp.Current <= 100) return (220, 180);
                if (comp.Current <= 250) return (300, 240);
                return (400, 300);
            }
            // 若为微型断路器
            if (comp.Name.Contains("微断") || comp.Name.Contains("断路器") || comp.Name.Contains("小型"))
            {
                int p = comp.PoleCount > 0 ? comp.PoleCount : 1;
                return (18 * p, 80);
            }
            // 若为接触器 / 继电器
            if (comp.Name.Contains("接触器") || comp.Name.Contains("继电器"))
            {
                return (55, 85);
            }
            // 若为仪表
            if (comp.Name.Contains("表") || comp.Name.Contains("多功能"))
            {
                return (96, 96);
            }
            // 默认基准尺寸
            return (50, 80);
        }

        /// <summary>
        /// 匹配电流对应的一次配线规格与单价条目
        /// </summary>
        /// <param name="current">回路额定电流 (A)</param>
        /// <param name="specTable">一次配线规格选型对照表</param>
        /// <returns>匹配到的 PrimaryWireSpecItem 实体</returns>
        private static PrimaryWireSpecItem FindPrimaryWireSpec(int current, List<PrimaryWireSpecItem> specTable)
        {
            // 校验规格表有效性
            if (specTable == null || specTable.Count == 0)
            {
                // 默认返回 4.0 平方导线作为兜底
                return new PrimaryWireSpecItem { MaxCurrent = 999, Spec = "BV-4.0", CrossSection = 4.0, PricePerMeter = 2.5 };
            }

            // 遍历规格阶梯寻找首个满足电流上限的规格
            foreach (var item in specTable)
            {
                if (current <= item.MaxCurrent)
                {
                    return item;
                }
            }

            // 若超出所有设定电流，返回表中最大规格
            return specTable[specTable.Count - 1];
        }

        /// <summary>
        /// 从型号文本中提取电流数字
        /// </summary>
        private static int ParseCurrentFromModel(string model)
        {
            if (string.IsNullOrWhiteSpace(model)) return 25;
            var match = Regex.Match(model, @"(?:C|D|In=|/|\s)(\d{1,4})(?:A|\b)", RegexOptions.IgnoreCase);
            if (match.Success && int.TryParse(match.Groups[1].Value, out int cur))
            {
                return cur;
            }
            var numMatch = Regex.Match(model, @"\b(\d{2,4})\b");
            if (numMatch.Success && int.TryParse(numMatch.Groups[1].Value, out int cur2))
            {
                if (cur2 >= 6 && cur2 <= 6300) return cur2;
            }
            return 25;
        }

        /// <summary>
        /// 从型号文本中提取极数
        /// </summary>
        private static string ParsePolesFromModel(string model)
        {
            if (string.IsNullOrWhiteSpace(model)) return "3";
            if (Regex.IsMatch(model, @"4P|/4300|/4\b|\b4极", RegexOptions.IgnoreCase)) return "4";
            if (Regex.IsMatch(model, @"3P\+N|3N", RegexOptions.IgnoreCase)) return "3+N";
            if (Regex.IsMatch(model, @"3P|/3300|/3\b|\b3极", RegexOptions.IgnoreCase)) return "3";
            if (Regex.IsMatch(model, @"2P|1P\+N|1N", RegexOptions.IgnoreCase)) return "2";
            if (Regex.IsMatch(model, @"1P|\b1极", RegexOptions.IgnoreCase)) return "1";
            return "3";
        }

        /// <summary>
        /// 解析极数字符串为数值
        /// </summary>
        private static int ParsePoleNumber(string poles)
        {
            if (string.IsNullOrWhiteSpace(poles)) return 3;
            if (poles.Contains("+N") || poles.Contains("＋N") || poles.Contains("1N")) return 4;
            if (poles.Contains("4")) return 4;
            if (poles.Contains("3")) return 3;
            if (poles.Contains("2")) return 2;
            if (poles.Contains("1")) return 1;
            return 3;
        }

        /// <summary>
        /// 针对单个指定箱柜执行智能推导分析并写入 Excel 工作表
        /// </summary>
        /// <param name="ws">目标工作表</param>
        /// <param name="detName">箱柜 Det 定义名称 (如 Cab_Det_1)</param>
        /// <param name="rules">定额与规则实体</param>
        /// <returns>包含操作结果、箱柜名称与反馈信息的元组</returns>
        public static (bool Success, string CabinetName, string Message) WriteSingleCabinetAuxAndShell(
            Worksheet ws,
            string detName,
            QuotationRules rules,
            CabinetScanData? cachedScanData = null,
            CabinetCalcResult? cachedResult = null)
        {
            // 基础空值防御校验
            if (ws == null || string.IsNullOrWhiteSpace(detName))
            {
                // 参数缺失时直接返回失败
                return (false, string.Empty, "工作表或箱柜标识为空。");
            }

            try
            {
                // 优先复用已缓存的扫描数据与计算结果，避免写入前重复计算
                var scanData = cachedScanData ?? ScanCabinetData(ws, detName, rules);
                if (scanData == null)
                {
                    // 扫描失败返回明确提示信息
                    return (false, string.Empty, $"未找到箱柜【{detName}】的有效数据或锚点定义。");
                }

                // 若已有有效计算结果则直接复用，否则执行智能推导
                var result = cachedResult ?? CalculateCabinetAuxAndShell(scanData, rules);
                if (result == null)
                {
                    // 推导失败提示
                    return (false, scanData.CabinetName, $"箱柜【{scanData.CabinetName}】推导计算失败。");
                }

                // 扣减「辅材壳体填写」模块当日试用次数（正式授权离线放行）
                if (!Auth.AuxBoxQuotaGuard.TryPrepareAndConsumeSingle("write_single_cabinet", out string quotaErr))
                {
                    return (false, scanData.CabinetName, quotaErr);
                }

                // 将计算结果与动态算式公式批量回写至 Excel
                bool ok = WriteCabinetCalcResultToSheet(ws, scanData, result, rules);
                if (ok)
                {
                    // 回写成功返回箱柜名称 (取消全局定义名称刷新，由 WriteCabinetCalcResultToSheet 就地维护小计行求和公式)
                    return (true, scanData.CabinetName, $"成功写入箱柜【{scanData.CabinetName}】的推导数据与公式！");
                }
                else
                {
                    // 回写异常提示
                    return (false, scanData.CabinetName, $"箱柜【{scanData.CabinetName}】回写数据至工作表失败。");
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志并安全返回
                System.Diagnostics.Debug.WriteLine($"[WriteSingleCabinetAuxAndShell] 写入单柜异常: {ex.Message}");
                return (false, string.Empty, $"写入过程发生异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 判断指定工作表是否为辅材壳体计算可处理的标准分类明细表 (排除隐藏表与系统保留辅助表)
        /// </summary>
        /// <param name="ws">待判定工作表</param>
        /// <returns>属于标准分类表返回 true，否则返回 false</returns>
        public static bool IsStandardCategorySheetForAux(Worksheet? ws)
        {
            if (ws == null) return false;
            try
            {
                // 仅处理处于可见状态的工作表
                if (ws.Visible != XlSheetVisibility.xlSheetVisible) return false;
                // 提取纯文本工作表名称
                string wsName = Convert.ToString(ws.Name)?.Trim() ?? string.Empty;
                if (string.IsNullOrEmpty(wsName)) return false;

                // 排除系统保留辅助工作表 --硬编码: 系统保留辅助工作表名称--
                if (string.Equals(wsName, "项目信息", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(wsName, Models.ComponentMatchDefaults.ComponentSummarySheetName, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(wsName, "元器件数据管理", StringComparison.OrdinalIgnoreCase))
                {
                    return false;
                }
                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 对「更新当前分类 / 更新所有分类」执行前置合规性校验 (不合规则直接返回明确错误信息，不做兜底)
        /// </summary>
        /// <param name="allCategories">true=更新所有分类，false=更新当前分类</param>
        /// <returns>(是否通过校验, 目标工作表名, 失败原因)</returns>
        public static (bool Valid, string TargetSheetName, string ErrorMessage) ValidateAuxBatchUpdateTarget(bool allCategories)
        {
            try
            {
                // 获取 Excel COM 实例并校验当前活动工作簿
                var app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return (false, string.Empty, "未能连接到 Excel 应用程序。");
                Workbook? wb = app.ActiveWorkbook;
                if (wb == null) return (false, string.Empty, "当前没有打开的工作簿，请先打开成套工程文件。");

                // 校验是否属于合法的成套工程工作簿 (必须包含【项目信息】表)
                if (!Tool.IsProjectWorkbook(wb))
                {
                    return (false, string.Empty, "当前工作簿不是标准的成套工程报价文件（缺少【项目信息】工作表），无法执行辅材壳体更新！");
                }

                // 分支一：更新所有分类 -> 至少需包含 1 个有效分类工作表
                if (allCategories)
                {
                    int validSheetCount = 0;
                    foreach (Worksheet sheet in wb.Worksheets)
                    {
                        if (IsStandardCategorySheetForAux(sheet)) validSheetCount++;
                    }
                    if (validSheetCount == 0)
                    {
                        return (false, string.Empty, "当前工程中未检测到任何可更新的标准分类明细表！");
                    }
                    return (true, string.Empty, string.Empty);
                }

                // 分支二：更新当前分类 -> 校验活动工作表及内部有效箱柜
                Worksheet? activeWs = app.ActiveSheet as Worksheet;
                if (!IsStandardCategorySheetForAux(activeWs))
                {
                    string curName = activeWs != null ? activeWs.Name : "未知";
                    return (false, string.Empty, $"当前工作表【{curName}】不是标准分类明细表，请先切换到需要更新的分类表！");
                }

                // 检查当前分类表内是否包含至少 1 台有效的明细箱柜
                var validCabinets = Tool.GetSheetValidCabinets(activeWs!, wb);
                int detCount = 0;
                foreach (var kvp in validCabinets)
                {
                    if (kvp.Value?.Det != null) detCount++;
                }
                if (detCount == 0)
                {
                    return (false, activeWs!.Name, $"当前分类表【{activeWs!.Name}】中未检测到有效的明细箱柜（缺少 Cab_Det 定义名称）！");
                }

                return (true, activeWs!.Name, string.Empty);
            }
            catch (Exception ex)
            {
                // 返回异常校验失败提示
                return (false, string.Empty, $"校验当前工作簿状态时发生异常：{ex.Message}");
            }
        }

        /// <summary>
        /// 解析当前 Excel 鼠标选中单元格或选区所属的箱柜上下文 (汇总行 Cab_Sum 与明细区 Cab_Det~Tolsum 均支持；未命中不兜底)
        /// </summary>
        /// <returns>ActiveCabinetSelectionContextDto 上下文实体</returns>
        public static ActiveCabinetSelectionContextDto ResolveActiveSelectionCabinetContext()
        {
            // 初始化空上下文对象
            var ctx = new ActiveCabinetSelectionContextDto
            {
                HasActiveCabinet = false,
                IsCategorySheet = false,
                EmptyReason = "请先打开成套工程文件并选中箱柜所在行。"
            };

            try
            {
                // 获取 Excel Application 实例与活动工作簿
                var app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) { ctx.EmptyReason = "未能连接到 Excel 应用程序。"; return ctx; }
                Workbook? wb = app.ActiveWorkbook;
                if (wb == null) { ctx.EmptyReason = "当前没有打开的工作簿。"; return ctx; }

                // 校验成套工程工作簿合法性
                if (!Tool.IsProjectWorkbook(wb))
                {
                    ctx.EmptyReason = "当前工作簿非成套工程文件，请在工程分类表中操作。";
                    return ctx;
                }

                // 提取当前活动工作表并校验是否为标准分类表
                Worksheet? activeWs = app.ActiveSheet as Worksheet;
                ctx.SheetName = activeWs?.Name ?? string.Empty;
                if (!IsStandardCategorySheetForAux(activeWs))
                {
                    ctx.IsCategorySheet = false;
                    ctx.EmptyReason = string.IsNullOrEmpty(ctx.SheetName)
                        ? "当前未激活有效分类表。"
                        : $"当前表【{ctx.SheetName}】非分类明细表，请切换到分类表后点击箱柜行。";
                    return ctx;
                }

                // 标记当前处于标准分类明细表
                ctx.IsCategorySheet = true;
                var validCabinets = Tool.GetSheetValidCabinets(activeWs!, wb);
                if (validCabinets.Count == 0)
                {
                    ctx.EmptyReason = $"分类表【{ctx.SheetName}】中未检测到有效箱柜。";
                    return ctx;
                }

                // 严格按选区与光标识别所属箱柜，禁止 single fallback 以确保空白处呈友好空状态
                // 显式转为 object 实参并强类型接收，彻底避免 dynamic 传染导致 Nullable 自动拆箱报错
                KeyValuePair<int, CabinetAnchorModel>? matched = Tool.GetActiveCabinet((object)app, validCabinets, fallbackSingle: false);
                if (!matched.HasValue || matched.Value.Value?.Det == null)
                {
                    ctx.EmptyReason = "当前鼠标位置不在箱柜行内，请点击汇总行或明细区任意箱柜行。";
                    return ctx;
                }

                // 提取箱柜索引、行号、B 列柜号与 A 列序号
                int cabIndex = matched.Value.Key;
                var anchor = matched.Value.Value;
                int detRow = anchor.DetRow > 0 ? anchor.DetRow : Convert.ToInt32(anchor.Det!.Row);
                string cabTitle = Convert.ToString(activeWs!.Range[$"B{detRow}"].Value)?.Trim() ?? string.Empty;

                // 优先读取汇总行 A 列序号与兜底柜名
                string seqNo = string.Empty;
                int sumRow = anchor.SumRow;
                if (sumRow <= 0 && anchor.Sum != null) { try { sumRow = Convert.ToInt32(anchor.Sum.Row); } catch { } }
                if (sumRow > 0)
                {
                    seqNo = Convert.ToString(activeWs.Range[$"A{sumRow}"].Value)?.Trim() ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(cabTitle))
                    {
                        cabTitle = Convert.ToString(activeWs.Range[$"B{sumRow}"].Value)?.Trim() ?? string.Empty;
                    }
                }

                // 缺失柜号或序号时采用规范占位
                if (string.IsNullOrWhiteSpace(cabTitle)) cabTitle = $"箱柜{cabIndex}";
                if (string.IsNullOrWhiteSpace(seqNo)) seqNo = cabIndex.ToString();

                // 组装命中上下文结果
                ctx.HasActiveCabinet = true;
                ctx.DetName = $"Cab_Det_{cabIndex}";
                ctx.CabinetName = cabTitle;
                ctx.SeqNo = seqNo;
                ctx.DisplayName = $"{cabTitle}({seqNo})";
                ctx.DetRow = detRow;
                ctx.EmptyReason = string.Empty;
                return ctx;
            }
            catch (Exception ex)
            {
                // 记录异常并返回友好提示
                System.Diagnostics.Debug.WriteLine($"[ResolveActiveSelectionCabinetContext] 解析选区箱柜异常: {ex.Message}");
                ctx.EmptyReason = $"读取当前箱柜位置异常：{ex.Message}";
                return ctx;
            }
        }

        /// <summary>
        /// 更新当前指定分类表中的所有箱柜 (自底向上倒序更新，保障行号绝对稳定，带四重极速性能保护与进度反馈)
        /// </summary>
        /// <param name="ws">目标分类工作表</param>
        /// <param name="rules">定额与规则实体</param>
        /// <param name="onProgress">阶段进度通知委托 (百分比, 状态描述)</param>
        /// <returns>包含是否成功、更新箱柜数量与反馈消息的元组</returns>
        public static (bool Success, int UpdatedCabinets, string Message) UpdateCurrentCategoryAuxAndShell(
            Worksheet ws,
            QuotationRules rules,
            Action<int, string>? onProgress = null)
        {
            // 委托给带报警统计的完整报告实现，保证单一逻辑源
            var report = UpdateCurrentCategoryAuxAndShellWithReport(ws, rules, onProgress);
            return (report.Success, report.UpdatedCabinets, report.Message);
        }

        /// <summary>
        /// 更新当前指定分类表中的所有箱柜，并返回含报警台数/条数的汇总报告 (自底向上倒序更新)
        /// </summary>
        /// <param name="ws">目标分类工作表</param>
        /// <param name="rules">定额与规则实体</param>
        /// <param name="onProgress">阶段进度通知委托 (百分比, 状态描述)</param>
        /// <param name="skipQuotaCheck">是否跳过内部额度扣减（供全工作簿批量更新外层统一扣减一次使用）</param>
        /// <returns>CabinetAuxBatchUpdateReport 汇总报告</returns>
        public static CabinetAuxBatchUpdateReport UpdateCurrentCategoryAuxAndShellWithReport(
            Worksheet ws,
            QuotationRules rules,
            Action<int, string>? onProgress = null,
            bool skipQuotaCheck = false)
        {
            // 初始化失败默认报告
            if (ws == null)
            {
                return new CabinetAuxBatchUpdateReport { Success = false, Message = "工作表对象为空。" };
            }

            // 获取 Excel Application COM 实例以控制全局渲染与重算
            dynamic? app = null;
            try { app = ws.Application; } catch { }

            // 暂存原有状态
            bool origScreenUpdating = true;
            bool origDisplayAlerts = true;
            bool origEnableEvents = true;
            XlCalculation origCalculation = XlCalculation.xlCalculationAutomatic;

            if (app != null)
            {
                try
                {
                    // 记录原有状态
                    origScreenUpdating = app.ScreenUpdating;
                    origDisplayAlerts = app.DisplayAlerts;
                    origEnableEvents = app.EnableEvents;
                    origCalculation = app.Calculation;

                    // 开启四重极速性能保护：挂起屏幕刷新、警告弹窗、COM事件与自动重算
                    app.ScreenUpdating = false;
                    app.DisplayAlerts = false;
                    app.EnableEvents = false;
                    app.Calculation = XlCalculation.xlCalculationManual;
                }
                catch { }
            }

            try
            {
                // 获取当前工作表的所属工作簿引用
                Workbook wb = ws.Parent as Workbook;
                // 探测当前分类表下的所有有效箱柜定义
                var validCabinets = Tool.GetSheetValidCabinets(ws, wb);

                // 若未识别到箱柜锚点，尝试执行一次定义名称补齐自愈
                if (validCabinets.Count == 0)
                {
                    // 触发工作表定义名称自动探测补齐
                    Tool.FixAndFillCabinetNamesForSheet(ws);
                    // 重新提取有效箱柜列表
                    validCabinets = Tool.GetSheetValidCabinets(ws, wb);
                }

                // 筛选出包含 Det 明细行的有效箱柜
                var targetCabinets = new List<KeyValuePair<int, CabinetAnchorModel>>();
                foreach (var kvp in validCabinets)
                {
                    // 仅处理具备明细块的箱柜
                    if (kvp.Value?.Det != null)
                    {
                        targetCabinets.Add(kvp);
                    }
                }

                // 若无有效箱柜，直接安全返回
                if (targetCabinets.Count == 0)
                {
                    // 返回无箱柜提示
                    return new CabinetAuxBatchUpdateReport
                    {
                        Success = false,
                        Message = $"工作表【{ws.Name}】中未检测到有效的明细箱柜。"
                    };
                }

                // 非外层全工作簿调度时，在此扣减当前分类更新的 1 次额度（正式授权离线放行）
                if (!skipQuotaCheck && !Auth.AuxBoxQuotaGuard.TryPrepareAndConsumeSingle("update_current_category", out string quotaErr))
                {
                    return new CabinetAuxBatchUpdateReport { Success = false, Message = quotaErr };
                }

                // 核心法则: 按照 Det 物理行号从大到小倒序排列 (自底向上遍历)
                // 优势: 即使下方箱柜因缺少空行插入了新铜排行，绝不影响上方任何箱柜的物理行号！
                targetCabinets.Sort((a, b) =>
                {
                    int rowA = Convert.ToInt32(a.Value.Det.Row);
                    int rowB = Convert.ToInt32(b.Value.Det.Row);
                    return rowB.CompareTo(rowA);
                });

                int totalCount = targetCabinets.Count;
                int successCount = 0;
                int warnCabCount = 0;
                int totalWarnings = 0;

                // 前置扫描当前分类表所有箱柜，统一去重汇总缺失尺寸的 DWG 并一次性预热（避免在多柜循环内反复冷启动 accoreconsole.exe）
                var preScannedCabinets = new List<(string DetName, CabinetScanData ScanData)>(totalCount);
                for (int i = 0; i < totalCount; i++)
                {
                    var kvp = targetCabinets[i];
                    string detName = $"Cab_Det_{kvp.Key}";
                    var scanData = ScanCabinetData(ws, kvp.Key, kvp.Value, rules);
                    if (scanData != null)
                    {
                        preScannedCabinets.Add((detName, scanData));
                    }
                }

                // 一次性批量预热全部缺失的元器件 DWG 尺寸并写入 SQLite（CAD 未开时自动走单次 accoreconsole.exe）
                PrewarmMissingDwgDimensionsForCabinets(preScannedCabinets.Select(x => x.ScanData), onProgress);

                int validScanCount = preScannedCabinets.Count;
                // 遍历倒序箱柜集合执行推导与回写
                for (int i = 0; i < validScanCount; i++)
                {
                    var item = preScannedCabinets[i];
                    string detName = item.DetName;
                    var scanData = item.ScanData;

                    // 计算当前进度百分比 (0~99)
                    int percent = (int)Math.Round((double)i / Math.Max(1, validScanCount) * 100);
                    // 触发进度回调通知
                    onProgress?.Invoke(percent, $"正在推导回写箱柜 [{detName}] ({i + 1}/{validScanCount})...");

                    // 计算推导结果（缺失图纸已在上游批量入库，此处直接命中 SQLite 毫秒级返回）
                    var result = CalculateCabinetAuxAndShell(scanData, rules);
                    if (result == null) continue;

                    // 直接统计计算阶段产生的报警数量，零额外扫描开销
                    if (result.Warnings != null && result.Warnings.Count > 0)
                    {
                        warnCabCount++;
                        totalWarnings += result.Warnings.Count;
                    }

                    // 回写计算结果至当前工作表
                    bool ok = WriteCabinetCalcResultToSheet(ws, scanData, result, rules);
                    if (ok)
                    {
                        // 递增成功计数器
                        successCount++;
                    }
                }

                // 结束前推送 100% 阶段完成提示 (取消全局定义名称刷新，由就地维护小计行求和公式保障准确性)
                onProgress?.Invoke(100, $"工作表【{ws.Name}】共 {successCount} 台箱柜更新完成！");

                // 返回含报警统计的完整汇报实体
                return new CabinetAuxBatchUpdateReport
                {
                    Success = successCount > 0,
                    UpdatedSheets = successCount > 0 ? 1 : 0,
                    UpdatedCabinets = successCount,
                    WarnCabinetCount = warnCabCount,
                    TotalWarnings = totalWarnings,
                    Message = $"成功更新分类表【{ws.Name}】共 {successCount} 台箱柜的数据与公式！"
                };
            }
            catch (Exception ex)
            {
                // 记录异常日志
                System.Diagnostics.Debug.WriteLine($"[UpdateCurrentCategoryAuxAndShell] 更新当前分类异常: {ex.Message}");
                return new CabinetAuxBatchUpdateReport
                {
                    Success = false,
                    Message = $"更新分类表【{ws.Name}】发生异常: {ex.Message}"
                };
            }
            finally
            {
                // 恢复 Excel 原有状态并触发一次全表重算
                if (app != null)
                {
                    try
                    {
                        // 恢复自动重算与事件通知
                        app.Calculation = origCalculation;
                        app.EnableEvents = origEnableEvents;
                        app.DisplayAlerts = origDisplayAlerts;
                        app.ScreenUpdating = origScreenUpdating;
                        // 强制触发当前工作表公式重算以刷新最新数值
                        ws.Calculate();
                    }
                    catch { }
                }
            }
        }

        /// <summary>
        /// 更新当前工作簿中所有分类表的全部箱柜 (全工作簿多表倒序更新，带屏幕刷新性能保护与多表层级进度反馈)
        /// </summary>
        /// <param name="rules">定额与规则实体</param>
        /// <param name="onProgress">阶段进度通知委托 (百分比, 状态描述)</param>
        /// <returns>包含是否成功、更新工作表总数、更新箱柜总数与提示消息的元组</returns>
        public static (bool Success, int UpdatedSheets, int UpdatedCabinets, string Message) UpdateAllCategoriesAuxAndShell(
            QuotationRules rules,
            Action<int, string>? onProgress = null)
        {
            // 委托给带报警统计的完整报告实现
            var report = UpdateAllCategoriesAuxAndShellWithReport(rules, onProgress);
            return (report.Success, report.UpdatedSheets, report.UpdatedCabinets, report.Message);
        }

        /// <summary>
        /// 更新当前工作簿中所有分类表的全部箱柜，并返回含报警汇总统计的完整报告
        /// </summary>
        /// <param name="rules">定额与规则实体</param>
        /// <param name="onProgress">阶段进度通知委托 (百分比, 状态描述)</param>
        /// <returns>CabinetAuxBatchUpdateReport 汇总报告</returns>
        public static CabinetAuxBatchUpdateReport UpdateAllCategoriesAuxAndShellWithReport(
            QuotationRules rules,
            Action<int, string>? onProgress = null)
        {
            // 获取当前 Excel Application COM 接口实例
            dynamic? app = ExcelDnaSafeAccessor.GetApplication();
            if (app == null) return new CabinetAuxBatchUpdateReport { Success = false, Message = "无法连接到 Excel 应用程序。" };

            // 获取当前活动工作簿
            Workbook activeWb = app.ActiveWorkbook;
            if (activeWb == null) return new CabinetAuxBatchUpdateReport { Success = false, Message = "当前没有打开的 Excel 工作簿。" };

            // 暂存原有状态
            bool origScreenUpdating = true;
            bool origDisplayAlerts = true;
            bool origEnableEvents = true;
            XlCalculation origCalculation = XlCalculation.xlCalculationAutomatic;

            try
            {
                origScreenUpdating = app.ScreenUpdating;
                origDisplayAlerts = app.DisplayAlerts;
                origEnableEvents = app.EnableEvents;
                origCalculation = app.Calculation;

                // 开启四重全局性能保护以提升数十倍批量更新吞吐性能
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;
                app.Calculation = XlCalculation.xlCalculationManual;
            }
            catch { }

            int totalUpdatedSheets = 0;
            int totalUpdatedCabinets = 0;
            int totalWarnCabinets = 0;
            int totalWarnings = 0;

            try
            {
                // 先过滤出所有符合条件的有效分类表
                var targetSheets = new List<Worksheet>();
                foreach (Worksheet ws in activeWb.Worksheets)
                {
                    // 复用标准分类表判定辅助函数
                    if (IsStandardCategorySheetForAux(ws))
                    {
                        targetSheets.Add(ws);
                    }
                }

                int sheetTotal = targetSheets.Count;
                if (sheetTotal == 0)
                {
                    return new CabinetAuxBatchUpdateReport { Success = false, Message = "未在工作簿中检测到可更新的有效分类表。" };
                }

                // 全工作簿批量更新统一在外层扣减 1 次额度，避免按工作表循环重复扣次
                if (!Auth.AuxBoxQuotaGuard.TryPrepareAndConsumeSingle("update_all_categories", out string quotaErr))
                {
                    return new CabinetAuxBatchUpdateReport { Success = false, Message = quotaErr };
                }

                // 逐个分类表执行批量倒序更新与公式回写
                for (int sIdx = 0; sIdx < sheetTotal; sIdx++)
                {
                    var ws = targetSheets[sIdx];
                    string wsName = Convert.ToString(ws.Name)?.Trim() ?? $"分类表{sIdx + 1}";

                    try
                    {
                        // 直接在目标工作表对象上更新，免除跨表切表 Activate 开销
                        int currentSheetIndex = sIdx;
                        // 调用当前分类表的批量更新方法（跳过内层重复扣次）并平滑聚合全局进度
                        var categoryResult = UpdateCurrentCategoryAuxAndShellWithReport(ws, rules, (subPercent, subMsg) =>
                        {
                            // 全局百分比 = (已完成表数 / 总表数) * 100 + (单表百分比 / 总表数)
                            int globalPercent = (int)Math.Round(((double)currentSheetIndex / sheetTotal * 100.0) + ((double)subPercent / sheetTotal));
                            if (globalPercent > 99) globalPercent = 99;
                            onProgress?.Invoke(globalPercent, $"[{wsName}] ({currentSheetIndex + 1}/{sheetTotal}): {subMsg}");
                        }, skipQuotaCheck: true);

                        if (categoryResult.Success && categoryResult.UpdatedCabinets > 0)
                        {
                            // 累加成功更新的工作表数量、箱柜数量及报警统计
                            totalUpdatedSheets++;
                            totalUpdatedCabinets += categoryResult.UpdatedCabinets;
                            totalWarnCabinets += categoryResult.WarnCabinetCount;
                            totalWarnings += categoryResult.TotalWarnings;
                        }
                    }
                    catch (Exception exSheet)
                    {
                        // 记录单表处理异常，不阻断后续工作表处理
                        System.Diagnostics.Debug.WriteLine($"[UpdateAllCategoriesAuxAndShell] 处理表【{ws.Name}】异常: {exSheet.Message}");
                    }
                }

                // 全工作簿处理完毕推送 100%
                onProgress?.Invoke(100, $"全工作簿更新完毕！共更新 {totalUpdatedSheets} 个分类表，{totalUpdatedCabinets} 台箱柜。");

                // 构建成功返回消息
                string msg = totalUpdatedSheets > 0
                    ? $"成功更新 {totalUpdatedSheets} 个分类表，共 {totalUpdatedCabinets} 台箱柜的数据与公式！"
                    : "未在工作簿中检测到可更新的有效分类表。";

                return new CabinetAuxBatchUpdateReport
                {
                    Success = totalUpdatedSheets > 0,
                    UpdatedSheets = totalUpdatedSheets,
                    UpdatedCabinets = totalUpdatedCabinets,
                    WarnCabinetCount = totalWarnCabinets,
                    TotalWarnings = totalWarnings,
                    Message = msg
                };
            }
            finally
            {
                // 强制恢复系统屏幕刷新、警告提示与自动计算（单表阶段已分别执行局部重算，免除全簿 Calculate）
                try
                {
                    app.Calculation = origCalculation;
                    app.EnableEvents = origEnableEvents;
                    app.DisplayAlerts = origDisplayAlerts;
                    app.ScreenUpdating = origScreenUpdating;
                }
                catch { }
            }
        }

        /// <summary>
        /// 纯高度驱动的箱柜深度推导方法 (完全解除与电流关联，严格依据高度阶梯推荐深度)
        /// </summary>
        /// <param name="height">箱柜高度 (mm)</param>
        /// <param name="shellConfig">壳体选型规则配置 (可选)</param>
        /// <returns>推荐深度 (mm)</returns>
        public static int DeriveDepthFromHeight(int height, ShellConfig? shellConfig = null)
        {
            // 若未传入规则，则读取全局缓存规则
            if (shellConfig == null)
            {
                // 加载全局计算定额规则
                var rules = LoadQuotationRules();
                // 提取壳体规则
                shellConfig = rules.ShellRules;
            }

            // 提取高度深度梯度列表
            var gradients = shellConfig?.HeightDepthGradients;
            // 校验梯度列表有效性，若为空则提供标准备用梯度 --硬编码--
            if (gradients == null || gradients.Count == 0)
            {
                // 默认标准高度对应深度梯度表 (H <= 400 对应 160mm)
                if (height <= 400) return 160;
                // 400 < H <= 600 对应 180mm
                if (height <= 600) return 180;
                // 600 < H <= 800 对应 200mm
                if (height <= 800) return 200;
                // 800 < H <= 1000 对应 250mm
                if (height <= 1000) return 250;
                // 1000 < H <= 1400 对应 300mm
                if (height <= 1400) return 300;
                // 1400 < H <= 1800 对应 400mm
                if (height <= 1800) return 400;
                // 1800 < H <= 2000 对应 800mm
                if (height <= 2000) return 800;
                // 大于 2000mm 对应 1000mm
                return 1000;
            }

            // 按最大高度升序遍历梯度表查找命中区间
            foreach (var item in gradients.OrderBy(g => g.MaxHeight))
            {
                // 当箱柜高度小于等于当前梯度上限门限时命中
                if (height <= item.MaxHeight)
                {
                    // 返回匹配推荐的深度数值
                    return item.Depth;
                }
            }

            // 若超过所有门限，返回最后一项最大深度的推荐值
            return gradients.Last().Depth;
        }

        /// <summary>
        /// 更新并持久化板材材质单价库与加工预留配置
        /// </summary>
        /// <param name="prices">最新的板材材质价格列表</param>
        /// <param name="allowance">加工预留配置 (可选)</param>
        public static void UpdateMaterialPrices(List<MaterialPriceItem> prices, CabinetAllowanceConfig? allowance = null)
        {
            // 加载当前全局定额规则
            var rules = LoadQuotationRules();
            // 校验输入板材列表
            if (prices != null && prices.Count > 0)
            {
                // 更新壳体规则中的板材单价集合
                rules.ShellRules.MaterialPrices = prices;
            }
            // 校验预留放量配置
            if (allowance != null)
            {
                // 同步更新壳体放量预留
                rules.ShellRules.Allowance = allowance;
            }
            // 将最新配置持久化写回磁盘
            SaveQuotationRules(rules);
        }

        /// <summary>
        /// 将柜体钣金计算出的规格型号与单价回写至当前工作表现有箱柜计费区 (严格遵循规则 6、7、8)
        /// </summary>
        /// <param name="ws">目标工作表</param>
        /// <param name="payload">算料回写载荷实体</param>
        /// <returns>操作结果元组 (是否成功, 提示消息)</returns>
        public static (bool Success, string Message) WriteCalculatedShellToFeeArea(Worksheet ws, CabinetShellWritePayload payload)
        {
            // 校验输入对象与参数有效性
            if (ws == null || payload == null || string.IsNullOrWhiteSpace(payload.CabDetName))
            {
                // 返回参数无效提示
                return (false, "无效的工作表或箱柜定位参数");
            }

            try
            {
                // 规则 8: 在操作 Excel 前必须调用自愈机制确保 4 个定义名称及结构有效
                Tool.FixAndFillCabinetNamesForSheet(ws);

                // 收集并获取当前工作表所有有效箱柜锚点字典
                var validCabinets = Tool.GetSheetValidCabinets(ws);
                CabinetAnchorModel? targetAnchor = null;

                // 遍历定位匹配目标箱柜
                foreach (var kvp in validCabinets)
                {
                    // 匹配 Det 命名 (如 Cab_Det_1)
                    if (string.Equals($"Cab_Det_{kvp.Key}", payload.CabDetName, StringComparison.OrdinalIgnoreCase))
                    {
                        // 命中目标锚点模型
                        targetAnchor = kvp.Value;
                        break;
                    }
                }

                // 校验关键锚点是否存在
                if (targetAnchor == null || targetAnchor.Subsum == null || targetAnchor.Tolsum == null)
                {
                    // 未定位到合法箱柜边界
                    return (false, $"未能在工作表【{ws.Name}】中找到匹配箱柜【{payload.CabDetName}】的计费区域锚点");
                }

                // 提取计费区域物理行号 (规则 6: Cab_Subsum 到 Cab_Tolsum - 1 为计费区域)
                int subsumRow = Convert.ToInt32(targetAnchor.Subsum.Row);
                int tolsumRow = Convert.ToInt32(targetAnchor.Tolsum.Row);
                int feeStartRow = subsumRow;
                int feeEndRow = tolsumRow - 1;

                // 记录是否已在计费区命中现有壳体行
                int matchedPhysRow = -1;

                // -------------------------------------------------------------
                // 1. 扫描现有计费区检查是否有现有“柜体/箱体/壳体”行
                // -------------------------------------------------------------
                if (feeEndRow >= feeStartRow && payload.WriteMode != "insert")
                {
                    // 规则 7: 采用 2D 数组一次性批量读取计费区域所有单元格至内存
                    Range feeRange = ws.Range[$"A{feeStartRow}:H{feeEndRow}"];
                    object[,] feeMatrix = feeRange.Formula as object[,];

                    if (feeMatrix != null)
                    {
                        int rowCount = feeMatrix.GetLength(0);
                        // 遍历计费区每一行
                        for (int r = 1; r <= rowCount; r++)
                        {
                            // 提取 B 列物料名称
                            string bName = feeMatrix[r, 2]?.ToString()?.Trim() ?? string.Empty;
                            // 检查是否命中壳体关键字或自定义名称
                            if (string.Equals(bName, payload.ItemName, StringComparison.OrdinalIgnoreCase) ||
                                bName.IndexOf("柜体", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                bName.IndexOf("箱体", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                bName.IndexOf("壳体", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                // 命中物理行
                                matchedPhysRow = feeStartRow + r - 1;
                                break;
                            }
                        }
                    }
                }

                // -------------------------------------------------------------
                // 2. 模式 A: 命中现有行，执行原位覆盖更新 (替换模式)
                // -------------------------------------------------------------
                if (matchedPhysRow > 0)
                {
                    // 写入 B 列物料名称
                    ws.Range[$"B{matchedPhysRow}"].Value2 = payload.ItemName;
                    // 写入 C 列拼装后的规格型号 (如 XM-800*2200*1000-1.5mm)
                    ws.Range[$"C{matchedPhysRow}"].Value2 = payload.Model;
                    // 写入 E 列单位
                    ws.Range[$"E{matchedPhysRow}"].Value2 = string.IsNullOrWhiteSpace(payload.Unit) ? "台" : payload.Unit;
                    // 写入 F 列数量 (默认 1)
                    ws.Range[$"F{matchedPhysRow}"].Value2 = payload.Quantity > 0 ? payload.Quantity : 1.0;
                    // 写入 G 列单价 (算出的总价)
                    ws.Range[$"G{matchedPhysRow}"].Value2 = Math.Round(payload.UnitPrice, 2);
                    // 写入 H 列总价公式
                    ws.Range[$"H{matchedPhysRow}"].Formula = $"=ROUND(F{matchedPhysRow}*G{matchedPhysRow}, 2)";

                    // 刷新计费区域与总计联动
                    ws.Calculate();
                    // 返回成功消息
                    return (true, $"已成功更新箱柜计费区第 {matchedPhysRow} 行壳体规格【{payload.Model}】与单价【¥{payload.UnitPrice:F2}】！");
                }

                // -------------------------------------------------------------
                // 3. 模式 B: 未找到现有壳体行，或者明确要求插入新行
                // -------------------------------------------------------------
                // 定位插入点在总计行 tolsumRow 之前
                Range insertPos = (Range)ws.Rows[tolsumRow];
                // 插入新行
                insertPos.Insert(XlInsertShiftDirection.xlShiftDown);

                // 新行的物理行号即为原本的 tolsumRow
                int newRowIdx = tolsumRow;
                // 复制上一行的单元格边框与对齐格式
                Range prevRow = (Range)ws.Rows[newRowIdx - 1];
                prevRow.Copy();
                ((Range)ws.Rows[newRowIdx]).PasteSpecial(XlPasteType.xlPasteFormats);

                // 写入序号 (A 列)
                ws.Range[$"A{newRowIdx}"].Value2 = feeEndRow - feeStartRow + 2;
                // 写入物料名称 (B 列)
                ws.Range[$"B{newRowIdx}"].Value2 = payload.ItemName;
                // 写入拼装型号 (C 列)
                ws.Range[$"C{newRowIdx}"].Value2 = payload.Model;
                // 写入单位 (E 列)
                ws.Range[$"E{newRowIdx}"].Value2 = string.IsNullOrWhiteSpace(payload.Unit) ? "台" : payload.Unit;
                // 写入数量 (F 列)
                ws.Range[$"F{newRowIdx}"].Value2 = payload.Quantity > 0 ? payload.Quantity : 1.0;
                // 写入单价 (G 列)
                ws.Range[$"G{newRowIdx}"].Value2 = Math.Round(payload.UnitPrice, 2);
                // 写入总价公式 (H 列)
                ws.Range[$"H{newRowIdx}"].Formula = $"=ROUND(F{newRowIdx}*G{newRowIdx}, 2)";

                // 重新对工作表执行规则 8 自愈以刷新小计和总计公式
                Tool.FixAndFillCabinetNamesForSheet(ws);
                // 刷新全表公式
                ws.Calculate();

                // 返回插入成功提示
                return (true, $"已在计费区第 {newRowIdx} 行成功插入壳体规格【{payload.Model}】，单价【¥{payload.UnitPrice:F2}】！");
            }
            catch (Exception ex)
            {
                // 捕获并返回异常信息
                return (false, $"回写壳体至计费区失败: {ex.Message}");
            }
        }

        /// <summary>
        /// 批量计算的“板材材质”确定策略
        /// 优先级 1（箱柜特征关键词自动识别）：
        /// 箱柜名称/图号中包含 304 -> 自动匹配 不锈钢304；
        /// 箱柜名称/图号中包含 不锈钢 或 201 -> 自动匹配 不锈钢201；
        /// 箱柜名称/图号中包含 冷轧 -> 自动匹配 冷轧板；
        /// 优先级 2（全局基准材质兜底）：
        /// 在【📦 壳体选型规则】中提供「批量计算默认材质」下拉项（默认：镀锌板）。未命中特殊材质关键字的所有箱柜均采用此材质。
        /// </summary>
        /// <param name="cabinetName">箱柜名称或图号</param>
        /// <param name="config">壳体价格定额配置对象</param>
        /// <returns>匹配出的材质名称</returns>
        public static string DetermineMaterial(string cabinetName, ShellPriceConfig? config = null)
        {
            // 提取全局基准材质兜底值，若未设置则默认为 "镀锌板" --硬编码--
            string defaultMaterial = !string.IsNullOrWhiteSpace(config?.DefaultMaterial) ? config.DefaultMaterial : "镀锌板";
            // 校验箱柜名称有效性
            if (string.IsNullOrWhiteSpace(cabinetName))
            {
                // 若箱柜名称为空直接采用基准材质兜底
                return defaultMaterial;
            }

            // 转为大写字母以进行不区分大小写匹配
            string nameUpper = cabinetName.ToUpperInvariant();

            // 优先级 1.1: 包含 304 -> 自动匹配 不锈钢304 --硬编码--
            if (nameUpper.Contains("304"))
            {
                // 返回不锈钢304材质
                return "不锈钢304";
            }

            // 优先级 1.2: 包含 不锈钢 或 201 -> 自动匹配 不锈钢201 --硬编码--
            if (cabinetName.Contains("不锈钢") || nameUpper.Contains("201"))
            {
                // 返回不锈钢201材质
                return "不锈钢201";
            }

            // 优先级 1.3: 包含 冷轧 -> 自动匹配 冷轧板 --硬编码--
            if (cabinetName.Contains("冷轧"))
            {
                // 返回冷轧板材质
                return "冷轧板";
            }

            // 优先级 1.4: 包含 镀锌 -> 自动匹配 镀锌板 --硬编码--
            if (cabinetName.Contains("镀锌"))
            {
                // 返回镀锌板材质
                return "镀锌板";
            }

            // 优先级 2: 全局基准材质兜底 (未命中特殊材质关键字的所有箱柜均采用此材质)
            return defaultMaterial;
        }

        /// <summary>
        /// 批量计算的“板材厚度”确定策略（高度阶梯决策法）
        /// H <= 800mm -> 1.2mm
        /// 800 < H <= 1600mm -> 1.5mm
        /// H > 1600mm -> 2.0mm
        /// </summary>
        /// <param name="height">箱柜高度 (mm)</param>
        /// <param name="config">壳体价格定额配置对象</param>
        /// <returns>推荐板厚 (mm)</returns>
        public static double DetermineThickness(int height, ShellPriceConfig? config = null)
        {
            // 尝试获取配置中的高度阶梯列表
            var gradients = config?.ThicknessGradients;
            // 若配置为空或无条目，采用默认阶梯决策 --硬编码--
            if (gradients == null || gradients.Count == 0)
            {
                // 高度 <= 800mm 对应 1.2mm 板厚 --硬编码--
                if (height <= 800) return 1.2;
                // 800 < H <= 1600mm 对应 1.5mm 板厚 --硬编码--
                if (height <= 1600) return 1.5;
                // H > 1600mm (成套落地开关柜) 对应 2.0mm 板厚 --硬编码--
                return 2.0;
            }

            // 按高度上限升序遍历梯度配置表
            foreach (var item in gradients.OrderBy(g => g.MaxHeight))
            {
                // 当箱柜高度小于等于当前阶梯门限时命中
                if (height <= item.MaxHeight)
                {
                    // 返回命中阶梯的推荐厚度
                    return item.Thickness > 0 ? item.Thickness : 1.5;
                }
            }

            // 若超过所有门限，返回最大高度档位的推荐厚度
            return gradients.Last().Thickness > 0 ? gradients.Last().Thickness : 2.0;
        }

        /// <summary>
        /// 批量计算的“面数”确定策略与钣金价格自动核算 (取消放量)
        /// 面数：自动采用封闭箱体标准（宽深 2.0、宽高 2.0、高深 2.0；若箱柜名称包含“二层板”则自动叠加 1.0 面二层板）
        /// 取消放量：外形尺寸直接算面积，不预留加工折弯放量
        /// </summary>
        /// <param name="cabinetName">箱柜名称</param>
        /// <param name="width">箱宽 (mm)</param>
        /// <param name="height">箱高 (mm)</param>
        /// <param name="depth">箱深 (mm)</param>
        /// <param name="isCabinet">是否为落地柜</param>
        /// <param name="rules">全局计算规则</param>
        /// <returns>核算结果元组 (单价, 展开总面积, 材质, 板厚, 标准型号)</returns>
        public static (double UnitPrice, double Area, string Material, double Thickness, string Model) CalculateShellPrice(
            string cabinetName, int width, int height, int depth, bool isCabinet, QuotationRules? rules = null)
        {
            // 提取壳体价格配置
            var priceConfig = rules?.ShellPriceRules ?? new ShellPriceConfig();

            // 1. 策略 1: 确定板材材质 (优先级1关键字，优先级2默认材质兜底)
            string material = DetermineMaterial(cabinetName, priceConfig);

            // 2. 策略 2: 确定板材厚度 (高度阶梯决策法)
            double thickness = DetermineThickness(height, priceConfig);

            // 3. 策略 3: 确定面数与计算展开面积 (取消放量，直接按外形几何尺寸)
            // 顶底板展开面数 (宽深 W*D，标准封闭箱体为 2.0) --硬编码--
            double faceWD = priceConfig.FaceCountWD > 0 ? priceConfig.FaceCountWD : 2.0;
            // 门背板展开面数 (宽高 H*W，标准封闭箱体为 2.0) --硬编码--
            double faceHW = priceConfig.FaceCountHW > 0 ? priceConfig.FaceCountHW : 2.0;
            // 左右侧板展开面数 (高深 H*D，标准封闭箱体为 2.0) --硬编码--
            double faceHD = priceConfig.FaceCountHD > 0 ? priceConfig.FaceCountHD : 2.0;

            // 检查箱柜名称是否包含“二层板”关键字
            bool hasSecondPlate = !string.IsNullOrWhiteSpace(cabinetName) && cabinetName.Contains("二层板");
            if (hasSecondPlate)
            {
                // 若包含二层板，自动叠加 1.0 面宽高面数 (二层板) --硬编码--
                double extraHW = priceConfig.SecondPlateExtraHW > 0 ? priceConfig.SecondPlateExtraHW : 1.0;
                faceHW += extraHW;
            }

            // 取消放量：宽深高展开面积计算，放量为 0 (单位由 mm² 换算为 m²: 除以 1,000,000)
            double areaWD = faceWD * (width * depth) / 1000000.0;
            // 计算门背板与二层板宽高展开总面积
            double areaHW = faceHW * (height * width) / 1000000.0;
            // 计算左右侧板高深展开总面积
            double areaHD = faceHD * (height * depth) / 1000000.0;
            // 汇总总展开面积 (保留 3 位小数)
            double totalArea = Math.Round(areaWD + areaHW + areaHD, 3);

            // 4. 从单价库匹配该材质该厚度的每平米单价
            double pricePerSq = 0.0;
            // 从配置的板材单价库中查找匹配材质
            var matItem = priceConfig.MaterialPrices?.FirstOrDefault(m => string.Equals(m.MaterialName, material, StringComparison.OrdinalIgnoreCase));
            // 若找到材质项且包含厚度单价明细
            if (matItem != null && matItem.ThicknessPrices != null && matItem.ThicknessPrices.Count > 0)
            {
                // 优先查找厚度完全吻合的规格
                var exact = matItem.ThicknessPrices.FirstOrDefault(t => Math.Abs(t.Thickness - thickness) < 0.05);
                if (exact != null)
                {
                    // 命中精确厚度单价
                    pricePerSq = exact.PricePerSqMeter;
                }
                else
                {
                    // 未命中则查找厚度差值最小的最接近规格
                    var nearest = matItem.ThicknessPrices.OrderBy(t => Math.Abs(t.Thickness - thickness)).First();
                    pricePerSq = nearest.PricePerSqMeter;
                }
            }

            // 兜底单价防为0 (按标准镀锌板基础单价兜底) --硬编码--
            if (pricePerSq <= 0)
            {
                // 1.2mm 兜底 58元/m²，1.5mm 兜底 72元/m²，2.0mm 兜底 96元/m² --硬编码--
                pricePerSq = thickness <= 1.2 ? 58.0 : (thickness <= 1.5 ? 72.0 : 96.0);
            }

            // 单价 = 展开总面积 × 每平米单价 (保留两位小数)
            double unitPrice = Math.Round(totalArea * pricePerSq, 2);

            // 5. 拼装符合工业规范的标准壳体型号
            // 检查是否需要追加二层板后缀
            string secondPlateSuffix = hasSecondPlate ? "(含二层板)" : string.Empty;
            // 拼装标准型号 (去除箱柜型号前缀，直接以尺寸开头: 如 "800*600*200-1.2mm 镀锌板")
            string model = $"{width}*{height}*{depth}-{thickness:F1}mm {material}{secondPlateSuffix}";

            // 返回核算元组
            return (unitPrice, totalArea, material, thickness, model);
        }

        /// <summary>
        /// 在 Excel 中自动滚动并选中指定箱柜明细行或具体元器件单元格
        /// </summary>
        /// <param name="sheetName">目标分类工作表名称</param>
        /// <param name="detName">箱柜 Det 名称 (如 Cab_Det_1)</param>
        /// <param name="targetRow">具体待定位修改的元器件物理行号 (0 表示定位箱柜头行)</param>
        /// <param name="targetCol">具体单元格列名 (如 "W" 列电流，默认 "W")</param>
        /// <returns>是否定位成功</returns>
        public static bool LocateCabinetDetail(string sheetName, string detName, int targetRow = 0, string targetCol = "W")
        {
            // 校验输入参数合法性
            if (string.IsNullOrWhiteSpace(sheetName) || string.IsNullOrWhiteSpace(detName))
            {
                return false;
            }

            try
            {
                // 获取 Excel COM Application 实例
                var app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return false;

                // 获取活动工作簿
                Workbook wb = app.ActiveWorkbook;
                if (wb == null) return false;

                // 获取目标工作表
                Worksheet ws = wb.Worksheets[sheetName] as Worksheet;
                if (ws == null) return false;

                // 若当前活动表不是目标表，先激活目标工作表
                if (app.ActiveSheet is Worksheet currentWs && currentWs.Name != ws.Name)
                {
                    ws.Activate();
                }

                // 获取目标工作表所有有效箱柜映射
                var validCabinets = Tool.GetSheetValidCabinets(ws, wb);
                int targetDetRow = 0;

                // 遍历匹配目标 detName 对应的箱柜行号
                foreach (var kvp in validCabinets)
                {
                    string currentDetTag = $"Cab_Det_{kvp.Key}";
                    if (string.Equals(currentDetTag, detName, StringComparison.OrdinalIgnoreCase))
                    {
                        if (kvp.Value?.Det != null)
                        {
                            targetDetRow = Convert.ToInt32(kvp.Value.Det.Row);
                            break;
                        }
                    }
                }

                // 若未在映射中找到，尝试通过名称管理器直接查询 Range
                if (targetDetRow <= 0)
                {
                    try
                    {
                        var nameRange = ws.Evaluate(detName) as Range;
                        if (nameRange != null)
                        {
                            targetDetRow = nameRange.Row;
                        }
                    }
                    catch { }
                }

                // 校验定位行有效性
                if (targetDetRow <= 0 && targetRow <= 0) return false;

                // 判断是否指定了具体的元器件行号 (如具体的 W 列缺失行)
                if (targetRow > 0)
                {
                    // 视口垂直滚动到目标行上方第 3 行，预留上下文视野
                    app.ActiveWindow.ScrollRow = Math.Max(1, targetRow - 3);
                    // 视口水平滚动回 A 列
                    app.ActiveWindow.ScrollColumn = 1;

                    // 规范化列名 (默认 W 列)
                    string colName = string.IsNullOrWhiteSpace(targetCol) ? "W" : targetCol.Trim();
                    // 显式精准选中目标单元格 (例如 W1072)
                    Range targetCell = ws.Range[$"{colName}{targetRow}"];
                    // 激活选中单元格
                    targetCell?.Select();
                }
                else
                {
                    // 未指定具体行时，视口垂直滚动置顶到该箱柜明细行 (首行展示)
                    app.ActiveWindow.ScrollRow = Math.Max(1, targetDetRow);
                    // 视口水平滚动回 A 列
                    app.ActiveWindow.ScrollColumn = 1;

                    // 显式选中目标明细行的 B 列 (箱柜名称单元格)
                    Range targetCell = ws.Range[$"B{targetDetRow}"];
                    // 激活选中单元格
                    targetCell?.Select();
                }

                // 若 Excel 窗口处于最小化，自动恢复为正常窗口
                if (app.WindowState == (int)XlWindowState.xlMinimized)
                {
                    app.WindowState = (int)XlWindowState.xlNormal;
                }

                return true;
            }
            catch (Exception ex)
            {
                // 记录定位异常日志
                System.Diagnostics.Debug.WriteLine($"[LocateCabinetDetail] 定位异常: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 扫描指定分类工作表下所有箱柜的警告信息 (只读内存推导，不产生任何单元格回写与物理修改)
        /// </summary>
        /// <param name="ws">目标分类工作表</param>
        /// <param name="rules">推导规则配置实体</param>
        /// <returns>全表箱柜报警汇总实体</returns>
        public static CabinetWarningReportDto ScanCategoryAllCabinetWarnings(Worksheet ws, QuotationRules rules)
        {
            // 初始化返回报文数据模型
            var report = new CabinetWarningReportDto
            {
                SheetName = ws?.Name ?? string.Empty
            };
            // 基础非空校验，若工作表为空则直接返回
            if (ws == null) return report;

            try
            {
                // 获取当前工作表所属的工作簿引用
                Workbook wb = ws.Parent as Workbook;
                // 探测提取当前分类表下所有已注册的箱柜锚点映射
                var validCabinets = Tool.GetSheetValidCabinets(ws, wb);

                // 若未识别到箱柜锚点，尝试执行一次定义名称自愈探测补齐
                if (validCabinets.Count == 0)
                {
                    // 修复补齐定义名称
                    Tool.FixAndFillCabinetNamesForSheet(ws);
                    // 重新提取有效箱柜映射
                    validCabinets = Tool.GetSheetValidCabinets(ws, wb);
                }

                // 筛选包含 Det 明细行的有效箱柜集合
                var targetCabinets = new List<KeyValuePair<int, CabinetAnchorModel>>();
                // 遍历全部已探测的箱柜
                foreach (var kvp in validCabinets)
                {
                    // 仅收录具备明细块有效锚点的箱柜
                    if (kvp.Value?.Det != null)
                    {
                        // 添加至待扫描列表
                        targetCabinets.Add(kvp);
                    }
                }

                // 按照明细行号从小到大正序排列，保证列表排布与表格自上而下物理顺序一致
                targetCabinets.Sort((a, b) =>
                {
                    // 提取箱柜 A 的明细行号
                    int rowA = Convert.ToInt32(a.Value.Det.Row);
                    // 提取箱柜 B 的明细行号
                    int rowB = Convert.ToInt32(b.Value.Det.Row);
                    // 执行从小到大正序比较
                    return rowA.CompareTo(rowB);
                });

                // 记录当前分类表下的有效箱柜总台数
                report.TotalCabinets = targetCabinets.Count;

                // 前置扫描所有箱柜，统一一次性预热缺失的 DWG 尺寸（避免逐柜重复拉起 accoreconsole.exe）
                var warningPreScans = new List<(int CabIndex, int DetRow, string CabTitle, string SeqNo, string DisplayName, CabinetScanData? ScanData)>(targetCabinets.Count);
                foreach (var kvp in targetCabinets)
                {
                    int cabIndex = kvp.Key;
                    var anchor = kvp.Value;
                    int detRow = Convert.ToInt32(anchor.Det.Row);

                    string cabTitle = ws.Range[$"B{detRow}"].Value?.ToString()?.Trim() ?? string.Empty;
                    string seqNo = string.Empty;
                    if (anchor.Sum != null)
                    {
                        int sumRow = Convert.ToInt32(anchor.Sum.Row);
                        seqNo = ws.Range[$"A{sumRow}"].Value?.ToString()?.Trim() ?? string.Empty;
                        if (string.IsNullOrWhiteSpace(cabTitle))
                        {
                            cabTitle = ws.Range[$"B{sumRow}"].Value?.ToString()?.Trim() ?? string.Empty;
                        }
                    }
                    if (string.IsNullOrWhiteSpace(cabTitle)) cabTitle = $"箱柜{cabIndex}";
                    if (string.IsNullOrWhiteSpace(seqNo)) seqNo = cabIndex.ToString();
                    string displayName = $"{cabTitle}({seqNo})";

                    var scanData = ScanCabinetData(ws, cabIndex, anchor, rules);
                    warningPreScans.Add((cabIndex, detRow, cabTitle, seqNo, displayName, scanData));
                }

                PrewarmMissingDwgDimensionsForCabinets(warningPreScans.Where(x => x.ScanData != null).Select(x => x.ScanData!));

                // 遍历每一个有效箱柜执行内存只读推导与告警提取
                foreach (var pre in warningPreScans)
                {
                    int cabIndex = pre.CabIndex;
                    int detRow = pre.DetRow;
                    string cabTitle = pre.CabTitle;
                    string seqNo = pre.SeqNo;
                    string displayName = pre.DisplayName;
                    var scanData = pre.ScanData;
                    // 初始化该箱柜的告警信息列表
                    var warnings = new List<string>();

                    // 若扫描数据有效，执行内存智能推导
                    if (scanData != null)
                    {
                        // 执行只读内存推导计算 (提取计算中拦截并生成的全部警告信息)
                        var result = CalculateCabinetAuxAndShell(scanData, rules);
                        // 校验并收集计算结果中的警告列表
                        if (result?.Warnings != null && result.Warnings.Count > 0)
                        {
                            // 将所有警告加入当前箱柜警告列表
                            warnings.AddRange(result.Warnings);
                        }
                    }

                    // 构建单个箱柜报警明细条目模型
                    var item = new CabinetWarningSummaryItem
                    {
                        // 所属工作表
                        SheetName = ws.Name,
                        // 箱柜定义名称
                        DetName = $"Cab_Det_{cabIndex}",
                        // 箱柜基础名称
                        CabinetName = cabTitle,
                        // 汇总序号
                        SeqNo = seqNo,
                        // 显示全称
                        DisplayName = displayName,
                        // 明细物理行号
                        DetRow = detRow,
                        // 警告内容列表
                        Warnings = warnings
                    };

                    // 若该箱柜存在告警项，累加统计指标
                    if (warnings.Count > 0)
                    {
                        // 递增异常箱柜计数
                        report.WarnCabinetCount++;
                        // 累加总报警项数
                        report.TotalWarnings += warnings.Count;
                    }

                    // 添加至汇总条目列表中
                    report.Items.Add(item);
                }
            }
            catch (Exception ex)
            {
                // 记录扫描异常日志
                System.Diagnostics.Debug.WriteLine($"[ScanCategoryAllCabinetWarnings] 扫描箱柜报警异常: {ex.Message}");
            }

            // 返回全表报警汇总实体
            return report;
        }
    }
}
