using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Text.RegularExpressions;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo
{
    /// <summary>
    /// ExcelServices 公共服务类: 元器件型号参数（极数与电流）双通道流水线解析与内存批量回填
    /// </summary>
    public static partial class ExcelServices
    {
        // 预定义排除占位掩码字符串
        private const string MASK_PLACEHOLDER = " ___MASKED___ ";

        // 缓存当前已打开的型号参数识别配置窗体实例
        private static ModelParamParserForm? _modelParamParserForm = null;

        /// <summary>
        /// 弹出基于 WebView2 + Vue 3 的“元器件型号参数识别设置”窗口
        /// </summary>
        public static void ShowModelParamParserDialog()
        {
            try
            {
                // 以标准非模态方式展示型号参数识别窗口 (挂载 Excel 主句柄并保持置顶交互)
                ShowModelessForm(ref _modelParamParserForm, () => new ModelParamParserForm());
            }
            catch (Exception ex)
            {
                // 弹出异常提示
                System.Windows.Forms.MessageBox.Show($"打开型号参数识别窗口失败: {ex.Message}", "错误", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 点击 Ribbon「识别极数电流」主按钮：读取本地配置直接识别选中单列并写回 Excel（成功写状态栏，失败弹窗）
        /// </summary>
        public static void ExecuteQuickModelParamParse()
        {
            try
            {
                // 加载并规范化当前本地保存的型号识别配置
                var controller = new Controllers.ModelParamParserController();
                var activeConfig = controller.LoadConfig();

                // 调用批量识别引擎处理当前选区并回填结果
                var batchResult = ExecuteBatchModelParse(activeConfig);
                if (batchResult.Success)
                {
                    // 成功时仅在 Excel 左下角状态栏轻量提示，不弹窗打断用户操作
                    try
                    {
                        dynamic? app = ExcelDna.Integration.ExcelDnaUtil.Application;
                        if (app != null)
                        {
                            app.StatusBar = $"✓ {batchResult.Message}";
                        }
                    }
                    catch { }
                }
                else
                {
                    // 校验不通过或执行失败时弹窗提醒原因
                    System.Windows.Forms.MessageBox.Show(
                        batchResult.Message,
                        "识别极数电流",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志并弹出错误提示
                LogHelper.WriteLog($"[ExcelServices] ExecuteQuickModelParamParse 异常: {ex.Message}");
                System.Windows.Forms.MessageBox.Show(
                    $"识别极数电流失败: {ex.Message}",
                    "错误",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 元器件名称/类别解析核心逻辑: 中文强直通 -> 清洗预处理 -> 漏电预检 -> 全字典长词降序优先匹配 -> 单双字母边界防护 -> 漏电自动升格
        /// </summary>
        /// <param name="rawModel">原始型号文本</param>
        /// <param name="config">配置对象</param>
        /// <param name="hitRuleTitle">命中的规则说明或决策轨迹</param>
        /// <returns>提取出的元器件分类名称 (如微型断路器、塑壳断路器、微型漏电)</returns>
        public static string ParseCategory(string rawModel, ModelParserConfig config, out string hitRuleTitle, out string matchedCode)
        {
            // 初始化输出命中规则说明
            hitRuleTitle = string.Empty;
            // 初始化输出命中的代号
            matchedCode = string.Empty;
            // 校验输入字符串是否为空
            if (string.IsNullOrWhiteSpace(rawModel)) return string.Empty;

            // 校验配置与特征字典是否存在
            if (config.CategoryDict == null || config.CategoryDict.Count == 0)
            {
                // 字典为空提示
                hitRuleTitle = "类别特征词典库为空";
                return string.Empty;
            }

            // 规整输入文本 (去除多余首尾空格)
            string trimmedModel = rawModel.Trim();

            // ==================== 1. 中文品名强直通 (最高优先级，零误判) ====================
            // 优先检查型号文本中是否已显式包含某个类别全名 (按类别名称字符长度降序比对)
            foreach (var catName in System.Linq.Enumerable.OrderByDescending(config.CategoryDict.Keys, k => k.Length))
            {
                // 若原始文本中包含完整的类别名称
                if (trimmedModel.IndexOf(catName, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    // 记录直接命中中文品名
                    hitRuleTitle = $"直接命中中文品名 [{catName}]";
                    // 记录命中的中文品名
                    matchedCode = catName;
                    // 检查是否需要漏电升格
                    return CheckLeakageUpgrade(catName, trimmedModel, config, ref hitRuleTitle);
                }
            }

            // ==================== 2. 清洗预处理与漏电特征预检 ====================
            // 检测是否存在漏电特征 (LE, VIGI, L, 漏电等)
            bool hasLeakage = DetectLeakageFeature(trimmedModel, config);

            // 清洗掉干扰字符：过滤末尾独立的额定电流(如 16A, 32A)、电压(如 400V, 220V)、极数(如 3P, 4P)
            // 避免单字母 A 误触发接触器，单字母 V 误触发浪涌
            string sanitizedModel = CleanModelInterference(trimmedModel);

            // 兼容性预处理: 处理工业标准中 KB0 与 KBO 的混淆
            sanitizedModel = Regex.Replace(sanitizedModel, @"\bKB0\b", "KBO", RegexOptions.IgnoreCase);

            // ==================== 3. 全字典代号按长度降序（从长到短）扁平化匹配 ====================
            // 收集所有分类的代号项，按代号长度严格降序排列 (实现长词优先原则，避免短词吞噬)
            var flattenedCodes = new List<(string Category, string Code)>();
            foreach (var kvp in config.CategoryDict)
            {
                // 遍历当前分类下的所有特征代号
                if (kvp.Value == null) continue;
                foreach (var code in kvp.Value)
                {
                    // 过滤空代号
                    if (!string.IsNullOrWhiteSpace(code))
                    {
                        flattenedCodes.Add((kvp.Key, code.Trim()));
                    }
                }
            }

            // 严格按代号字符长度降序排序 (如 PMAC515A > BM30L > DZ47 > XT > A)
            var sortedCodes = System.Linq.Enumerable.ToList(System.Linq.Enumerable.OrderByDescending(flattenedCodes, x => x.Code.Length));

            // 循环遍历排序后的代号项逐一比对
            foreach (var item in sortedCodes)
            {
                // 提取当前比对分类与代号
                string category = item.Category;
                string code = item.Code;

                // 判断当前代号是否命中型号文本 (区分长代号与短代号边界保护)
                if (IsCodeMatched(sanitizedModel, code, config.EnableShortCodeBoundaryGuard))
                {
                    // 记录命中的代号
                    hitRuleTitle = $"命中代号 [{code}] ➔ 归类为 [{category}]";
                    // 记录命中的特征代号 (如 CJ20)
                    matchedCode = code;

                    // ==================== 4. 漏电自动升格机制 (规则 4) ====================
                    if (config.EnableLeakageUpgrade && hasLeakage)
                    {
                        // 若命中微型断路器且带漏电，升格为微型漏电
                        if (category.Equals("微型断路器", StringComparison.OrdinalIgnoreCase))
                        {
                            hitRuleTitle = $"命中微断代号 [{code}] ➔ 识别漏电特征升格为 [微型漏电]";
                            return "微型漏电"; // --硬编码-- 升格为微型漏电
                        }
                        // 若命中塑壳断路器且带漏电，升格为塑壳漏电
                        if (category.Equals("塑壳断路器", StringComparison.OrdinalIgnoreCase))
                        {
                            hitRuleTitle = $"命中塑壳代号 [{code}] ➔ 识别漏电特征升格为 [塑壳漏电]";
                            return "塑壳漏电"; // --硬编码-- 升格为塑壳漏电
                        }
                    }

                    // 返回命中的元器件分类名称
                    return category;
                }
            }

            // 未命中任何分类代号
            hitRuleTitle = "未匹配到已知元器件代号";
            return string.Empty;
        }

        /// <summary>
        /// 兼容保留原有单输出 ParseCategory 接口签名
        /// </summary>
        public static string ParseCategory(string rawModel, ModelParserConfig config, out string hitRuleTitle)
        {
            // 转发调用完整方法并忽略命中代号输出
            return ParseCategory(rawModel, config, out hitRuleTitle, out _);
        }

        /// <summary>
        /// 对原始型号文本中已识别出的元器件代号或中文品名执行安全遮蔽（替换为等长空格），
        /// 确保系列型号代号中包含的数字（如 CJ20 的 20、DZ47 的 47、NM1 的 1、C65 的 65 等）
        /// 彻底不参与后续极数与电流流水线的计算与提取，从根本上杜绝误判干扰
        /// </summary>
        /// <param name="rawModel">原始型号字符串</param>
        /// <param name="matchedCode">类别通道命中的特征代号或中文品名</param>
        /// <returns>代号安全遮蔽后的型号字符串</returns>
        public static string MaskMatchedCategoryCode(string rawModel, string matchedCode)
        {
            // 校验原始型号与命中的代号是否有效
            if (string.IsNullOrWhiteSpace(rawModel) || string.IsNullOrWhiteSpace(matchedCode))
            {
                // 无有效代号时直接返回原始文本
                return rawModel ?? string.Empty;
            }

            // 获取规整后的代号文本
            string code = matchedCode.Trim();

            // 1. 针对 2 个字符及以上的代号或中文（如 CJ20, DZ47, NM1, C65, 接触器等）
            if (code.Length >= 2)
            {
                // 查找该代号在原始型号中第一次出现的位置（不区分大小写）
                int idx = rawModel.IndexOf(code, StringComparison.OrdinalIgnoreCase);
                if (idx >= 0)
                {
                    // 构造等长度的占位空格字符串，保持其他文本位置不产生粘连
                    string padSpaces = new string(' ', code.Length);
                    // 将命中的代号切片替换为等长空格
                    return rawModel.Substring(0, idx) + padSpaces + rawModel.Substring(idx + code.Length);
                }
            }
            // 2. 针对单字符短代号（如单字母 A 接触器、G 隔离开关）
            else if (code.Length == 1)
            {
                // 单字母必须严格限制在开头或带分隔符的位置，防止将 16A 的 A 误遮蔽
                string pattern = $@"(^|[\s\-_/]){Regex.Escape(code)}(?=[0-9\-_/])";
                // 使用 Regex 进行安全首个替换为相同长度空格
                return Regex.Replace(rawModel, pattern, m => m.Groups[1].Value + " ", RegexOptions.IgnoreCase);
            }

            // 兜底返回原文本
            return rawModel;
        }

        /// <summary>
        /// 仅移除已识别的元器件名称代号（保留壳架后缀如 -40），并折叠多余空白
        /// </summary>
        private static string RemoveCategoryCodeForParams(string rawModel, string matchedCode)
        {
            // 先执行代号精准遮蔽替换为空格
            string masked = MaskMatchedCategoryCode(rawModel, matchedCode);
            // 将连续空白折叠为单个空格并去除首尾空白
            return Regex.Replace(masked, @"\s+", " ").Trim();
        }

        /// <summary>
        /// 在电流匹配前将已识别到的极数原始文本替换为空，并折叠多余空白
        /// </summary>
        private static string RemoveMatchedPoleText(string sourceText, string matchedPoleRaw)
        {
            if (string.IsNullOrWhiteSpace(sourceText)) return string.Empty;
            // 未捕获到具体原始文本时直接返回清理空白后的源串
            if (string.IsNullOrWhiteSpace(matchedPoleRaw))
            {
                return Regex.Replace(sourceText, @"\s+", " ").Trim();
            }

            // 查找极数原始匹配文本的首次出现位置（不区分大小写）
            int idx = sourceText.IndexOf(matchedPoleRaw, StringComparison.OrdinalIgnoreCase);
            if (idx >= 0)
            {
                // 将极数片段替换为空格，防止两侧字符直接粘连
                string replaced = sourceText.Substring(0, idx) + " " + sourceText.Substring(idx + matchedPoleRaw.Length);
                return Regex.Replace(replaced, @"\s+", " ").Trim();
            }

            return Regex.Replace(sourceText, @"\s+", " ").Trim();
        }

        /// <summary>
        /// 从当前 Excel 用户选中的规则区域一键导入元器件分类与系列特征代号库 (第一行是类别名称，下方是各代号)
        /// </summary>
        /// <param name="message">导入结果汇总提示文本</param>
        /// <returns>导入成功的字典集合 (若失败返回 null)</returns>
        public static Dictionary<string, List<string>>? ImportCategoryDictFromExcelSelection(out string message)
        {
            try
            {
                // 获取当前正在运行的 Excel 顶级 Application 实例
                dynamic? app = ExcelDna.Integration.ExcelDnaUtil.Application;
                if (app == null)
                {
                    // 无法获取 Excel 应用提示
                    message = "未检测到运行中的 Excel 应用程序实例";
                    return null;
                }

                // 获取用户在 Excel 中当前选中的区域 (Selection)
                dynamic? selection = app.Selection;
                if (selection == null)
                {
                    // 未选择区域提示
                    message = "请先在 Excel 中选择包含表头分类与型号字母的区域";
                    return null;
                }

                // 获取选区行列数
                int totalRows = (int)selection.Rows.Count;
                int totalCols = (int)selection.Columns.Count;

                // 至少需要 2 行 1 列才构成有效的特征表 (第 1 行是类别名称，第 2 行开始是代号)
                if (totalRows < 2 || totalCols < 1)
                {
                    message = "所选区域过小，请选择至少包含 1 行表头分类与下方代号的表格区域";
                    return null;
                }

                // ==================== 纯内存一次性直读二维数组 (符合规范第 7 条) ====================
                object[,] rawArray = ConvertTo2DArray(selection.Value2, totalRows, totalCols);

                // 构造导入的目标分类字典
                var importedDict = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
                int totalCodesCount = 0;

                // 遍历选区中的每一列
                for (int col = 1; col <= totalCols; col++)
                {
                    // 第一行是元器件分类名称
                    object headerVal = rawArray[1, col];
                    string categoryName = headerVal?.ToString()?.Trim() ?? string.Empty;

                    // 若表头名称为空则跳过该列
                    if (string.IsNullOrWhiteSpace(categoryName)) continue;

                    // 若字典中未包含该分类则初始化代号列表
                    if (!importedDict.ContainsKey(categoryName))
                    {
                        importedDict[categoryName] = new List<string>();
                    }

                    // 从第 2 行开始往下遍历该列所有代号
                    for (int row = 2; row <= totalRows; row++)
                    {
                        // 获取当前单元格文本
                        object cellVal = rawArray[row, col];
                        string code = cellVal?.ToString()?.Trim() ?? string.Empty;

                        // 过滤空值
                        if (string.IsNullOrWhiteSpace(code)) continue;

                        // 避免同一个分类中代号重复
                        if (!importedDict[categoryName].Contains(code, StringComparer.OrdinalIgnoreCase))
                        {
                            importedDict[categoryName].Add(code);
                            totalCodesCount++;
                        }
                    }
                }

                // 检查导入成果
                if (importedDict.Count == 0)
                {
                    message = "未能从选区第一行识别到有效的元器件分类名称";
                    return null;
                }

                // 成功导入汇总提示
                message = $"成功从 Excel 选区导入 {importedDict.Count} 个元器件类别，共 {totalCodesCount} 个型号特征代号！";
                return importedDict;
            }
            catch (Exception ex)
            {
                // 记录异常信息
                message = $"从 Excel 导入特征库异常: {ex.Message}";
                return null;
            }
        }

        /// <summary>
        /// 检测型号文本中是否包含漏电保护特征
        /// </summary>
        private static bool DetectLeakageFeature(string text, ModelParserConfig config)
        {
            // 校验漏电升格开关
            if (!config.EnableLeakageUpgrade) return false;
            // 校验漏电关键词列表
            if (config.LeakageKeywords == null || config.LeakageKeywords.Count == 0) return false;

            // 遍历配置的漏电关键词列表进行正则或包含判断
            foreach (var kw in config.LeakageKeywords)
            {
                // 跳过空关键词
                if (string.IsNullOrWhiteSpace(kw)) continue;

                // 针对单字母 L: 必须紧随在断路器代号或极数后面 (如 BM30L, HSM1L, CH3L, DZ47L, 3P+L)
                if (kw.Trim().Equals("L", StringComparison.OrdinalIgnoreCase))
                {
                    // 正则匹配断路器常见紧贴 L 后缀 (如 BM30L, DZ47LE, DZ47L, 3300L)
                    if (Regex.IsMatch(text, @"(?:[A-Za-z0-9]+L\b|[A-Za-z0-9]+L(?=[-\s/]))", RegexOptions.IgnoreCase))
                    {
                        return true;
                    }
                }
                // 针对多字符关键词 (如 LE, VIGI, GS, 漏电, 残流)
                else
                {
                    // 使用不区分大小写的包含匹配
                    if (text.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        return true;
                    }
                }
            }

            // 未检测到漏电特征
            return false;
        }

        /// <summary>
        /// 清洗型号文本中的干扰电气参数 (避免 16A 的 A 误判为接触器, 400V 的 V 误判为浪涌)
        /// </summary>
        private static string CleanModelInterference(string raw)
        {
            // 空字符串直接返回
            if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
            // 过滤末尾独立电流单位 A (如 16A, 32A, 100A, 630A)，保留主代号
            string cleaned = Regex.Replace(raw, @"(?<=\b|\d)(?:\d+(?:\.\d+)?)\s*A\b", " ", RegexOptions.IgnoreCase);
            // 过滤电压单位 V / VAC / VDC (如 220V, 380V, 400V)
            cleaned = Regex.Replace(cleaned, @"(?<=\b|\d)(?:220|230|380|400|690)\s*V(?:AC|DC)?\b", " ", RegexOptions.IgnoreCase);
            // 过滤分断能力 kA (如 4.5kA, 6kA, 10kA)
            cleaned = Regex.Replace(cleaned, @"(?<=\b|\d)(?:\d+(?:\.\d+)?)\s*kA\b", " ", RegexOptions.IgnoreCase);
            // 过滤剩余动作电流 mA (如 30mA, 100mA)
            cleaned = Regex.Replace(cleaned, @"(?<=\b|\d)(?:\d+(?:\.\d+)?)\s*mA\b", " ", RegexOptions.IgnoreCase);
            // 返回清洗后的字符串
            return cleaned;
        }

        /// <summary>
        /// 判定特定特征代号是否在清洗后的型号文本中有效命中 (结合长短代号与安全边界策略)
        /// </summary>
        private static bool IsCodeMatched(string text, string code, bool enableBoundaryGuard)
        {
            // 校验入参有效性
            if (string.IsNullOrWhiteSpace(text) || string.IsNullOrWhiteSpace(code)) return false;

            // 1. 针对 3 字符及以上的长代号 (如 DZ47, NXB, NSX, PMAC515A)
            if (code.Length >= 3)
            {
                // 直接使用不区分大小写的匹配
                return text.IndexOf(code, StringComparison.OrdinalIgnoreCase) >= 0;
            }

            // 2. 针对 1~2 字符的短代号 (如 A, T, G, SC, VC, DD, DT, XT)
            if (!enableBoundaryGuard)
            {
                // 若未开启安全边界，使用普通包含
                return text.IndexOf(code, StringComparison.OrdinalIgnoreCase) >= 0;
            }

            // 3. 针对单字符短代号 (如接触器的 A, 热继电器的 T, 隔离开关的 G)
            if (code.Length == 1)
            {
                // 排除施耐德 A9 微断误判为接触器
                if (code.Equals("A", StringComparison.OrdinalIgnoreCase))
                {
                    // 若是 A9 或 Acti9 开头，绝不是接触器，而是微型断路器
                    if (Regex.IsMatch(text, @"\bA9[A-Za-z0-9]*\b", RegexOptions.IgnoreCase) ||
                        text.IndexOf("Acti9", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        return false;
                    }
                }

                // 单字母必须位于起始位置、或前面有分隔符，且后面紧跟数字或破折号 (如 A9-10, CJX2, T-10)
                string patternSingle = $@"(?:^|[\s\-_/]){Regex.Escape(code)}(?=[0-9\-_/])";
                return Regex.IsMatch(text, patternSingle, RegexOptions.IgnoreCase);
            }

            // 4. 针对双字符短代号 (如 SC, VC, VB, DD, DT, T1~T7, XT)
            // 必须满足前后不是英文字母 (防止 ISCB 中的 SC, VAC 中的 VC 误命中)
            string patternDouble = $@"(?<![A-Za-z]){Regex.Escape(code)}(?![A-Za-z])";
            if (Regex.IsMatch(text, patternDouble, RegexOptions.IgnoreCase))
            {
                return true;
            }

            // 双字母若后面紧跟破折号或数字 (如 XT1, T1-100, VC-40) 亦视为命中
            string patternWithNumber = $@"(?<![A-Za-z]){Regex.Escape(code)}[0-9\-_/]";
            return Regex.IsMatch(text, patternWithNumber, RegexOptions.IgnoreCase);
        }

        /// <summary>
        /// 检查命中中文品名时是否需进行漏电升格
        /// </summary>
        private static string CheckLeakageUpgrade(string catName, string text, ModelParserConfig config, ref string hitRuleTitle)
        {
            // 判断是否启用升格并且含有漏电特征
            if (config.EnableLeakageUpgrade && DetectLeakageFeature(text, config))
            {
                // 微型断路器升格为微型漏电
                if (catName.Equals("微型断路器", StringComparison.OrdinalIgnoreCase))
                {
                    hitRuleTitle = $"直接命中中文 [{catName}] ➔ 识别漏电特征升格为 [微型漏电]";
                    return "微型漏电"; // --硬编码-- 升格为微型漏电
                }
                // 塑壳断路器升格为塑壳漏电
                if (catName.Equals("塑壳断路器", StringComparison.OrdinalIgnoreCase))
                {
                    hitRuleTitle = $"直接命中中文 [{catName}] ➔ 识别漏电特征升格为 [塑壳漏电]";
                    return "塑壳漏电"; // --硬编码-- 升格为塑壳漏电
                }
            }
            // 不需要升格则返回原名称
            return catName;
        }

        /// <summary>
        /// 极数解析核心逻辑: 经历前置排除过滤 -> 多级顺位流水线 -> 后置标称白名单校验
        /// </summary>
        /// <param name="rawModel">原始型号文本</param>
        /// <param name="config">配置对象</param>
        /// <param name="hitRuleTitle">命中的规则标题</param>
        /// <param name="matchedRawText">在文本中实际命中的极数原始片段 (供电流识别前移除)</param>
        /// <returns>提取出的极数结果（如 3, 1N, 3N）</returns>
        public static string ParsePoles(string rawModel, ModelParserConfig config, out string hitRuleTitle, out string matchedRawText)
        {
            // 初始化命中规则与原始匹配文本输出变量
            hitRuleTitle = string.Empty;
            matchedRawText = string.Empty;
            // 校验输入字符串是否为空
            if (string.IsNullOrWhiteSpace(rawModel)) return string.Empty;

            // 1. 前置必去项与负向排除过滤 (如将 IP65, IP20 中的 P 过滤，避免误识别为极数)
            string cleanText = MaskPoleExclusions(rawModel, config.PoleExcludeKeywords);

            // 2. 依次遍历用户配置的极数顺位流水线规则
            if (config.PolePipeline != null)
            {
                foreach (var rule in config.PolePipeline)
                {
                    // 若当前顺位规则被用户禁用，则跳过
                    if (!rule.Enabled) continue;

                    // 尝试使用当前规则提取极数及命中的原始片段
                    string extracted = TryExtractPoleByRule(cleanText, rule, out string rawMatchedSpan);

                    // 检查是否提取到了非空内容
                    if (!string.IsNullOrWhiteSpace(extracted))
                    {
                        // 3. 后置标称白名单校验 (如过滤 8P, 99P 等非标极数)
                        if (ValidatePoleWhitelist(extracted, config))
                        {
                            // 记录命中的顺位规则标题与原始匹配片段
                            hitRuleTitle = rule.Title;
                            matchedRawText = rawMatchedSpan;
                            // 格式化输出 (统一去除 P、+ 和空格，如 3, 1N, 3N)
                            return FormatPoleOutput(extracted, config.PoleFormat);
                        }
                    }
                }
            }

            // 所有顺位均未匹配或未通过白名单，返回空
            return string.Empty;
        }

        /// <summary>
        /// 兼容保留原有 3 参数 ParsePoles 接口签名
        /// </summary>
        public static string ParsePoles(string rawModel, ModelParserConfig config, out string hitRuleTitle)
        {
            return ParsePoles(rawModel, config, out hitRuleTitle, out _);
        }

        /// <summary>
        /// 电流解析核心逻辑: 经历前置排除 -> 按顺位短路匹配 (首条合规规则即停止) -> 取绝对值与白名单校验 -> 取最小值
        /// </summary>
        /// <param name="rawModel">已去除名称与极数的型号文本</param>
        /// <param name="config">配置对象</param>
        /// <param name="hitRuleTitle">命中的规则标题</param>
        /// <param name="candidateList">命中顺位规则内通过白名单的候选电流值</param>
        /// <returns>提取出的最小电流与空最大电流元组 (MinCurrent, "")</returns>
        public static (string MinCurrent, string MaxCurrent) ParseCurrentMinMax(string rawModel, ModelParserConfig config, out string hitRuleTitle, out List<string> candidateList)
        {
            // 初始化命中规则输出变量
            hitRuleTitle = string.Empty;
            // 初始化候选值输出列表
            candidateList = new List<string>();

            // 校验输入字符串有效性
            if (string.IsNullOrWhiteSpace(rawModel)) return (string.Empty, string.Empty);

            // 1. 前置必去项与负向排除过滤 (如将 100mA, 10kA, 220V 掩码，避免误提取为额定电流)
            string cleanText = MaskCurrentExclusions(rawModel, config.CurrentExcludeKeywords);

            // 存储首条合规顺位规则命中的所有合法数值
            var validCandidates = new List<(double Value, string OriginalStr, string RuleTitle)>();

            // 2. 依次遍历用户配置的所有启用电流顺位规则，命中即停止 (顺位短路)
            if (config.CurrentPipeline != null)
            {
                foreach (var rule in config.CurrentPipeline)
                {
                    // 跳过未启用的顺位规则
                    if (!rule.Enabled) continue;

                    // 从清洗后的文本中提取符合该规则的所有候选原始字符串
                    var rawMatches = ExtractRawCurrentCandidatesByRule(cleanText, rule);
                    var ruleCandidates = new List<(double Value, string OriginalStr, string RuleTitle)>();

                    foreach (var rawMatch in rawMatches)
                    {
                        // 提取数值并统一取绝对值 (防止连字符被解析为负数)
                        var numericValues = ExtractPureNumbersFromMatch(rawMatch);

                        foreach (var numVal in numericValues)
                        {
                            string numStr = numVal.ToString("0.###", CultureInfo.InvariantCulture);

                            // 3. 后置标称范围白名单校验 (如过滤 0.03、99 等非标数值)
                            if (ValidateCurrentWhitelist(numStr, config))
                            {
                                // 防止同一规则重复添加完全相同的值
                                if (!ruleCandidates.Exists(c => Math.Abs(c.Value - numVal) < 0.0001))
                                {
                                    ruleCandidates.Add((numVal, numStr, rule.Title));
                                }
                            }
                        }
                    }

                    // 只要当前顺位规则产生了合规候选，立即采用并停止后续顺位规则
                    if (ruleCandidates.Count > 0)
                    {
                        validCandidates.AddRange(ruleCandidates);
                        break;
                    }
                }
            }

            // 若未找到任何合规的候选电流，返回空元组
            if (validCandidates.Count == 0)
            {
                return (string.Empty, string.Empty);
            }

            // 填充输出的候选字符串列表
            foreach (var item in validCandidates)
            {
                candidateList.Add(item.OriginalStr);
            }

            // 4. 在命中规则的候选中取最小电流
            var minItem = validCandidates[0];
            for (int i = 1; i < validCandidates.Count; i++)
            {
                if (validCandidates[i].Value < minItem.Value)
                {
                    minItem = validCandidates[i];
                }
            }

            // 记录命中的规则名称
            hitRuleTitle = minItem.RuleTitle;

            // 5. 统一输出纯数字格式，最大电流已废弃固定置空
            string minFormatted = FormatCurrentOutput(minItem.OriginalStr, "NumberOnly");
            return (minFormatted, string.Empty);
        }

        /// <summary>
        /// 兼容保留原 ParseCurrent 接口 (返回最小电流)
        /// </summary>
        public static string ParseCurrent(string rawModel, ModelParserConfig config, out string hitRuleTitle, out List<string> candidateList)
        {
            // 调用最小最大解析接口
            var (minCur, _) = ParseCurrentMinMax(rawModel, config, out hitRuleTitle, out candidateList);
            // 返回最小电流
            return minCur;
        }

        /// <summary>
        /// 兼容保留原单输出 ParseCurrent 接口
        /// </summary>
        public static string ParseCurrent(string rawModel, ModelParserConfig config, out string hitRuleTitle)
        {
            // 调用重载方法
            return ParseCurrent(rawModel, config, out hitRuleTitle, out _);
        }

        /// <summary>
        /// 脱扣方式解析核心逻辑: 经历前置排除过滤 -> 多级顺位流水线 -> 后置标称白名单校验
        /// </summary>
        /// <param name="rawModel">原始型号文本</param>
        /// <param name="config">配置对象</param>
        /// <param name="hitRuleTitle">命中的规则标题</param>
        /// <returns>提取出的脱扣方式简写代号（如 TM, C, D, MA, Elec 等）</returns>
        public static string ParseTripMode(string rawModel, ModelParserConfig config, out string hitRuleTitle)
        {
            // 初始化命中规则输出变量
            hitRuleTitle = string.Empty;
            // 校验输入字符串有效性
            if (string.IsNullOrWhiteSpace(rawModel)) return string.Empty;

            // 1. 前置必去项排除过滤
            string cleanText = MaskTripModeExclusions(rawModel, config.TripModeExcludeKeywords);

            // 2. 依次遍历用户配置的脱扣方式顺位流水线规则
            if (config.TripModePipeline != null)
            {
                foreach (var rule in config.TripModePipeline)
                {
                    // 跳过未启用的顺位规则
                    if (!rule.Enabled) continue;

                    // 尝试使用当前顺位模式提取脱扣方式
                    string extracted = TryExtractTripModeByRule(cleanText, rule);

                    // 判断是否提取到了有效简写代号
                    if (!string.IsNullOrWhiteSpace(extracted))
                    {
                        // 3. 后置白名单校验 (若开启严格白名单)
                        if (ValidateTripModeWhitelist(extracted, config))
                        {
                            // 记录命中的顺位规则名称
                            hitRuleTitle = rule.Title;
                            return extracted.Trim();
                        }
                    }
                }
            }

            // 未成功提取，返回空
            return string.Empty;
        }

        /// <summary>
        /// 单个型号解析综合测试接口 (用于前端沙盒实时预览)
        /// </summary>
        public static ParseResultDto ParseSingleModel(string rawModel, ModelParserConfig config)
        {
            // 创建解析结果 DTO 实例
            var result = new ParseResultDto
            {
                // 记录原始输入
                RawModel = rawModel ?? string.Empty
            };

            // 针对空输入直接返回 Failed 状态
            if (string.IsNullOrWhiteSpace(rawModel))
            {
                result.Status = "Failed";
                return result;
            }

            // 0. 执行元器件名称/类别解析 (同时提取命中的系列特征代号)
            result.Category = ParseCategory(rawModel ?? string.Empty, config, out string hitCat, out string matchedCode);
            result.HitCategoryRule = hitCat;

            // 0.1 判断当前命中的分类是否属于“仅匹配名称 (免提取极数与电流)”分类
            bool isNameOnly = !string.IsNullOrWhiteSpace(result.Category) &&
                config.NameOnlyCategories != null &&
                config.NameOnlyCategories.Exists(c => string.Equals(c, result.Category, StringComparison.OrdinalIgnoreCase));
            result.IsNameOnly = isNameOnly;

            // 若属于纯名称分类，短路阻断后续极数、电流与脱扣流水线，确保型号内的数字不被误判为电流与极数
            if (isNameOnly)
            {
                // 极数与电流等参数全部保持空白
                result.Pole = string.Empty;
                result.MinCurrent = string.Empty;
                result.MaxCurrent = string.Empty;
                result.Current = string.Empty;
                result.TripMode = string.Empty;
                result.HitPoleRule = "免提取 (仅匹配名称)";
                result.HitCurrentRule = "免提取 (仅匹配名称)";
                result.HitTripModeRule = "免提取 (仅匹配名称)";
                result.CandidateCurrents = new List<string>();
                // 纯名称元器件识别出名称即视为完全成功
                result.Status = "Success";
                return result;
            }

            // 0.2 核心防护：先仅移除已识别命中的名称特征代号（保留壳架后缀如 -40）
            string textAfterCategory = RemoveCategoryCodeForParams(rawModel ?? string.Empty, matchedCode);

            // 1. 执行极数流水线解析，同时获取实际命中的极数原始片段
            result.Pole = ParsePoles(textAfterCategory, config, out string hitPole, out string matchedPoleRaw);
            result.HitPoleRule = hitPole;

            // 2. 电流匹配前将极数原始片段也替换为空，得到干净的电流待匹配文本
            string textForCurrent = RemoveMatchedPoleText(textAfterCategory, matchedPoleRaw);
            result.CurrentCleanModel = textForCurrent;

            // 3. 执行电流流水线解析 (顺位短路 + 绝对值提取 + 纯数字最小电流)
            var (minCur, _) = ParseCurrentMinMax(textForCurrent, config, out string hitCurrent, out var candidateList);
            result.MinCurrent = minCur;
            result.MaxCurrent = string.Empty;
            result.Current = minCur; // 兼容旧字段
            result.HitCurrentRule = hitCurrent;
            result.CandidateCurrents = candidateList;

            // 4. 执行脱扣方式流水线解析 (基于去名称后的文本，避免 33002/3200 等代号被极数清洗误删)
            result.TripMode = ParseTripMode(textAfterCategory, config, out string hitTrip);
            result.HitTripModeRule = hitTrip;

            // 综合评估解析结果状态
            bool hasCat = !string.IsNullOrWhiteSpace(result.Category);
            bool hasPole = !string.IsNullOrWhiteSpace(result.Pole);
            bool hasCur = !string.IsNullOrWhiteSpace(result.MinCurrent);
            bool hasTrip = !string.IsNullOrWhiteSpace(result.TripMode);

            // 四项核心要素判定：若识别到类别且极数与电流均有效识别，记为 Success
            bool expectTrip = config.TripModePipeline != null && config.TripModePipeline.Exists(r => r.Enabled);
            if ((hasCat || hasPole) && hasCur && (!expectTrip || hasTrip))
            {
                result.Status = "Success";
            }
            // 任意提取到其中一项记为 Partial
            else if (hasCat || hasPole || hasCur || hasTrip)
            {
                result.Status = "Partial";
            }
            // 均未提取到记为 Failed
            else
            {
                result.Status = "Failed";
            }

            // 返回综合分析结果
            return result;
        }

        /// <summary>
        /// 执行 Excel 批量解析与回填任务 (严格采用二维数组一次性读入与写入)
        /// </summary>
        public static BatchParseResult ExecuteBatchModelParse(ModelParserConfig config)
        {
            // 初始化计时器精确计算总耗时
            var stopwatch = Stopwatch.StartNew();
            // 初始化批量执行结果返回对象
            var batchResult = new BatchParseResult();

            try
            {
                // 获取当前正在运行的 Excel 顶级 Application 实例
                dynamic? app = ExcelDna.Integration.ExcelDnaUtil.Application;
                if (app == null)
                {
                    batchResult.Success = false;
                    batchResult.Message = "未检测到运行中的 Excel 应用程序实例";
                    return batchResult;
                }

                // 获取当前活动工作簿
                dynamic? activeWb = app.ActiveWorkbook;
                // 获取当前活动工作表
                dynamic? activeSheet = app.ActiveSheet;

                if (activeWb == null || activeSheet == null)
                {
                    batchResult.Success = false;
                    batchResult.Message = "请先在 Excel 中打开或激活一个工作表";
                    return batchResult;
                }

                // 0. 根据当前活动工作表类型路由写死输出列 (不支持的工作表直接报错阻断)
                if (!ResolveWorksheetOutputColumns(activeWb, activeSheet, out string sheetTypeLabel, out string colCat, out string colMinCur, out string colPole, out string colTrip, out string routeErr))
                {
                    batchResult.Success = false;
                    batchResult.Message = routeErr;
                    return batchResult;
                }

                // 获取用户在 Excel 中当前选中的区域 (Selection)
                dynamic? selection = app.Selection;
                if (selection == null)
                {
                    batchResult.Success = false;
                    batchResult.Message = "请先在 Excel 中选中单列源型号单元格区域";
                    return batchResult;
                }

                // 1. 校验选区必须为单列且所有多选区处于同一列
                int srcColIndex = -1;
                foreach (dynamic area in selection.Areas)
                {
                    int areaColCount = (int)area.Columns.Count;
                    int areaCol = (int)area.Column;
                    // 不允许选中多列，避免目标列错位
                    if (areaColCount != 1)
                    {
                        batchResult.Success = false;
                        batchResult.Message = "请仅选中单列源型号单元格区域，不支持跨多列同时识别！";
                        return batchResult;
                    }
                    if (srcColIndex < 0)
                    {
                        srcColIndex = areaCol;
                    }
                    else if (srcColIndex != areaCol)
                    {
                        batchResult.Success = false;
                        batchResult.Message = "多个选区必须位于同一列，请重新选择单列源型号区域！";
                        return batchResult;
                    }
                }

                if (srcColIndex <= 0)
                {
                    batchResult.Success = false;
                    batchResult.Message = "未检测到有效的源型号选区";
                    return batchResult;
                }

                // 将选中列索引转为列字母，并与当前工作表写死输出列做冲突校验
                string colSrc = GetExcelColumnLetter(srcColIndex);
                string? conflictErr = CheckColumnConflicts(colSrc, colCat, colMinCur, string.Empty, colPole, colTrip);
                if (conflictErr != null)
                {
                    batchResult.Success = false;
                    batchResult.Message = $"选中的源型号列 [{colSrc}] 与当前【{sheetTypeLabel}】固定输出列冲突：{conflictErr}";
                    return batchResult;
                }

                // 初始化统计计数器
                int totalRows = 0;
                int successCount = 0;
                int failedCount = 0;

                // 判断名称覆盖模式是否仅填充空单元格
                bool onlyEmptyCat = string.Equals(config.CategoryOverwriteMode, "OnlyEmpty", StringComparison.OrdinalIgnoreCase);

                // 使用批量性能作用域挂起刷新、事件与自动计算，提升选区批量写回流畅度
                using (new ExcelBatchScope((object)app, disableAlerts: false, manualCalculation: true))
                {
                // 遍历当前选择的所有选区 (支持单个连续选区或按住 Ctrl 的同列多选区)
                foreach (dynamic area in selection.Areas)
                {
                    // 获取当前选区的起始物理行号与总行数
                    int startRow = (int)area.Row;
                    int rowCount = (int)area.Rows.Count;
                    int endRow = startRow + rowCount - 1;

                    // 若选区行数无效则跳过
                    if (rowCount <= 0) continue;
                    totalRows += rowCount;

                    // ==================== 1. 一次性将选中区域对应源型号及已有目标列整块读入二维数组 ====================
                    dynamic srcRange = activeSheet.Range[$"{colSrc}{startRow}:{colSrc}{endRow}"];
                    object[,] rawArray = ConvertTo2DArray(srcRange.Value2, rowCount);

                    // 整块读入已有名称数据 (供覆盖模式判断)
                    object[,] existCatArray = ConvertTo2DArray(activeSheet.Range[$"{colCat}{startRow}:{colCat}{endRow}"].Value2, rowCount);
                    // 预先整块读入各参数列原有数据 (针对“仅匹配名称”元器件，保留原有单元格值)
                    object[,] existMinCurArray = ConvertTo2DArray(activeSheet.Range[$"{colMinCur}{startRow}:{colMinCur}{endRow}"].Value2, rowCount);
                    object[,] existPoleArray = ConvertTo2DArray(activeSheet.Range[$"{colPole}{startRow}:{colPole}{endRow}"].Value2, rowCount);
                    object[,] existTripArray = ConvertTo2DArray(activeSheet.Range[$"{colTrip}{startRow}:{colTrip}{endRow}"].Value2, rowCount);

                    // ==================== 2. 在内存中创建当前选区对应的目标二维数组 ====================
                    object[,] categoryArray = new object[rowCount, 1];
                    object[,] minCurrentArray = new object[rowCount, 1];
                    object[,] poleArray = new object[rowCount, 1];
                    object[,] tripArray = new object[rowCount, 1];

                    // 循环遍历当前选区内存中的二维数组行
                    for (int i = 0; i < rowCount; i++)
                    {
                        // 获取当前行源型号内容
                        object val = rawArray[i + 1, 1];
                        string rawModel = val?.ToString()?.Trim() ?? string.Empty;

                        // 若为空行则继承并保留各列原有单元格内容，绝不盲目清空
                        if (string.IsNullOrWhiteSpace(rawModel))
                        {
                            categoryArray[i, 0] = existCatArray[i + 1, 1] ?? string.Empty;
                            minCurrentArray[i, 0] = existMinCurArray[i + 1, 1] ?? string.Empty;
                            poleArray[i, 0] = existPoleArray[i + 1, 1] ?? string.Empty;
                            tripArray[i, 0] = existTripArray[i + 1, 1] ?? string.Empty;
                            continue;
                        }

                        // 调用多通道流水线解析名称 (同时提取命中的系列特征代号)
                        string category = ParseCategory(rawModel, config, out _, out string matchedCode);

                        // 核心判断：当前命中的分类是否属于“仅匹配名称 (免提取极数与电流)”分类
                        bool isNameOnly = !string.IsNullOrWhiteSpace(category) &&
                            config.NameOnlyCategories != null &&
                            config.NameOnlyCategories.Exists(c => string.Equals(c, category, StringComparison.OrdinalIgnoreCase));

                        // 填充名称二维数组 (根据覆盖策略判断: 仅填空白或强制覆盖)
                        if (onlyEmptyCat)
                        {
                            object existVal = existCatArray[i + 1, 1];
                            string existStr = existVal?.ToString()?.Trim() ?? string.Empty;
                            // 仅当原本单元格为空时才填入识别结果
                            categoryArray[i, 0] = string.IsNullOrWhiteSpace(existStr) ? category : existStr;
                        }
                        else
                        {
                            // 强制覆盖模式直接填入识别分类
                            categoryArray[i, 0] = category;
                        }

                        // 分支处理：若属于“仅匹配名称”分类，极数与电流严格保持原有内容不变
                        if (isNameOnly)
                        {
                            minCurrentArray[i, 0] = existMinCurArray[i + 1, 1] ?? string.Empty;
                            poleArray[i, 0] = existPoleArray[i + 1, 1] ?? string.Empty;
                            tripArray[i, 0] = existTripArray[i + 1, 1] ?? string.Empty;

                            if (!string.IsNullOrWhiteSpace(category))
                            {
                                successCount++;
                            }
                            else
                            {
                                failedCount++;
                            }
                            continue;
                        }

                        // 常规有参元器件处理：先仅去除名称特征代号（保留壳架后缀如 -40）
                        string textAfterCategory = RemoveCategoryCodeForParams(rawModel, matchedCode);
                        // 解析极数并获取命中的原始文本片段
                        string pole = ParsePoles(textAfterCategory, config, out _, out string matchedPoleRaw);
                        // 电流匹配前再去除极数原始片段
                        string textForCurrent = RemoveMatchedPoleText(textAfterCategory, matchedPoleRaw);
                        // 解析最小电流 (顺位短路 + 绝对值 + 纯数字)
                        var (minCurrent, _) = ParseCurrentMinMax(textForCurrent, config, out _, out _);
                        // 基于去名称后的文本解析脱扣方式
                        string tripMode = ParseTripMode(textAfterCategory, config, out _);

                        // 填充常规参数内存二维数组
                        minCurrentArray[i, 0] = minCurrent;
                        poleArray[i, 0] = pole;
                        tripArray[i, 0] = tripMode;

                        // 统计识别成功与失败数 (类别、极数、电流任意有效识别算成功)
                        if (!string.IsNullOrWhiteSpace(category) || !string.IsNullOrWhiteSpace(pole) || !string.IsNullOrWhiteSpace(minCurrent))
                        {
                            successCount++;
                        }
                        else
                        {
                            failedCount++;
                        }
                    }

                    // ==================== 3. 一次性将二维数组整块写回当前选区目标列 ====================
                    activeSheet.Range[$"{colCat}{startRow}:{colCat}{endRow}"].Value2 = categoryArray;
                    activeSheet.Range[$"{colMinCur}{startRow}:{colMinCur}{endRow}"].Value2 = minCurrentArray;
                    activeSheet.Range[$"{colPole}{startRow}:{colPole}{endRow}"].Value2 = poleArray;
                    activeSheet.Range[$"{colTrip}{startRow}:{colTrip}{endRow}"].Value2 = tripArray;
                }
                }

                // 检查选区内是否有有效数据行
                if (totalRows == 0)
                {
                    batchResult.Success = true;
                    batchResult.TotalRows = 0;
                    batchResult.Message = "当前选择区域内无有效数据行";
                    return batchResult;
                }

                // 停止计时并汇总结果
                stopwatch.Stop();
                batchResult.Success = true;
                batchResult.TotalRows = totalRows;
                batchResult.SuccessCount = successCount;
                batchResult.FailedCount = failedCount;
                batchResult.ElapsedMilliseconds = stopwatch.ElapsedMilliseconds;
                batchResult.Message = $"【{sheetTypeLabel}】识别完成 (源={colSrc} -> 名称={colCat},电流={colMinCur},极数={colPole},脱扣={colTrip})：共 {totalRows} 行，有效 {successCount} 行，耗时 {stopwatch.ElapsedMilliseconds} ms";
            }
            catch (Exception ex)
            {
                stopwatch.Stop();
                batchResult.Success = false;
                batchResult.Message = $"批量执行异常: {ex.Message}";
            }

            // 返回最终执行统计报告
            return batchResult;
        }

        /// <summary>
        /// 按当前活动工作表类型写死输出列路由 (分类明细表 / 元件汇总表 / 元器件数据管理；其余表直接报错)
        /// </summary>
        private static bool ResolveWorksheetOutputColumns(
            dynamic activeWb,
            dynamic activeSheet,
            out string sheetTypeLabel,
            out string colCat,
            out string colMinCur,
            out string colPole,
            out string colTrip,
            out string errorMsg)
        {
            sheetTypeLabel = string.Empty;
            colCat = string.Empty;
            colMinCur = string.Empty;
            colPole = string.Empty;
            colTrip = string.Empty;
            errorMsg = string.Empty;

            // 读取当前活动工作表名称
            string sheetName = activeSheet.Name != null ? Convert.ToString(activeSheet.Name).Trim() : string.Empty;
            if (string.IsNullOrWhiteSpace(sheetName))
            {
                errorMsg = "当前活动工作表名称为空，无法识别表类型！";
                return false;
            }

            // 1. 【元器件数据管理】写死输出：名称 C，最小电流 G，极数 I，脱扣 J (D 列为系列，H 列为壳架电流)
            if (string.Equals(sheetName, Models.ComponentManageDefaults.DefaultSheetName, StringComparison.OrdinalIgnoreCase))
            {
                sheetTypeLabel = "元器件数据管理";
                colCat = "C";    // --硬编码-- 元器件数据管理名称列 C
                colMinCur = "G"; // --硬编码-- 元器件数据管理最小电流列 G
                colPole = "I";   // --硬编码-- 元器件数据管理极数列 I
                colTrip = "J";   // --硬编码-- 元器件数据管理脱扣列 J
                return true;
            }

            // 2. 【元件汇总表】写死输出：名称 B，最小电流 T，极数 U，脱扣 V
            if (string.Equals(sheetName, Models.ComponentMatchDefaults.ComponentSummarySheetName, StringComparison.OrdinalIgnoreCase) ||
                (sheetName.Contains("元件汇总") && !sheetName.Contains("分布") && !sheetName.Contains("调价清单")))
            {
                sheetTypeLabel = "元件汇总表";
                colCat = "B";    // --硬编码-- 元件汇总表名称列 B
                colMinCur = "T"; // --硬编码-- 元件汇总表最小电流列 T
                colPole = "U";   // --硬编码-- 元件汇总表极数列 U
                colTrip = "V";   // --硬编码-- 元件汇总表脱扣列 V
                return true;
            }

            // 3. 排除系统非分类辅助表
            string[] excludedSheets = new string[]
            {
                "项目信息", "封面", "材料分布表", "元件汇总分布表", "元件汇总调价清单", "屏柜汇总表", "屏柜分项表" // --硬编码-- 非分类系统表名单
            };
            foreach (var excluded in excludedSheets)
            {
                if (string.Equals(sheetName, excluded, StringComparison.OrdinalIgnoreCase))
                {
                    errorMsg = $"当前工作表【{sheetName}】为系统辅助表，不支持型号参数识别回填！";
                    return false;
                }
            }

            // 4. 校验是否为【分类明细表】：登记在【项目信息】分类表清单中，或工作表内含 Cab_Det 定义名称
            bool isCategorySheet = false;
            var wb = activeWb as Microsoft.Office.Interop.Excel.Workbook;
            if (wb != null && Tool.IsProjectWorkbook(wb))
            {
                var categorySheets = Tool.GetProjectCategorySheetNames(wb);
                if (categorySheets != null && categorySheets.Contains(sheetName))
                {
                    isCategorySheet = true;
                }
            }

            // 兜底检查工作表私有定义名称是否包含箱柜明细前缀
            if (!isCategorySheet && activeSheet.Names != null)
            {
                string detPrefix = Models.CabinetPrefixConfig.Current.DetPrefix;
                foreach (dynamic n in activeSheet.Names)
                {
                    string nName = n?.Name != null ? Convert.ToString(n.Name) : string.Empty;
                    if (!string.IsNullOrEmpty(nName) && nName.IndexOf(detPrefix, StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        isCategorySheet = true;
                        break;
                    }
                }
            }

            if (isCategorySheet)
            {
                sheetTypeLabel = "分类明细表";
                colCat = "B";    // --硬编码-- 分类明细表名称列 B
                colMinCur = "W"; // --硬编码-- 分类明细表最小电流列 W
                colPole = "X";   // --硬编码-- 分类明细表极数列 X
                colTrip = "Y";   // --硬编码-- 分类明细表脱扣列 Y
                return true;
            }

            // 5. 不属于上述三类工作表时直接报错阻断，不做替代兜底
            errorMsg = $"当前工作表【{sheetName}】不属于分类明细表、元件汇总表或元器件数据管理表，无法执行参数识别回填！";
            return false;
        }

        /// <summary>
        /// 校验列映射配置是否存在重复冲突
        /// </summary>
        private static string? CheckColumnConflicts(string colSrc, string colCat, string colMinCur, string colMaxCur, string colPole, string colTrip)
        {
            // 构造参与校验的列配置清单
            var definedCols = new (string Col, string Name)[]
            {
                (colSrc, "源型号列"),
                (colCat, "名称输出列"),
                (colMinCur, "最小电流列"),
                (colMaxCur, "最大电流列"),
                (colPole, "极数输出列"),
                (colTrip, "脱扣输出列")
            };

            // 双重循环遍历比对是否存在重复列配置
            for (int i = 0; i < definedCols.Length; i++)
            {
                // 跳过未配置的空列
                if (string.IsNullOrWhiteSpace(definedCols[i].Col)) continue;
                for (int j = i + 1; j < definedCols.Length; j++)
                {
                    // 跳过未配置的空列
                    if (string.IsNullOrWhiteSpace(definedCols[j].Col)) continue;
                    // 若存在完全相同的列字母
                    if (definedCols[i].Col == definedCols[j].Col)
                    {
                        // 返回冲突提示信息
                        return $"列映射配置冲突：{definedCols[i].Name} 与 {definedCols[j].Name} 不能设为同一列 [{definedCols[i].Col}]";
                    }
                }
            }

            // 无冲突返回 null
            return null;
        }

        // ===================================================================================
        // 内部辅助方法与正则提取引擎
        // ===================================================================================

        /// <summary>
        /// 屏蔽极数前置排除关键词 (如将 IP65, DPN, PF 等干扰项掩码)
        /// </summary>
        private static string MaskPoleExclusions(string input, List<string>? exclusions)
        {
            if (string.IsNullOrWhiteSpace(input) || exclusions == null || exclusions.Count == 0)
                return input;

            string result = input;
            foreach (var word in exclusions)
            {
                if (string.IsNullOrWhiteSpace(word)) continue;
                // 正则匹配排除词后跟数字或字母的组合 (例如 IP\s*\d+)
                string pattern = $@"(?i)\b{Regex.Escape(word.Trim())}\s*\d*\b";
                result = Regex.Replace(result, pattern, MASK_PLACEHOLDER);
            }
            return result;
        }

        /// <summary>
        /// 屏蔽电流前置排除关键词 (如将 100mA, 10kA, 220VAC, 50Hz 等干扰项掩码)
        /// </summary>
        private static string MaskCurrentExclusions(string input, List<string>? exclusions)
        {
            if (string.IsNullOrWhiteSpace(input) || exclusions == null || exclusions.Count == 0)
                return input;

            string result = input;
            foreach (var word in exclusions)
            {
                if (string.IsNullOrWhiteSpace(word)) continue;
                // 正则匹配紧跟排除单位的数值 (例如 100mA, 6kA, 220V)
                string pattern = $@"(?i)\d+(?:\.\d+)?\s*{Regex.Escape(word.Trim())}\b";
                result = Regex.Replace(result, pattern, MASK_PLACEHOLDER);
            }
            return result;
        }

        /// <summary>
        /// 根据指定的顺位规则尝试提取极数（去除映射输出，仅保留正则表达式与固定值，匹配后统一二次清理）
        /// </summary>
        private static string TryExtractPoleByRule(string text, PipelineRuleItem rule, out string matchedRawText)
        {
            matchedRawText = string.Empty;
            switch (rule.Mode)
            {
                // 模式 1: 固定极数值 (直接返回二次清理后的值，不从源文本移除片段)
                case "FixedValue":
                    return CleanPoleValue(rule.FixedValue);

                // 模式 2: 正则表达式 (优先取捕获组，无捕获组取完整匹配，再执行二次清理)
                case "CustomRegex":
                    if (!string.IsNullOrWhiteSpace(rule.CustomRegex))
                    {
                        try
                        {
                            var matchCustom = Regex.Match(text, rule.CustomRegex);
                            if (matchCustom.Success)
                            {
                                // 确定用于提取极数的捕获组 (优先命名组 pole，其次第 1 捕获组)
                                Group? capturedGroup = null;
                                if (matchCustom.Groups["pole"].Success)
                                {
                                    capturedGroup = matchCustom.Groups["pole"];
                                }
                                else if (matchCustom.Groups.Count > 1 && matchCustom.Groups[1].Success)
                                {
                                    capturedGroup = matchCustom.Groups[1];
                                }

                                // 原始待清理文本：有捕获组取捕获组，无捕获组取完整匹配
                                string rawForPole = capturedGroup != null ? capturedGroup.Value : matchCustom.Value;
                                string cleanedPole = CleanPoleValue(rawForPole);
                                if (string.IsNullOrEmpty(cleanedPole))
                                {
                                    return string.Empty;
                                }

                                // 确定电流前需移除的完整极数词段 (如整段 3300、1P+N、3极、/4)
                                string spanToRemove = matchCustom.Value;
                                if (capturedGroup != null)
                                {
                                    int endOffset = (capturedGroup.Index - matchCustom.Index) + capturedGroup.Length;
                                    // 若尾部多吞入了字母 (如旧式消费边界把 C16 的 C 吞入)，截断至捕获组末尾
                                    if (endOffset > 0 && endOffset < spanToRemove.Length && char.IsLetter(spanToRemove[endOffset]))
                                    {
                                        spanToRemove = spanToRemove.Substring(0, endOffset);
                                    }
                                }
                                matchedRawText = spanToRemove.Trim();

                                return cleanedPole;
                            }
                        }
                        catch { }
                    }
                    break;
            }

            return string.Empty;
        }

        /// <summary>
        /// 极数二次数据清理：转大写后仅保留数字 0-9 与字母 N (剔除 P、+、/、空格及中文等其余字符)
        /// </summary>
        private static string CleanPoleValue(string? raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
            return Regex.Replace(raw.Trim().ToUpperInvariant(), @"[^0-9N]", "");
        }

        /// <summary>
        /// 根据指定的顺位规则尝试提取电流（返回首个匹配，保持旧接口兼容）
        /// </summary>
        private static string TryExtractCurrentByRule(string text, PipelineRuleItem rule)
        {
            // 提取该规则下的所有候选原始匹配项
            var candidates = ExtractRawCurrentCandidatesByRule(text, rule);
            if (candidates.Count > 0)
            {
                // 提取首个候选中的纯数字部分
                var numbers = ExtractPureNumbersFromMatch(candidates[0]);
                if (numbers.Count > 0)
                {
                    return numbers[0].ToString("0.###", CultureInfo.InvariantCulture);
                }
                return candidates[0];
            }
            return string.Empty;
        }

        /// <summary>
        /// 根据规则提取清洗后文本中的所有原始候选匹配项（仅保留正则表达式 CustomRegex 与固定值 FixedValue）
        /// </summary>
        private static List<string> ExtractRawCurrentCandidatesByRule(string text, PipelineRuleItem rule)
        {
            var list = new List<string>();
            if (string.IsNullOrWhiteSpace(text) || rule == null) return list;

            switch (rule.Mode)
            {
                // 模式 1: 固定电流值 (如固定 100)
                case "FixedValue":
                    if (!string.IsNullOrWhiteSpace(rule.FixedValue))
                    {
                        list.Add(rule.FixedValue.Trim());
                    }
                    break;

                // 模式 2: 正则表达式 (去除映射输出，优先取捕获组或完整匹配，交由后续二次清理提取数字部分)
                case "CustomRegex":
                    if (!string.IsNullOrWhiteSpace(rule.CustomRegex))
                    {
                        try
                        {
                            var matchesCustom = Regex.Matches(text, rule.CustomRegex);
                            foreach (Match m in matchesCustom)
                            {
                                if (!m.Success) continue;
                                // 有捕获组优先取捕获组，否则取完整匹配交由 ExtractPureNumbersFromMatch 清理数字
                                if (m.Groups["current"].Success)
                                {
                                    list.Add(m.Groups["current"].Value.Trim());
                                }
                                else if (m.Groups.Count > 1 && m.Groups[1].Success)
                                {
                                    list.Add(m.Groups[1].Value.Trim());
                                }
                                else
                                {
                                    list.Add(m.Value.Trim());
                                }
                            }
                        }
                        catch { }
                    }
                    break;
            }

            return list;
        }

        /// <summary>
        /// 从正则匹配到的候选文本中提取纯数字；统一取绝对值 Math.Abs 防止连字符被解析为负数；若是区间则展开端点
        /// </summary>
        /// <param name="rawMatch">匹配到的原始文本 (如 200A, C32, 2.5-4A, -40)</param>
        /// <returns>提取出的非负浮点数值集合</returns>
        private static List<double> ExtractPureNumbersFromMatch(string rawMatch)
        {
            var results = new List<double>();
            if (string.IsNullOrWhiteSpace(rawMatch)) return results;

            string clean = rawMatch.Trim();

            // 1. 先检查是否为区间格式 (如 2.5-4A, 6~10A)，两端数值取绝对值
            var rangeMatch = Regex.Match(clean, @"(\d+(?:\.\d+)?)\s*[-~～至]\s*(\d+(?:\.\d+)?)");
            if (rangeMatch.Success && rangeMatch.Groups.Count > 2)
            {
                if (double.TryParse(rangeMatch.Groups[1].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double lowVal))
                {
                    results.Add(Math.Abs(lowVal));
                }
                if (double.TryParse(rangeMatch.Groups[2].Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double highVal))
                {
                    results.Add(Math.Abs(highVal));
                }
                return results;
            }

            // 2. 检查是否可直接转为整数 int，取绝对值
            if (int.TryParse(clean, out int intVal))
            {
                results.Add(Math.Abs((double)intVal));
                return results;
            }

            // 3. 检查是否可直接转为浮点数 double，取绝对值
            if (double.TryParse(clean, NumberStyles.Any, CultureInfo.InvariantCulture, out double doubleVal))
            {
                results.Add(Math.Abs(doubleVal));
                return results;
            }

            // 4. 若无法直接解析为数值，固定正则提取其中的数字并统一取绝对值
            var numMatches = Regex.Matches(clean, @"-?\d+(?:\.\d+)?");
            foreach (Match nm in numMatches)
            {
                if (nm.Success && double.TryParse(nm.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out double parsedVal))
                {
                    results.Add(Math.Abs(parsedVal));
                }
            }

            return results;
        }

        /// <summary>
        /// 校验极数是否命中白名单 (统一执行仅保留数字与 N 的二次清理后再比对)
        /// </summary>
        private static bool ValidatePoleWhitelist(string pole, ModelParserConfig config)
        {
            // 若未启用严格白名单，直接通过
            if (!config.EnableStrictPoleWhitelist) return true;
            if (string.IsNullOrWhiteSpace(pole)) return false;

            // 规范化待校验极数字符串 (只保留数字和 N)
            string cleanPole = CleanPoleValue(pole);
            if (string.IsNullOrEmpty(cleanPole)) return false;

            // 遍历白名单项校验
            if (config.PoleAllowedValues != null)
            {
                foreach (var item in config.PoleAllowedValues)
                {
                    if (string.IsNullOrWhiteSpace(item)) continue;
                    string standardItem = CleanPoleValue(item);
                    if (cleanPole == standardItem)
                    {
                        return true;
                    }
                }
            }

            // 白名单未命中
            return false;
        }

        /// <summary>
        /// 校验电流是否命中标称白名单 (如 99 不在白名单内返回 false)
        /// </summary>
        private static bool ValidateCurrentWhitelist(string current, ModelParserConfig config)
        {
            // 若未启用严格白名单，直接通过
            if (!config.EnableStrictCurrentWhitelist) return true;
            if (string.IsNullOrWhiteSpace(current)) return false;

            // 若为区间型电流 (如 2.5-4)，视为合法
            if (current.Contains("-") || current.Contains("~") || current.Contains("～"))
            {
                return true;
            }

            // 尝试将电流转为浮点数
            if (double.TryParse(current, NumberStyles.Any, CultureInfo.InvariantCulture, out double curVal))
            {
                if (config.CurrentAllowedValues != null)
                {
                    foreach (var item in config.CurrentAllowedValues)
                    {
                        if (double.TryParse(item, NumberStyles.Any, CultureInfo.InvariantCulture, out double standardVal))
                        {
                            // 浮点数近零差值比较
                            if (Math.Abs(curVal - standardVal) < 0.001)
                            {
                                return true;
                            }
                        }
                    }
                }
            }

            // 未通过白名单校验
            return false;
        }

        /// <summary>
        /// 格式化极数输出 (执行二次清理：仅保留数字和 N，例如 3P -> 3、1P+N -> 1N、3极 -> 3)
        /// </summary>
        private static string FormatPoleOutput(string pole, string format)
        {
            return CleanPoleValue(pole);
        }

        /// <summary>
        /// 格式化电流输出 (固定输出纯数字，去除末尾单位 A)
        /// </summary>
        private static string FormatCurrentOutput(string current, string format)
        {
            if (string.IsNullOrWhiteSpace(current)) return string.Empty;
            string clean = current.Trim();
            // 统一去除末尾电流单位 A
            return clean.EndsWith("A", StringComparison.OrdinalIgnoreCase)
                ? clean.Substring(0, clean.Length - 1).Trim()
                : clean;
        }

        /// <summary>
        /// 屏蔽脱扣方式前置排除关键词
        /// </summary>
        private static string MaskTripModeExclusions(string input, List<string>? exclusions)
        {
            if (string.IsNullOrWhiteSpace(input) || exclusions == null || exclusions.Count == 0)
                return input;

            string result = input;
            foreach (var word in exclusions)
            {
                if (string.IsNullOrWhiteSpace(word)) continue;
                string pattern = $@"(?i)\b{Regex.Escape(word.Trim())}\b";
                result = Regex.Replace(result, pattern, MASK_PLACEHOLDER);
            }
            return result;
        }

        /// <summary>
        /// 根据指定的顺位规则尝试提取脱扣方式简写代号（仅保留正则表达式 CustomRegex 与固定值 FixedValue）
        /// </summary>
        private static string TryExtractTripModeByRule(string text, PipelineRuleItem rule)
        {
            switch (rule.Mode)
            {
                // 模式 1: 固定脱扣方式简写
                case "FixedValue":
                    return rule.FixedValue?.Trim() ?? string.Empty;

                // 模式 2: 正则表达式提取 (支持可选 OutputValue 映射输出值)
                case "CustomRegex":
                    if (!string.IsNullOrWhiteSpace(rule.CustomRegex))
                    {
                        try
                        {
                            var matchCustom = Regex.Match(text, rule.CustomRegex);
                            if (matchCustom.Success)
                            {
                                // 若配置了映射输出值，优先返回 OutputValue
                                if (!string.IsNullOrWhiteSpace(rule.OutputValue))
                                {
                                    return rule.OutputValue.Trim();
                                }
                                if (matchCustom.Groups["trip"].Success)
                                {
                                    return matchCustom.Groups["trip"].Value.Trim();
                                }
                                if (matchCustom.Groups.Count > 1 && matchCustom.Groups[1].Success)
                                {
                                    return matchCustom.Groups[1].Value.Trim();
                                }
                                return matchCustom.Value.Trim();
                            }
                        }
                        catch { }
                    }
                    break;
            }

            return string.Empty;
        }

        /// <summary>
        /// 校验脱扣方式简写代号是否命中白名单
        /// </summary>
        private static bool ValidateTripModeWhitelist(string tripMode, ModelParserConfig config)
        {
            // 若未启用严格白名单校验，直接通过
            if (!config.EnableStrictTripModeWhitelist) return true;
            if (string.IsNullOrWhiteSpace(tripMode)) return false;

            string clean = tripMode.Trim().ToUpper();
            if (config.TripModeAllowedValues != null)
            {
                foreach (var item in config.TripModeAllowedValues)
                {
                    if (string.IsNullOrWhiteSpace(item)) continue;
                    if (string.Equals(clean, item.Trim().ToUpper(), StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }

            return false;
        }

        /// <summary>
        /// 将 COM 读取的单个对象或二维数组统一转换为标准 object[,] 二维数组
        /// </summary>
        private static object[,] ConvertTo2DArray(object? value, int expectedRows)
        {
            // 如果本来就是二维数组，直接强制转换
            if (value is object[,] arr2D)
            {
                return arr2D;
            }

            // 如果是单个单元格对象，构造 1x1 二维数组
            object[,] result = new object[expectedRows + 1, 2];
            result[1, 1] = value ?? string.Empty;
            return result;
        }
    }
}
