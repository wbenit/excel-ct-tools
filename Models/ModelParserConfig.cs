using System;
using System.Collections.Generic;

namespace ExcelAddInDemo.Models
{
    /// <summary>
    /// 流水线单项匹配规则模型
    /// </summary>
    public class PipelineRuleItem
    {
        // 规则唯一标识符
        public string Id { get; set; } = Guid.NewGuid().ToString("N");

        // 规则标题名称（如“寻找 P 前面的数字”）
        public string Title { get; set; } = string.Empty;

        // 是否启用当前规则
        public bool Enabled { get; set; } = true;

        // 匹配模式代号 (如 FindBeforeP, CodeMapping, FindBeforeJi 等)
        public string Mode { get; set; } = string.Empty;

        // 脱扣代号映射表 (针对 CodeMapping 模式，例如 {"/3300": "3P", "/4300": "4P"})，区分大小写
        public Dictionary<string, string> Mapping { get; set; } = new Dictionary<string, string>();

        // 固定取值 (针对 FixedValue 模式，如固定为 3P)
        public string FixedValue { get; set; } = string.Empty;

        // 自定义正则表达式 (针对 CustomRegex 模式，如 \b(?<pole>[1-4]P(?:\+N)?)\b)
        public string CustomRegex { get; set; } = string.Empty;

        // 正则命中后可选映射输出值 (留空则直接取正则捕获组或完整匹配结果)
        public string OutputValue { get; set; } = string.Empty;
    }

    /// <summary>
    /// 元器件型号参数提取完整配置模型
    /// </summary>
    public class ModelParserConfig
    {
        // 默认源数据型号所在列 (如 C 列)
        public string SourceColumn { get; set; } = "C"; // --硬编码-- 默认源型号列

        // 默认提取后元器件名称/类别输出的目标列 (分类明细表标准: B 列 Name)
        public string CategoryColumn { get; set; } = "B"; // --硬编码-- 默认类别名称输出列

        // 元器件名称回填覆盖模式: "OnlyEmpty" (仅填充空单元格) 或 "OverwriteAll" (强制覆盖全部)
        public string CategoryOverwriteMode { get; set; } = "OnlyEmpty"; // --硬编码-- 默认仅填空白

        // 是否开启断路器遇到漏电特征自动升格机制 (如微断->微漏, 塑壳->塑壳漏电)
        public bool EnableLeakageUpgrade { get; set; } = true; // --硬编码-- 默认开启漏电升格

        // 漏电特征关键词列表 (如 LE, VIGI, L 等)
        public List<string> LeakageKeywords { get; set; } = new List<string>
        {
            "LE", "VIGI", "L", "GS", "漏电", "残流" // --硬编码-- 默认漏电特征词
        };

        // 是否开启单字母/双字母短代号安全边界保护 (防止 16A 中的 A 误判为接触器)
        public bool EnableShortCodeBoundaryGuard { get; set; } = true; // --硬编码-- 默认启用安全边界

        // 核心元器件类别特征词典库 (类别名称 -> 型号前缀/特征字母集合)
        public Dictionary<string, List<string>> CategoryDict { get; set; } = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);

        // 仅匹配名称/免提取极数与电流的元器件分类名单集合 (如 "直接式表", "多功能表", "互感器", "电涌后备" 等)
        // 属于该集合的分类在识别出类别后短路跳过极数、电流与脱扣提取，且回填 Excel 时保持参数列原有内容不变
        public List<string> NameOnlyCategories { get; set; } = new List<string>
        {
            "直接式表", "多功能表", "消防电源监控", "电气火灾探测器", "互感器", "智能照明", "电涌后备", "集中电表"
        }; // --硬编码-- 默认仅匹配名称的分类库

        // 默认提取后最小电流输出的目标列 (分类明细表标准: W 列 Current)
        public string MinCurrentColumn { get; set; } = "W"; // --硬编码-- 默认最小电流输出列

        // 默认提取后最大电流输出的目标列 (可自由配置，留空则不写入)
        public string MaxCurrentColumn { get; set; } = string.Empty; // --硬编码-- 默认最大电流输出列

        // 默认提取后极数输出的目标列 (分类明细表标准: X 列 Poles)
        public string PoleColumn { get; set; } = "X"; // --硬编码-- 默认极数输出列

        // 默认提取后脱扣方式输出的目标列 (分类明细表标准: Y 列 trip)
        public string TripModeColumn { get; set; } = "Y"; // --硬编码-- 默认脱扣方式输出列

        // 默认处理的起始行号 (表头下方第 2 行开始)
        public int StartRow { get; set; } = 2; // --硬编码-- 默认起始数据行

        // 处理范围模式: "AllValid" (整表有效行) 或 "Selection" (仅选中区域)
        public string ProcessRangeMode { get; set; } = "AllValid";

        // ===================== 极数通道配置 =====================

        // 极数前置必去项/负向排除关键词列表 (如 IP 防护等级、DPN 前缀等)
        public List<string> PoleExcludeKeywords { get; set; } = new List<string>
        {
            "IP", "DPN", "PF", "PT", "PIN", "PAGE", "PRO" // --硬编码-- 默认极数排除词
        };

        // 极数后置标称白名单有效值集合 (已规范化去除 P 与 +)
        public List<string> PoleAllowedValues { get; set; } = new List<string>
        {
            "1", "2", "3", "4", "1N", "3N" // --硬编码-- 默认极数白名单
        };

        // 是否开启极数严格白名单校验
        public bool EnableStrictPoleWhitelist { get; set; } = true;

        // 极数多级顺位匹配流水线规则列表
        public List<PipelineRuleItem> PolePipeline { get; set; } = new List<PipelineRuleItem>();

        // 极数输出格式: 固定为 "NumberOnly" (去除 P 和 +，如 3, 1N, 3N)
        public string PoleFormat { get; set; } = "NumberOnly"; // --硬编码-- 默认极数输出格式

        // ===================== 电流通道配置 =====================

        // 电流前置必去项/负向排除关键词列表 (如 mA 漏电电流、kA 分断能力、电压等)
        public List<string> CurrentExcludeKeywords { get; set; } = new List<string>
        {
            "mA", "毫安", "kA", "千安", "VAC", "VDC", "V", "Hz", "ms" // --硬编码-- 默认电流排除词
        };

        // 电流后置标称白名单有效值集合 (工业常用标称电流)
        public List<string> CurrentAllowedValues { get; set; } = new List<string>
        {
            "0.5", "1", "1.6", "2", "2.5", "3", "4", "5", "6", "10", "16", "20", "25",
            "32", "40", "50", "63", "80", "100", "125", "140", "160", "180", "200",
            "225", "250", "315", "350", "400", "500", "630", "800", "1000", "1250",
            "1600", "2000", "2500", "3200", "4000", "6300" // --硬编码-- 默认标称电流白名单
        };

        // 是否开启电流严格白名单校验 (不在列表内如 99 将被拒绝)
        public bool EnableStrictCurrentWhitelist { get; set; } = true;

        // 电流多级顺位匹配流水线规则列表
        public List<PipelineRuleItem> CurrentPipeline { get; set; } = new List<PipelineRuleItem>();

        // 电流输出格式: "NumberOnly" (如 100) 或 "WithA" (如 100A)
        public string CurrentFormat { get; set; } = "NumberOnly"; // --硬编码-- 默认电流输出格式

        // 匹配到多个电流或区间电流时是否选择最大值 (true: 取最大值，false: 取最小值)
        public bool PreferMaxCurrent { get; set; } = true; // --硬编码-- 默认取最大值

        // ===================== 脱扣方式通道配置 =====================

        // 脱扣方式前置必去项/负向排除关键词列表
        public List<string> TripModeExcludeKeywords { get; set; } = new List<string>();

        // 脱扣方式后置标称白名单有效值集合 (输出简写代号)
        public List<string> TripModeAllowedValues { get; set; } = new List<string>
        {
            "TM", "TMD", "TMA", "MA", "Elec", "C", "D", "B", "K", "Z", "LE" // --硬编码-- 默认脱扣方式白名单
        };

        // 是否开启脱扣方式严格白名单校验
        public bool EnableStrictTripModeWhitelist { get; set; } = false;

        // 脱扣方式多级顺位匹配流水线规则列表
        public List<PipelineRuleItem> TripModePipeline { get; set; } = new List<PipelineRuleItem>();

        /// <summary>
        /// 创建带有出厂默认规则的配置对象
        /// </summary>
        public static ModelParserConfig CreateDefault()
        {
            // 初始化基础配置实例
            var cfg = new ModelParserConfig();

            // 0. 初始化出厂默认元器件分类特征词库 (对应分类明细表标准)
            cfg.CategoryDict = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase)
            {
                // 微型断路器特征代号库 (含施耐德 Acti9 系列 A9F/A9N) --硬编码--
                { "微型断路器", new List<string> { "NXB", "DZ47", "IC65", "IDPN", "DPN", "S20", "CH1", "CH2", "CH3", "C65", "FTB", "ABB1", "EA9AN", "M20", "NB1", "IC60", "MCB", "SP4", "NDB", "HUM18", "HSM8", "NB45", "XA10", "XA5", "A9F", "A9N" } },

                // 微型漏电断路器特征代号库 (含施耐德 A9D) --硬编码--
                { "微型漏电", new List<string> { "VIGI", "CSH20", "GS20", "ABB1L", "NB1LE", "BM65L", "CH3L", "CH2L", "ESM8NL", "RCCB", "XA10L", "A9D" } },

                // 塑壳断路器特征代号库 --硬编码--
                { "塑壳断路器", new List<string> { "NM1", "CM1", "NSX", "NS", "CM3", "XT1", "XT2", "XT3", "XT4", "EZD", "GM1", "FTM", "ABBM1", "XT", "NM8", "MCCB", "TS", "CKB", "CVS", "BM30", "RDM", "HUM8", "HSM1", "BM3", "XAM", "T1", "T2", "T3", "T4", "T5", "T6", "T7", "MB50" } },

                // 塑壳漏电断路器特征代号库 --硬编码--
                { "塑壳漏电", new List<string> { "BM30L", "HSM1L" } },

                // 微型隔离开关特征代号库 --硬编码--
                { "微型隔离", new List<string> { "IINT", "INT", "EA9D", "FTG11", "E20", "NH42", "SD20", "CH3G", "HSM8D", "XAHL" } },

                // 隔离开关特征代号库 --硬编码--
                { "隔离开关", new List<string> { "INS", "NH40", "G", "IINS", "OT", "WG", "FTG2", "AEB-GL", "NDC", "HUH", "CM5G", "HSC1" } },

                // 双电源转换开关特征代号库 --硬编码--
                { "双电源", new List<string> { "VATSG", "WATSN", "XTS", "ATS", "OTM", "FTQ", "VTS", "CAP", "WTS", "NDQ", "ESQ1", "WHKQ8" } },

                // 双投刀开关特征代号库 --硬编码--
                { "双头刀", new List<string> { "HS11", "HZ10", "HS13" } },

                // 交流接触器特征代号库 --硬编码--
                { "接触器", new List<string> { "LC1", "MC1", "SC", "AX", "A", "CJ", "BSB", "MDC" } },

                // 热继电器特征代号库 --硬编码--
                { "热继电器", new List<string> { "LR", "MR1", "TK", "T", "TA", "NDR" } },

                // 变频器特征代号库 --硬编码--
                { "变频器", new List<string> { "ATV", "ACS510" } },

                // 智能照明控制模块特征代号库 --硬编码--
                { "智能照明", new List<string> { "A1-MLC", "ALC.PRL", "ASL" } },

                // 直接式电能表特征代号库 --硬编码--
                { "直接式表", new List<string> { "PMAC903", "ACR", "DD", "DT" } },

                // 多功能电力仪表特征代号库 --硬编码--
                { "多功能表", new List<string> { "PD760", "IM300" } },

                // 消防电源监控模块特征代号库 --硬编码--
                { "消防电源监控", new List<string> { "HS-V", "PMAC515A", "AFPM" } },

                // 电气火灾监控探测器特征代号库 --硬编码--
                { "电气火灾探测器", new List<string> { "PMAC503", "2HSAD", "WEFPT", "HS-L810", "AcuRC", "HS-L", "TEF-T", "ARCM" } },

                // 电流互感器特征代号库 --硬编码--
                { "互感器", new List<string> { "AKH", "ASH" } },

                // 熔断器特征代号库 --硬编码--
                { "熔断器", new List<string> { "RT", "NT" } },

                // 控制与保护开关 (CPS) 特征代号库 (兼容 KBO 与 KB0) --硬编码--
                { "控制与保护开关", new List<string> { "XCPS", "KBO", "KB0", "LBC" } },

                // 电涌后备保护器 (SCB) 特征代号库 --硬编码--
                { "电涌后备", new List<string> { "ISCB", "CTR-SCB" } },

                // 浪涌保护器 (SPD) 特征代号库 --硬编码--
                { "电涌保护器", new List<string> { "TDXD", "VB", "VC", "ARD" } },

                // 集中式电能表特征代号库 --硬编码--
                { "集中电表", new List<string> { "DFKS" } }
            };

            // 0.1 初始化出厂默认“仅匹配名称(免提取参数)”分类列表
            cfg.NameOnlyCategories = new List<string>
            {
                "直接式表", "多功能表", "消防电源监控", "电气火灾探测器", "互感器", "智能照明", "电涌后备", "集中电表"
            }; // --硬编码-- 出厂默认免提取参数分类

            // 1. 初始化极数多级顺位流水线 (仅保留 CustomRegex / FixedValue 模式，匹配后统一做二次清理)
            cfg.PolePipeline.Add(new PipelineRuleItem
            {
                // 顺位 1：正则提取数字+P (零宽边界防止误吞相邻字符，如 1P+N -> 1N)
                Title = "正则提取数字+P (如 3P, 4P, 1P+N)",
                Mode = "CustomRegex",
                Enabled = true,
                CustomRegex = @"(?i)(?<![a-zA-Z0-9])[1-4]\s*P(?:\s*\+\s*N)?(?![a-zA-Z0-9])",
                OutputValue = string.Empty
            });

            cfg.PolePipeline.Add(new PipelineRuleItem
            {
                // 顺位 2：正则提取 3/4 极脱扣代号 (首数字捕获组直出 3/4，清洗时移除整段代号)
                Title = "正则提取 3/4 极脱扣代号 (3300/4300 等)",
                Mode = "CustomRegex",
                Enabled = true,
                // 优先匹配长后缀 3002，避免被 300 截断
                CustomRegex = @"([34])(?:3002|300|320)",
                OutputValue = string.Empty
            });

            cfg.PolePipeline.Add(new PipelineRuleItem
            {
                // 顺位 3：正则提取中文'极'前数字 (如 3极 -> 3)
                Title = "正则提取中文'极'前数字 (如 3极)",
                Mode = "CustomRegex",
                Enabled = true,
                CustomRegex = @"[1-4]\s*极",
                OutputValue = string.Empty
            });

            cfg.PolePipeline.Add(new PipelineRuleItem
            {
                // 顺位 4：正则提取斜杠后极数 (如 /3, /4 -> 3, 4)
                Title = "正则提取斜杠后极数 (如 /3, /4)",
                Mode = "CustomRegex",
                Enabled = true,
                CustomRegex = @"\/[1-4](?=\s|$|[A-Za-z])",
                OutputValue = string.Empty
            });

            // 2. 初始化电流多级顺位流水线 (仅保留 CustomRegex / FixedValue 模式)
            cfg.CurrentPipeline.Add(new PipelineRuleItem
            {
                // 顺位 1：正则提取脱扣曲线后电流 (如 C16, D32)
                Title = "正则提取脱扣曲线后电流 (如 C16, D32)",
                Mode = "CustomRegex",
                Enabled = true,
                // 放在带单位 A 之前，优先匹配 C16 等微断额定电流
                CustomRegex = @"(?i)(?:^|[^a-zA-Z0-9])[CDKZ](\d+(?:\.\d+)?)(?:[^\d\.]|$)",
                OutputValue = string.Empty
            });

            cfg.CurrentPipeline.Add(new PipelineRuleItem
            {
                // 顺位 2：正则提取带单位'A'电流 (如 100A, 63A)
                Title = "正则提取带单位'A'电流 (如 100A, 63A)",
                Mode = "CustomRegex",
                Enabled = true,
                CustomRegex = @"(?i)(?:^|[^a-zA-Z0-9\.])(\d+(?:\.\d+)?)\s*A(?:[^a-zA-Z0-9]|$)",
                OutputValue = string.Empty
            });

            cfg.CurrentPipeline.Add(new PipelineRuleItem
            {
                // 顺位 3：正则提取整定电流区间 (如 2.5-4A, 0.63-1A)
                Title = "正则提取整定电流区间 (如 2.5-4A)",
                Mode = "CustomRegex",
                Enabled = true,
                CustomRegex = @"(?i)(\d+(?:\.\d+)?\s*[-~～至]\s*\d+(?:\.\d+)?)\s*A?",
                OutputValue = string.Empty
            });

            cfg.CurrentPipeline.Add(new PipelineRuleItem
            {
                // 顺位 4：正则提取末尾纯数字 (如 NM1-125 100)
                Title = "正则提取末尾纯数字 (如 NM1-125 100)",
                Mode = "CustomRegex",
                Enabled = true,
                CustomRegex = @"(?i)(?:^|\s|-|_|/)(\d+(?:\.\d+)?)\s*$",
                OutputValue = string.Empty
            });

            // 3. 初始化脱扣方式多级顺位流水线 (仅保留 CustomRegex / FixedValue 模式)
            cfg.TripModePipeline.Add(new PipelineRuleItem
            {
                // 顺位 1：正则映射电操热磁代号 (33002/43002 -> D)
                Title = "正则映射电操热磁代号 (33002/43002 -> D)",
                Mode = "CustomRegex",
                Enabled = true,
                CustomRegex = @"(?:33002|43002)",
                OutputValue = "D" // --硬编码-- 电操热磁默认输出代号
            });

            cfg.TripModePipeline.Add(new PipelineRuleItem
            {
                // 顺位 2：正则映射单电磁带辅助代号 (32002 -> DMA)
                Title = "正则映射单电磁带辅助代号 (32002 -> DMA)",
                Mode = "CustomRegex",
                Enabled = true,
                CustomRegex = @"32002",
                OutputValue = "DMA" // --硬编码-- 单电磁带辅助默认输出代号
            });

            cfg.TripModePipeline.Add(new PipelineRuleItem
            {
                // 顺位 3：正则映射单电磁代号 (3200/4200 -> MA)
                Title = "正则映射单电磁代号 (3200/4200 -> MA)",
                Mode = "CustomRegex",
                Enabled = true,
                CustomRegex = @"(?:3200|4200)",
                OutputValue = "MA" // --硬编码-- 单电磁默认输出代号
            });

            cfg.TripModePipeline.Add(new PipelineRuleItem
            {
                // 顺位 4：正则映射 MA 脱扣代号 (MA -> DMA)
                Title = "正则映射 MA 脱扣代号 (MA -> DMA)",
                Mode = "CustomRegex",
                Enabled = true,
                CustomRegex = @"\bMA\b",
                OutputValue = "DMA" // --硬编码-- 品牌 MA 脱扣映射输出
            });

            cfg.TripModePipeline.Add(new PipelineRuleItem
            {
                // 顺位 5：正则提取微断脱扣特性曲线 (如 C16->C, D20->D)
                Title = "正则提取微断脱扣特性曲线 (如 C16->C, D20->D)",
                Mode = "CustomRegex",
                Enabled = true,
                CustomRegex = @"(?i)(?:^|[^a-zA-Z0-9])([CDBKZ])\d+(?:[^\d\.]|$)",
                OutputValue = string.Empty
            });

            // 返回构造完成的默认配置对象
            return cfg;
        }
    }

    /// <summary>
    /// 单个型号解析结果数据传输对象
    /// </summary>
    public class ParseResultDto
    {
        // 原始输入型号
        public string RawModel { get; set; } = string.Empty;

        // 电流匹配前清洗文本 (已去除名称代号与极数原始文本)
        public string CurrentCleanModel { get; set; } = string.Empty;

        // 解析提取出的元器件名称/类别 (如 微型断路器、塑壳断路器、微型漏电)
        public string Category { get; set; } = string.Empty;

        // 当前命中的分类是否被标记为“仅匹配名称 (免提取极数与电流)”
        public bool IsNameOnly { get; set; } = false;

        // 命中的元器件类别规则标题或推导轨迹
        public string HitCategoryRule { get; set; } = string.Empty;

        // 解析提取出的极数
        public string Pole { get; set; } = string.Empty;

        // 解析提取出的最小电流 (如 2.5 或 100)
        public string MinCurrent { get; set; } = string.Empty;

        // 解析提取出的最大电流 (如 4 或 100)
        public string MaxCurrent { get; set; } = string.Empty;

        // 兼容性字段：电流 (默认与 MinCurrent 一致)
        public string Current { get; set; } = string.Empty;

        // 解析提取出的脱扣方式简写代号 (如 TM, C, D, MA, Elec, LE)
        public string TripMode { get; set; } = string.Empty;

        // 命中的极数规则标题
        public string HitPoleRule { get; set; } = string.Empty;

        // 命中的电流规则标题
        public string HitCurrentRule { get; set; } = string.Empty;

        // 命中的脱扣方式规则标题
        public string HitTripModeRule { get; set; } = string.Empty;

        // 识别到的所有候选电流列表 (用于前端沙盒展示多匹配情况)
        public List<string> CandidateCurrents { get; set; } = new List<string>();

        // 解析状态标识: Success (均成功), Partial (部分成功), Failed (均失败)
        public string Status { get; set; } = "Failed";
    }

    /// <summary>
    /// Excel 批量解析与回填执行统计结果
    /// </summary>
    public class BatchParseResult
    {
        // 是否执行成功
        public bool Success { get; set; } = true;

        // 处理的总数据行数
        public int TotalRows { get; set; } = 0;

        // 完全解析成功的行数 (极数、电流、脱扣方式均有效识别)
        public int SuccessCount { get; set; } = 0;

        // 部分或完全未识别的行数
        public int FailedCount { get; set; } = 0;

        // 执行总耗时 (毫秒)
        public long ElapsedMilliseconds { get; set; } = 0;

        // 结果摘要消息
        public string Message { get; set; } = string.Empty;
    }
}
