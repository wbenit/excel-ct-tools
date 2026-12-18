using System;
using System.Collections.Generic;

namespace ExcelAddInDemo.Models
{
    /// <summary>
    /// 按目标表调价：单个可调行规则（支持动态增删改及本地持久化）
    /// </summary>
    public class TargetPriceRuleItem
    {
        // 规则匹配的 B 列精确名称（如：人工费、辅材、箱体）
        public string Name { get; set; } = string.Empty;

        // 允许写入的最小单价/金额下限（直接作用于写入列 M 或回退列 H）
        public double MinValue { get; set; } = 1;

        // 允许写入的最大单价/金额上限（直接作用于写入列 M 或回退列 H）
        public double MaxValue { get; set; } = 2000;

        // 是否启用本规则参与比例分摊
        public bool Enabled { get; set; } = true;
    }

    /// <summary>
    /// 按目标表调价：本地持久化配置模型
    /// </summary>
    public class TargetPriceAdjustConfig
    {
        // 来源表 Key 列字母（默认 D 列）
        public string SourceKeyColumn { get; set; } = "D";

        // 来源表目标单价列字母（默认 H 列）
        public string SourceValueColumn { get; set; } = "H";

        // 来源表数据起始行号（默认第 7 行）
        public int SourceStartRow { get; set; } = 7;

        // 允许的价格容差（元，默认 100）
        public double Tolerance { get; set; } = 100;

        // 可调行规则集合（默认包含 人工费、辅材、箱体）
        public List<TargetPriceRuleItem> Rules { get; set; } = CreateDefaultRules();

        /// <summary>
        /// 生成默认可调行规则集合
        /// </summary>
        public static List<TargetPriceRuleItem> CreateDefaultRules()
        {
            return new List<TargetPriceRuleItem>
            {
                new TargetPriceRuleItem { Name = "人工费", MinValue = 1, MaxValue = 2000, Enabled = true },
                new TargetPriceRuleItem { Name = "辅材", MinValue = 1, MaxValue = 1000, Enabled = true },
                new TargetPriceRuleItem { Name = "箱体", MinValue = 1, MaxValue = 3000, Enabled = true }
            };
        }
    }

    /// <summary>
    /// 按目标表调价：初始化弹窗数据包
    /// </summary>
    public class TargetPriceAdjustInitData
    {
        // 操作是否成功
        public bool Success { get; set; } = true;

        // 提示或错误消息
        public string Message { get; set; } = string.Empty;

        // 当前活动工作簿名称
        public string WorkbookName { get; set; } = string.Empty;

        // 当前活动工作表名称
        public string ActiveSheetName { get; set; } = string.Empty;

        // 当前工作簿全部可见工作表名称列表
        public List<string> SheetNames { get; set; } = new List<string>();

        // 推荐默认选中的来源表（如 安装）
        public string SuggestedSourceSheet { get; set; } = string.Empty;

        // 推荐默认选中的待调价明细表（如 调价）
        public string SuggestedTargetSheet { get; set; } = string.Empty;

        // 本地持久化配置（列设置、容差与动态规则）
        public TargetPriceAdjustConfig Config { get; set; } = new TargetPriceAdjustConfig();
    }

    /// <summary>
    /// 按目标表调价：前端发起预览或执行的统一请求实体
    /// </summary>
    public class TargetPriceAdjustRequest
    {
        // 来源表名称（当前工作簿内）
        public string SourceSheetName { get; set; } = string.Empty;

        // 待调价表名称（当前工作簿内）
        public string TargetSheetName { get; set; } = string.Empty;

        // 来源表 Key 列（如 D）
        public string SourceKeyColumn { get; set; } = "D";

        // 来源表目标单价列（如 H）
        public string SourceValueColumn { get; set; } = "H";

        // 来源表起始行号（默认 7）
        public int SourceStartRow { get; set; } = 7;

        // 允许容差（默认 100 元）
        public double Tolerance { get; set; } = 100;

        // 是否强制忽略体检告警继续执行（二次确认后置 true）
        public bool IgnoreWarnings { get; set; } = false;

        // 本次生效的可调行规则列表
        public List<TargetPriceRuleItem> Rules { get; set; } = new List<TargetPriceRuleItem>();
    }

    /// <summary>
    /// 前置体检问题条目（重复定义名称、错位公式、文本型数字、疑似漏匹配等）
    /// </summary>
    public class TargetPriceHealthIssue
    {
        // 严重级别：error（严重异常）或 warning（提醒告警）
        public string Severity { get; set; } = "warning";

        // 异常类别标签
        public string Category { get; set; } = string.Empty;

        // 所在工作表名称
        public string SheetName { get; set; } = string.Empty;

        // 定位单元格地址（如 H125、B88）
        public string CellAddress { get; set; } = string.Empty;

        // 相关箱柜编号/名称
        public string CabinetKey { get; set; } = string.Empty;

        // 问题描述与修复建议
        public string Description { get; set; } = string.Empty;
    }

    /// <summary>
    /// 单行写入明细计划（记录写入 M 列或 H 列、原值、新值及灵敏度）
    /// </summary>
    public class TargetPriceRowWritePlan
    {
        // 物理行号
        public int Row { get; set; }

        // B 列名称
        public string ItemName { get; set; } = string.Empty;

        // 写入列字母："M" 或 "H"
        public string WriteColumn { get; set; } = "M";

        // 是否处于计费区（Subsum < row < Tolsum）
        public bool IsFeeArea { get; set; }

        // 原值（写入列的当前数值）
        public double OldValue { get; set; }

        // 拟写入新值（整数且在 [Min, Max] 内）
        public double NewValue { get; set; }

        // 写入列每变动 +1 对 Tolsum H 列的灵敏度系数 c_i
        public double Sensitivity { get; set; }

        // 该行允许的最小/最大值
        public double MinValue { get; set; }
        public double MaxValue { get; set; }
    }

    /// <summary>
    /// 单个箱柜的调价测算结果明细
    /// </summary>
    public class TargetPriceCabinetPlan
    {
        // 箱柜定义名称序号
        public string CabinetId { get; set; } = string.Empty;

        // Det 行 B 列箱柜 Key
        public string CabinetKey { get; set; } = string.Empty;

        // 顶部汇总行号 / 明细行号 / 小计行号 / 总计行号
        public int SumRow { get; set; }
        public int DetRow { get; set; }
        public int SubsumRow { get; set; }
        public int TolsumRow { get; set; }

        // 目标表是否存在对应 Key
        public bool HasTarget { get; set; }

        // 调价前 Tolsum H 列原值
        public double OriginalTolsum { get; set; }

        // 来源表目标单价
        public double? TargetPrice { get; set; }

        // 预估调价后 Tolsum H 列值
        public double PredictedTolsum { get; set; }

        // 实际重算后 Tolsum H 列值（仅正式执行另存副本后填充）
        public double? ActualTolsum { get; set; }

        // 预估差额 (PredictedTolsum - TargetPrice)
        public double? PredictedDiff { get; set; }

        // 动态推导的计费区综合乘数 K_fee
        public double FeeMultiplier { get; set; } = 1.0;

        // 调价状态标签：已在容差内 / 已达标 / 达上限仍有差额 / 达下限仍有差额 / 无匹配可调项 / 目标表无匹配 / 公式异常跳过
        public string Status { get; set; } = string.Empty;

        // 写入列汇总（如 M / H / M+H / 无）
        public string WriteColumnsSummary { get; set; } = string.Empty;

        // 调整说明摘要（各行前后变化）
        public string AdjustmentSummary { get; set; } = string.Empty;

        // 具体待写入单元格列表
        public List<TargetPriceRowWritePlan> Writes { get; set; } = new List<TargetPriceRowWritePlan>();
    }

    /// <summary>
    /// 按目标表调价：预览与执行统一返回结果
    /// </summary>
    public class TargetPriceAdjustResult
    {
        // 是否成功
        public bool Success { get; set; } = true;

        // 返回消息
        public string Message { get; set; } = string.Empty;

        // 是否为正式执行（false 为预览，true 为已另存副本并回写）
        public bool Executed { get; set; }

        // 另存副本的完整物理路径（仅 Executed=true 时有值）
        public string SavedCopyPath { get; set; } = string.Empty;

        // 来源字典有效键总数 / 覆盖重复键次数
        public int SourceKeyCount { get; set; }
        public int SourceDuplicateOverwriteCount { get; set; }

        // 扫描统计指标
        public int TotalCabinets { get; set; }
        public int MatchedCabinets { get; set; }
        public int WithinToleranceCount { get; set; }
        public int AdjustedOkCount { get; set; }
        public int GapCount { get; set; }
        public int UnmatchedCabinetCount { get; set; }
        public int ErrorSkippedCount { get; set; }

        // 来源表中未被任何箱柜使用的多余 Key 列表
        public List<string> UnusedSourceKeys { get; set; } = new List<string>();

        // 前置体检告警与异常清单
        public List<TargetPriceHealthIssue> HealthIssues { get; set; } = new List<TargetPriceHealthIssue>();

        // 逐箱柜测算/执行结果明细
        public List<TargetPriceCabinetPlan> Cabinets { get; set; } = new List<TargetPriceCabinetPlan>();
    }
}
