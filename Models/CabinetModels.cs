using System;
using System.Collections.Generic;
using System.Linq;

namespace ExcelAddInDemo.Models
{
    /// <summary>
    /// 箱柜顶部固定属性实体对象
    /// </summary>
    public class CabinetHeader
    {
        // 柜号 (如: 箱柜1, 箱柜2)
        public string CabinetNo { get; set; } = string.Empty;

        // 箱柜型号
        public string Model { get; set; } = string.Empty;

        // 箱柜名称
        public string Name { get; set; } = string.Empty;

        // 备注信息
        public string Remark { get; set; } = string.Empty;

        // 箱柜安装/布置位置 (如: 1F强电井, 负一层水泵房)
        public string Position { get; set; } = string.Empty;

        // 重名区分标记 (如: (2), (3)，同名且唯一或首台时为空)
        public string DuplicateTag { get; set; } = string.Empty;

        // 安装方式 (如: 暗装, 明装, 落地式)
        public string InstallMode { get; set; } = string.Empty;

        // 箱柜数量
        public int Quantity { get; set; } = 1;

        // 计量单位 (顶部箱柜默认: 台)
        public string Unit { get; set; } = "台"; // --硬编码: 默认箱柜单位--

        // 箱柜尺寸 (宽*高*深)
        public string Dimensions { get; set; } = string.Empty;

        // 箱柜类别 / 所属分类表名称 (如: 1F强电井)
        public string Category { get; set; } = string.Empty;

        // 图纸编号
        public string DrawingNo { get; set; } = string.Empty;

        // CAD 图元句柄/坐标范围
        public List<string> MinMaxPoints { get; set; } = new List<string>();

        // 跨图扒图源 DWG 图纸完整物理路径 (写入 Cab_Det 行 AE 列)
        public string SourceDwgPath { get; set; } = string.Empty;
    }

    /// <summary>
    /// 新建箱柜关键行号与序号返回结果实体
    /// 替代可空 ValueTuple，防止在 DLR 动态调用上下文中发生 HasValue 拆箱异常
    /// </summary>
    public class CabinetCreatedInfo
    {
        // 新箱柜序号 K
        public int CabinetK { get; set; }
        // 顶部汇总行物理行号
        public int SumRow { get; set; }
        // 底部明细箱柜信息行物理行号
        public int DetRow { get; set; }
        // 底部明细小计行物理行号
        public int SubsumRow { get; set; }
        // 底部明细总计行物理行号
        public int TolsumRow { get; set; }
    }

    /// <summary>
    /// Excel 活动运行环境上下文实体对象
    /// 封装当前 Application、ActiveWorkbook 及 ActiveSheet 的 COM 句柄
    /// </summary>
    public class ExcelContext
    {
        // Excel 应用程序 COM 实例
        public dynamic App { get; set; }

        // 活动工作簿 COM 实例
        public dynamic Wb { get; set; }

        // 目标工作表 COM 实例
        public dynamic Sheet { get; set; }

        // 构造函数初始化上下文对象
        public ExcelContext(dynamic app, dynamic wb, dynamic sheet)
        {
            App = app;
            Wb = wb;
            Sheet = sheet;
        }
    }


    /// <summary>
    /// 元器件明细项实体对象
    /// </summary>
    public class ComponentItem
    {
        // 相对行序号
        public int Index { get; set; }

        // 元件名称
        public string Name { get; set; } = string.Empty;

        // 型号规格
        public string Specification { get; set; } = string.Empty;

        // 生产厂家
        public string Manufacturer { get; set; } = string.Empty;

        // 计量单位 (如: 台、个)
        public string Unit { get; set; } = string.Empty;

        // CAD 图元句柄
        public string Handle { get; set; } = string.Empty;

        // 数量
        public decimal Quantity { get; set; }

        // 销售单价
        public decimal UnitPrice { get; set; }

        // 销售总价 (计算属性: 数量 * 单价)
        public decimal TotalPrice => Quantity * UnitPrice;

        // 成本单价
        public decimal CostUnitPrice { get; set; }

        // 成本总价 (计算属性: 数量 * 成本单价)
        public decimal CostTotalPrice => Quantity * CostUnitPrice;

        // 备注
        public string Remark { get; set; } = string.Empty;

        // 表价
        public decimal ListPrice { get; set; }

        // 折扣/成套费
        public decimal SetFee { get; set; }

        // 元件类别
        public string Category { get; set; } = string.Empty;

        // 物料编码
        public string MaterialCode { get; set; } = string.Empty;

        // 产地
        public string Origin { get; set; } = string.Empty;

        // 加工费
        public decimal ProcessingFee { get; set; }

        // 订货号
        public string OrderNumber { get; set; } = string.Empty;

        // 人工费
        public decimal LaborFee { get; set; }

        // 辅料费
        public decimal AccessoriesFee { get; set; }

        // 额定电流 (纯数值文本，对应分类明细表 W 列)
        public string Current { get; set; } = string.Empty;

        // 极数 (纯数值文本，对应分类明细表 X 列)
        public string Poles { get; set; } = string.Empty;

        // 脱扣方式 (对应分类明细表 Y 列)
        public string TripMode { get; set; } = string.Empty;
    }

    /// <summary>
    /// 费用项计算模式枚举
    /// </summary>
    public enum CalculationMode
    {
        // 手工输入固定金额
        FixedValue,

        // 按小计或基数的百分比计算
        Percentage,

        // 动态公式/脚本计算
        CustomFormula
    }

    /// <summary>
    /// 弹性费用项数据对象
    /// </summary>
    public class BillingFeeItem
    {
        // 费用项唯一标识 Key (如: Subtotal, LaborFee, Tax)
        public string FeeKey { get; set; } = string.Empty;

        // 界面显示名称 (如: 小计、管理费、利润)
        public string DisplayName { get; set; } = string.Empty;

        // 计算模式
        public CalculationMode Mode { get; set; } = CalculationMode.FixedValue;

        // 费率或系数 (如 0.12 表示 12%)
        public decimal Rate { get; set; }

        // 最终计算结果金额
        public decimal Amount { get; set; }

        // Excel 对应的公式字符串 (如 =ROUND(H26*0.12, 2))
        public string ExcelFormula { get; set; } = string.Empty;

        // 是否在表格底部展示
        public bool IsVisible { get; set; } = true;
    }

    /// <summary>
    /// 抽象计费策略接口 (策略模式)
    /// </summary>
    public interface IBillingStrategy
    {
        // 策略名称
        string StrategyName { get; }

        // 执行调费计算并返回结果费用项集合
        List<BillingFeeItem> Calculate(List<ComponentItem> components, List<BillingFeeItem> feeItems);
    }

    /// <summary>
    /// 公式组明细行模板定义对象 (对应“公式法调费”界面明细网格的每一行)
    /// </summary>
    public class FormulaFeeRowDefinition
    {
        // 序号标记 (如: "[序号]", "5", "总计")
        public string IndexTag { get; set; } = "[序号]";

        // 费用项名称 (如: "小计", "综合费(管理、税金、利润等)", "单台合计")
        public string Name { get; set; } = string.Empty;

        // 型号规格 (对应C列，为空调价时不修改项目内容)
        public string Specification { get; set; } = string.Empty;

        // 生产厂家 (对应D列)
        public string Manufacturer { get; set; } = string.Empty;

        // 单位 (对应E列，如: "台", "公斤")
        public string Unit { get; set; } = string.Empty;

        // 数量或数量公式 (对应F列)
        public string QuantityFormula { get; set; } = string.Empty;

        // 单价或单价公式 (对应G列)
        public string UnitPriceFormula { get; set; } = string.Empty;

        // 总价或总价公式 (对应H列，如: "[总价小计]", "=ROUND(H2*0.2, 2)")
        public string TotalPriceFormula { get; set; } = string.Empty;

        // 成本单价公式 (对应J列)
        public string CostUnitPriceFormula { get; set; } = string.Empty;

        // 成本总价公式 (对应K列，如: "[成本总价]")
        public string CostTotalPriceFormula { get; set; } = string.Empty;

        // 加价/报出系数公式或数值 (对应L列，如: "1.15" 或 "=ROUND(L2*1.05, 2)")
        public string CoefficientFormula { get; set; } = string.Empty;

        // 官方表价/面价公式或数值 (对应M列，如: "280" 或 "=ROUND(H1*0.8, 2)")
        public string MarkedPriceFormula { get; set; } = string.Empty;
    }

    /// <summary>
    /// 基于 Excel 公式组的调费策略实现对象
    /// </summary>
    public class FormulaBillingGroupStrategy : IBillingStrategy
    {
        // 策略 ID
        public string StrategyId { get; set; } = Guid.NewGuid().ToString();

        // 策略名称 (如: "简易费用公式", "多费用公式", "国网报价费用公式")
        public string StrategyName { get; set; } = "简易费用公式";

        // 是否为默认系统公式组
        public bool IsDefault { get; set; } = false;

        // 公式组包含的模板行定义列表
        public List<FormulaFeeRowDefinition> RowDefinitions { get; set; } = new List<FormulaFeeRowDefinition>();

        // 执行策略计算逻辑
        public List<BillingFeeItem> Calculate(List<ComponentItem> components, List<BillingFeeItem> feeItems)
        {
            // 依据组件与公式行模板调用转换引擎计算
            return FormulaEngine.ProcessFormulaGroup(components, RowDefinitions);
        }
    }

    /// <summary>
    /// 动态公式重映射与计算引擎
    /// </summary>
    public static class FormulaEngine
    {
        /// <summary>
        /// 处理公式组解析，根据组件计算小计并转换相对行号
        /// </summary>
        public static List<BillingFeeItem> ProcessFormulaGroup(List<ComponentItem> components, List<FormulaFeeRowDefinition> rowDefs)
        {
            // 创建计算结果列表
            var results = new List<BillingFeeItem>();

            // 如果模板行定义为空直接返回
            if (rowDefs == null || rowDefs.Count == 0) return results;

            // 计算元器件销售总价小计
            decimal subtotal = components?.Sum(c => c.TotalPrice) ?? 0m;

            // 遍历公式行定义
            foreach (var rowDef in rowDefs)
            {
                // 实例化新的费用项
                var item = new BillingFeeItem
                {
                    FeeKey = rowDef.Name,
                    DisplayName = rowDef.Name,
                    ExcelFormula = rowDef.TotalPriceFormula
                };

                // 判断是否为小计占位符
                if (rowDef.TotalPriceFormula.Contains("[总价小计]"))
                {
                    // 赋值小计金额
                    item.Amount = subtotal;
                    item.Mode = CalculationMode.FixedValue;
                }
                else
                {
                    // 标记为公式类型模式
                    item.Mode = CalculationMode.CustomFormula;
                }

                // 添加至结果集合
                results.Add(item);
            }

            // 返回转换后的费用项列表
            return results;
        }

        /// <summary>
        /// 将模板公式中的相对模板行号重映射转换为真实 Excel 行号公式
        /// </summary>
        /// <param name="rawFormula">原始模板公式 (如 =ROUND(H2*0.2, 2))</param>
        /// <param name="templateStartRow">模板起始行号 (通常为 1)</param>
        /// <param name="excelStartRow">Excel 真实落地起始行号</param>
        /// <param name="componentStartRow">元器件起始行</param>
        /// <param name="componentEndRow">元器件结束行</param>
        /// <returns>转换后的真实 Excel 公式 (如 =ROUND(H26*0.2, 2))</returns>
        public static string ConvertToExcelFormula(string rawFormula, int templateStartRow, int excelStartRow, int componentStartRow, int componentEndRow)
        {
            // 空字符串直接返回
            if (string.IsNullOrWhiteSpace(rawFormula)) return string.Empty;

            // 替换 [总价小计] 动态范围公式
            if (rawFormula.Contains("[总价小计]"))
            {
                // 生成自适应动态求和公式并保留两位小数 (起点为表头总价行，防止首行上方插行漏算)
                return $"=ROUND(SUM(H{componentStartRow - 1}:INDEX(H:H,ROW()-1)),2)";
            }

            // 替换 [成本总价] 或 [成本总价小计] 动态范围公式
            if (rawFormula.Contains("[成本总价]") || rawFormula.Contains("[成本总价小计]"))
            {
                // 生成自适应成本动态求和公式并保留两位小数 (起点为表头总价行，防止首行上方插行漏算)
                return $"=ROUND(SUM(K{componentStartRow - 1}:INDEX(K:K,ROW()-1)),2)";
            }

            // 若不是以等号开头的表达式，原样返回文本
            if (!rawFormula.StartsWith("=")) return rawFormula;

            // 正则匹配提取公式中的行号引用并动态偏移重映射
            string resultFormula = System.Text.RegularExpressions.Regex.Replace(
                rawFormula,
                @"([A-Z]+)(\d+)",
                match =>
                {
                    // 提取列名 (如 H)
                    string col = match.Groups[1].Value;

                    // 提取模板相对行号
                    if (int.TryParse(match.Groups[2].Value, out int tmplRow))
                    {
                        // 基准模板起始行默认设为 1 (F1 映射为 excelStartRow 计费首行，F2 映射为 excelStartRow + 1)
                        int baseStart = templateStartRow > 0 ? templateStartRow : 1;
                        // 计算基于真实落地的真实 Excel 行号
                        int realRow = excelStartRow + (tmplRow - baseStart);
                        // 防呆防御：杜绝因基准行号异常减到上一行 (不小于计费首行 excelStartRow)
                        if (realRow < excelStartRow) realRow = excelStartRow;

                        // 返回重映射后的单元格标识 (如 H26)
                        return $"{col}{realRow}";
                    }

                    // 无法解析时保持原样
                    return match.Value;
                }
            );

            // 返回替换完毕的真实 Excel 公式
            return resultFormula;
        }
    }

    /// <summary>
    /// 箱柜面向对象主实体 (聚合根)
    /// </summary>
    public class CabinetObject
    {
        // 箱柜对应在 Excel 工作表中的定义名称序号 (如 1, 2, 3)
        public int CabinetIndex { get; set; }

        // 明细表头锚点在 Excel 中的真实绝对行号 (Cab_Det_k.Row)
        public int DetAnchorRow { get; set; }

        // 汇总小计锚点在 Excel 中的真实绝对行号 (Cab_Sum_k.Row)
        public int SumAnchorRow { get; set; }

        // 明细小计锚点在 Excel 中的真实绝对行号 (Cab_Subsum_k.Row)
        public int SubsumAnchorRow { get; set; }

        // 明细总计锚点在 Excel 中的真实绝对行号 (Cab_Tolsum_k.Row)
        public int TolsumAnchorRow { get; set; }

        // 顶部固定信息对象
        public CabinetHeader Header { get; set; } = new CabinetHeader();

        // 中间元器件明细列表
        public List<ComponentItem> Components { get; set; } = new List<ComponentItem>();

        // 底部弹性计费项列表
        public List<BillingFeeItem> BillingFeeItems { get; set; } = new List<BillingFeeItem>();

        // 当前箱柜绑定的计费策略对象 (默认简易公式组)
        public IBillingStrategy BillingStrategy { get; set; } = new FormulaBillingGroupStrategy();

        // 重新触发计费策略计算
        public void Recalculate()
        {
            // 执行策略计算更新费用项
            if (BillingStrategy != null)
            {
                BillingFeeItems = BillingStrategy.Calculate(Components, BillingFeeItems);
            }
        }
    }

    /// <summary>
    /// 单张 Excel 工作表及其包含的所有箱柜对象容器模型
    /// </summary>
    public class CabinetSheetObject
    {
        // 工作表名称 (如 "分类1", "配电房A")
        public string SheetName { get; set; } = string.Empty;

        // 当前工作表中包含的所有箱柜对象集合
        public List<CabinetObject> Cabinets { get; set; } = new List<CabinetObject>();
    }

    /// <summary>
    /// 单台箱柜极速直通导出结果模型 (携带关键物理行号以支持 0ms 视口对焦与缓存同步)
    /// </summary>
    public class CabinetExportResult
    {
        // 标记本次导出是否成功
        public bool Success { get; set; }
        // 箱柜名称 (柜号)
        public string CabinetName { get; set; } = string.Empty;
        // 箱柜序号标识 (如 1, 2)
        public int CabinetK { get; set; }
        // 汇总行物理行号 (Cab_Sum_k)
        public int SumRow { get; set; }
        // 明细信息行物理行号 (Cab_Det_k)
        public int DetRow { get; set; }
        // 元器件起始物理行号 (Cab_Det_k + 2)
        public int CompStartRow { get; set; }
        // 元器件终止物理行号 (Cab_Subsum_k - 1)
        public int CompEndRow { get; set; }
        // 小计行物理行号 (Cab_Subsum_k)
        public int SubsumRow { get; set; }
        // 总计行物理行号 (Cab_Tolsum_k)
        public int TolsumRow { get; set; }
        // 错误信息描述 (导出失败时)
        public string ErrorMessage { get; set; } = string.Empty;
    }

    /// <summary>
    /// 标准箱柜面向对象实体工厂
    /// </summary>
    public static class CabinetObjectFactory
    {
        /// <summary>
        /// 创建一个干净的标准初始箱柜对象 (预置空插槽与默认简易公式组策略)
        /// </summary>
        /// <param name="cabinetIndex">箱柜序号 (如 1, 2, 3)</param>
        /// <param name="slotCount">预置空白元件插槽行数 (默认 32)</param>
        /// <returns>全新的干净 CabinetObject 实体</returns>
        public static CabinetObject CreateCleanCabinet(int cabinetIndex, int slotCount = 32)
        {
            // 实例化全新的箱柜对象
            var cab = new CabinetObject
            {
                CabinetIndex = cabinetIndex
            };

            // 设置表头默认属性
            cab.Header.CabinetNo = $"箱柜{cabinetIndex}";
            cab.Header.Name = $"箱柜{cabinetIndex}";
            cab.Header.Model = string.Empty;
            cab.Header.Remark = string.Empty;

            // 循环生成 slotCount 个干净空白元器件插槽对象
            for (int i = 1; i <= slotCount; i++)
            {
                // 创建空白元器件实体
                cab.Components.Add(new ComponentItem
                {
                    Index = i,
                    Name = string.Empty,
                    Specification = string.Empty,
                    Manufacturer = string.Empty,
                    Unit = string.Empty,
                    Quantity = 0m,
                    UnitPrice = 0m,
                    CostUnitPrice = 0m
                });
            }

            // 创建默认【简易费用公式组策略】
            var defaultStrategy = new FormulaBillingGroupStrategy
            {
                StrategyName = "简易费用公式",
                IsDefault = true,
                RowDefinitions = new List<FormulaFeeRowDefinition>
                {
                    // 1. 小计
                    new FormulaFeeRowDefinition
                    {
                        IndexTag = "[序号]",
                        Name = "小计",
                        TotalPriceFormula = "[总价小计]",
                        CostTotalPriceFormula = "[成本总价]"
                    },
                    // 2. 综合费 (管理、税金、利润等)
                    new FormulaFeeRowDefinition
                    {
                        IndexTag = "[序号]",
                        Name = "综合费(管理、税金、利润等)",
                        TotalPriceFormula = "=ROUND(H2*0.2, 2)"
                    },
                    // 3. 单台合计
                    new FormulaFeeRowDefinition
                    {
                        IndexTag = "[序号]",
                        Name = "单台合计",
                        TotalPriceFormula = "=ROUND(SUM(H2:H3), 2)"
                    }
                }
            };

            // 绑定至箱柜策略对象
            cab.BillingStrategy = defaultStrategy;

            // 重新计算费用项
            cab.Recalculate();

            // 返回干净的初始实体对象
            return cab;
        }
    }

    /// <summary>
    /// 箱柜在 Excel 工作表中的 4 个定义名称 Range 锚点强类型模型 (Cab_Det, Cab_Sum, Cab_Subsum, Cab_Tolsum)
    /// </summary>
    public class CabinetAnchorModel
    {
        // 箱柜信息行 Range (Cab_Det)
        public dynamic Det { get; set; }

        // 顶部汇总行 Range (Cab_Sum)
        public dynamic Sum { get; set; }

        // 底部明细小计行 Range (Cab_Subsum)
        public dynamic Subsum { get; set; }

        // 底部明细总计行 Range (Cab_Tolsum)
        public dynamic Tolsum { get; set; }

        // 箱柜信息行物理行号 (Det.Row) 纯内存缓存，避免重复跨进程 COM 查询
        public int DetRow { get; set; }

        // 顶部汇总行物理行号 (Sum.Row) 纯内存缓存
        public int SumRow { get; set; }

        // 底部明细小计行物理行号 (Subsum.Row) 纯内存缓存
        public int SubsumRow { get; set; }

        // 底部明细总计行物理行号 (Tolsum.Row) 纯内存缓存
        public int TolsumRow { get; set; }

        // 构造函数
        public CabinetAnchorModel(dynamic det = null, dynamic sum = null, dynamic subsum = null, dynamic tolsum = null)
        {
            Det = det;
            Sum = sum;
            Subsum = subsum;
            Tolsum = tolsum;
        }
    }

    /// <summary>
    /// 箱柜定义名称前缀只读值类型（轻量不可变结构体，零堆分配）
    /// </summary>
    public readonly struct CabinetPrefixConfig
    {
        // 默认汇总行前缀 --硬编码--
        public const string DefaultSumPrefix = "Cab_Sum_";
        // 默认明细信息行前缀 --硬编码--
        public const string DefaultDetPrefix = "Cab_Det_";
        // 默认明细小计行前缀 --硬编码--
        public const string DefaultSubsumPrefix = "Cab_Subsum_";
        // 默认明细总计行前缀 --硬编码--
        public const string DefaultTolsumPrefix = "Cab_Tolsum_";

        // 顶部汇总行使用的 Excel 定义名称前缀 (如 "Cab_Sum_")
        public string SumPrefix { get; }

        // 底部明细箱柜信息行使用的 Excel 定义名称前缀 (如 "Cab_Det_")
        public string DetPrefix { get; }

        // 底部明细小计行使用的 Excel 定义名称前缀 (如 "Cab_Subsum_")
        public string SubsumPrefix { get; }

        // 底部明细总计行使用的 Excel 定义名称前缀 (如 "Cab_Tolsum_")
        public string TolsumPrefix { get; }

        // 显式全参构造函数
        public CabinetPrefixConfig(string? sumPrefix, string? detPrefix, string? subsumPrefix, string? tolsumPrefix)
        {
            // 初始化汇总行前缀，空值回退默认兜底 --硬编码--
            SumPrefix = !string.IsNullOrEmpty(sumPrefix) ? sumPrefix! : DefaultSumPrefix;
            // 初始化明细信息行前缀，空值回退默认兜底 --硬编码--
            DetPrefix = !string.IsNullOrEmpty(detPrefix) ? detPrefix! : DefaultDetPrefix;
            // 初始化小计行前缀，空值回退默认兜底 --硬编码--
            SubsumPrefix = !string.IsNullOrEmpty(subsumPrefix) ? subsumPrefix! : DefaultSubsumPrefix;
            // 初始化总计行前缀，空值回退默认兜底 --硬编码--
            TolsumPrefix = !string.IsNullOrEmpty(tolsumPrefix) ? tolsumPrefix! : DefaultTolsumPrefix;
        }

        // 从 ExcelSettings 配置模型构造
        public CabinetPrefixConfig(ExcelSettings? cfg)
            : this(cfg?.SumNamePrefix, cfg?.DetNamePrefix, cfg?.SubsumNamePrefix, cfg?.TolsumNamePrefix)
        {
        }

        // 静态便捷属性：获取当前全局配置的前缀快照
        public static CabinetPrefixConfig Current => new CabinetPrefixConfig(ConfigManager.Instance.Current?.Excel);

        // 静态默认兜底实例
        public static CabinetPrefixConfig Default => new CabinetPrefixConfig(DefaultSumPrefix, DefaultDetPrefix, DefaultSubsumPrefix, DefaultTolsumPrefix);

        // 支持元组解构: var (sum, det, subsum, tolsum) = CabinetPrefixConfig.Current;
        public void Deconstruct(out string sumPrefix, out string detPrefix, out string subsumPrefix, out string tolsumPrefix)
        {
            // 输出汇总行前缀
            sumPrefix = SumPrefix;
            // 输出明细信息行前缀
            detPrefix = DetPrefix;
            // 输出明细小计行前缀
            subsumPrefix = SubsumPrefix;
            // 输出明细总计行前缀
            tolsumPrefix = TolsumPrefix;
        }

        // 快速生成第 K 台箱柜的汇总行定义名称 (如 "Cab_Sum_1")
        public string GetSumName(int k) => $"{SumPrefix}{k}";

        // 快速生成第 K 台箱柜的明细信息行定义名称 (如 "Cab_Det_1")
        public string GetDetName(int k) => $"{DetPrefix}{k}";

        // 快速生成第 K 台箱柜的小计行定义名称 (如 "Cab_Subsum_1")
        public string GetSubsumName(int k) => $"{SubsumPrefix}{k}";

        // 快速生成第 K 台箱柜的总计行定义名称 (如 "Cab_Tolsum_1")
        public string GetTolsumName(int k) => $"{TolsumPrefix}{k}";
    }

    /// <summary>
    /// 箱柜类型枚举：区分标准有明细箱柜与纯汇总无明细箱柜
    /// </summary>
    public enum CabinetKind
    {
        // 标准有明细箱柜 (包含 4 个定义名称及底部明细区域)
        Normal = 0,
        // 纯汇总无明细箱柜 (仅在顶部汇总表占 1 行，注册 1 个 Cab_Sum_k，无底部明细)
        NoDetail = 1
    }

    /// <summary>
    /// 内存中暂存的复制/剪切箱柜上下文实体对象
    /// 支持整块二维数组、公式与格式的内存驻留，跨分类表粘贴
    /// </summary>
    public class CopiedCabinetContext
    {
        // 原始箱柜序号 K
        public int SourceCabinetK { get; set; }
        // 原始柜号 (如 "1#进线柜")
        public string CabinetNo { get; set; } = string.Empty;
        // 箱柜名称
        public string Name { get; set; } = string.Empty;
        // 箱柜型号
        public string Model { get; set; } = string.Empty;
        // 箱柜数量
        public double Quantity { get; set; } = 1.0;
        // 计量单位 (如 "台")
        public string Unit { get; set; } = "台"; // --硬编码--
        // 箱柜类型 (普通有明细 / 纯汇总无明细)
        public CabinetKind Kind { get; set; } = CabinetKind.Normal;
        // 是否属于剪切操作 (若为剪切，在插入粘贴成功后需物理删除原源箱柜)
        public bool IsCut { get; set; }
        // 来源工作表名称
        public string SourceSheetName { get; set; } = string.Empty;
        // 来源工作簿名称 (如 "报价单A.xlsx" 或未保存的 "工作簿1"，用于跨工作簿复制/剪切定位)
        public string SourceWorkbookName { get; set; } = string.Empty;
        // 来源工作簿完整路径 (用于精确区分同名不同路径工作簿，未保存时与名称一致)
        public string SourceWorkbookFullName { get; set; } = string.Empty;
        // 顶部汇总行的一维/二维值数组快照
        public object[,] SumRowValues { get; set; } = new object[0, 0];
        // 顶部汇总行的公式数组快照
        public object[,] SumRowFormulas { get; set; } = new object[0, 0];
        // 底部明细整块物理行数值二维数组快照 (仅普通箱柜有效)
        public object[,] DetailBlockValues { get; set; } = new object[0, 0];
        // 底部明细整块物理行公式二维数组快照 (仅普通箱柜有效)
        public object[,] DetailBlockFormulas { get; set; } = new object[0, 0];
        // 底部明细整块物理行总行数
        public int DetailBlockRowCount { get; set; }
        // 来源箱柜汇总行原始物理行号
        public int SourceSumRow { get; set; }
        // 来源箱柜明细起始物理行号 (通常为 detRow - 3)
        public int SourceDetStartRow { get; set; }
        // 来源箱柜明细终止物理行号 (通常为 tolsumRow + 3)
        public int SourceDetEndRow { get; set; }
        // 来源箱柜明细表头行号 (Cab_Det)
        public int SourceDetRow { get; set; }
        // 来源箱柜明细小计行号 (Cab_Subsum)
        public int SourceSubsumRow { get; set; }
        // 来源箱柜明细总计行号 (Cab_Tolsum)
        public int SourceTolsumRow { get; set; }
    }

    /// <summary>
    /// 批建箱柜前端传入的单项数据传输模型
    /// </summary>
    public class BatchCabinetItemDto
    {
        // 分类/工作表名称 (如 "分类1")
        public string Category { get; set; } = string.Empty;
        // 柜号 (如 "1#进线柜")
        public string CabinetNo { get; set; } = string.Empty;
        // 箱柜名称 (如 "低压开关柜")
        public string Name { get; set; } = string.Empty;
        // 型号规格 (如 "GGD")
        public string Model { get; set; } = string.Empty;
        // 数量
        public double Quantity { get; set; } = 1.0;
        // 单位
        public string Unit { get; set; } = "台"; // --硬编码--
        // 单价 (无明细柜时使用)
        public double UnitPrice { get; set; }
        // 成本单价 (无明细柜时使用)
        public double CostPrice { get; set; }
        // 是否建为无明细箱柜
        public bool IsNoDetail { get; set; }
    }

    /// <summary>
    /// 编辑箱柜信息的前后端交互模型
    /// </summary>
    public class CabinetEditDto
    {
        // 箱柜序号 K
        public int CabinetIndex { get; set; }
        // 柜号
        public string CabinetNo { get; set; } = string.Empty;
        // 箱柜名称
        public string Name { get; set; } = string.Empty;
        // 型号规格
        public string Model { get; set; } = string.Empty;
        // 数量
        public double Quantity { get; set; } = 1.0;
        // 单位
        public string Unit { get; set; } = "台"; // --硬编码--
        // 销售单价 (仅针对无明细箱柜开放直接修改)
        public double UnitPrice { get; set; }
        // 成本单价 (仅针对无明细箱柜开放直接修改)
        public double CostPrice { get; set; }
        // 箱柜类型是否为无明细
        public bool IsNoDetail { get; set; }
    }

    /// <summary>
    /// 箱柜调序列表中单项模型
    /// </summary>
    public class CabinetOrderItemDto
    {
        // 箱柜全局唯一序号 K
        public int CabinetIndex { get; set; }
        // 柜号
        public string CabinetNo { get; set; } = string.Empty;
        // 箱柜名称
        public string Name { get; set; } = string.Empty;
        // 箱柜备注 (对应汇总行 I 列与明细 det-1 行 I 列)
        public string Remark { get; set; } = string.Empty;
        // 箱柜型号
        public string Model { get; set; } = string.Empty;
        // 数量
        public double Quantity { get; set; } = 1.0;
        // 单位
        public string Unit { get; set; } = "台"; // --硬编码--
        // 是否为无明细箱柜
        public bool IsNoDetail { get; set; }
        // 当前展示排序顺序 (1-based)
        public int DisplayOrder { get; set; }
    }
}



