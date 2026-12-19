using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json.Serialization;

namespace ExcelAddInDemo.Models
{
    /// <summary>
    /// 二次图控制回路方案与定额配置实体模型
    /// 遵循规范：每 3 行代码至少包含 1 行中文注释，配置与硬编码显式标明
    /// </summary>
    public class SecondarySchemeEntity
    {
        // 方案唯一主键自增 ID (SQLite 数据库主键)
        [JsonPropertyName("id")]
        public int Id { get; set; }

        // 所属二次组别分类 / 二次排布图 (对应 SQLite 数据库 group_name，如: "通用排布图", "FA")
        [JsonPropertyName("groupName")]
        public string GroupName { get; set; } = string.Empty;

        // 二次回路方案主名称 (如: "双电源标准控制回路方案A")
        [JsonPropertyName("schemeName")]
        public string SchemeName { get; set; } = string.Empty;

        // 共享同一套配置的适用回路代号列表 (如: ["双电源1", "CA1B", "ATS-1"])
        [JsonPropertyName("applicableCodes")]
        public List<string> ApplicableCodes { get; set; } = new List<string>();

        // 对应的 AutoCAD 图纸名称 / 图号 / 图块名称 (如: "双电源二次图_V1.dwg")
        [JsonPropertyName("cadDrawingName")]
        public string CadDrawingName { get; set; } = string.Empty;

        // 方案级二次线跨门数量或总长度 (单位: 根或米，默认 0.0)
        [JsonPropertyName("crossDoorCount")]
        public double CrossDoorCount { get; set; } = 0.0;

        // 箱体门板开孔规范描述 (如: "圆2", "圆3方1")
        [JsonPropertyName("holeSpec")]
        public string HoleSpec { get; set; } = string.Empty;

        // 二次装配与配线接线人工工费 (单位: 元，默认 0.0)
        [JsonPropertyName("laborCost")]
        public double LaborCost { get; set; } = 0.0;

        // 关联本地个人物料库的子 BOM 元器件明细清单
        [JsonPropertyName("bomItems")]
        public List<SecondaryBomItem> BomItems { get; set; } = new List<SecondaryBomItem>();

        // 方案级二次材料费计算属性：由其下所有子物料材料费实时动态求和累加，绝不存死值
        [JsonPropertyName("totalMaterialCost")]
        public double TotalMaterialCost
        {
            // 实时计算子 BOM 材料费总和并保留两位小数
            get => BomItems == null ? 0.0 : Math.Round(BomItems.Sum(item => item.SubtotalCost), 2);
        }

        // 方案级综合总费用计算属性：二次材料费 + 人工工费
        [JsonPropertyName("totalCost")]
        public double TotalCost
        {
            // 综合成本由材料与人工实时动态合并
            get => Math.Round(TotalMaterialCost + LaborCost, 2);
        }

        // 方案级品牌/生产厂家 (如: "施耐德", "正泰", "德力西")
        [JsonPropertyName("brand")]
        public string Brand { get; set; } = string.Empty;

        // 方案详细技术描述与使用工况说明
        [JsonPropertyName("description")]
        public string Description { get; set; } = string.Empty;

        // 方案级“只调一次”开关：勾选后读取 Excel 明细 F 列数量时，此方案强制按 1 计算
        [JsonPropertyName("onlyOnce")]
        public bool OnlyOnce { get; set; } = false;

        // 门板元器件二维拖拽网格配置（为空表示尚未配置网格的老方案）
        [JsonPropertyName("doorGrid")]
        public DoorGridConfig? DoorGrid { get; set; }

        // 方案创建时间戳
        [JsonPropertyName("createdAt")]
        public string CreatedAt { get; set; } = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");

        // 方案最后修改更新时间戳
        [JsonPropertyName("updatedAt")]
        public string UpdatedAt { get; set; } = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
    }

    /// <summary>
    /// 二次方案下的单个元器件子物料明细实体模型 (与本地物料库强关联)
    /// 遵循规范：每 3 行代码至少包含 1 行中文注释
    /// </summary>
    public class SecondaryBomItem
    {
        // 关联本地个人物料库 components 表的主键 ID (为 0 表示未入库临时元件)
        [JsonPropertyName("componentId")]
        public int ComponentId { get; set; } = 0;

        // 元器件规范名称 (如: "指示灯", "熔断器", "中间继电器")
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        // 元器件规格型号 (如: "AD11 AC220V 红", "RT18-32 4A")
        [JsonPropertyName("model")]
        public string Model { get; set; } = string.Empty;

        // 元器件生产厂家或品牌 (如: "正泰", "施耐德")
        [JsonPropertyName("brand")]
        public string Brand { get; set; } = string.Empty;

        // 元器件使用数量 (默认 1)
        [JsonPropertyName("quantity")]
        public int Quantity { get; set; } = 1;

        // 计量单位 (如: "只", "台", "个")
        [JsonPropertyName("unit")]
        public string Unit { get; set; } = "只"; // --硬编码-- 默认单位为"只"

        // 元器件单价 (动态从本地物料库关联读取，保持全局一致性)
        [JsonPropertyName("unitPrice")]
        public double UnitPrice { get; set; } = 0.0;

        // 元器件图块分类目录（对应 SQLite components 表的 param2，如: "门上元器件", "二次", "熔断器"）
        [JsonPropertyName("category")]
        public string Category { get; set; } = string.Empty;

        // 元器件绑定的 CAD 图块名称（对应 SQLite components 表的 param1，如: "旋钮", "指示灯", "按钮", "RT18-1P", "K4"）
        [JsonPropertyName("blockName")]
        public string BlockName { get; set; } = string.Empty;

        // 门板嵌入安装类元器件绑定的标签（多数量用逗号分隔，如: "低速运行, 高速运行" 或 "手动/自动"）
        [JsonPropertyName("doorLabels")]
        public string DoorLabels { get; set; } = string.Empty;

        // 门板元件各实例在槽位中的排序索引列表（如数量为2的红按钮排在第2、第4槽位则为 [2, 4]）
        [JsonPropertyName("doorSlotIndices")]
        public List<int> DoorSlotIndices { get; set; } = new List<int>();

        // 物理开孔备注（门上元器件默认 "圆23"，可填写 "孔91" / "孔76*45" / "KLW5" 等）
        [JsonPropertyName("remark")]
        public string Remark { get; set; } = string.Empty;

        // 门板元件各实例在二维拖拽网格中的 (row, col) 坐标列表（按数量一一对应）
        [JsonPropertyName("doorGridPositions")]
        public List<DoorGridPosition> DoorGridPositions { get; set; } = new List<DoorGridPosition>();

        // 子项材料费合价计算属性：数量 * 单价，动态计算不存静态死值
        [JsonPropertyName("subtotalCost")]
        public double SubtotalCost
        {
            // 实时公式驱动计算并四舍五入保留 2 位小数
            get => Math.Round(Quantity * UnitPrice, 2);
        }
    }

    /// <summary>
    /// 门板二维网格坐标节点（0-based 行列索引）
    /// </summary>
    public class DoorGridPosition
    {
        // 网格行号（从 0 开始，自上而下）
        [JsonPropertyName("row")]
        public int Row { get; set; } = 0;

        // 网格列号（从 0 开始，自左而右）
        [JsonPropertyName("col")]
        public int Col { get; set; } = 0;
    }

    /// <summary>
    /// 二次方案门板二维拖拽网格全局尺寸与可选步距配置
    /// </summary>
    public class DoorGridConfig
    {
        // 网格总行数
        [JsonPropertyName("rows")]
        public int Rows { get; set; } = 0;

        // 网格总列数
        [JsonPropertyName("cols")]
        public int Cols { get; set; } = 0;

        // 可选自定义列心距 (mm，<=0 表示自动按圆孔/大孔防撞间距计算)
        [JsonPropertyName("colPitch")]
        public double ColPitch { get; set; } = 0.0;

        // 可选自定义行心距 (mm，<=0 表示自动按圆孔/大孔防撞间距计算)
        [JsonPropertyName("rowPitch")]
        public double RowPitch { get; set; } = 0.0;

        // 启用“整行水平居中”模式的行索引集合（0-based，空集合表示全部按网格列对齐）
        [JsonPropertyName("centeredRows")]
        public List<int> CenteredRows { get; set; } = new List<int>();
    }
}
