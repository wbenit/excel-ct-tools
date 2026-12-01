using System.Collections.Generic;

namespace ExcelAddInDemo.Models
{
    /// <summary>
    /// 门板标签聚合统计项模型
    /// </summary>
    public class DoorLabelSummaryItem
    {
        // 门板标签文本内容 (例如: "手动 自动")
        public string LabelText { get; set; } = string.Empty;

        // 统计累计总数量 (单位: 只)
        public int Quantity { get; set; }

        // 首次扫描出现顺序 (用于数量相同时稳定排序)
        public int FirstOrder { get; set; }
    }

    /// <summary>
    /// 门板标签分类工作表选择项 DTO
    /// </summary>
    public class DoorLabelCategoryDto
    {
        // 分类工作表名称
        public string SheetName { get; set; } = string.Empty;

        // 该分类表下包含的有效箱柜数量 (> 0)
        public int CabinetCount { get; set; }

        // 前端复选框是否默认选中
        public bool IsSelected { get; set; } = true;
    }

    /// <summary>
    /// 门板标签统计向导初始化数据 DTO 模型
    /// </summary>
    public class DoorLabelInitDataDto
    {
        // 当前工作簿可选的分类明细工作表列表
        public List<DoorLabelCategoryDto> Categories { get; set; } = new List<DoorLabelCategoryDto>();

        // 工程项目名称 (优先提取自项目信息 B5，回退工作簿文件名)
        public string ProjectName { get; set; } = string.Empty;

        // 当前工作簿是否已存在【9x41标签】工作表
        public bool HasExistingLabelSheet { get; set; } = false;
    }

    /// <summary>
    /// 门板标签统计导出执行结果模型
    /// </summary>
    public class DoorLabelExportResult
    {
        // 导出操作是否成功完成
        public bool Success { get; set; }

        // 结果提示或错误详情文本
        public string Message { get; set; } = string.Empty;

        // 去重后的标签种类总数
        public int LabelTypeCount { get; set; }

        // 全部门板标签累计总只数
        public int TotalLabelCount { get; set; }

        // 已绑定 AF 列但本地二次方案库未匹配到的图号清单
        public List<string> UnmatchedCodes { get; set; } = new List<string>();
    }
}
