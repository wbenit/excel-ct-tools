using System.Collections.Generic;

namespace ExcelAddInDemo.Models
{
    /// <summary>
    /// 二次元器件汇总分类工作表选择项 DTO
    /// </summary>
    public class SecondaryComponentCategoryDto
    {
        // 分类明细工作表名称
        public string SheetName { get; set; } = string.Empty;

        // 该分类表下包含的有效箱柜数量 (> 0)
        public int CabinetCount { get; set; }

        // 前端复选框是否默认勾选
        public bool IsSelected { get; set; } = true;
    }

    /// <summary>
    /// 二次元器件汇总向导初始化数据 DTO 模型
    /// </summary>
    public class SecondaryComponentSummaryInitDataDto
    {
        // 当前工作簿中可选的有效分类明细工作表列表
        public List<SecondaryComponentCategoryDto> Categories { get; set; } = new List<SecondaryComponentCategoryDto>();

        // 工程项目名称 (优先提取自项目信息 B5，回退工作簿文件名)
        public string ProjectName { get; set; } = string.Empty;

        // 当前工作簿是否已存在【二次元器件汇总】工作表
        public bool HasExistingSummarySheet { get; set; } = false;
    }

    /// <summary>
    /// 二次元器件汇总导出执行结果模型
    /// </summary>
    public class SecondaryComponentSummaryExportResult
    {
        // 导出操作是否成功完成
        public bool Success { get; set; }

        // 操作结果提示或异常信息文本
        public string Message { get; set; } = string.Empty;

        // 汇总去重后的元器件种类数
        public int ItemCount { get; set; }

        // 全部二次元器件累计总数量
        public decimal TotalQuantity { get; set; }

        // 已绑定 AF 列但本地二次方案库未匹配到的图号清单
        public List<string> UnmatchedCodes { get; set; } = new List<string>();
    }
}
