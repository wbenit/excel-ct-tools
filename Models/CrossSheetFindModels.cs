using System.Collections.Generic;

namespace ExcelAddInDemo.Models
{
    /// <summary>
    /// 工作表元数据 DTO
    /// </summary>
    public class CrossSheetSheetDto
    {
        // 工作表名称
        public string SheetName { get; set; } = string.Empty;

        // 是否为普通隐藏工作表
        public bool IsHidden { get; set; }

        // 是否为当前活动工作表
        public bool IsActive { get; set; }
    }

    /// <summary>
    /// 工作簿元数据 DTO (支持已打开工作簿 / 本地文件 / 文件夹文件)
    /// </summary>
    public class CrossSheetWorkbookDto
    {
        // 工作簿唯一标识键 (有路径时为规范化完整路径，未保存工作簿为 open::名称)
        public string WorkbookKey { get; set; } = string.Empty;

        // 工作簿显示文件名
        public string Name { get; set; } = string.Empty;

        // 工作簿物理磁盘完整路径 (未保存的新建工作簿为空)
        public string FullPath { get; set; } = string.Empty;

        // 来源类型: opened / file / folder --硬编码: 来源类型枚举值--
        public string SourceType { get; set; } = "opened";

        // 当前是否已在 Excel 中打开
        public bool IsOpened { get; set; }

        // 是否为当前活动工作簿
        public bool IsActive { get; set; }

        // 读取工作表结构失败时的错误说明 (无错误时为空)
        public string LoadError { get; set; } = string.Empty;

        // 工作簿下的工作表清单
        public List<CrossSheetSheetDto> Sheets { get; set; } = new List<CrossSheetSheetDto>();
    }

    /// <summary>
    /// 单个待查找工作簿目标及其勾选的工作表清单
    /// </summary>
    public class CrossSheetTargetWorkbookDto
    {
        // 工作簿唯一标识键
        public string WorkbookKey { get; set; } = string.Empty;

        // 工作簿显示名称
        public string Name { get; set; } = string.Empty;

        // 工作簿物理路径
        public string FullPath { get; set; } = string.Empty;

        // 是否已打开
        public bool IsOpened { get; set; }

        // 选中要扫描的工作表名称集合
        public List<string> SheetNames { get; set; } = new List<string>();
    }

    /// <summary>
    /// 跨表查找执行请求 DTO
    /// </summary>
    public class CrossSheetFindRequest
    {
        // 选中的目标工作簿与工作表列表
        public List<CrossSheetTargetWorkbookDto> Targets { get; set; } = new List<CrossSheetTargetWorkbookDto>();

        // 原始关键词输入字符串 (支持空格或换行分隔，双引号包裹短语)
        public string KeywordsRaw { get; set; } = string.Empty;

        // 多关键词逻辑: or / and --硬编码: 多关键词逻辑默认值为 or--
        public string KeywordLogic { get; set; } = "or";

        // 查找目标: value(单元格值) / formula(公式) --硬编码: 默认查找单元格值--
        public string SearchIn { get; set; } = "value";

        // 匹配模式: contains / exact / wildcard / regex --硬编码: 默认包含匹配--
        public string MatchMode { get; set; } = "contains";

        // 是否区分大小写
        public bool CaseSensitive { get; set; }

        // 查找范围模式: all(全表) / rowcol(列或行) / range(自定义区域) --硬编码: 默认全表扫描--
        public string ScopeMode { get; set; } = "all";

        // 列范围描述 (支持 B,C,E 或 B:F)
        public string ColSpec { get; set; } = string.Empty;

        // 起始行号 (1-based，可空)
        public int? RowStart { get; set; }

        // 结束行号 (1-based，可空)
        public int? RowEnd { get; set; }

        // 自定义区域描述 (支持 A1:D50,F1:F50 多区域)
        public string RangeSpec { get; set; } = string.Empty;

        // 查找前预设的展示列 (如 B,C,F,M)
        public string PresetDisplayCols { get; set; } = string.Empty;

        // 参考表头行号 (用于展示列提示名，默认第 1 行) --硬编码: 默认表头行号 1--
        public int HeaderRow { get; set; } = 1;
    }

    /// <summary>
    /// 单个命中单元格明细 DTO
    /// </summary>
    public class CrossSheetMatchedCellDto
    {
        // 命中列索引 (1-based)
        public int ColIndex { get; set; }

        // 命中列字母 (如 B、AA)
        public string ColLetter { get; set; } = string.Empty;

        // 命中单元格坐标 (如 B25)
        public string Address { get; set; } = string.Empty;

        // 命中的文本内容 (值或公式)
        public string MatchedText { get; set; } = string.Empty;
    }

    /// <summary>
    /// 结果可用列元数据 DTO (用于前端动态勾选展示列)
    /// </summary>
    public class CrossSheetColumnMetaDto
    {
        // 列索引 (1-based)
        public int ColIndex { get; set; }

        // 列字母
        public string ColLetter { get; set; } = string.Empty;

        // 探测到的表头样本名称 (便于用户识别列含义)
        public string SampleHeader { get; set; } = string.Empty;
    }

    /// <summary>
    /// 按命中行合并后的单条查找结果 DTO
    /// </summary>
    public class CrossSheetHitRowDto
    {
        // 前端表格唯一行键
        public string RowId { get; set; } = string.Empty;

        // 所属工作簿唯一标识键
        public string WorkbookKey { get; set; } = string.Empty;

        // 所属工作簿名称
        public string WorkbookName { get; set; } = string.Empty;

        // 所属工作簿物理路径
        public string FullPath { get; set; } = string.Empty;

        // 所属工作簿查找时是否已打开
        public bool IsOpened { get; set; }

        // 所属工作表名称
        public string SheetName { get; set; } = string.Empty;

        // 命中行号 (1-based)
        public int RowIndex { get; set; }

        // 该行首个命中单元格列号 (用于整行双击/快捷跳转)
        public int FirstMatchCol { get; set; }

        // 该行首个命中单元格坐标
        public string FirstMatchAddress { get; set; } = string.Empty;

        // 合并展示的命中内容摘要
        public string SummaryMatchedText { get; set; } = string.Empty;

        // 该行内全部命中的单元格列表
        public List<CrossSheetMatchedCellDto> MatchedCells { get; set; } = new List<CrossSheetMatchedCellDto>();

        // 缓存的该行各列非空文本值 (键为列字母如 "A"、"B")
        public Dictionary<string, string> RowValues { get; set; } = new Dictionary<string, string>();
    }

    /// <summary>
    /// 跨表查找执行响应 DTO
    /// </summary>
    public class CrossSheetFindResponse
    {
        // 是否执行成功
        public bool Success { get; set; }

        // 提示或错误信息
        public string Message { get; set; } = string.Empty;

        // 查找总耗时 (毫秒)
        public long ElapsedMs { get; set; }

        // 本次扫描的工作簿数量
        public int ScannedWorkbookCount { get; set; }

        // 本次扫描的工作表数量
        public int ScannedSheetCount { get; set; }

        // 命中的总行数
        public int TotalHitRows { get; set; }

        // 命中的总单元格数
        public int TotalHitCells { get; set; }

        // 是否因达到单次安全上限而被截断
        public bool Truncated { get; set; }

        // 本次结果涉及的所有可用列元数据
        public List<CrossSheetColumnMetaDto> AvailableColumns { get; set; } = new List<CrossSheetColumnMetaDto>();

        // 命中行明细集合
        public List<CrossSheetHitRowDto> Items { get; set; } = new List<CrossSheetHitRowDto>();

        // 单文件或单表扫描告警集合
        public List<string> Warnings { get; set; } = new List<string>();
    }

    /// <summary>
    /// 跳转定位请求 DTO
    /// </summary>
    public class CrossSheetLocateRequest
    {
        // 目标工作簿标识键
        public string WorkbookKey { get; set; } = string.Empty;

        // 目标工作簿名称
        public string WorkbookName { get; set; } = string.Empty;

        // 目标工作簿物理路径
        public string FullPath { get; set; } = string.Empty;

        // 目标工作表名称
        public string SheetName { get; set; } = string.Empty;

        // 目标行号 (1-based)
        public int RowIndex { get; set; }

        // 目标列号 (1-based)
        public int ColIndex { get; set; } = 1;
    }

    /// <summary>
    /// 跳转定位响应 DTO
    /// </summary>
    public class CrossSheetLocateResponse
    {
        // 是否定位成功
        public bool Success { get; set; }

        // 状态说明或失败原因
        public string Message { get; set; } = string.Empty;
    }

    /// <summary>
    /// 导出列定义 DTO
    /// </summary>
    public class CrossSheetExportColumnDto
    {
        // 列字母 (如 B)
        public string ColLetter { get; set; } = string.Empty;

        // 导出列标题
        public string Label { get; set; } = string.Empty;
    }

    /// <summary>
    /// 待导出的单行结果 DTO
    /// </summary>
    public class CrossSheetExportRowDto
    {
        // 工作簿名称
        public string WorkbookName { get; set; } = string.Empty;

        // 工作表名称
        public string SheetName { get; set; } = string.Empty;

        // 行号
        public int RowIndex { get; set; }

        // 命中坐标串 (如 B25, C25)
        public string MatchedAddresses { get; set; } = string.Empty;

        // 命中内容摘要
        public string SummaryMatchedText { get; set; } = string.Empty;

        // 动态列键值对
        public Dictionary<string, string> RowValues { get; set; } = new Dictionary<string, string>();
    }

    /// <summary>
    /// 导出结果到当前工作簿请求 DTO
    /// </summary>
    public class CrossSheetExportRequest
    {
        // 查找关键词描述 (写入导出表概览行)
        public string KeywordsSummary { get; set; } = string.Empty;

        // 用户勾选的动态列清单
        public List<CrossSheetExportColumnDto> Columns { get; set; } = new List<CrossSheetExportColumnDto>();

        // 当前筛选后的待导出行
        public List<CrossSheetExportRowDto> Rows { get; set; } = new List<CrossSheetExportRowDto>();
    }

    /// <summary>
    /// 导出结果响应 DTO
    /// </summary>
    public class CrossSheetExportResponse
    {
        // 是否导出成功
        public bool Success { get; set; }

        // 导出结果消息
        public string Message { get; set; } = string.Empty;

        // 实际导出的工作表名称
        public string SheetName { get; set; } = string.Empty;

        // 导出的数据行数
        public int ExportedCount { get; set; }
    }

    /// <summary>
    /// 跨表查找用户持久化偏好 DTO
    /// </summary>
    public class CrossSheetUserPrefs
    {
        // 已勾选的动态展示列字母清单
        public List<string> SelectedDisplayCols { get; set; } = new List<string>();

        // 预设展示列文本 (如 B,C,F,M)
        public string PresetDisplayCols { get; set; } = "B,C,F";

        // 表头行号 --硬编码: 默认表头行号 1--
        public int HeaderRow { get; set; } = 1;

        // 查找目标: value / formula --硬编码: 默认查找单元格值--
        public string SearchIn { get; set; } = "value";

        // 匹配模式: contains / exact / wildcard / regex --硬编码: 默认包含匹配--
        public string MatchMode { get; set; } = "contains";

        // 多关键词逻辑: or / and --硬编码: 默认任一命中--
        public string KeywordLogic { get; set; } = "or";

        // 是否区分大小写
        public bool CaseSensitive { get; set; }

        // 是否包含普通隐藏工作表
        public bool IncludeHiddenSheets { get; set; }
    }
}
