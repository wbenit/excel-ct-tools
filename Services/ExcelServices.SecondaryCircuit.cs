using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using ExcelAddInDemo.Models;
using ExcelAddInDemo.Services;
using ExcelDna.Integration;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 业务服务分部类：二次回路方案与 BOM 表的 Excel 工作表智能解析导入
    /// 遵循规范：每 3 行代码至少包含 1 行中文注释，操作均在服务层完成，数组一次性读入内存
    /// </summary>
    public static partial class ExcelServices
    {
        // 缓存独立“二次图绑定”工作台窗体单例引用 (与辅材壳体计算主窗口互不干扰)
        private static Forms.CabinetAuxCalcForm? _secondaryBindingForm = null;

        /// <summary>
        /// 启动并弹出独立的【二次图绑定】全屏工作台窗口 (非模态，可与 Excel 协同操作)
        /// </summary>
        public static void ShowSecondaryBindingDialog()
        {
            try
            {
                // 以非模态方式展示独立二次图绑定工作台，保持 Excel 处于可交互编辑状态
                ShowModelessForm(ref _secondaryBindingForm, () => new Forms.CabinetAuxCalcForm(standaloneBindingMode: true));
            }
            catch (Exception ex)
            {
                // 捕获异常防止程序闪退 --硬编码: 错误提示文案--
                MessageBox.Show($"弹出二次图绑定工作台失败: {ex.Message}", "系统提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 获取当前工程工作簿中的标准分类明细表清单及当前活动分类表名
        /// 若当前活动表不是标准分类明细表，ActiveCategorySheetName 严格返回空字符串（不做兜底）
        /// </summary>
        /// <returns>标准分类表清单与当前活动分类表名元组</returns>
        public static (List<string> CategorySheets, string ActiveCategorySheetName) GetSecondaryBindingCategorySheets()
        {
            var categorySheets = new List<string>();
            string activeCategorySheetName = string.Empty;

            try
            {
                // 获取当前活动 Excel 实例与工作簿
                var context = Tool.GetActiveExcelContext();
                if (context == null || context.Wb == null)
                {
                    return (categorySheets, activeCategorySheetName);
                }

                dynamic activeWb = context.Wb;
                // 非标准成套工程工作簿直接返回空清单
                if (!Tool.IsProjectWorkbook(activeWb))
                {
                    return (categorySheets, activeCategorySheetName);
                }

                // 提取当前活动工作表名称
                string currentActiveName = string.Empty;
                try
                {
                    if (context.Sheet != null)
                    {
                        currentActiveName = Convert.ToString(context.Sheet.Name)?.Trim() ?? string.Empty;
                    }
                }
                catch { }

                // 遍历工作簿全部工作表，筛选出标准分类明细表
                foreach (dynamic ws in activeWb.Worksheets)
                {
                    if (Tool.IsProjectCategorySheet(ws, activeWb))
                    {
                        string wsName = Convert.ToString(ws.Name)?.Trim() ?? string.Empty;
                        if (!string.IsNullOrEmpty(wsName))
                        {
                            // 加入标准分类明细表清单
                            categorySheets.Add(wsName);
                            // 仅当当前活动工作表属于标准分类明细表时才标记为默认选中
                            if (!string.IsNullOrEmpty(currentActiveName) &&
                                string.Equals(wsName, currentActiveName, StringComparison.OrdinalIgnoreCase))
                            {
                                activeCategorySheetName = wsName;
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录获取分类明细清单异常日志
                LogHelper.WriteLog($"[SecondaryBind] GetSecondaryBindingCategorySheets 异常: {ex.Message}");
            }

            return (categorySheets, activeCategorySheetName);
        }

        /// <summary>
        /// 从当前 Excel 活动工作表中一键批量识别解析二次图 BOM 表及方案定额数据并入库
        /// 遵循规则 7：二维数组一次性读入内存，不逐格 COM 交互
        /// </summary>
        /// <returns>导入执行结果与统计消息</returns>
        public static (bool Success, string Message, int SchemeCount, int BomCount) ImportSecondarySchemesFromActiveSheet()
        {
            try
            {
                // 获取当前活动 Excel Application 实例
                dynamic app = ExcelDnaUtil.Application;
                // 获取当前活动工作簿
                dynamic activeWb = app.ActiveWorkbook;
                if (activeWb == null)
                {
                    return (false, "当前未检测到打开的 Excel 工作簿！", 0, 0);
                }

                // 获取当前活动工作表
                dynamic sheet = activeWb.ActiveSheet;
                if (sheet == null)
                {
                    return (false, "当前未检测到活动工作表！", 0, 0);
                }

                // 获取工作表已使用数据区域 UsedRange
                dynamic usedRange = sheet.UsedRange;
                if (usedRange == null)
                {
                    return (false, "当前工作表为空，无可用数据！", 0, 0);
                }

                // 读取总行数与总列数
                int rowCount = usedRange.Rows.Count;
                int colCount = usedRange.Columns.Count;
                // 校验基础维度 (至少需要 2 行且至少 6 列)
                if (rowCount < 2 || colCount < 6)
                {
                    return (false, "当前表格数据区域过小，无法识别为二次图 BOM 表 (至少需要包含名称、型号、数量、跨门等列)！", 0, 0);
                }

                // 规则 7：采用二维数组一次性将所有单元格数据读入内存
                object[,] valMatrix = usedRange.Value2 as object[,];
                if (valMatrix == null)
                {
                    return (false, "读取工作表内存数据失败！", 0, 0);
                }

                // 解析出的方案集合
                var schemes = new List<SecondarySchemeEntity>();
                // 当前正处理的方案对象引用
                SecondarySchemeEntity? currentScheme = null;
                // 子 BOM 物料总计数
                int totalBomCount = 0;

                // 从第 2 行开始逐行向下扫描 (第 1 行为表头)
                for (int r = 2; r <= rowCount; r++)
                {
                    // 提取 B 列: 名称
                    string colB = GetSafeString(valMatrix, r, 2);
                    // 提取 C 列: 型号 / 方案名
                    string colC = GetSafeString(valMatrix, r, 3);
                    // 提取 D 列: 数量
                    string colD = GetSafeString(valMatrix, r, 4);
                    // 提取 E 列: 单位
                    string colE = GetSafeString(valMatrix, r, 5);
                    // 提取 F 列: 二次线跨门 / 单价
                    string colF = GetSafeString(valMatrix, r, 6);
                    // 提取 G 列: 二次材料费小计
                    string colG = GetSafeString(valMatrix, r, 7);
                    // 提取 H 列: 开孔
                    string colH = colCount >= 8 ? GetSafeString(valMatrix, r, 8) : string.Empty;
                    // 提取 I 列: 人工
                    string colI = colCount >= 9 ? GetSafeString(valMatrix, r, 9) : string.Empty;
                    // 提取 J 列: 二次组
                    string colJ = colCount >= 10 ? GetSafeString(valMatrix, r, 10) : string.Empty;
                    // 提取 K 列: CAD 图名 (若存在)
                    string colK = colCount >= 11 ? GetSafeString(valMatrix, r, 11) : string.Empty;

                    // 若整行关键列全部为空，则直接跳过
                    if (string.IsNullOrWhiteSpace(colB) && string.IsNullOrWhiteSpace(colC) && string.IsNullOrWhiteSpace(colF))
                    {
                        continue;
                    }

                    // 1. 判断是否为【主方案行】：
                    // 特征：B 列名称为空，且 C 列非空（方案型号代号），或 H/I 列（开孔/人工）有值
                    bool isSchemeRow = string.IsNullOrWhiteSpace(colB) && !string.IsNullOrWhiteSpace(colC);
                    // 辅助判断：若 H 列有开孔（如“圆2”）或 I 列有人工（如 35），即使 B 列有少量标记也是主方案行
                    if (!isSchemeRow && (!string.IsNullOrWhiteSpace(colH) || !string.IsNullOrWhiteSpace(colI)))
                    {
                        // 若 D 列数量为空，判定为主方案行
                        if (string.IsNullOrWhiteSpace(colD) || !double.TryParse(colD, out _))
                        {
                            isSchemeRow = true;
                        }
                    }

                    if (isSchemeRow)
                    {
                        // 实例化全新二次方案实体
                        currentScheme = new SecondarySchemeEntity();

                        // 解析 C 列同配置适用回路代号 (如: "双电源1, CA1B")
                        var codes = colC.Split(new[] { ',', '，' }, StringSplitOptions.RemoveEmptyEntries)
                                        .Select(s => s.Trim())
                                        .Where(s => !string.IsNullOrWhiteSpace(s))
                                        .ToList();

                        // 方案主名称取第一个代号或合并名称
                        currentScheme.SchemeName = codes.Count > 0 ? codes[0] : colC.Trim();
                        // 适用回路代号列表
                        currentScheme.ApplicableCodes = codes;

                        // 解析 F 列: 方案级二次线跨门根数 (四舍五入为整数根数)
                        if (double.TryParse(colF, out double crossDoor))
                        {
                            // 赋值整数跨门根数
                            currentScheme.CrossDoorCount = Math.Round(crossDoor);
                        }

                        // 解析 H 列: 开孔规范 (如: "圆2")
                        currentScheme.HoleSpec = colH.Trim();

                        // 解析 I 列: 人工工费 (如: 35)
                        if (double.TryParse(colI, out double labor))
                        {
                            currentScheme.LaborCost = labor;
                        }

                        // 解析 J 列: 二次排布图 (若为空则自动默认赋予)
                        currentScheme.GroupName = string.IsNullOrWhiteSpace(colJ) ? "" : colJ.Trim(); // --硬编码-- 默认排布图名称

                        // 解析 K 列: CAD 图名 (若有)
                        if (!string.IsNullOrWhiteSpace(colK))
                        {
                            currentScheme.CadDrawingName = colK.Trim();
                        }

                        // 将当前方案加入方案列表
                        schemes.Add(currentScheme);
                    }
                    // 2. 否则判断是否为当前方案下的【子物料 BOM 行】：
                    // 特征：存在当前活跃方案，且 B 列（名称）或 C 列（型号）有内容，且 D 列有数量
                    else if (currentScheme != null && (!string.IsNullOrWhiteSpace(colB) || !string.IsNullOrWhiteSpace(colC)))
                    {
                        // 解析数量 (默认为 1)
                        int qty = 1;
                        if (double.TryParse(colD, out double dQty))
                        {
                            qty = (int)Math.Round(dQty);
                            if (qty <= 0) qty = 1;
                        }

                        // 解析单价 (F 列在子项中对应单价)
                        double price = 0.0;
                        if (double.TryParse(colF, out double dPrice))
                        {
                            price = dPrice;
                        }

                        // 实例化子物料对象
                        var bomItem = new SecondaryBomItem
                        {
                            Name = colB.Trim(),
                            Model = colC.Trim(),
                            Quantity = qty,
                            Unit = string.IsNullOrWhiteSpace(colE) ? "只" : colE.Trim(), // --硬编码-- 默认单位为"只"
                            UnitPrice = price
                        };

                        // 追加到当前方案的子物料清单中
                        currentScheme.BomItems.Add(bomItem);
                        // 子 BOM 计数自增
                        totalBomCount++;
                    }
                }

                // 校验是否识别到有效方案
                if (schemes.Count == 0)
                {
                    return (false, "未能在当前表格中识别到符合规范的二次方案行！请检查方案行 C 列是否包含方案名且 B 列为空。", 0, 0);
                }

                // 批量保存入库到 SQLite 个人数据库中
                int savedCount = PersonalComponentDbService.BatchSaveSecondarySchemes(schemes);

                // 组装成功消息
                string msg = $"成功识别并导入 {savedCount} 个二次图回路方案，包含 {totalBomCount} 条二次 BOM 物料明细！已同步存入本地 SQLite 数据库。";
                return (true, msg, savedCount, totalBomCount);
            }
            catch (Exception ex)
            {
                // 记录日志并返回错误
                LogHelper.WriteLog($"[SecondaryImport] 导入异常: {ex.Message}");
                return (false, $"解析工作表发生异常: {ex.Message}", 0, 0);
            }
        }

        #region 内部辅助安全取值

        /// <summary>
        /// 从 Excel 2D 内存矩阵中安全提取指定行列的字符串
        /// </summary>
        private static string GetSafeString(object[,] matrix, int row, int col)
        {
            // 校验边界
            if (matrix == null || row > matrix.GetLength(0) || col > matrix.GetLength(1))
            {
                return string.Empty;
            }

            // 提取单元格对象
            object val = matrix[row, col];
            // 为空返回空串
            if (val == null) return string.Empty;

            // 转换为安全字符串
            return val.ToString()?.Trim() ?? string.Empty;
        }

        #endregion

        #region Excel 元件组与二次回路图号绑定业务

        /// <summary>
        /// Excel 二次元件组按型号聚合去重后的 DTO
        /// </summary>
        public class ExcelComponentGroupItemDto
        {
            // 元件组规格型号 (如 *KM变频器，唯一键)
            public string GroupModel { get; set; } = string.Empty;
            // 绑定的回路图号 (如 接触器变频器)
            public string BoundDwgCode { get; set; } = string.Empty;
            // 在已选分类表中出现的总次数
            public int OccurrenceCount { get; set; }
            // 涵盖的分类表名称列表
            public List<string> Sheets { get; set; } = new List<string>();
            // 涵盖的箱柜名称列表 (如 ["1AA1", "1AA2"])
            public List<string> Cabinets { get; set; } = new List<string>();
            // 对应的全部物理行号列表 (单表兼容，如 [346, 415, 480, 514])
            public List<int> RowIndexes { get; set; } = new List<int>();
            // 按分类表名归类的物理行号映射 (支持跨多表精准回写第 32 列 AF)
            public Dictionary<string, List<int>> SheetRowIndexes { get; set; } = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);
            // 跨表或同表多行已有非空绑定图号是否不一致 (冲突提示标记)
            public bool HasBindingConflict { get; set; }
            // 已有非空绑定图号去重列表 (供前端悬停提示冲突详情)
            public List<string> ExistingBoundCodes { get; set; } = new List<string>();
        }

        /// <summary>
        /// 保存绑定的请求入参 DTO
        /// </summary>
        public class ComponentGroupBindingSaveDto
        {
            // 元件组型号规格
            public string GroupModel { get; set; } = string.Empty;
            // 绑定的回路图号 (如 接触器变频器)
            public string BoundDwgCode { get; set; } = string.Empty;
            // 按分类表名归类的物理行号映射 (优先按表精准跨表回写)
            public Dictionary<string, List<int>>? SheetRowIndexes { get; set; }
            // 目标物理行号列表 (单表兼容回退)
            public List<int>? RowIndexes { get; set; }
            // 兼容单行号传递
            public int RowIndex { get; set; }
        }

        /// <summary>
        /// 扫描指定分类表或当前活动 Excel 工作表中所有的二次元件组 (按型号跨表合并去重输出)
        /// 遵循规范：每 3 行代码至少包含 1 行中文注释，操作在服务层完成
        /// </summary>
        /// <param name="targetSheetNames">目标分类表清单；传 null 兼容单表扫描活动表，传空列表则直接返回空集合</param>
        /// <returns>去重后的二次元件组集合</returns>
        public static List<ExcelComponentGroupItemDto> ScanExcelComponentGroups(List<string>? targetSheetNames = null)
        {
            var resultList = new List<ExcelComponentGroupItemDto>();
            // 若显式传入空分类集合，说明用户未勾选任何分类表，直接返回空结果
            if (targetSheetNames != null && targetSheetNames.Count == 0)
            {
                return resultList;
            }

            try
            {
                // 使用公共上下文安全获取当前活动 Excel 实例与活动工作簿
                var context = Tool.GetActiveExcelContext();
                if (context == null || context.Wb == null)
                {
                    return resultList;
                }

                dynamic activeWb = context.Wb;
                // 确定待扫描的工作表列表
                var targetSheets = new List<(dynamic Sheet, string SheetName)>();
                if (targetSheetNames != null)
                {
                    // 去重后按用户选择顺序解析目标分类工作表
                    var seenNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    foreach (string rawName in targetSheetNames)
                    {
                        string sName = rawName?.Trim() ?? string.Empty;
                        if (string.IsNullOrEmpty(sName) || !seenNames.Add(sName)) continue;
                        try
                        {
                            dynamic? ws = activeWb.Worksheets[sName];
                            // 仅允许扫描有效的工程标准分类明细表
                            if (ws != null && Tool.IsProjectCategorySheet(ws, activeWb))
                            {
                                targetSheets.Add((ws, Convert.ToString(ws.Name)?.Trim() ?? sName));
                            }
                        }
                        catch { }
                    }
                }
                else if (context.Sheet != null)
                {
                    // 兼容旧版未传 sheetNames 的调用：扫描当前活动工作表
                    string activeName = Convert.ToString(context.Sheet.Name)?.Trim() ?? string.Empty;
                    targetSheets.Add((context.Sheet, activeName));
                }

                if (targetSheets.Count == 0) return resultList;

                // 判断是否为多表聚合模式 (决定箱柜展示标签是否带表名前缀)
                bool isMultiSheet = targetSheets.Count > 1;
                // 使用字典按型号规格进行跨表唯一去重聚合
                var groupMap = new Dictionary<string, ExcelComponentGroupItemDto>(StringComparer.OrdinalIgnoreCase);

                // 依次扫描每张目标分类明细表
                foreach (var (sheet, sheetName) in targetSheets)
                {
                    // 单次扫描当前工作表中定义的所有有效箱柜集合
                    var cabinets = Tool.GetSheetValidCabinets((object)sheet, activeWb);
                    if (cabinets == null || cabinets.Count == 0) continue;

                    // 遍历每一个有效箱柜
                    foreach (var cab in cabinets)
                    {
                        var anchor = cab.Value;
                        // 防空核验：必须具备明细信息行 Det 与小计行 Subsum
                        if (anchor?.Det == null || anchor?.Subsum == null) continue;

                        int detRow = anchor.Det.Row;
                        int subsumRow = anchor.Subsum.Row;
                        int compStartRow = detRow + 2;
                        int compEndRow = subsumRow - 1;
                        if (compStartRow > compEndRow) continue;

                        // 提取箱柜物理名称 (如 1AA1)
                        string cabName = sheet.Cells[detRow, 1]?.Value?.ToString()?.Trim() ?? $"柜{cab.Key}";
                        if (cabName.StartsWith("Cab_Det_", StringComparison.OrdinalIgnoreCase))
                        {
                            cabName = sheet.Cells[detRow, 2]?.Value?.ToString()?.Trim() ?? $"柜{cab.Key}";
                        }
                        string cabDisplay = isMultiSheet ? $"[{sheetName}] {cabName}" : cabName;

                        // 规则 7：二维数组一次性批量读入 B~AF (2~32 列) 内存数据
                        int rowCount = compEndRow - compStartRow + 1;
                        int colStart = 2;   // --硬编码: B 列起始索引--
                        int colEnd = 32;    // --硬编码: AF 第32列绑定图号列索引--
                        int totalCols = colEnd - colStart + 1;
                        dynamic range = sheet.Range[sheet.Cells[compStartRow, colStart], sheet.Cells[compEndRow, colEnd]];
                        object[,] data = ConvertTo2DArray(range.Value2, rowCount, totalCols);

                        // 在内存中遍历当前箱柜的所有元器件
                        for (int r = 1; r <= rowCount; r++)
                        {
                            int realRow = compStartRow + r - 1;
                            // B 列类别与 C 列型号规格
                            string category = data[r, 1]?.ToString()?.Trim() ?? string.Empty;
                            string model = data[r, 2]?.ToString()?.Trim() ?? string.Empty;

                            // 判别准则：B 列为 "元件组"，或 B 列为空且 C 列以 "*" 开头兜底
                            bool isCategoryGroup = string.Equals(category, "元件组", StringComparison.OrdinalIgnoreCase);
                            bool isModelStar = string.IsNullOrWhiteSpace(category) && model.StartsWith("*");
                            bool isComponentGroup = (isCategoryGroup || isModelStar) && !string.IsNullOrWhiteSpace(model);

                            if (!isComponentGroup) continue;

                            // AF 列: 已绑定的回路图号 (相对偏移: 32 - 2 + 1 = 31)
                            string boundCode = data[r, 31]?.ToString()?.Trim() ?? string.Empty;

                            // 查找或创建该型号对应的跨表聚合实体
                            if (!groupMap.TryGetValue(model, out var item))
                            {
                                item = new ExcelComponentGroupItemDto
                                {
                                    GroupModel = model,
                                    BoundDwgCode = boundCode
                                };
                                groupMap[model] = item;
                            }

                            // 累加总出现次数并记录兼容性物理行号
                            item.OccurrenceCount++;
                            item.RowIndexes.Add(realRow);

                            // 按分类表名记录对应行号列表，供跨表回写第 32 列使用
                            if (!string.IsNullOrEmpty(sheetName))
                            {
                                if (!item.SheetRowIndexes.TryGetValue(sheetName, out var sheetRows))
                                {
                                    sheetRows = new List<int>();
                                    item.SheetRowIndexes[sheetName] = sheetRows;
                                }
                                sheetRows.Add(realRow);
                                // 去重收录涉及的分类表名称
                                if (!item.Sheets.Contains(sheetName, StringComparer.OrdinalIgnoreCase))
                                {
                                    item.Sheets.Add(sheetName);
                                }
                            }

                            // 去重收录涵盖箱柜展示名称
                            if (!string.IsNullOrWhiteSpace(cabDisplay) && !item.Cabinets.Contains(cabDisplay))
                            {
                                item.Cabinets.Add(cabDisplay);
                            }

                            // 收集已有非空图号并检测是否跨表/多行存在冲突
                            if (!string.IsNullOrWhiteSpace(boundCode))
                            {
                                if (!item.ExistingBoundCodes.Contains(boundCode, StringComparer.OrdinalIgnoreCase))
                                {
                                    item.ExistingBoundCodes.Add(boundCode);
                                }
                                // 首次遇到非空图号时作为默认显示值
                                if (string.IsNullOrWhiteSpace(item.BoundDwgCode))
                                {
                                    item.BoundDwgCode = boundCode;
                                }
                                // 存在 2 种及以上不同非空图号则打上冲突警告标记
                                if (item.ExistingBoundCodes.Count > 1)
                                {
                                    item.HasBindingConflict = true;
                                }
                            }
                        }
                    }
                }

                // 将跨表聚合去重后的结果转为列表输出
                resultList.AddRange(groupMap.Values);
            }
            catch (Exception ex)
            {
                // 记录扫描异常日志
                LogHelper.WriteLog($"[SecondaryBind] ScanExcelComponentGroups 异常: {ex.Message}");
            }

            return resultList;
        }

        /// <summary>
        /// 批量将二次元件组绑定的回路图号持久化写入对应分类工作表行的第 32 列 (AF 列)
        /// 遵循规范：每 3 行代码至少包含 1 行中文注释
        /// </summary>
        /// <param name="bindings">待写入的绑定映射列表</param>
        /// <returns>写入成功行数与结果信息</returns>
        public static (bool Success, int UpdatedCount, string Message) SaveExcelComponentGroupBindings(List<ComponentGroupBindingSaveDto>? bindings)
        {
            if (bindings == null || bindings.Count == 0)
            {
                return (false, 0, "提交的绑定映射列表为空！");
            }

            dynamic? app = null;
            bool originalScreenUpdating = true;
            bool originalEnableEvents = true;
            dynamic? originalCalc = null;

            try
            {
                // 使用公共上下文安全获取当前活动 Excel 实例与工作簿
                var context = Tool.GetActiveExcelContext();
                if (context == null || context.App == null || context.Wb == null)
                {
                    return (false, 0, "未检测到可操作的活动 Excel 工作簿，请确保工作簿处于打开状态！");
                }

                app = context.App;
                dynamic activeWb = context.Wb;
                dynamic? activeSheet = context.Sheet;

                // 备份原始刷新、事件与计算模式状态
                originalScreenUpdating = app.ScreenUpdating;
                try { originalEnableEvents = app.EnableEvents; } catch { }
                originalCalc = app.Calculation;

                // 挂起屏幕刷新、自动计算与全局事件以提速
                app.ScreenUpdating = false;
                app.EnableEvents = false;
                app.Calculation = -4135; // --硬编码: Excel xlCalculationManual 常量--

                int count = 0;
                int modelCount = 0;
                var affectedSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                // 遍历所有待写入的绑定映射
                foreach (var item in bindings)
                {
                    string code = item.BoundDwgCode?.Trim() ?? string.Empty;
                    bool modelUpdated = false;

                    // 1. 优先按分类表名精准跨表回写第 32 列 AF
                    if (item.SheetRowIndexes != null && item.SheetRowIndexes.Count > 0)
                    {
                        foreach (var kvp in item.SheetRowIndexes)
                        {
                            string targetSheetName = kvp.Key?.Trim() ?? string.Empty;
                            if (string.IsNullOrEmpty(targetSheetName) || kvp.Value == null || kvp.Value.Count == 0) continue;

                            dynamic? targetWs = null;
                            try { targetWs = activeWb.Worksheets[targetSheetName]; } catch { }
                            if (targetWs == null) continue;

                            // 逐行写入第 32 列 (AF 列)
                            foreach (int r in kvp.Value)
                            {
                                if (r > 0)
                                {
                                    targetWs.Cells[r, 32].Value = code;
                                    count++;
                                    modelUpdated = true;
                                }
                            }
                            affectedSheets.Add(targetSheetName);
                        }
                    }
                    // 2. 兼容单表 RowIndexes 回退模式 (回写当前活动工作表)
                    else if (activeSheet != null && item.RowIndexes != null && item.RowIndexes.Count > 0)
                    {
                        foreach (int r in item.RowIndexes)
                        {
                            if (r > 0)
                            {
                                activeSheet.Cells[r, 32].Value = code;
                                count++;
                                modelUpdated = true;
                            }
                        }
                        string activeName = Convert.ToString(activeSheet.Name)?.Trim() ?? string.Empty;
                        if (!string.IsNullOrEmpty(activeName)) affectedSheets.Add(activeName);
                    }
                    // 3. 兼容单行号回退模式
                    else if (activeSheet != null && item.RowIndex > 0)
                    {
                        activeSheet.Cells[item.RowIndex, 32].Value = code;
                        count++;
                        modelUpdated = true;
                        string activeName = Convert.ToString(activeSheet.Name)?.Trim() ?? string.Empty;
                        if (!string.IsNullOrEmpty(activeName)) affectedSheets.Add(activeName);
                    }

                    if (modelUpdated)
                    {
                        modelCount++;
                    }
                }

                // 返回成功结果 (注明覆盖分类表数与单元格总数)
                return (true, count, $"成功将 {modelCount} 个元件组型号 (覆盖 {affectedSheets.Count} 个分类表、共计 {count} 处单元格) 持久化写入 Excel 第 32 列 (AF列)！");
            }
            catch (Exception ex)
            {
                // 记录写入异常日志
                LogHelper.WriteLog($"[SecondaryBind] SaveExcelComponentGroupBindings 异常: {ex.Message}");
                return (false, 0, $"持久化保存至 Excel 发生异常: {ex.Message}");
            }
            finally
            {
                // 严格成对恢复原有全局事件、计算模式与屏幕刷新
                if (app != null)
                {
                    try
                    {
                        if (originalCalc != null) app.Calculation = originalCalc;
                        app.EnableEvents = originalEnableEvents;
                        app.ScreenUpdating = originalScreenUpdating;
                    }
                    catch { }
                }
            }
        }

        #endregion
    }
}
