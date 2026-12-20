using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelAddInDemo.Models;
using ExcelAddInDemo.Services;
using ExcelDna.Integration;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 在线查价与批量静默回写业务服务层 (严格遵守规则 2、3、4、7)
    /// </summary>
    public static partial class ExcelServices
    {
        // 剥离括号及其内部参数的正则表达式（兼容中英文圆括号）
        private static readonly Regex ParenthesesRegex = new Regex(@"[\(（][^\)）]*[\)）]", RegexOptions.Compiled);

        /// <summary>
        /// 智能清理并提取纯净的检索规格型号
        /// </summary>
        /// <param name="raw">单元格原始文字</param>
        /// <param name="trimParentheses">是否剥离括号参数</param>
        /// <returns>清洗后的规格型号</returns>
        public static string CleanSearchModel(string raw, bool trimParentheses)
        {
            // 空值保护
            if (string.IsNullOrWhiteSpace(raw)) return string.Empty;

            // 清理首尾空格与制表符
            string cleaned = raw.Trim();
            // 若开启剥离括号则移除中英文括号及内部文本
            if (trimParentheses)
            {
                cleaned = ParenthesesRegex.Replace(cleaned, "");
            }

            // 再次去除多余首尾空白并返回
            return cleaned.Trim();
        }

        /// <summary>
        /// 判定当前行是否属于需要过滤的保留行 (表头、小计、合计等)
        /// </summary>
        private static bool IsIgnoredRow(string text)
        {
            // 空文本不单独作为保留特征
            if (string.IsNullOrWhiteSpace(text)) return false;

            // 包含常见汇总统计关键字的行进行排除 --硬编码: 保留行关键字--
            return text.Contains("小计") ||
                   text.Contains("合计") ||
                   text.Contains("总计") ||
                   text.Contains("箱柜") ||
                   text.Contains("名称") ||
                   text.Contains("型号") ||
                   text.Contains("单台合计");
        }

        /// <summary>
        /// 统一将 Excel 区域 Value2 一次性读取为 1-based 二维数组，彻底兼容单格与多格选区
        /// </summary>
        private static object[,] ReadRangeMatrix(object rangeObj, int rowCount, int colCount)
        {
            // 规则 7: 转为 dynamic 执行单次 COM 读取区域原始值（避免外层方法调用走 DLR）
            dynamic range = rangeObj;
            object? raw = range.Value2;
            // 多格区域 Excel COM 原生返回 1-based object[,]，直接复用避免多余拷贝
            if (raw is object[,] matrix && (rowCount > 1 || colCount > 1))
            {
                return matrix;
            }

            // 单格场景构造严格 1-based 的 [1..1, 1..1] 数组，与多格下标保持完全一致
            var single = (object[,])Array.CreateInstance(typeof(object), new[] { 1, 1 }, new[] { 1, 1 });
            single[1, 1] = raw!;
            return single;
        }

        /// <summary>
        /// 统一读取当前 Excel 选区内的有效待查价元器件条目（不支持非连续多区域）
        /// </summary>
        private static List<OnlinePriceItemDto> ReadSelectionItemsInternal(
            object selectionObj,
            bool trimParentheses,
            out int startRow,
            out int endRow)
        {
            // 转为 dynamic 并在内部访问 COM 属性，防止静态调用退化为 DLR 调度
            dynamic selection = selectionObj;
            // 初始化输出参数与结果集合
            var items = new List<OnlinePriceItemDto>();
            startRow = 0;
            endRow = 0;

            // 前置规则校验：禁止非连续多选区，防止 Value2 仅返回首区域导致行号错位
            int areaCount = 1;
            try { areaCount = (int)selection.Areas.Count; } catch { }
            if (areaCount > 1)
            {
                throw new InvalidOperationException("在线查价不支持按住 Ctrl 选择多个不连续区域，请仅框选单个连续区域。");
            }

            // 提取选区几何范围
            int rowCount = (int)selection.Rows.Count;
            int colCount = (int)selection.Columns.Count;
            startRow = (int)selection.Row;
            int startCol = (int)selection.Column;
            endRow = startRow + rowCount - 1;

            // 规则 7: 一次性批量读取选区至 1-based 内存二维数组
            object[,] rawValues = ReadRangeMatrix(selection, rowCount, colCount);

            // 确定型号所在相对列：默认第 1 列；若跨多列且覆盖 C 列 (Column 3)，优先取 C 列
            int targetRelativeCol = 1;
            if (colCount > 1)
            {
                int cColRel = 3 - startCol + 1;
                if (cColRel >= 1 && cColRel <= colCount)
                {
                    targetRelativeCol = cColRel;
                }
            }

            // 遍历内存二维数组提取有效元器件行
            for (int r = 1; r <= rowCount; r++)
            {
                // 计算物理行号并读取单元格文本
                int physicalRow = startRow + r - 1;
                string cellText = rawValues[r, targetRelativeCol]?.ToString() ?? string.Empty;

                // 过滤空行与表头/小计/合计等保留行
                if (string.IsNullOrWhiteSpace(cellText) || IsIgnoredRow(cellText)) continue;

                // 清洗并提取有效型号（长度至少 2 个字符）
                string searchModel = CleanSearchModel(cellText, trimParentheses);
                if (searchModel.Length < 2) continue;

                // 组装待查价传输项
                items.Add(new OnlinePriceItemDto
                {
                    Row = physicalRow,
                    RawText = cellText,
                    SearchModel = searchModel,
                    Status = "Pending"
                });
            }

            return items;
        }

        /// <summary>
        /// 快速探测当前 Excel 选区概况并返回预览数据
        /// </summary>
        /// <param name="trimParentheses">是否剥离括号</param>
        /// <returns>选区探测结果包</returns>
        public static SelectionDetectDto DetectSelectionForPriceSearch(bool trimParentheses = true)
        {
            // 初始化返回对象
            var result = new SelectionDetectDto();
            try
            {
                // 获取 Excel 顶级应用程序接口与当前活动对象
                dynamic? app = ExcelDnaUtil.Application;
                if (app == null) return result;
                dynamic? activeSheet = app.ActiveSheet;
                dynamic? selection = app.Selection;
                if (activeSheet == null || selection == null) return result;

                // 记录工作表名称
                result.SheetName = activeSheet.Name?.ToString() ?? string.Empty;

                // 复用统一选区解析逻辑提取有效条目（显式传 object 避免 DLR 动态调度）
                var items = ReadSelectionItemsInternal((object)selection, trimParentheses, out int startRow, out int endRow);
                result.StartRow = startRow;
                result.EndRow = endRow;
                result.ValidRowCount = items.Count;
                result.HasSelection = items.Count > 0;
                // 仅取前 5 条作为前端预览展示
                result.PreviewModels = items.Take(5).Select(i => $"行 {i.Row}: {i.SearchModel}").ToList();
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"DetectCurrentSelection 选区探测异常: {ex.Message}");
            }

            return result;
        }

        /// <summary>
        /// 从当前 Excel 选区中一次性提取待查价的元器件条目列表 (遵循规则 7)
        /// </summary>
        /// <param name="trimParentheses">是否剥离括号参数</param>
        /// <returns>待查价项集合</returns>
        public static List<OnlinePriceItemDto> GetSelectedItemsForSearch(bool trimParentheses = true)
        {
            try
            {
                // 获取 Excel 宿主句柄与当前活动选区
                dynamic? app = ExcelDnaUtil.Application;
                dynamic? selection = app?.Selection;
                if (selection == null) return new List<OnlinePriceItemDto>();

                // 复用统一选区解析逻辑提取条目列表（显式传 object 避免 DLR 动态调度）
                return ReadSelectionItemsInternal((object)selection, trimParentheses, out _, out _);
            }
            catch (Exception ex)
            {
                // 记录异常日志并返回空集合
                LogHelper.WriteLog($"GetSelectedItemsForSearch 提取选区条目异常: {ex.Message}");
                return new List<OnlinePriceItemDto>();
            }
        }

        /// <summary>
        /// 规范化用户选择或手填的 Excel 列字母标识符 (如 "C", "C 列", "d" 统一转为大写 "C", "D")
        /// </summary>
        private static string NormalizeColLetter(string? rawCol)
        {
            // 空值保护处理
            if (string.IsNullOrWhiteSpace(rawCol)) return string.Empty;
            // 转换为全大写并裁剪空格
            string trimmed = rawCol.Trim().ToUpper();
            // 若为显式不回填标记则统一返回 NONE
            if (trimmed == "NONE" || trimmed.Contains("不回填")) return "NONE";
            // 正则匹配提取纯英文字母序列 (支持单字母 C 或双字母 AA 等)
            var match = Regex.Match(trimmed, @"[A-Z]+");
            return match.Success ? match.Value : string.Empty;
        }

        /// <summary>
        /// 统一对单列执行“读旧值快照 -> 按行构造新值 -> 记撤销切片 -> 整块写入 Excel”
        /// </summary>
        private static void ApplyColumnWriteBack(
            object activeSheetObj,
            string colLetter,
            int minRow,
            int maxRow,
            Dictionary<int, OnlinePriceItemDto> rowItemMap,
            Func<OnlinePriceItemDto, object?> valueSelector,
            List<RangeDeltaSlice> undoSlices)
        {
            // 转为 dynamic 访问工作表区域，保持外层强类型编译与 lambda 推导
            dynamic activeSheet = activeSheetObj;
            // 计算跨度行数并锁定目标区域 A1 表达式
            int totalSpanRows = maxRow - minRow + 1;
            string rangeAddr = $"{colLetter}{minRow}:{colLetter}{maxRow}";
            dynamic targetRange = activeSheet.Range[rangeAddr];

            // 规则 7: 一次性读取旧值快照为严格 1-based 二维数组
            object[,] oldMatrix = ReadRangeMatrix((object)targetRange, totalSpanRows, 1);
            // 构造同样尺寸的 0-based 新值二维数组供批量写回
            object[,] newMatrix = new object[totalSpanRows, 1];

            // 逐行合并新值与未命中行的原始旧值
            for (int r = 1; r <= totalSpanRows; r++)
            {
                int currentRow = minRow + r - 1;
                object? newVal = rowItemMap.TryGetValue(currentRow, out var matchDto)
                    ? valueSelector(matchDto)
                    : null;
                // 若选择器返回有效值则写入新值，否则原样保留旧值
                newMatrix[r - 1, 0] = newVal ?? oldMatrix[r, 1];
            }

            // 记录撤销快照切片
            undoSlices.Add(new RangeDeltaSlice
            {
                SheetName = activeSheet.Name,
                RangeAddress = rangeAddr,
                OldValues = oldMatrix,
                NewValues = newMatrix
            });

            // 规则 7: 单次 COM 调用将整列新矩阵批量写回 Excel
            targetRange.Value2 = newMatrix;
        }

        /// <summary>
        /// 解析单条查价结果的最终回写品牌名称（优先返回厂商 -> 界面指定品牌 -> 型号前缀推导）
        /// </summary>
        private static string ResolveBrandForWriteBack(OnlinePriceItemDto matchDto, OnlinePriceConfig config)
        {
            // 优先回写返回的实际品牌名称 (排除“全部”占位符)
            string brandVal = !string.IsNullOrWhiteSpace(matchDto.Vendor) && matchDto.Vendor != "全部"
                ? matchDto.Vendor
                : string.Empty;
            // 若厂商字段为空，次之取用户界面指定的明确品牌
            if (string.IsNullOrWhiteSpace(brandVal) && config.Brand != "全部")
            {
                brandVal = config.Brand;
            }
            // 若依然为空，从匹配官方型号或检索型号特征前缀智能推导实际品牌
            if (string.IsNullOrWhiteSpace(brandVal))
            {
                string modelForDeduce = !string.IsNullOrWhiteSpace(matchDto.MatchedModel)
                    ? matchDto.MatchedModel
                    : matchDto.SearchModel;
                brandVal = OnlinePriceSearchClient.DeduceBrandFromModel(modelForDeduce);
            }

            return brandVal;
        }

        /// <summary>
        /// 将在线查价结果批量静默写回 Excel (严格遵循规则 7，支持用户自选/自填列与撤销栈)
        /// </summary>
        /// <param name="items">已完成查价的结果列表</param>
        /// <param name="config">查价与回填列配置</param>
        /// <returns>回写执行状态元组 (成功状态, 更新行数, 提示消息)</returns>
        public static (bool success, int updatedCount, string message) BatchWriteBackPrices(
            List<OnlinePriceItemDto> items,
            OnlinePriceConfig config)
        {
            // 过滤出查价成功且有有效单价的数据项
            var successItems = items?
                .Where(i => i.Status == "Success" && i.Price > 0)
                .OrderBy(i => i.Row)
                .ToList();

            // 若无有效数据则直接返回提示
            if (successItems == null || successItems.Count == 0)
            {
                return (false, 0, "没有成功查得价格的有效元器件项");
            }

            // 获取 Excel 宿主对象与当前活动工作表
            dynamic? app = ExcelDnaUtil.Application;
            if (app == null) return (false, 0, "无法获取 Excel 应用程序实例");
            dynamic? activeSheet = app.ActiveSheet;
            if (activeSheet == null) return (false, 0, "当前无有效活动工作表");

            // 挂起屏幕重绘、事件通知与自动公式重算，防止卡顿与级联重算风暴
            using (new ExcelAppScope(app, suspendScreenUpdating: true, suspendEvents: true, suspendCalculation: true))
            {
                try
                {
                    // 解析各列目标列字母（价格默认回填 M 列）
                    string priceColLetter = NormalizeColLetter(config.PriceTargetCol);
                    if (string.IsNullOrWhiteSpace(priceColLetter) || priceColLetter == "NONE") priceColLetter = "M";

                    // 解析型号、品牌、订货号列启用状态
                    string modelColLetter = NormalizeColLetter(config.ModelTargetCol);
                    bool needWriteModel = !config.OnlyUpdatePrice && !string.IsNullOrWhiteSpace(modelColLetter) && modelColLetter != "NONE";

                    string brandColLetter = NormalizeColLetter(config.BrandTargetCol);
                    bool needWriteBrand = !string.IsNullOrWhiteSpace(brandColLetter) && brandColLetter != "NONE";

                    string orderNoColLetter = NormalizeColLetter(config.OrderNoTargetCol);
                    bool needWriteOrderNo = !string.IsNullOrWhiteSpace(orderNoColLetter) && orderNoColLetter != "NONE";

                    // 计算受影响的行范围并构建行号映射字典
                    int minRow = successItems.Min(i => i.Row);
                    int maxRow = successItems.Max(i => i.Row);
                    var rowItemMap = successItems.ToDictionary(i => i.Row, i => i);
                    var undoSlices = new List<RangeDeltaSlice>();

                    // 1. 批量回写价格列（保留 2 位小数）
                    object sheetObj = (object)activeSheet;
                    ApplyColumnWriteBack(sheetObj, priceColLetter, minRow, maxRow, rowItemMap,
                        dto => Math.Round(dto.Price, 2), undoSlices);

                    // 2. 按需批量回写标准型号列
                    if (needWriteModel)
                    {
                        ApplyColumnWriteBack(sheetObj, modelColLetter, minRow, maxRow, rowItemMap,
                            dto => !string.IsNullOrWhiteSpace(dto.MatchedModel) ? dto.MatchedModel : null, undoSlices);
                    }

                    // 3. 按需批量回写品牌厂商列
                    if (needWriteBrand)
                    {
                        ApplyColumnWriteBack(sheetObj, brandColLetter, minRow, maxRow, rowItemMap,
                            dto =>
                            {
                                string b = ResolveBrandForWriteBack(dto, config);
                                return !string.IsNullOrWhiteSpace(b) ? b : null;
                            }, undoSlices);
                    }

                    // 4. 按需批量回写订货号列
                    if (needWriteOrderNo)
                    {
                        ApplyColumnWriteBack(sheetObj, orderNoColLetter, minRow, maxRow, rowItemMap,
                            dto =>
                            {
                                string o = dto.OrderNo?.Trim() ?? string.Empty;
                                return !string.IsNullOrWhiteSpace(o) ? o : null;
                            }, undoSlices);
                    }

                    // 5. 注册撤销栈命令，支持一键撤销本次批量回写
                    if (undoSlices.Count > 0)
                    {
                        var cmd = new RangeDeltaCommand($"在线查价批量回写 ({successItems.Count} 项)", undoSlices);
                        UndoRedoManager.Instance.PushCommand(cmd);
                    }

                    // 返回成功统计
                    return (true, successItems.Count, $"成功更新 {successItems.Count} 个元器件数据");
                }
                catch (Exception ex)
                {
                    // 记录错误日志并返回失败信息
                    LogHelper.WriteLog($"BatchWriteBackPrices 回写异常: {ex.Message}");
                    return (false, 0, $"回写 Excel 异常: {ex.Message}");
                }
            }
        }

        /// <summary>
        /// 弹出基于 WebView2 + Vue 3 的在线查价与静默回写窗口 (非模态置顶)
        /// </summary>
        public static void ShowOnlinePriceSearchDialog()
        {
            // 统一服务入口权限拦截，防止通过 Ribbon、右键菜单或历史路由绕过
            if (!Auth.PluginAuthService.Instance.IsCloudAdmin)
            {
                // 弹窗明确提示仅管理员可使用在线查价
                System.Windows.Forms.MessageBox.Show(
                    "当前账号无在线查价功能权限，仅管理员可使用！",
                    "权限提示",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Warning);
                return;
            }
            try
            {
                // 实例化在线查价窗体，绑定当前活动 Excel 窗口为 Owner 非模态显示（失焦时不遮挡其他应用）
                var form = new Forms.OnlinePriceSearchForm();
                // 获取当前活动 Excel 主窗口句柄
                IntPtr excelHwnd = ExcelDnaSafeAccessor.GetWindowHandle();
                if (excelHwnd != IntPtr.Zero)
                {
                    // 依托 Excel Owner 显示，保证前台浮于 Excel 之上且失焦随 Excel 退后
                    form.Show(new ExcelWin32Window(excelHwnd));
                }
                else
                {
                    // 无有效主句柄时直接非模态显示
                    form.Show();
                }
            }
            catch (Exception ex)
            {
                // 记录错误日志
                LogHelper.WriteLog($"ShowOnlinePriceSearchDialog 弹窗异常: {ex.Message}");
            }
        }
    }
}
