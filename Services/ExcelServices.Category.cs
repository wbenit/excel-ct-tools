using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelDna.Integration;
using ExcelAddInDemo.Models;
using ExcelAddInDemo.Controllers;
using static ExcelAddInDemo.Tool;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 业务服务分部类：新建分类工作表、分类表通用初始化与定义名称绑定
    /// </summary>
    public static partial class ExcelServices
    {
        // 缓存单例模态/非模态窗体引用，避免多开
        private static Forms.CategoryForm? _categoryFormInstance;

        // 缓存批量删除分类窗体单例引用，避免重复打开
        private static Forms.DeleteCategoryForm? _deleteCategoryFormInstance;

        // 缓存合并分类窗体单例引用，避免重复打开
        private static Forms.MergeCategoryForm? _mergeCategoryFormInstance;

        // 剪贴板中暂存的被复制源分类工作表名称
        private static string _copiedCategorySheetName = string.Empty;

        /// <summary>
        /// 供 Ribbon 菜单调用的分类弹窗入口：支持新建、编辑与插入复制分类模式 (非模态，可交互编辑 Excel)
        /// </summary>
        /// <param name="mode">弹窗操作模式: create(新建) / edit(编辑) / insertCopied(插入复制)</param>
        public static void ShowCategoryDialog(string mode = "create")
        {
            try
            {
                // 获取当前正在运行的 Excel Application 对象 (安全调用)
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                // 校验工作簿是否打开
                if (app == null || app.ActiveWorkbook == null)
                {
                    // 若无工作簿打开则提示用户
                    System.Windows.Forms.MessageBox.Show(
                        "请先打开或新建一个报价项目工作簿！",
                        "系统提示",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Information);
                    return;
                }

                // 如果是插入复制模式，必须校验是否存在已复制的源表
                if (mode == "insertCopied")
                {
                    // 校验是否已执行过复制
                    if (string.IsNullOrWhiteSpace(_copiedCategorySheetName))
                    {
                        System.Windows.Forms.MessageBox.Show(
                            "请先在需要复制的分类工作表中点击【复制分类】！",
                            "系统提示",
                            System.Windows.Forms.MessageBoxButtons.OK,
                            System.Windows.Forms.MessageBoxIcon.Information);
                        return;
                    }
                }

                // 以统一非模态方式展示分类窗口，传递当前指定的业务模式
                ShowModelessForm(ref _categoryFormInstance, () => new Forms.CategoryForm(mode));
            }
            catch (Exception ex)
            {
                // 全局捕获异常并记录日志
                LogHelper.WriteLog($"弹出分类窗口异常: {ex.Message}");
                // 弹出异常提示对话框
                System.Windows.Forms.MessageBox.Show(
                    $"弹出分类窗口失败: {ex.Message}",
                    "系统提示",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 供 Ribbon 菜单直接调用的“编辑分类”入口
        /// </summary>
        public static void ShowEditCategoryDialog()
        {
            // 调度通用弹窗并指定为 edit 模式
            ShowCategoryDialog("edit");
        }

        /// <summary>
        /// 供 Ribbon 菜单直接调用的“插入复制的分类”入口
        /// </summary>
        public static void ShowInsertCopiedCategoryDialog()
        {
            // 调度通用弹窗并指定为 insertCopied 模式
            ShowCategoryDialog("insertCopied");
        }

        /// <summary>
        /// 供 Ribbon 菜单直接调用的“复制分类”功能
        /// </summary>
        public static void CopyCurrentCategory()
        {
            try
            {
                // 获取当前正在运行的 Excel Application 对象 (安全调用)
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                // 校验工作簿与活动工作表
                if (app == null || app.ActiveWorkbook == null || app.ActiveSheet == null)
                {
                    System.Windows.Forms.MessageBox.Show("请先打开一个项目工作簿！", "系统提示");
                    return;
                }

                // 读取当前活动工作表名称
                string sheetName = Convert.ToString(app.ActiveSheet.Name)?.Trim() ?? string.Empty;

                // 排除系统辅助工作表 (如项目信息) --硬编码--
                if (string.Equals(sheetName, "项目信息", StringComparison.OrdinalIgnoreCase))
                {
                    System.Windows.Forms.MessageBox.Show("【项目信息】是系统主表中枢，不能作为分类复制！", "系统提示");
                    return;
                }

                // 暂存被复制的分类名称
                _copiedCategorySheetName = sheetName;

                // 无焦点悬浮 Toast 与状态栏反馈（不阻断连续操作）
                ToastHelper.ShowSuccess($"已复制分类【{sheetName}】，可点击【插入复制的分类】添加到项目中", app);
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"复制分类异常: {ex.Message}");
                System.Windows.Forms.MessageBox.Show($"复制分类失败: {ex.Message}", "系统提示");
            }
        }

        /// <summary>
        /// 供 Ribbon 菜单直接调用的“删除分类”功能 (含安全校验与项目信息联动)
        /// </summary>
        public static void DeleteCurrentCategory()
        {
            try
            {
                // 获取当前正在运行的 Excel Application 对象 (安全调用)
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                // 校验工作簿与活动工作表
                if (app == null || app.ActiveWorkbook == null || app.ActiveSheet == null)
                {
                    System.Windows.Forms.MessageBox.Show("请先打开一个项目工作簿！", "系统提示");
                    return;
                }

                dynamic activeWb = app.ActiveWorkbook;
                dynamic activeSheet = app.ActiveSheet;
                string sheetName = Convert.ToString(activeSheet.Name)?.Trim() ?? string.Empty;

                // 若当前聚焦在【项目信息】表，智能调起“一次性删除一个或多个分类”管理窗口
                if (string.Equals(sheetName, "项目信息", StringComparison.OrdinalIgnoreCase))
                {
                    // 弹出基于 WebView2 + Vue 3 + Element Plus 的批量删除分类窗口
                    ShowDeleteCategoryDialog();
                    return;
                }

                // 统一调用汇总展示分类方法统计当前工作簿有效分类表总数量
                int catCount = GetCategorySheetsWithCabinetCount().Count;

                // 保证项目中至少保留一个分类工作表
                if (catCount <= 1)
                {
                    System.Windows.Forms.MessageBox.Show("项目中至少必须保留一个分类工作表，无法继续删除！", "系统提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                // 弹出二次确认防呆对话框
                var confirm = System.Windows.Forms.MessageBox.Show(
                    $"确定要彻底删除分类【{sheetName}】及其包含的所有箱柜与明细数据吗？\n此操作将同步移除【项目信息】中的对应汇总，且不可撤销！",
                    "确认删除分类",
                    System.Windows.Forms.MessageBoxButtons.YesNo,
                    System.Windows.Forms.MessageBoxIcon.Question);

                if (confirm != System.Windows.Forms.DialogResult.Yes)
                {
                    return;
                }

                // 执行删除分类核心业务
                var result = DeleteCategory(sheetName, app);
                if (result.Success)
                {
                    ToastHelper.ShowSuccess(result.Message, app);
                }
                else
                {
                    System.Windows.Forms.MessageBox.Show(result.Message, "删除失败", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"删除分类外层调度异常: {ex.Message}");
                System.Windows.Forms.MessageBox.Show($"删除分类异常: {ex.Message}", "系统提示");
            }
        }

        /// <summary>
        /// 供 Ribbon 菜单直接调用的“删除无数量的箱柜”入口
        /// 严格遵循规则 6 (4个定义名称拓扑)、规则 7 (数组一次性读入内存)、规则 8 (操作前预检自愈) 与规则 9 (不符合要求直接报错提醒)
        /// </summary>
        public static void DeleteZeroQuantityCabinets()
        {
            try
            {
                // 获取当前正在运行的 Excel 运行上下文 (安全调度)
                var context = Tool.GetActiveExcelContext();
                // 校验宿主上下文有效性
                if (context == null) return;
                // 提取 Excel Application COM 句柄
                dynamic app = context.App;
                // 提取活动工作簿与活动工作表
                dynamic activeWb = context.Wb;
                dynamic activeSheet = context.Sheet;

                // 读取当前活动工作表名称
                string sheetName = Convert.ToString(activeSheet.Name)?.Trim() ?? string.Empty;

                // 规则 9: 不符合要求直接报错提醒，不写防御兼容代码
                if (string.Equals(sheetName, "项目信息", StringComparison.OrdinalIgnoreCase) || Tool.IsReservedOrReportSheet(sheetName))
                {
                    // 弹出明确的不支持提示弹窗 --硬编码: 系统提示文本--
                    System.Windows.Forms.MessageBox.Show(
                        "当前工作表不是分类明细表，无法执行删除无数量箱柜操作！",
                        "系统提示",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                // 严格遵循规则 8：在操作 Excel 表格前，检查当前表格规则 6 的正确性，先纠正自愈后再操作
                Tool.FixAndFillCabinetNamesForSheet(activeSheet, forceRebuild: false);

                // 获取当前工作表经过规则 6 校验的全部有效箱柜映射字典
                List<KeyValuePair<int, CabinetAnchorModel>> validCabinets = Tool.GetSheetValidCabinets(activeSheet, activeWb);
                // 校验工作表中是否存在有效箱柜
                if (validCabinets == null || validCabinets.Count == 0)
                {
                    // 规则 9: 未识别到箱柜直接报错提醒
                    System.Windows.Forms.MessageBox.Show(
                        "当前工作表未识别到任何箱柜，无法执行操作！",
                        "系统提示",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                // 严格遵守规则 7：读写多个区域，采用数组一次性读到内存
                // 计算顶部汇总行的最小与最大物理行号范围
                int minSumRow = int.MaxValue;
                int maxSumRow = int.MinValue;
                // 遍历搜集所有汇总行的行号
                foreach (var cab in validCabinets)
                {
                    // 提取汇总行锚点
                    if (cab.Value.Sum != null)
                    {
                        // 转换物理行号
                        int r = Convert.ToInt32(cab.Value.Sum.Row);
                        // 更新最小行号
                        if (r < minSumRow) minSumRow = r;
                        // 更新最大行号
                        if (r > maxSumRow) maxSumRow = r;
                    }
                }

                // 规则 9: 校验行号边界，异常则直接报错提示
                if (minSumRow > maxSumRow || minSumRow < 1)
                {
                    // 弹出错误提示 --硬编码: 系统提示文本--
                    System.Windows.Forms.MessageBox.Show(
                        "未找到有效的箱柜顶部汇总行，无法执行操作！",
                        "系统提示",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                // 一次性读取顶部汇总行区域 (A列到F列，包含B列柜号、C列名称与F列数量)
                dynamic sumRange = activeSheet.Range[$"A{minSumRow}:F{maxSumRow}"];
                // 声明承载内存数据的二维数组
                object[,] dataMatrix;
                // 校验并接收 COM 区域的二维数组
                if (sumRange.Value2 is object[,] arr)
                {
                    // 直接赋给内存矩阵
                    dataMatrix = arr;
                }
                else
                {
                    // 单单元格场景保底构建 1 行 6 列数组
                    dataMatrix = new object[2, 7];
                    // 提取第 6 列数量
                    dataMatrix[1, 6] = sumRange.Value2;
                }

                // 初始化待删除箱柜序号与展示文本集合
                var zeroQtyKs = new List<int>();
                var zeroQtyNames = new List<string>();

                // 遍历所有箱柜判定其数量
                foreach (var cab in validCabinets)
                {
                    // 获取当前箱柜序号 K
                    int k = cab.Key;
                    // 获取箱柜锚点数据
                    var anchor = cab.Value;
                    // 若无汇总锚点则跳过
                    if (anchor.Sum == null) continue;

                    // 计算在内存矩阵中的相对行号 (1-based)
                    int sumRow = Convert.ToInt32(anchor.Sum.Row);
                    int matrixRow = sumRow - minSumRow + 1;

                    // 内存读取 A 列序号(第1列) 与 B 列箱柜名称(第2列)
                    string cabNo = Convert.ToString(dataMatrix[matrixRow, 1])?.Trim() ?? string.Empty;
                    string cabName = Convert.ToString(dataMatrix[matrixRow, 2])?.Trim() ?? string.Empty;
                    // 内存读取 F 列数量对象
                    object? qtyObj = dataMatrix[matrixRow, 6];

                    // 判定是否为无数量箱柜：①未填/空白、②数值等于0、③小于0
                    bool isZeroQty = false;
                    // 检查单元格对象是否为空
                    if (qtyObj == null)
                    {
                        // 单元格空即无数量
                        isZeroQty = true;
                    }
                    else
                    {
                        // 转换为字符串进行文本与数值双重比对
                        string qtyStr = Convert.ToString(qtyObj)?.Trim() ?? string.Empty;
                        // 空字符串视为无数量
                        if (string.IsNullOrEmpty(qtyStr))
                        {
                            isZeroQty = true;
                        }
                        // 尝试数值解析
                        else if (double.TryParse(qtyStr, out double dQty))
                        {
                            // 小于或等于 0 均视为无数量
                            if (dQty <= 0.000001)
                            {
                                isZeroQty = true;
                            }
                        }
                        else
                        {
                            // 非法字符无法转为数值，按无数量处理
                            isZeroQty = true;
                        }
                    }

                    // 若判定为无数量箱柜，加入待删除队列
                    if (isZeroQty)
                    {
                        // 记录箱柜序号
                        zeroQtyKs.Add(k);
                        // 拼接规范的显示名称 (例如: 序号 1: BXF1 或 序号 1)
                        string displayName;
                        if (!string.IsNullOrWhiteSpace(cabNo) && !string.IsNullOrWhiteSpace(cabName))
                        {
                            displayName = $"序号 {cabNo}: {cabName}";
                        }
                        else if (!string.IsNullOrWhiteSpace(cabName))
                        {
                            displayName = cabName;
                        }
                        else if (!string.IsNullOrWhiteSpace(cabNo))
                        {
                            displayName = $"序号 {cabNo}";
                        }
                        else
                        {
                            displayName = $"箱柜{k}";
                        }
                        // 添加至清单列表
                        zeroQtyNames.Add($"• 【{displayName}】(定义序号: {k})");
                    }
                }

                // 校验扫描结果：若没有无数量箱柜则提示并安全返回
                if (zeroQtyKs.Count == 0)
                {
                    // 提示用户无需删除 --硬编码: 系统提示文本--
                    System.Windows.Forms.MessageBox.Show(
                        $"当前分类表【{sheetName}】中所有箱柜数量均大于 0，未发现无数量的箱柜。",
                        "系统提示",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Information);
                    return;
                }

                // 构建带箱柜清单的提示文本 (超过15台进行折叠)
                string listText = zeroQtyNames.Count <= 15
                    ? string.Join("\n", zeroQtyNames)
                    : string.Join("\n", zeroQtyNames.Take(15)) + $"\n...等共 {zeroQtyNames.Count} 台箱柜";

                // 组装二次确认消息文本
                string confirmMsg;
                // 区分全选所有箱柜与部分删除场景
                if (zeroQtyKs.Count >= validCabinets.Count)
                {
                    // 全选场景：提醒首台重置保护
                    confirmMsg = $"在当前分类表【{sheetName}】中，检测到全部 {zeroQtyKs.Count} 台箱柜的数量均为 0 或未填写：\n\n" +
                                 $"{listText}\n\n" +
                                 "⚠️ 注意：若删除全部箱柜，系统将重置保留首台初始空白箱柜。\n\n" +
                                 "确定要执行删除并重置吗？";
                }
                else
                {
                    // 部分删除场景：提示将被物理删除的箱柜
                    confirmMsg = $"在当前分类表【{sheetName}】中，共检测到 {zeroQtyKs.Count} 台数量为 0 或未填写的箱柜：\n\n" +
                                 $"{listText}\n\n" +
                                 "此操作将删除上述箱柜的顶部汇总行及对应的底表明细块，且不可恢复。\n\n" +
                                 "确定要执行删除吗？";
                }

                // 弹出模态二次确认对话框
                var dialogRes = System.Windows.Forms.MessageBox.Show(
                    confirmMsg,
                    "确认删除无数量箱柜",
                    System.Windows.Forms.MessageBoxButtons.YesNo,
                    System.Windows.Forms.MessageBoxIcon.Question);

                // 若用户点击【否】或取消，直接终止退出
                if (dialogRes != System.Windows.Forms.DialogResult.Yes) return;

                // 调用公共删除引擎 DeleteCabinets 执行物理删除与定义名称注销
                bool success = DeleteCabinets(app, activeSheet, zeroQtyKs);
                // 校验删除执行结果
                if (success)
                {
                    // 无焦点悬浮 Toast 与状态栏反馈 --硬编码: 成功提示文本--
                    ToastHelper.ShowSuccess($"已成功删除分类表【{sheetName}】中 {zeroQtyKs.Count} 台无数量箱柜", app);
                }
            }
            catch (Exception ex)
            {
                // 记录错误日志
                LogHelper.WriteLog($"DeleteZeroQuantityCabinets 异常: {ex.Message}");
                // 弹出异常错误弹窗 --硬编码: 异常提示文本--
                System.Windows.Forms.MessageBox.Show(
                    $"删除无数量箱柜失败: {ex.Message}",
                    "系统提示",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 扫描当前激活工作簿，探测已有分类列表并自动建议下一个可用分类名称
        /// </summary>
        /// <param name="mode">当前操作模式: create / edit / insertCopied</param>
        /// <returns>分类建议与已有列表对象</returns>
        public static CategorySuggestInfo GetSuggestedCategoryInfo(string mode = "create")
        {
            var info = new CategorySuggestInfo
            {
                Mode = mode,
                CopiedCategoryName = _copiedCategorySheetName
            };

            try
            {
                // 获取 Excel 应用实例 (安全调用)
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return info;

                // 获取当前活动工作簿
                dynamic activeWb = app.ActiveWorkbook;
                if (activeWb == null) return info;

                // 尝试执行一次工作簿分类汇总超链接自愈规范化，确保历史错乱的超链接自动对齐 ExWinner 原生样式
                NormalizeCategorySummaryLinks(activeWb);

                // 获取当前活动工作表名称，过滤系统保留表及隐藏模板表
                string activeSheetName = Convert.ToString(app.ActiveSheet?.Name)?.Trim() ?? string.Empty;
                if (!string.IsNullOrWhiteSpace(activeSheetName) && !Tool.IsReservedOrReportSheet(activeSheetName))
                {
                    // 若当前处于有效分类表，则记录为当前激活分类
                    info.ActiveCategoryName = activeSheetName;
                }

                int maxCatIndex = 0;
                var existingNames = new List<string>();

                // 统一调用汇总展示分类明细方法提取全部已有分类表名称
                var summaryCategories = GetCategorySheetsWithCabinetCount();
                foreach (var cat in summaryCategories)
                {
                    string sName = cat.SheetName?.Trim() ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(sName)) continue;

                    // 记录已有分类表名
                    existingNames.Add(sName);

                    // 匹配 "分类N" 形式的序号
                    if (sName.StartsWith("分类", StringComparison.OrdinalIgnoreCase))
                    {
                        string suffix = sName.Substring("分类".Length);
                        if (int.TryParse(suffix, out int idx) && idx > maxCatIndex)
                        {
                            maxCatIndex = idx;
                        }
                    }
                }

                // 设置已有分类表列表
                info.ExistingCategories = existingNames;

                // 根据不同的模式设定初始推荐名称
                if (mode == "edit" && !string.IsNullOrWhiteSpace(info.ActiveCategoryName))
                {
                    // 编辑模式默认使用当前表名
                    info.SuggestedName = info.ActiveCategoryName;
                }
                else if (mode == "insertCopied" && !string.IsNullOrWhiteSpace(_copiedCategorySheetName))
                {
                    // 插入复制模式推荐 "原名称_副本" 或下一个序号
                    string candidate = $"{_copiedCategorySheetName}_副本";
                    if (existingNames.Contains(candidate, StringComparer.OrdinalIgnoreCase))
                    {
                        candidate = $"分类{maxCatIndex + 1}";
                    }
                    info.SuggestedName = candidate;
                }
                else
                {
                    // 默认新建模式：推荐下一个分类名称 (如已有 分类1，则推荐 分类2)
                    info.SuggestedName = $"分类{maxCatIndex + 1}";
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"探测分类建议名称异常: {ex.Message}");
            }

            return info;
        }

        /// <summary>
        /// 核心方法：执行新建分类工作表（克隆模板 -> 清洗公式 -> 调用通用分类初始化 -> 联动项目信息表）
        /// </summary>
        /// <param name="request">新建分类参数请求</param>
        /// <param name="explicitApp">可选显式传入的 Excel COM Application 实例</param>
        /// <returns>操作结果对象</returns>
        public static CategoryOperationResult CreateNewCategory(CreateCategoryRequest request, dynamic? explicitApp = null)
        {
            // 校验请求对象
            if (request == null || string.IsNullOrWhiteSpace(request.CategoryName))
            {
                return new CategoryOperationResult { Success = false, Message = "分类名称不能为空" };
            }

            string newCategoryName = request.CategoryName.Trim();

            try
            {
                // 获取 Excel COM Application 接口 (优先支持外部传入，回退 ExcelDnaSafeAccessor)
                dynamic? app = explicitApp ?? ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return new CategoryOperationResult { Success = false, Message = "无法连接 Excel 实例" };

                // 获取活动工作簿
                dynamic activeWb = app.ActiveWorkbook;
                if (activeWb == null) return new CategoryOperationResult { Success = false, Message = "当前无活动工作簿" };

                // 检查是否已存在同名工作表
                foreach (dynamic ws in activeWb.Worksheets)
                {
                    if (string.Equals(Convert.ToString(ws.Name)?.Trim(), newCategoryName, StringComparison.OrdinalIgnoreCase))
                    {
                        return new CategoryOperationResult
                        {
                            Success = false,
                            Message = $"工作簿中已存在名为【{newCategoryName}】的工作表，请更换名称！"
                        };
                    }
                }

                // 保存调用前的 Excel 环境状态，防止在批量导出等外部上下文中提前泄露恢复全局事件
                bool prevScreenUpdating = true;
                bool prevDisplayAlerts = true;
                bool prevEnableEvents = true;
                // 安全提取原始环境状态
                try { prevScreenUpdating = app.ScreenUpdating; } catch { }
                try { prevDisplayAlerts = app.DisplayAlerts; } catch { }
                try { prevEnableEvents = app.EnableEvents; } catch { }

                // 临时关闭屏幕刷新与提示警告以提高初始化速度
                try { app.ScreenUpdating = false; } catch { }
                try { app.DisplayAlerts = false; } catch { }
                try { app.EnableEvents = false; } catch { }

                try
                {
                    // 1. 优先从工作簿常驻隐藏模板表克隆纯净模板工作表（完整保留汇总表头、合计行、大写、说明及明细模板）
                    dynamic? templateSheet = EnsureHiddenCabinetTemplateSheet(app, activeWb);
                    if (templateSheet == null)
                    {
                        return new CategoryOperationResult { Success = false, Message = "无法加载工作簿隐藏模板工作表" };
                    }

                    // 临时将隐藏模板设为可见后复制，避免 Excel 拷贝 VeryHidden 工作表导致新表不可见
                    dynamic? newSheet = null;
                    int origVis = 2;
                    try { origVis = Convert.ToInt32(templateSheet.Visible); } catch { }
                    try
                    {
                        // 当前 ScreenUpdating=false，临时显式可见无视觉闪烁
                        templateSheet.Visible = -1;
                        templateSheet.Copy(After: activeWb.Sheets[activeWb.Sheets.Count]);
                        newSheet = activeWb.Sheets[activeWb.Sheets.Count];
                    }
                    finally
                    {
                        // 复制完成后立即还原隐藏模板工作表原有隐藏级别
                        try { templateSheet.Visible = origVis; } catch { }
                    }

                    if (newSheet == null)
                    {
                        return new CategoryOperationResult { Success = false, Message = "复制创建分类工作表失败" };
                    }

                    // 确保新建分类工作表处于正常可见状态
                    try { newSheet.Visible = -1; } catch { }

                    // 2. 重命名新工作表为用户指定的分类名称
                    newSheet.Name = newCategoryName;

                    // 3. 清洗跨工作簿公式引用 (将 [CabinetTemplate.xlsx] 转换为当前工作簿本地公式，保护 A 列定义名称)
                    Tool.CleanRangeFormulas(newSheet.UsedRange);

                    // 4. 动态计算下一个全局唯一的箱柜序号 K
                    int cabinetK = GetNextCabinetIndex(activeWb, newSheet);

                    // 5. 联动更新【项目信息】工作表中的【分类汇总】区域 (优先注册以获取正确的分类序号物理行号)
                    UpdateProjectInfoCategorySummary(activeWb, newCategoryName);

                    // 6. 调用公共通用分类初始化方法 (新建项目与新建分类 100% 共用此逻辑)
                    string initCabName = string.IsNullOrWhiteSpace(request.InitialCabinetName) ? "箱柜1" : request.InitialCabinetName.Trim();
                    InitializeCategorySheet(activeWb, newSheet, cabinetK, initCabName, request.FormulaGroupId);

                    // 返回操作成功结果
                    return new CategoryOperationResult
                    {
                        Success = true,
                        Message = $"分类【{newCategoryName}】创建成功！",
                        CategoryName = newCategoryName
                    };
                }
                finally
                {
                    // 保护性还原 Excel 屏幕刷新、告警与事件调度（遵循进入前原始状态）
                    try { app.ScreenUpdating = prevScreenUpdating; } catch { }
                    try { app.DisplayAlerts = prevDisplayAlerts; } catch { }
                    try { app.EnableEvents = prevEnableEvents; } catch { }
                }
            }
            catch (Exception ex)
            {
                // 记录全局执行异常
                LogHelper.WriteLog($"新建分类异常: {ex.Message}");
                return new CategoryOperationResult
                {
                    Success = false,
                    Message = $"新建分类失败: {ex.Message}"
                };
            }
        }

        /// <summary>
        /// 公共通用方法：初始化分类工作表结构（计费矩阵写入、元器件动态序号、4个定义名称锚点绑定、公式联动与双向超链接）
        /// 遵循规则 6（行号结构与 4 个定义名称）与规则 7（内存二维数组批量操作）
        /// </summary>
        /// <param name="targetWb">目标工作簿 COM 实例</param>
        /// <param name="catSheet">目标分类工作表 COM 实例</param>
        /// <param name="cabinetIndex">分配的全局箱柜编号 K</param>
        /// <param name="cabinetName">初始箱柜名称 (默认: 箱柜1)</param>
        /// <param name="formulaGroupId">选中的调费公式组 ID (可选，为空时采用默认组)</param>
        public static void InitializeCategorySheet(
            dynamic targetWb,
            dynamic catSheet,
            int cabinetIndex,
            string cabinetName = "箱柜1",
            string formulaGroupId = "")
        {
            if (targetWb == null || catSheet == null) return;

            try
            {
                string sheetName = Convert.ToString(catSheet.Name) ?? "";

                // 1. 动态智能探测当前分类表的基准行号分布 (自动适配模板实际布局，彻底杜绝硬编码行号 +1 偏移)
                var rowIndexes = Tool.FindStandardCategoryRowIndexes((object)catSheet);
                int cabSumRow = rowIndexes.cabSumRow;
                int cabDetRow = rowIndexes.cabDetRow;
                int detectedSubsumRow = rowIndexes.cabSubsumRow;
                int cabTolsumRow = rowIndexes.cabTolsumRow;

                // 读取箱柜定义名称前缀值对象 (零堆分配)
                var (sumPrefix, detPrefix, subsumPrefix, tolsumPrefix) = CabinetPrefixConfig.Current;

                // 2. 加载调费公式组明细项并计算计费矩阵 (规则 6 & 7)
                int subsumRow = detectedSubsumRow; // 动态探测得到的小计行物理行号
                int compStartRow = cabDetRow + 2; // 元器件起始行物理行号
                int compEndRow = cabTolsumRow - 1; // 元器件终止行物理行号

                try
                {
                    // 实例化公式调费控制器
                    var feeController = new Controllers.FormulaAdjustFeeController();
                    FormulaGroupModel? targetGroup = null;

                    // 若传入了指定的公式组 ID 则按 ID 查找
                    if (!string.IsNullOrWhiteSpace(formulaGroupId))
                    {
                        targetGroup = feeController.GetFormulaGroups()?.FirstOrDefault(g => g.Id == formulaGroupId);
                    }
                    // 否则回退至默认公式组
                    targetGroup = targetGroup ?? feeController.GetDefaultGroup();
                    var items = targetGroup?.Details ?? new List<FormulaItemModel>();

                    // 当明细项集合有效非空时，执行向上对齐覆盖
                    if (items.Count > 0)
                    {
                        int N = items.Count;
                        // 向上对齐总计行计算小计行物理行号: 小计行 = 总计行 - N + 1
                        subsumRow = cabTolsumRow - N + 1;
                        // 元器件区域终止物理行号: 元器件终止行 = 小计行 - 1
                        compEndRow = subsumRow - 1;

                        // 方案 3: 提取与保护原总计行 F 列数量 (在覆盖前读取旧单元格，防清空台数)
                        object? preservedTolQty = null;
                        try
                        {
                            if (cabTolsumRow > 0)
                            {
                                dynamic oldTolCell = catSheet.Cells[cabTolsumRow, 6];
                                string oldFormula = Convert.ToString(oldTolCell.Formula) ?? "";
                                object oldVal = oldTolCell.Value2;
                                if (!string.IsNullOrWhiteSpace(oldFormula) && oldFormula.Trim() != "=")
                                    preservedTolQty = oldFormula;
                                else if (oldVal != null && !string.IsNullOrWhiteSpace(oldVal.ToString()) && Convert.ToString(oldVal) != "0")
                                    preservedTolQty = oldVal;
                            }
                            // 若原单元格为空且存在汇总行，自动联动汇总行 =F{cabSumRow}
                            if (preservedTolQty == null && cabSumRow > 0)
                            {
                                preservedTolQty = $"=F{cabSumRow}";
                            }
                        }
                        catch (Exception exReadTol)
                        {
                            LogHelper.WriteLog($"InitializeCategorySheet 读取原总计行数量异常: {exReadTol.Message}");
                        }

                        // 调用公共服务方法构建 N 行 17 列的计费二维矩阵 (覆盖 A 列至 Q 列，透传 cabSumRow 与 preservedTolQty)
                        object[,] feeMatrix = Tool.BuildFeeMatrix(items, cabDetRow, subsumRow, compStartRow, compEndRow, 17, cabSumRow, preservedTolQty);

                        // 将构建完成的计费二维矩阵一次性批量覆盖写入 Excel 计费区域 (规则 7)
                        dynamic feeRange = catSheet.Range[$"A{subsumRow}:Q{cabTolsumRow}"];
                        feeRange.Formula = feeMatrix;

                        // 为元器件区域 (compStartRow 到 compEndRow) 批量写入 A~Q 列自适应公式矩阵 (规则 6 & 规则 7)
                        int compRowCount = compEndRow - compStartRow + 1;
                        if (compRowCount > 0)
                        {
                            // 生成 17 列包含 F/G/H/J/K/L/N/Q 自适应判断公式的二维数据矩阵
                            object[,] compMatrix = Tool.BuildComponentRowsMatrix(compStartRow, compEndRow, cabDetRow, 17);
                            // 一次性批量覆盖写入元器件完整区域 (覆盖 A 列至 Q 列)
                            catSheet.Range[$"A{compStartRow}:Q{compEndRow}"].Formula = compMatrix;
                        }
                    }

                    // 3. 注册绑定 4 个工作表级别定义名称锚点 (规则 6)
                    // 绑定箱柜汇总行工作表级定义名称
                    Tool.SafeSetSheetName(catSheet, sheetName, $"{sumPrefix}{cabinetIndex}", cabSumRow);
                    // 绑定箱柜信息行工作表级定义名称
                    Tool.SafeSetSheetName(catSheet, sheetName, $"{detPrefix}{cabinetIndex}", cabDetRow);
                    // 绑定箱柜小计行工作表级定义名称
                    Tool.SafeSetSheetName(catSheet, sheetName, $"{subsumPrefix}{cabinetIndex}", subsumRow);
                    // 绑定箱柜总计行工作表级定义名称
                    Tool.SafeSetSheetName(catSheet, sheetName, $"{tolsumPrefix}{cabinetIndex}", cabTolsumRow);
                }
                catch (Exception exNames)
                {
                    LogHelper.WriteLog($"绑定分类表定义名称与写入计费矩阵异常: {exNames.Message}");
                }

                // 4. 顶部汇总行 (cabSumRow) 公式与超链接联动
                try
                {
                    // 获取安全的箱柜名称
                    string safeCabName = string.IsNullOrWhiteSpace(cabinetName) ? "箱柜1" : cabinetName.Trim();

                    // A 列超链接跳转至明细信息行定义名称 (Cab_Det_K) 并显示箱柜序号
                    // 屏幕提示明确标注：点击进入本箱柜明细表 --硬编码: 屏幕提示文本--
                    catSheet.Hyperlinks.Add(
                        Anchor: catSheet.Range[$"A{cabSumRow}"],
                        Address: "",
                        SubAddress: $"'{sheetName}'!{detPrefix}{cabinetIndex}",
                        ScreenTip: "点击进入本箱柜明细表",
                        TextToDisplay: Convert.ToString(cabinetIndex)
                    );
                    // 重新写入 A 列序号公式，使其兼具超链接跳转与动态行序号计算能力
                    catSheet.Cells[cabSumRow, 1].Formula = "=ROW()-ROW(A$6)";

                    // 填入箱柜名称
                    catSheet.Cells[cabSumRow, 2].Value = safeCabName;
                    // 写入汇总行单位 (E 列即第 5 列，默认 "台") --硬编码: 箱柜单位--
                    catSheet.Cells[cabSumRow, 5].Value = "台";
                    // 写入汇总行数量 (F 列即第 6 列，默认 1) --硬编码: 第 6 列为 F 列 (数量列)--
                    catSheet.Cells[cabSumRow, 6].Value = 1;
                    // 在 tolsum 总计行 F 列自动绑定联动公式指向顶部汇总行 F 列 (双向自适应联动)
                    catSheet.Cells[cabTolsumRow, 6].Formula = $"=F{cabSumRow}";
                    // G 列单价公式指向明细总计行的单台单价 G 列 (方式 B 稳健绑定，避免数量二次相乘)
                    catSheet.Cells[cabSumRow, 7].Formula = $"=G{cabTolsumRow}";
                    // H 列总价公式 = 数量(F列) * 单价(G列)
                    catSheet.Cells[cabSumRow, 8].Formula = $"=F{cabSumRow}*G{cabSumRow}";
                    // J 列成本总价公式指向明细总计行的成本总价 (K 列)
                    catSheet.Cells[cabSumRow, 10].Formula = $"=K{cabTolsumRow}";
                    // K 列毛利公式 = 总价 - 成本总价
                    catSheet.Cells[cabSumRow, 11].Formula = $"=H{cabSumRow}-J{cabSumRow}";
                    // L 列毛利率公式
                    catSheet.Cells[cabSumRow, 12].Formula = $"=IF(H{cabSumRow}=0,0,K{cabSumRow}/H{cabSumRow})";
                }
                catch { }

                // 5. 底部明细信息行 (cabDetRow) 联动与超链接
                try
                {
                    // 获取安全的箱柜名称
                    string safeCabName = string.IsNullOrWhiteSpace(cabinetName) ? "箱柜1" : cabinetName.Trim();

                    // A 列超链接跳转回顶部汇总行定义名称 (Cab_Sum_K)
                    catSheet.Hyperlinks.Add(
                        Anchor: catSheet.Range[$"A{cabDetRow}"],
                        Address: "",
                        SubAddress: $"'{sheetName}'!{sumPrefix}{cabinetIndex}",
                        TextToDisplay: "柜号:"
                    );

                    // 填入箱柜名称
                    catSheet.Cells[cabDetRow, 2].Value = safeCabName;
                }
                catch { }

                // 6. 激活当前分类工作表为当前主视口
                try
                {
                    // 激活工作表
                    catSheet.Activate();
                    // 默认选中 A1 单元格
                    catSheet.Range["A1"].Select();
                }
                catch { }
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"初始化分类工作表异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 执行编辑分类工作表名称核心业务（修改表名 -> 同步项目信息表超链接与公式）
        /// </summary>
        /// <param name="request">编辑分类请求对象</param>
        /// <param name="explicitApp">可选显式传入的 Excel COM Application 实例</param>
        /// <returns>操作执行结果</returns>
        public static CategoryOperationResult EditCategoryName(EditCategoryRequest request, dynamic? explicitApp = null)
        {
            // 基础入参校验
            if (request == null || string.IsNullOrWhiteSpace(request.OldCategoryName) || string.IsNullOrWhiteSpace(request.NewCategoryName))
            {
                return new CategoryOperationResult { Success = false, Message = "原分类名称与新分类名称均不能为空！" };
            }

            string oldName = request.OldCategoryName.Trim();
            string newName = request.NewCategoryName.Trim();

            // 若新旧名称一致则无需变更
            if (string.Equals(oldName, newName, StringComparison.OrdinalIgnoreCase))
            {
                return new CategoryOperationResult { Success = true, Message = "分类名称未发生改变", CategoryName = newName };
            }

            try
            {
                // 获取 Excel COM Application 接口
                dynamic? app = explicitApp ?? ExcelDnaSafeAccessor.GetApplication();
                if (app == null || app.ActiveWorkbook == null) return new CategoryOperationResult { Success = false, Message = "无法连接 Excel 实例" };

                dynamic activeWb = app.ActiveWorkbook;

                // 检查旧工作表是否存在
                dynamic? targetSheet = null;
                foreach (dynamic ws in activeWb.Worksheets)
                {
                    if (string.Equals(Convert.ToString(ws.Name)?.Trim(), oldName, StringComparison.OrdinalIgnoreCase))
                    {
                        targetSheet = ws;
                        break;
                    }
                }

                if (targetSheet == null)
                {
                    return new CategoryOperationResult { Success = false, Message = $"未找到原分类工作表【{oldName}】！" };
                }

                // 检查新工作表名是否已存在同名冲突
                foreach (dynamic ws in activeWb.Worksheets)
                {
                    if (string.Equals(Convert.ToString(ws.Name)?.Trim(), newName, StringComparison.OrdinalIgnoreCase))
                    {
                        return new CategoryOperationResult { Success = false, Message = $"工作簿中已存在名为【{newName}】的工作表，请更换新名称！" };
                    }
                }

                // 临时关闭屏幕刷新与事件处理
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;

                try
                {
                    // 1. 重命名目标分类工作表 (Excel 会自动级联更新大部分公式中的表名引用)
                    targetSheet.Name = newName;

                    // 2. 同步更新【项目信息】表中的分类汇总行超链接与公式文本
                    RenameProjectInfoCategorySummary(activeWb, oldName, newName);

                    // 3. 重新激活并聚焦
                    targetSheet.Activate();

                    // 若被复制的暂存表恰好为原表，同步更新暂存名称
                    if (string.Equals(_copiedCategorySheetName, oldName, StringComparison.OrdinalIgnoreCase))
                    {
                        _copiedCategorySheetName = newName;
                    }

                    return new CategoryOperationResult
                    {
                        Success = true,
                        Message = $"分类【{oldName}】已成功重命名为【{newName}】！",
                        CategoryName = newName
                    };
                }
                finally
                {
                    // 恢复屏幕刷新与告警
                    app.ScreenUpdating = true;
                    app.DisplayAlerts = true;
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"编辑分类名称异常: {ex.Message}");
                return new CategoryOperationResult { Success = false, Message = $"编辑分类名称失败: {ex.Message}" };
            }
        }

        /// <summary>
        /// 执行删除指定分类工作表核心业务（联动移除项目信息表汇总行，防止公式出现 #REF! 损坏）
        /// </summary>
        /// <param name="targetCategoryName">目标删除的分类工作表名称（为空则取当前活动工作表）</param>
        /// <param name="explicitApp">可选显式传入的 Excel COM Application 实例</param>
        /// <returns>操作执行结果</returns>
        public static CategoryOperationResult DeleteCategory(string? targetCategoryName = null, dynamic? explicitApp = null)
        {
            try
            {
                // 获取 Excel COM Application 实例
                dynamic? app = explicitApp ?? ExcelDnaSafeAccessor.GetApplication();
                if (app == null || app.ActiveWorkbook == null) return new CategoryOperationResult { Success = false, Message = "当前无活动工作簿" };

                dynamic activeWb = app.ActiveWorkbook;

                // 若未指定表名则默认取当前激活表
                string catName = string.IsNullOrWhiteSpace(targetCategoryName)
                    ? (Convert.ToString(app.ActiveSheet?.Name)?.Trim() ?? string.Empty)
                    : targetCategoryName.Trim();

                if (string.IsNullOrWhiteSpace(catName))
                {
                    return new CategoryOperationResult { Success = false, Message = "未指定要删除的目标分类！" };
                }

                // 严禁删除系统主表中枢 --硬编码--
                if (string.Equals(catName, "项目信息", StringComparison.OrdinalIgnoreCase))
                {
                    return new CategoryOperationResult { Success = false, Message = "【项目信息】是系统主表中枢，严禁删除！" };
                }

                // 查找目标工作表并统计有效分类表数量（排除系统保留表及隐藏模板表）
                dynamic? sheetToDelete = null;
                int totalCatSheets = 0;
                foreach (dynamic ws in activeWb.Worksheets)
                {
                    string name = Convert.ToString(ws.Name)?.Trim() ?? string.Empty;
                    if (string.Equals(name, catName, StringComparison.OrdinalIgnoreCase))
                    {
                        sheetToDelete = ws;
                    }
                    // 仅统计非保留且非极深隐藏的真实分类工作表
                    if (!string.IsNullOrWhiteSpace(name) && !Tool.IsReservedOrReportSheet(name))
                    {
                        bool isVeryHidden = false;
                        try { isVeryHidden = Convert.ToInt32(ws.Visible) == 2; } catch { }
                        if (!isVeryHidden) totalCatSheets++;
                    }
                }

                if (sheetToDelete == null)
                {
                    return new CategoryOperationResult { Success = false, Message = $"未找到待删除的分类表【{catName}】！" };
                }

                // 校验项目内分类表保有量，至少保留一个分类表
                if (totalCatSheets <= 1)
                {
                    return new CategoryOperationResult { Success = false, Message = "项目中至少需要保留一个分类工作表，无法继续删除！" };
                }

                // 暂停界面刷新与删除告警对话框
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;

                try
                {
                    // 1. 先在【项目信息】表中精准清理对应的分类汇总行（暂不触发全量对齐，避免待删表被重新写回导致 #REF!）
                    RemoveProjectInfoCategorySummary(activeWb, catName, normalizeAfter: false);

                    // 2. 物理删除分类工作表
                    sheetToDelete.Delete();

                    // 3. 工作表彻底删除后，再全量紧凑重排剩余分类汇总行并保留模板预留空行与 A 列样式
                    NormalizeCategorySummaryLinks(activeWb);

                    // 若被复制的暂存表恰好是被删除的表，清空暂存
                    if (string.Equals(_copiedCategorySheetName, catName, StringComparison.OrdinalIgnoreCase))
                    {
                        _copiedCategorySheetName = string.Empty;
                    }

                    // 3. 激活第一个剩余的可见分类工作表或项目信息表
                    try
                    {
                        foreach (dynamic ws in activeWb.Worksheets)
                        {
                            string wName = Convert.ToString(ws.Name)?.Trim() ?? string.Empty;
                            // 跳过系统保留表及极深隐藏模板表
                            if (!string.IsNullOrWhiteSpace(wName) && !Tool.IsReservedOrReportSheet(wName))
                            {
                                bool isVeryHidden = false;
                                try { isVeryHidden = Convert.ToInt32(ws.Visible) == 2; } catch { }
                                if (!isVeryHidden)
                                {
                                    ws.Activate();
                                    break;
                                }
                            }
                        }
                    }
                    catch { }

                    // 同步清空项目分类工作表白名单缓存
                    Tool.InvalidateProjectCategorySheetCache();

                    return new CategoryOperationResult
                    {
                        Success = true,
                        Message = $"分类【{catName}】及【项目信息】中的对应汇总已彻底删除！",
                        CategoryName = catName
                    };
                }
                finally
                {
                    // 恢复刷新与事件调度
                    app.ScreenUpdating = true;
                    app.DisplayAlerts = true;
                    app.EnableEvents = true;
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"删除分类业务执行异常: {ex.Message}");
                return new CategoryOperationResult { Success = false, Message = $"删除分类执行失败: {ex.Message}" };
            }
        }

        /// <summary>
        /// 启动并弹出基于 WebView2 + Vue 3 的“删除分类”窗口 (非模态，支持一次性删除一个或多个分类)
        /// </summary>
        public static void ShowDeleteCategoryDialog()
        {
            try
            {
                // 获取当前正在运行的 Excel Application 对象 (安全调用)
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                // 校验工作簿是否打开
                if (app == null || app.ActiveWorkbook == null)
                {
                    // 若无工作簿打开则提示用户
                    System.Windows.Forms.MessageBox.Show("请先打开或新建一个报价项目工作簿！", "系统提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Information);
                    return;
                }

                // 以统一非模态方式展示删除分类窗口，保持 Excel 处于可交互编辑状态
                ShowModelessForm(ref _deleteCategoryFormInstance, () => new Forms.DeleteCategoryForm());
            }
            catch (Exception ex)
            {
                // 记录弹出窗体异常
                LogHelper.WriteLog($"弹出删除分类窗口异常: {ex.Message}");
                System.Windows.Forms.MessageBox.Show($"弹出删除分类窗口失败: {ex.Message}", "系统提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 获取待删除分类列表数据及当前选区智能感知信息 (全面支持正常分类表与 #REF! 僵尸失效行)
        /// </summary>
        /// <returns>待删除分类列表与选区命中数据</returns>
        public static DeleteCategoriesDataResponse GetDeleteCategoriesData()
        {
            var response = new DeleteCategoriesDataResponse();

            try
            {
                // 获取 Excel COM Application 接口实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null || app.ActiveWorkbook == null) return response;

                dynamic activeWb = app.ActiveWorkbook;
                dynamic? activeSheet = app.ActiveSheet;
                string activeSheetName = Convert.ToString(activeSheet?.Name)?.Trim() ?? string.Empty;

                // 判断当前活动工作表是否为【项目信息】--硬编码: 项目信息工作表名--
                bool isProjectInfo = string.Equals(activeSheetName, "项目信息", StringComparison.OrdinalIgnoreCase);
                response.IsActiveSheetProjectInfo = isProjectInfo;

                // 准备选区行范围检测集合
                var selectedRowIndices = new HashSet<int>();
                try
                {
                    // 仅当当前处于【项目信息】表时提取选区行
                    if (isProjectInfo && app.Selection != null)
                    {
                        dynamic sel = app.Selection;
                        int selStartRow = sel.Row;
                        int selRowCount = sel.Rows.Count;
                        // 记录选区覆盖的行区间
                        for (int r = selStartRow; r < selStartRow + selRowCount; r++)
                        {
                            selectedRowIndices.Add(r);
                        }
                    }
                }
                catch { }

                // 统一调用汇总展示分类明细方法收集现存有效分类工作表名称集合（自动过滤保留表及 _CabinetTemplate_）
                var existingCategorySheetNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var cat in GetCategorySheetsWithCabinetCount())
                {
                    string wsName = cat.SheetName?.Trim() ?? string.Empty;
                    if (!string.IsNullOrWhiteSpace(wsName))
                    {
                        existingCategorySheetNames.Add(wsName);
                    }
                }

                // 1. 优先从【项目信息】表的分类汇总区域读取分类列表与金额/台数及 #REF! 损坏行
                dynamic? infoSheet = null;
                try { infoSheet = activeWb.Sheets["项目信息"]; } catch { }

                var detectedCategories = new Dictionary<string, DeleteCategoryItemDto>(StringComparer.OrdinalIgnoreCase);
                if (infoSheet != null)
                {
                    // 读取配置中的分类汇总起始物理行号与最大扫描数
                    var cfg = ConfigManager.Instance.Current.Excel;
                    int startRow = cfg.ProjectInfoCategorySummaryStartRow;
                    int maxScan = cfg.ProjectInfoCategorySummaryMaxScanRows;

                    // 扫描项目信息表分类汇总行
                    for (int r = startRow; r < startRow + maxScan; r++)
                    {
                        // 读取 B 列单元格的值、文本与公式
                        string cellB = Convert.ToString(infoSheet.Cells[r, 2].Value)?.Trim() ?? "";
                        string textB = string.Empty;
                        try { textB = Convert.ToString(infoSheet.Cells[r, 2].Text)?.Trim() ?? ""; } catch { }
                        string formulaB = Convert.ToString(infoSheet.Cells[r, 2].Formula)?.Trim() ?? "";

                        // 读取 C 列单元格的值与文本作为辅助校验
                        string cellC = Convert.ToString(infoSheet.Cells[r, 3].Value)?.Trim() ?? "";
                        string textC = string.Empty;
                        try { textC = Convert.ToString(infoSheet.Cells[r, 3].Text)?.Trim() ?? ""; } catch { }

                        // 遇到小计行说明汇总数据结束
                        if (cellB.Contains("小计") || textB.Contains("小计")) break;

                        // 判定是否为破坏性的 #REF! 错误或底表已删除导致的断链行
                        bool isRefError = cellB.Contains("#REF") || formulaB.Contains("#REF") || textB.Contains("#REF")
                            || cellC.Contains("#REF") || textC.Contains("#REF") || cellB.StartsWith("#") || cellB == "-2146826288" || cellC == "-2146826288";

                        // 若 B 列无值且无公式且无 #REF! 错误，说明到达未启用的预留空白行，跳过继续
                        if (!isRefError && string.IsNullOrWhiteSpace(cellB) && string.IsNullOrWhiteSpace(formulaB) && string.IsNullOrWhiteSpace(textB))
                        {
                            continue;
                        }

                        // 判断当前行是否落在用户选区中
                        bool isHit = selectedRowIndices.Contains(r);

                        // 校验底表是否真实存在
                        bool sheetExists = !string.IsNullOrWhiteSpace(cellB) && existingCategorySheetNames.Contains(cellB);

                        if (isRefError || !sheetExists)
                        {
                            // 发现已损坏或底表丢失的失效残留行
                            string displayName = isRefError ? $"#REF! (第 {r} 行)" : $"{cellB} (底表已丢失，第 {r} 行)";
                            var item = new DeleteCategoryItemDto
                            {
                                CategoryName = displayName,
                                CabinetCount = 0,
                                TotalPrice = 0.0,
                                CostPrice = 0.0,
                                // 如果是失效行或选区命中，默认推荐勾选以方便用户一键清理
                                IsSelectedInSheet = isHit || isRefError,
                                InfoRowIndex = r,
                                IsInvalid = true,
                                InvalidReason = isRefError ? "#REF! 引用失效" : "对应工作表已不存在"
                            };

                            detectedCategories[$"__INVALID_ROW_{r}"] = item;
                        }
                        else
                        {
                            // 正常的现存分类汇总行
                            int cabCount = 0;
                            int.TryParse(Convert.ToString(infoSheet.Cells[r, 3].Value)?.Trim(), out cabCount);

                            double totalPrice = 0.0;
                            double.TryParse(Convert.ToString(infoSheet.Cells[r, 4].Value)?.Trim(), out totalPrice);

                            double costPrice = 0.0;
                            double.TryParse(Convert.ToString(infoSheet.Cells[r, 5].Value)?.Trim(), out costPrice);

                            var item = new DeleteCategoryItemDto
                            {
                                CategoryName = cellB,
                                CabinetCount = cabCount,
                                TotalPrice = Math.Round(totalPrice, 2),
                                CostPrice = Math.Round(costPrice, 2),
                                IsSelectedInSheet = isHit,
                                InfoRowIndex = r,
                                IsInvalid = false,
                                InvalidReason = string.Empty
                            };

                            detectedCategories[cellB] = item;
                        }
                    }
                }

                // 2. 遍历补充未在【项目信息】表中登记的孤立分类工作表
                foreach (string wsName in existingCategorySheetNames)
                {
                    if (!detectedCategories.ContainsKey(wsName))
                    {
                        bool isCurrentActive = string.Equals(wsName, activeSheetName, StringComparison.OrdinalIgnoreCase);
                        detectedCategories[wsName] = new DeleteCategoryItemDto
                        {
                            CategoryName = wsName,
                            CabinetCount = 0,
                            TotalPrice = 0.0,
                            CostPrice = 0.0,
                            IsSelectedInSheet = isCurrentActive,
                            InfoRowIndex = 0,
                            IsInvalid = false,
                            InvalidReason = string.Empty
                        };
                    }
                }

                // 装载最终待删除分类列表响应模型
                response.Categories = detectedCategories.Values.ToList();
                response.TotalCategoryCount = existingCategorySheetNames.Count;
                response.PreSelectedCount = response.Categories.Count(c => c.IsSelectedInSheet);
                response.InvalidRowsCount = response.Categories.Count(c => c.IsInvalid);
            }
            catch (Exception ex)
            {
                // 记录数据提取异常日志
                LogHelper.WriteLog($"提取待删除分类数据异常: {ex.Message}");
            }

            return response;
        }

        /// <summary>
        /// 一次性批量删除一个或多个分类工作表（支持删除正常分类与清理 #REF! 失效汇总行）
        /// </summary>
        /// <param name="categoryNames">待删除的目标分类工作表名称集合</param>
        /// <param name="explicitRowIndices">可选显式传入待整行删除的项目信息表物理行号集合</param>
        /// <param name="explicitApp">可选显式传入的 Excel COM Application 实例</param>
        /// <returns>操作执行结果</returns>
        public static CategoryOperationResult DeleteCategories(List<string> categoryNames, List<int>? explicitRowIndices = null, dynamic? explicitApp = null)
        {
            // 整理待删除行号集合与待删除表名集合
            var targetRowIndices = new HashSet<int>(explicitRowIndices ?? new List<int>());
            categoryNames = categoryNames ?? new List<string>();

            // 清洗待删除分类名称 (去重、去空、排除项目信息等保留表与纯 #REF! 标记) --硬编码: 系统保留表名--
            var validCatNames = new List<string>();
            foreach (var n in categoryNames)
            {
                if (string.IsNullOrWhiteSpace(n)) continue;
                string trimmed = n.Trim();
                if (string.Equals(trimmed, "项目信息", StringComparison.OrdinalIgnoreCase)) continue;

                // 若项名为形如 "#REF! (第 30 行)"，尝试解析提取其物理行号
                if (trimmed.StartsWith("#REF!") || trimmed.StartsWith("__INVALID_ROW_"))
                {
                    int leftParen = trimmed.IndexOf("第 ");
                    int rightParen = trimmed.IndexOf(" 行");
                    if (leftParen >= 0 && rightParen > leftParen)
                    {
                        string rowStr = trimmed.Substring(leftParen + 2, rightParen - leftParen - 2).Trim();
                        if (int.TryParse(rowStr, out int rIdx) && rIdx > 0)
                        {
                            targetRowIndices.Add(rIdx);
                        }
                    }
                }
                else
                {
                    validCatNames.Add(trimmed);
                }
            }

            // 若既无有效表名也无行号，返回提示
            if (validCatNames.Count == 0 && targetRowIndices.Count == 0)
            {
                return new CategoryOperationResult { Success = false, Message = "未指定有效待删除的分类或待清理的失效行！" };
            }

            try
            {
                // 获取 Excel COM Application 实例
                dynamic? app = explicitApp ?? ExcelDnaSafeAccessor.GetApplication();
                if (app == null || app.ActiveWorkbook == null) return new CategoryOperationResult { Success = false, Message = "当前无活动工作簿" };

                dynamic activeWb = app.ActiveWorkbook;

                // 统一调用汇总展示分类明细方法统计当前现存有效分类表总数
                int totalCatSheets = GetCategorySheetsWithCabinetCount().Count;

                // 校验项目内分类表保有量：若删除了真实分类表，删除后必须至少保留一个有效分类工作表
                if (validCatNames.Count > 0 && (totalCatSheets - validCatNames.Count < 1))
                {
                    return new CategoryOperationResult
                    {
                        Success = false,
                        Message = $"项目中至少需要保留一个分类工作表！当前共有 {totalCatSheets} 个分类，无法全部删除。"
                    };
                }

                // 挂起界面重绘、删除告警与系统事件以保障极速执行
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;

                try
                {
                    // 1. 先在删表前扫描【项目信息】表匹配待删除分类行（删表后 B 列会变为 #REF! 导致按名匹配失效）
                    dynamic? infoSheet = null;
                    try { infoSheet = activeWb.Sheets["项目信息"]; } catch { }
                    if (infoSheet != null)
                    {
                        var cfg = ConfigManager.Instance.Current.Excel;
                        int startRow = cfg.ProjectInfoCategorySummaryStartRow;
                        int maxScan = cfg.ProjectInfoCategorySummaryMaxScanRows;
                        int headerRowIndex = startRow - 1;
                        var rowsToDelete = new HashSet<int>(targetRowIndices);
                        int subtotalRow = -1;

                        // 扫描查找 B 列匹配待删除分类名的行号及小计行位置
                        for (int r = startRow; r < startRow + maxScan; r++)
                        {
                            string cellB = Convert.ToString(infoSheet.Cells[r, 2].Value)?.Trim() ?? "";
                            string textB = "";
                            try { textB = Convert.ToString(infoSheet.Cells[r, 2].Text)?.Trim() ?? ""; } catch { }
                            if (cellB.Contains("小计") || textB.Contains("小计"))
                            {
                                subtotalRow = r;
                                break;
                            }

                            if (validCatNames.Contains(cellB, StringComparer.OrdinalIgnoreCase))
                            {
                                rowsToDelete.Add(r);
                            }
                        }

                        int styleTemplateRow = FindProjectInfoSummaryStyleTemplateRow(infoSheet, startRow, subtotalRow > startRow ? subtotalRow : startRow + maxScan);

                        // 清理待删除分类所在行的超链接与单元格内容，保留物理行及 A 列原有对齐与边框样式
                        foreach (int r in rowsToDelete)
                        {
                            try
                            {
                                ClearProjectInfoSummaryRowPreserveStyle(infoSheet, r, headerRowIndex, styleTemplateRow, writeSeqFormula: false);
                            }
                            catch (Exception exRow)
                            {
                                LogHelper.WriteLog($"清空项目信息表第 {r} 行异常: {exRow.Message}");
                            }
                        }
                    }

                    // 2. 批量物理删除目标分类工作表
                    foreach (var catName in validCatNames)
                    {
                        try
                        {
                            dynamic? ws = null;
                            try { ws = activeWb.Sheets[catName]; } catch { }
                            if (ws != null)
                            {
                                ws.Delete();
                            }
                        }
                        catch (Exception exWs)
                        {
                            LogHelper.WriteLog($"物理删除分类工作表【{catName}】异常: {exWs.Message}");
                        }

                        // 若暂存的复制源分类恰好被删除，重置暂存变量
                        if (string.Equals(_copiedCategorySheetName, catName, StringComparison.OrdinalIgnoreCase))
                        {
                            _copiedCategorySheetName = string.Empty;
                        }
                    }

                    // 3. 统一全量紧凑重排剩余分类汇总行，保留模板预留空行与 A 列样式
                    NormalizeCategorySummaryLinks(activeWb);

                    // 4. 激活【项目信息】工作表或首个剩余分类表
                    try
                    {
                        if (infoSheet != null)
                        {
                            infoSheet.Activate();
                        }
                        else
                        {
                            // 遍历工作表激活首个非保留且可见的分类工作表
                            foreach (dynamic ws in activeWb.Worksheets)
                            {
                                string wName = Convert.ToString(ws.Name)?.Trim() ?? string.Empty;
                                if (!string.IsNullOrWhiteSpace(wName) && !Tool.IsReservedOrReportSheet(wName))
                                {
                                    bool isVeryHidden = false;
                                    try { isVeryHidden = Convert.ToInt32(ws.Visible) == 2; } catch { }
                                    if (!isVeryHidden)
                                    {
                                        ws.Activate();
                                        break;
                                    }
                                }
                            }
                        }
                    }
                    catch { }

                    // 拼装反馈成功提示信息
                    string msg = validCatNames.Count > 0
                        ? $"已成功彻底删除 {validCatNames.Count} 个分类工作表及其在【项目信息】中的对应汇总！"
                        : $"已成功彻底清理【项目信息】表中的失效分类残留行！";

                    // 同步清空项目分类工作表白名单缓存
                    Tool.InvalidateProjectCategorySheetCache();

                    return new CategoryOperationResult
                    {
                        Success = true,
                        Message = msg
                    };
                }
                finally
                {
                    // 恢复界面重绘、告警与系统事件调度
                    app.ScreenUpdating = true;
                    app.DisplayAlerts = true;
                    app.EnableEvents = true;
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"批量删除分类业务执行异常: {ex.Message}");
                return new CategoryOperationResult { Success = false, Message = $"批量删除分类执行失败: {ex.Message}" };
            }
        }

        /// <summary>
        /// 执行插入复制的分类核心业务（克隆源工作表 -> 重新分配全局箱柜定义名称 -> 联动项目信息表）
        /// </summary>
        /// <param name="request">插入复制分类请求对象</param>
        /// <param name="explicitApp">可选显式传入的 Excel COM Application 实例</param>
        /// <returns>操作执行结果</returns>
        public static CategoryOperationResult InsertCopiedCategory(InsertCopiedCategoryRequest request, dynamic? explicitApp = null)
        {
            // 入参校验
            if (request == null || string.IsNullOrWhiteSpace(request.TargetCategoryName))
            {
                return new CategoryOperationResult { Success = false, Message = "目标分类名称不能为空！" };
            }

            // 获取来源分类表名，未指定则取静态暂存表名
            string srcName = string.IsNullOrWhiteSpace(request.SourceCategoryName) ? _copiedCategorySheetName : request.SourceCategoryName.Trim();
            string targetName = request.TargetCategoryName.Trim();

            if (string.IsNullOrWhiteSpace(srcName))
            {
                return new CategoryOperationResult { Success = false, Message = "未指定来源被复制的分类，请先在源分类中点击【复制分类】！" };
            }

            try
            {
                // 获取 Excel COM Application 接口
                dynamic? app = explicitApp ?? ExcelDnaSafeAccessor.GetApplication();
                if (app == null || app.ActiveWorkbook == null) return new CategoryOperationResult { Success = false, Message = "当前无活动工作簿" };

                dynamic activeWb = app.ActiveWorkbook;

                // 检查源工作表是否存在
                dynamic? srcSheet = null;
                foreach (dynamic ws in activeWb.Worksheets)
                {
                    string name = Convert.ToString(ws.Name)?.Trim() ?? string.Empty;
                    if (string.Equals(name, srcName, StringComparison.OrdinalIgnoreCase))
                    {
                        srcSheet = ws;
                    }
                    // 校验目标新表名是否重名冲突
                    if (string.Equals(name, targetName, StringComparison.OrdinalIgnoreCase))
                    {
                        return new CategoryOperationResult { Success = false, Message = $"工作簿中已存在名为【{targetName}】的工作表，请更换名称！" };
                    }
                }

                if (srcSheet == null)
                {
                    return new CategoryOperationResult { Success = false, Message = $"未找到被复制的源工作表【{srcName}】！" };
                }

                // 统一接入 ExcelBatchScope（关闭屏幕刷新、告警、事件并切至手动计算，避免克隆与自愈期间反复全簿重算）
                using (new ExcelBatchScope((object)app, disableAlerts: true, manualCalculation: true))
                {
                    // 1. 克隆源工作表并放置在最后一个工作表之后
                    srcSheet.Copy(After: activeWb.Sheets[activeWb.Sheets.Count]);
                    // 获取克隆生成的新工作表 COM 实例
                    dynamic newSheet = activeWb.Sheets[activeWb.Sheets.Count];
                    // 重命名为用户指定的新分类名称
                    newSheet.Name = targetName;

                    // 2. 高性能二维数组批量清洗跨工作簿外部链接与源表名前缀（单次读/写，替代逐格 COM 遍历）
                    Tool.CleanRangeFormulas(newSheet.UsedRange, sourceSheetNameToStrip: srcName);

                    // 3. 在【项目信息】工作表中追加或更新分类汇总行 (先在主表注册新分类并挂载 A5 反向超链接)
                    UpdateProjectInfoCategorySummary(activeWb, targetName);

                    // 4. 强制刷新分类表白名单缓存，确保新工作表立即被工程纳管识别
                    Tool.GetProjectCategorySheetNames(activeWb, forceRefresh: true);

                    // 5. 严格遵守规则 8：在手动计算状态下一次性重建所有箱柜的 4 个定义名称与双向超链接（消除此前重复遍历 Hyperlinks 的开销）
                    Tool.FixAndFillCabinetNamesForSheet(newSheet, forceRebuild: true);

                    // 6. 激活聚焦新工作表并默认定位至 A1
                    newSheet.Activate();
                    newSheet.Range["A1"].Select();

                    return new CategoryOperationResult
                    {
                        Success = true,
                        Message = $"分类【{targetName}】已成功复制并插入！",
                        CategoryName = targetName
                    };
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"插入复制分类执行异常: {ex.Message}");
                return new CategoryOperationResult { Success = false, Message = $"插入复制分类失败: {ex.Message}" };
            }
        }

        /// <summary>
        /// 公共通用方法：在【项目信息】工作表的【分类汇总】区域中追加或更新指定分类的联动汇总行
        /// 具备防覆盖插行保护机制与与 ExWinner 母版 100% 对齐的标准 C~H 列公式体系
        /// </summary>
        /// <param name="targetWb">目标工作簿 COM 实例</param>
        /// <param name="categorySheetName">分类工作表名称</param>
        public static void UpdateProjectInfoCategorySummary(dynamic targetWb, string categorySheetName)
        {
            // 基础参数校验
            if (targetWb == null || string.IsNullOrWhiteSpace(categorySheetName)) return;

            try
            {
                // 获取【项目信息】工作表
                dynamic infoSheet = null;
                try { infoSheet = targetWb.Sheets["项目信息"]; } catch { }
                if (infoSheet == null) return;

                // 读取配置中的分类汇总起始物理行号与最大扫描数
                var cfg = ConfigManager.Instance.Current.Excel;
                int startRow = cfg.ProjectInfoCategorySummaryStartRow;
                int maxScan = cfg.ProjectInfoCategorySummaryMaxScanRows;

                // 寻找【分类汇总】区域的下一个可用行 (从配置的 startRow 开始向下扫描)
                int targetInfoRow = startRow;
                int maxRow = startRow + maxScan;
                bool needInsertRow = false;

                while (targetInfoRow < maxRow)
                {
                    // 读取 B 列单元格分类名称与内容
                    string cellB = Convert.ToString(infoSheet.Cells[targetInfoRow, 2].Value)?.Trim() ?? "";

                    // 若找到同名分类行，直接复用该物理行覆盖更新
                    if (string.Equals(cellB, categorySheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        break;
                    }

                    // 若遇到“小计”行，说明预留的分类空行已经全部用满，必须在此处向上插入物理行以保护小计不被覆盖
                    if (cellB.Contains("小计"))
                    {
                        needInsertRow = true;
                        break;
                    }

                    // 若遇到空白行，进一步检查下一行是否是小计，确保处于安全区域
                    if (string.IsNullOrEmpty(cellB))
                    {
                        break;
                    }

                    // 行号递增继续扫描
                    targetInfoRow++;
                }

                // 若遇小计行触发插行保护：在小计行前插入一个物理行 (向下推移 -4121)，小计行动态 INDEX 自动包裹该新行
                if (needInsertRow)
                {
                    infoSheet.Rows[targetInfoRow].Insert(-4121);
                }

                // 1. 挂载 A 列超链接并写入序号公式: 对齐 ExWinner 原生机制，原地更新并保护 A 列居中与虚线边框
                int headerRowIndex = startRow - 1;
                SetProjectInfoSummaryAHyperlink(infoSheet, targetInfoRow, categorySheetName, headerRowIndex);

                // 动态探测分类表顶部汇总三元组行 (用于动态替换写死的 31 与 35)
                dynamic catSheet = null;
                try { catSheet = targetWb.Sheets[categorySheetName]; } catch { }
                int subtotalRow = 31; // 默认小计基准行 --硬编码: 默认小计基准行 31--
                int totRow = 35; // 默认合计基准行 --硬编码: 默认合计基准行 35--
                int minDetRow = -1; // 默认首台明细行
                if (catSheet != null)
                {
                    // 动态提取三元组物理行号 (显式传 object 避免 DLR 动态分派)
                    (int detSub, int detTot, int detMinDet) = FindCategorySheetTopSummaryRows((object)catSheet);
                    if (detTot > 0) totRow = detTot;
                    if (detSub > 0) subtotalRow = detSub;
                    minDetRow = detMinDet;
                }

                // 2. 写入 B 列分类名称动态公式: 对齐 ExWinner 原生机制，根据工作表引用动态解析分类名
                // 使用 CELL("filename") 与 FIND 提取工作表名，实现随 Sheet 改名自动级联联动
                try
                {
                    // 仅当 B 列存在超链接时才删除，避免无谓触发 Excel 样式重置
                    dynamic bCell = infoSheet.Range[$"B{targetInfoRow}"];
                    if (bCell.Hyperlinks != null && bCell.Hyperlinks.Count > 0)
                    {
                        bCell.Hyperlinks.Delete();
                    }
                }
                catch { }
                // 写入动态工作表名公式 --硬编码: Excel公式函数名--
                infoSheet.Cells[targetInfoRow, 2].Formula = $"=MID(CELL(\"filename\",'{categorySheetName}'!$A$1),FIND(\"]\",CELL(\"filename\",'{categorySheetName}'!$A$1))+1,31)";

                // 3. 写入 C 列箱柜数量公式: 对齐 ExWinner 母版公式，结合 H 列属性与合计行 F{totRow} 动态联动
                infoSheet.Cells[targetInfoRow, 3].Formula = $"=IF(H{targetInfoRow}=\"箱变\",'{categorySheetName}'!F{totRow},'{categorySheetName}'!F{subtotalRow}*IF('{categorySheetName}'!F{totRow}=\"\",1,'{categorySheetName}'!F{totRow}))";

                // 4. 写入 D 列总价公式: 精准直连分类表合计行销售总价 H{totRow}，保留 2 位小数
                infoSheet.Cells[targetInfoRow, 4].Formula = $"=ROUND('{categorySheetName}'!H{totRow},2)";

                // 5. 写入 E 列成本总价公式: 直连分类表合计行成本总价 J{totRow}，保留 2 位小数
                infoSheet.Cells[targetInfoRow, 5].Formula = $"=ROUND('{categorySheetName}'!J{totRow},2)";

                // 6. 写入 F 列毛利公式: 销售总价 - 成本总价
                infoSheet.Cells[targetInfoRow, 6].Formula = $"=ROUND((D{targetInfoRow}-E{targetInfoRow}),2)";

                // 7. 写入 G 列毛利率公式: 毛利 / 销售总价 (防 0 除保护)
                infoSheet.Cells[targetInfoRow, 7].Formula = $"=IF(D{targetInfoRow}=0,0,F{targetInfoRow}/D{targetInfoRow})";

                // 8. 写入 H 列分类属性公式: 智能判定箱变/欧变/美变/常规类型
                infoSheet.Cells[targetInfoRow, 8].Formula = $"=IF(OR(ISNUMBER(FIND(\"箱变\",B{targetInfoRow}))=TRUE,ISNUMBER(FIND(\"欧变\",B{targetInfoRow}))=TRUE,ISNUMBER(FIND(\"美变\",B{targetInfoRow}))=TRUE,ISNUMBER(FIND(\"KVA\",UPPER(B{targetInfoRow})))=TRUE,ISNUMBER(FIND(\"箱式变电\",B{targetInfoRow}))=TRUE),\"箱变\",\"常规\")";

                // 9. 双向自愈：同步校准分类表内部关联【项目信息】的全部表头、合计行与表尾公式及反向超链接
                if (catSheet != null)
                {
                    AlignCategorySheetToProjectInfo(targetWb, catSheet, categorySheetName, targetInfoRow, totRow, minDetRow);
                }

                // 同步清空项目分类工作表白名单缓存
                Tool.InvalidateProjectCategorySheetCache();
            }
            catch (Exception ex)
            {
                // 记录更新异常日志
                LogHelper.WriteLog($"更新项目信息表分类汇总异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 公共通用方法：在【项目信息】工作表中根据旧分类名称更新超链接与公式
        /// </summary>
        /// <param name="targetWb">目标工作簿 COM 实例</param>
        /// <param name="oldName">原旧分类工作表名称</param>
        /// <param name="newName">新分类工作表名称</param>
        public static void RenameProjectInfoCategorySummary(dynamic targetWb, string oldName, string newName)
        {
            if (targetWb == null || string.IsNullOrWhiteSpace(oldName) || string.IsNullOrWhiteSpace(newName)) return;

            try
            {
                // 获取【项目信息】工作表
                dynamic infoSheet = null;
                try { infoSheet = targetWb.Sheets["项目信息"]; } catch { }
                if (infoSheet == null) return;

                // 读取配置起始行与最大扫描数
                var cfg = ConfigManager.Instance.Current.Excel;
                int startRow = cfg.ProjectInfoCategorySummaryStartRow;
                int maxScan = cfg.ProjectInfoCategorySummaryMaxScanRows;
                int headerRowIndex = startRow - 1;

                // 遍历寻找旧分类名所在的行
                for (int r = startRow; r < startRow + maxScan; r++)
                {
                    string cellB = Convert.ToString(infoSheet.Cells[r, 2].Value)?.Trim() ?? "";
                    // 判断匹配旧分类名，或者从 A 列超链接匹配
                    bool isMatched = string.Equals(cellB, oldName, StringComparison.OrdinalIgnoreCase);
                    if (!isMatched)
                    {
                        try
                        {
                            dynamic aCell = infoSheet.Cells[r, 1];
                            if (aCell.Hyperlinks != null && aCell.Hyperlinks.Count > 0)
                            {
                                string subAddr = Convert.ToString(aCell.Hyperlinks[1].SubAddress) ?? "";
                                if (subAddr.Contains($"'{oldName}'") || subAddr.Contains($"{oldName}!"))
                                {
                                    isMatched = true;
                                }
                            }
                        }
                        catch { }
                    }

                    if (isMatched)
                    {
                        // 1. 更新 A 列超链接：原地更新 SubAddress 并保护 A 列居中与虚线边框
                        try
                        {
                            SetProjectInfoSummaryAHyperlink(infoSheet, r, newName, headerRowIndex);
                        }
                        catch { }

                        // 2. 更新 B 列分类名称动态公式：重新写入指向新分类工作表 A1 的动态联动公式
                        try
                        {
                            // 仅当 B 列存在残留超链接时才删除
                            dynamic bCell = infoSheet.Range[$"B{r}"];
                            if (bCell.Hyperlinks != null && bCell.Hyperlinks.Count > 0)
                            {
                                bCell.Hyperlinks.Delete();
                            }
                        }
                        catch { }
                        // 写入最新分类表的动态工作表名公式 --硬编码: Excel公式函数名--
                        infoSheet.Cells[r, 2].Formula = $"=MID(CELL(\"filename\",'{newName}'!$A$1),FIND(\"]\",CELL(\"filename\",'{newName}'!$A$1))+1,31)";

                        // 动态探测重命名后分类表顶部汇总三元组行
                        dynamic catSheet = null;
                        try { catSheet = targetWb.Sheets[newName]; } catch { }
                        int subtotalRow = 31; // 默认小计基准行 --硬编码: 默认小计基准行 31--
                        int totRow = 35; // 默认合计基准行 --硬编码: 默认合计基准行 35--
                        int minDetRow = -1; // 默认首台明细行
                        if (catSheet != null)
                        {
                            // 动态提取三元组物理行号 (显式传 object 避免 DLR 动态分派)
                            (int detSub, int detTot, int detMinDet) = FindCategorySheetTopSummaryRows((object)catSheet);
                            if (detTot > 0) totRow = detTot;
                            if (detSub > 0) subtotalRow = detSub;
                            minDetRow = detMinDet;
                        }

                        // 3. 重新写入 C/D/E/F/G/H 列联动公式，精准直连动态合计行与小计行
                        infoSheet.Cells[r, 3].Formula = $"=IF(H{r}=\"箱变\",'{newName}'!F{totRow},'{newName}'!F{subtotalRow}*IF('{newName}'!F{totRow}=\"\",1,'{newName}'!F{totRow}))";
                        infoSheet.Cells[r, 4].Formula = $"=ROUND('{newName}'!H{totRow},2)";
                        infoSheet.Cells[r, 5].Formula = $"=ROUND('{newName}'!J{totRow},2)";
                        infoSheet.Cells[r, 6].Formula = $"=ROUND((D{r}-E{r}),2)";
                        infoSheet.Cells[r, 7].Formula = $"=IF(D{r}=0,0,F{r}/D{r})";

                        // 4. 重新触发行属性判断公式 (箱变/常规)
                        infoSheet.Cells[r, 8].Formula = $"=IF(OR(ISNUMBER(FIND(\"箱变\",B{r}))=TRUE,ISNUMBER(FIND(\"欧变\",B{r}))=TRUE,ISNUMBER(FIND(\"美变\",B{r}))=TRUE,ISNUMBER(FIND(\"KVA\",UPPER(B{r})))=TRUE,ISNUMBER(FIND(\"箱式变电\",B{r}))=TRUE),\"箱变\",\"常规\")";

                        // 5. 双向自愈：同步校准分类表内部关联【项目信息】的全部表头、合计行与表尾公式及反向超链接
                        if (catSheet != null)
                        {
                            AlignCategorySheetToProjectInfo(targetWb, catSheet, newName, r, totRow, minDetRow);
                        }

                        // 同步清空项目分类工作表白名单缓存
                        Tool.InvalidateProjectCategorySheetCache();
                        break;
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录重命名同步异常日志
                LogHelper.WriteLog($"更新项目信息表分类重命名异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 公共通用方法：在【项目信息】工作表中彻底物理删除指定分类对应的汇总行
        /// （整行删除机制使得 A 列动态序号自动平滑递补，杜绝产生 #REF! 损坏）
        /// </summary>
        /// <param name="targetWb">目标工作簿 COM 实例</param>
        /// <param name="categorySheetName">待移除的分类工作表名称</param>
        public static void RemoveProjectInfoCategorySummary(dynamic targetWb, string categorySheetName, bool normalizeAfter = true)
        {
            if (targetWb == null || string.IsNullOrWhiteSpace(categorySheetName)) return;

            try
            {
                // 获取【项目信息】工作表
                dynamic infoSheet = null;
                try { infoSheet = targetWb.Sheets["项目信息"]; } catch { }
                if (infoSheet == null) return;

                // 读取配置起始行与最大扫描数
                var cfg = ConfigManager.Instance.Current.Excel;
                int startRow = cfg.ProjectInfoCategorySummaryStartRow;
                int maxScan = cfg.ProjectInfoCategorySummaryMaxScanRows;
                int headerRowIndex = startRow - 1;

                int matchedRow = -1;
                int subtotalRow = -1;

                // 遍历寻找匹配该分类名的物理行及小计行位置
                for (int r = startRow; r < startRow + maxScan; r++)
                {
                    string cellB = Convert.ToString(infoSheet.Cells[r, 2].Value)?.Trim() ?? "";
                    string textB = "";
                    try { textB = Convert.ToString(infoSheet.Cells[r, 2].Text)?.Trim() ?? ""; } catch { }

                    if (cellB.Contains("小计") || textB.Contains("小计"))
                    {
                        subtotalRow = r;
                        break;
                    }

                    if (matchedRow == -1 && string.Equals(cellB, categorySheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        matchedRow = r;
                    }
                }

                if (matchedRow > 0)
                {
                    int styleTemplateRow = FindProjectInfoSummaryStyleTemplateRow(infoSheet, startRow, subtotalRow > startRow ? subtotalRow : startRow + maxScan, excludeRow: matchedRow);
                    // 清理该分类汇总行超链接与单元格内容，保留物理行并还原 A 列居中与虚线边框
                    ClearProjectInfoSummaryRowPreserveStyle(infoSheet, matchedRow, headerRowIndex, styleTemplateRow, writeSeqFormula: false);
                }

                // 按需执行全量校准（删除工作表前调用应传 normalizeAfter: false，待删表完成后再统一对齐）
                if (normalizeAfter)
                {
                    NormalizeCategorySummaryLinks(targetWb);
                }

                // 同步清空项目分类工作表白名单缓存
                Tool.InvalidateProjectCategorySheetCache();
            }
            catch (Exception ex)
            {
                // 记录删除同步异常日志
                LogHelper.WriteLog($"移除项目信息表分类汇总行异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 动态探测分类工作表顶部箱柜汇总表的“合计”或“总计”物理行号
        /// 遵循规则 4（禁止硬编码）、规则 6（顶部汇总与底表明细分界）、规则 7（二维数组单次读取）、规则 9（不盲目兜底，未找到返回 -1）
        /// </summary>
        /// <param name="catSheet">分类工作表 COM 实例</param>
        /// <returns>合计行真实物理行号，若未检测到则返回 -1</returns>
        public static int FindCategorySheetTopSummaryTotalRow(dynamic catSheet)
        {
            // 显式转为 object 避免 DLR 动态分派导致元组无法在编译期析构
            (int _, int totRow, int _) = FindCategorySheetTopSummaryRows((object)catSheet);
            // 返回合计行物理行号
            return totRow;
        }

        /// <summary>
        /// 动态探测分类工作表顶部箱柜汇总表的“小计”、“合计”以及首台明细行“Cab_Det_1”的物理行号
        /// 遵循规则 4（禁止硬编码）、规则 6（顶部汇总与底表明细分界）、规则 7（二维数组单次读取）、规则 9（不盲目兜底，未找到返回 -1）
        /// </summary>
        /// <param name="catSheet">分类工作表 COM 实例</param>
        /// <returns>三元组：(subtotalRow 小计物理行号, totalRow 合计物理行号, minDetRow 首台明细行号)，未找到则为 -1</returns>
        public static (int subtotalRow, int totalRow, int minDetRow) FindCategorySheetTopSummaryRows(dynamic catSheet)
        {
            // 校验工作表入参有效性
            if (catSheet == null) return (-1, -1, -1);
            try
            {
                // 1. 动态获取汇总起始行：优先读取配置中心 CabSumRowIndex
                int startRow = ConfigManager.Instance.Current?.Excel?.CabSumRowIndex ?? 7;
                // 起始行安全下限保护（默认基准 7）
                if (startRow <= 0) startRow = 7; // --硬编码: 基准起始行 7--

                // 2. 依据规则 6 寻找明细表首行 Cab_Det 的最小物理行作为天然分界线
                int minDetRow = int.MaxValue;
                try
                {
                    // 扫描当前工作表所有已定义的名称以寻找 Cab_Det_* 锚点
                    dynamic names = catSheet.Names;
                    if (names != null)
                    {
                        // 遍历工作表级定义名称
                        foreach (dynamic nObj in names)
                        {
                            try
                            {
                                string n = Convert.ToString(nObj.Name) ?? "";
                                // 匹配明细行前缀 Cab_Det_
                                if (n.Contains("Cab_Det_"))
                                {
                                    // 提取物理行号
                                    int r = Convert.ToInt32(nObj.RefersToRange.Row);
                                    if (r > 0 && r < minDetRow) minDetRow = r;
                                }
                            }
                            catch { }
                        }
                    }
                }
                catch { }

                // 若工作表级未找到，尝试从工作簿级定义名称反查该表对应的 Cab_Det
                if (minDetRow == int.MaxValue)
                {
                    try
                    {
                        dynamic wbNames = catSheet.Parent?.Names;
                        string sheetName = Convert.ToString(catSheet.Name) ?? "";
                        if (wbNames != null)
                        {
                            // 遍历工作簿级定义名称
                            foreach (dynamic nObj in wbNames)
                            {
                                try
                                {
                                    string n = Convert.ToString(nObj.Name) ?? "";
                                    if (n.Contains("Cab_Det_"))
                                    {
                                        string refersTo = Convert.ToString(nObj.RefersTo) ?? "";
                                        // 确保定义名称属于当前分类表
                                        if (refersTo.Contains($"'{sheetName}'!") || refersTo.Contains($"{sheetName}!"))
                                        {
                                            int r = Convert.ToInt32(nObj.RefersToRange.Row);
                                            if (r > 0 && r < minDetRow) minDetRow = r;
                                        }
                                    }
                                }
                                catch { }
                            }
                        }
                    }
                    catch { }
                }

                // 记录首台明细行有效行号
                int validMinDetRow = (minDetRow != int.MaxValue) ? minDetRow : -1;

                // 动态计算扫描终止物理行
                int scanEndRow;
                if (minDetRow != int.MaxValue)
                {
                    // 汇总表严格位于首台明细行上方
                    scanEndRow = minDetRow - 1;
                }
                else
                {
                    // 若尚无明细块定义名称，顶部汇总区域通常在起始行后 30-40 行内，防止跨入明细行导致合计行误判
                    dynamic usedRange = catSheet.UsedRange;
                    int usedEnd = Convert.ToInt32(usedRange.Row) + Convert.ToInt32(usedRange.Rows.Count) - 1;
                    scanEndRow = Math.Min(usedEnd, startRow + 35);
                }

                // 行数不足以构成汇总区则直接返回
                if (scanEndRow < startRow) return (-1, -1, validMinDetRow);

                // 3. 规则 7: 使用二维数组一次性读取 A 列至 E 列数据到内存 (覆盖柜号、名称、型号等列)
                dynamic scanRng = catSheet.Range[catSheet.Cells[startRow, 1], catSheet.Cells[scanEndRow, 5]];
                object[,]? arr = scanRng.Value2 as object[,];
                int subtotalRow = -1;
                int totalRow = -1;
                if (arr != null)
                {
                    // 获取矩阵行数与列数
                    int rowCount = arr.GetLength(0);
                    int colCount = arr.GetLength(1);
                    // 遍历行检索小计与合计关键字
                    for (int i = 1; i <= rowCount; i++)
                    {
                        bool hitTotal = false;
                        // 遍历 A~E 各列文本
                        for (int c = 1; c <= colCount; c++)
                        {
                            // 清洗单元格文本
                            string text = Convert.ToString(arr[i, c])?.Trim()?.Replace(" ", "") ?? "";
                            // 遇到说明、报价人或明细表标志说明已超出顶部汇总区，立即终止
                            if (text.Contains("说明") || text.Contains("报价人") || text.Contains("明细表") || text.StartsWith("柜号"))
                            {
                                hitTotal = true;
                                break;
                            }
                            // 命中“小计”关键字且尚未记录
                            if (text.Contains("小计") && subtotalRow == -1)
                            {
                                subtotalRow = startRow + i - 1;
                            }
                            // 命中“合计”或“总计”关键字
                            if (text.Contains("合计") || text.Contains("总计"))
                            {
                                // 计算对应的真实物理行号 (startRow + i - 1)
                                totalRow = startRow + i - 1;
                                hitTotal = true;
                                break;
                            }
                        }
                        // 一旦顶部汇总合计行被命中或离开汇总区，立即停止向下扫描，防止明细箱柜内部合计干扰
                        if (hitTotal && totalRow != -1)
                        {
                            break;
                        }
                    }
                }

                // 若未找到独立小计行但找到了合计行，小计回退为合计行
                if (subtotalRow == -1 && totalRow != -1)
                {
                    subtotalRow = totalRow;
                }

                // 若尚未通过定义名称锚定首台明细行，从合计行下方探测“柜号”关键字作为首台明细行
                if (validMinDetRow == -1 && totalRow > 0)
                {
                    try
                    {
                        // 扫描合计行后方 20 行以确定首台箱柜明细行 (Cab_Det_1)
                        int probeEnd = totalRow + 20;
                        dynamic probeRng = catSheet.Range[catSheet.Cells[totalRow + 1, 1], catSheet.Cells[probeEnd, 2]];
                        object[,]? pArr = probeRng.Value2 as object[,];
                        if (pArr != null)
                        {
                            int pRows = pArr.GetLength(0);
                            for (int pi = 1; pi <= pRows; pi++)
                            {
                                string pt1 = Convert.ToString(pArr[pi, 1])?.Trim() ?? "";
                                string pt2 = Convert.ToString(pArr[pi, 2])?.Trim() ?? "";
                                if (pt1.StartsWith("柜号") || pt2.StartsWith("柜号"))
                                {
                                    validMinDetRow = totalRow + pi;
                                    break;
                                }
                            }
                        }
                    }
                    catch { }
                }

                return (subtotalRow, totalRow, validMinDetRow);
            }
            catch (Exception ex)
            {
                // 记录探测异常日志
                LogHelper.WriteLog($"[FindCategorySheetTopSummaryRows] 动态探测异常: {ex.Message}");
            }

            // 规则 9: 未匹配到直接返回 -1，绝不自以为是盲目兜底返回 35
            return (-1, -1, -1);
        }

        /// <summary>
        /// 规范化与自愈分类明细表与【项目信息】主表之间的所有关联公式及正反向超链接
        /// 遵循标杆规范：
        /// 1. A2: =T(项目信息!B22) （企业单位名称）
        /// 2. A3: =T(项目信息!B23) （企业英文名称）
        /// 3. A5: =CONCATENATE("项目名称:",项目信息!B5) 并挂载反向超链接跳回 '项目信息'!A{targetInfoRow}
        /// 4. H5: =CONCATENATE("报价序号:",项目信息!B7) （报价单号）
        /// 5. F{totRow}: =IF(项目信息!H{targetInfoRow}="箱变",1,"") （箱变台数智能联动）
        /// 6. 表尾报价人与日期所在行（动态探测“报价人”关键字或位于 totRow 与首柜明细行之间）：
        ///    - A{quoterRow}: =CONCATENATE("报价人：",项目信息!B8)
        ///    - H{quoterRow}: =项目信息!B9
        ///    - A{quoterRow+1}: =T(项目信息!$B$22)
        ///    - A{quoterRow+2}: =T(项目信息!$B$23)
        /// </summary>
        /// <param name="targetWb">目标工作簿 COM 实例</param>
        /// <param name="catSheet">分类工作表 COM 实例</param>
        /// <param name="categorySheetName">分类工作表名称</param>
        /// <param name="targetInfoRow">【项目信息】表中对应的汇总行物理行号</param>
        /// <param name="totRow">分类表顶部汇总表的合计行物理行号</param>
        /// <param name="minDetRow">分类表明细首台箱柜明细行号 (若无传 -1)</param>
        public static void AlignCategorySheetToProjectInfo(
            dynamic targetWb,
            dynamic catSheet,
            string categorySheetName,
            int targetInfoRow,
            int totRow,
            int minDetRow)
        {
            // 校验基础入参
            if (targetWb == null || catSheet == null || targetInfoRow <= 0) return;

            try
            {
                // 1. 设置表头企业名称与英文名称动态公式 (A2, A3)
                try
                {
                    // A2 单元格绑定单位名称公式
                    catSheet.Range["A2"].Formula = "=T(项目信息!B22)";
                    // A3 单元格绑定英文名称公式
                    catSheet.Range["A3"].Formula = "=T(项目信息!B23)";
                }
                catch { }

                // 2. 设置表头工程名称与报价序号动态公式 (A5, H5)
                try
                {
                    // A5 单元格绑定项目名称连接公式
                    catSheet.Range["A5"].Formula = "=CONCATENATE(\"项目名称:\",项目信息!B5)";
                    // H5 单元格绑定报价序号连接公式
                    catSheet.Range["H5"].Formula = "=CONCATENATE(\"报价序号:\",项目信息!B7)";
                }
                catch { }

                // 3. 挂载 A5 单元格反向超链接，跳回【项目信息】当前分类汇总行 A 列
                SetCategorySheetBackHyperlink(targetWb, categorySheetName, targetInfoRow);

                // 4. 设置顶部汇总表合计行 F 列台数智能联动公式
                if (totRow > 0)
                {
                    try
                    {
                        // 联动项目信息表 H 列属性，箱变则自动赋值 1，常规柜为空
                        catSheet.Range[$"F{totRow}"].Formula = $"=IF(项目信息!H{targetInfoRow}=\"箱变\",1,\"\")";
                    }
                    catch { }
                }

                // 5. 动态探测表尾报价人所在物理行 (在 totRow 与首柜明细行之间)
                int quoterRow = -1;
                // 报价人扫描起始行在合计行下方
                int startScanQuoter = totRow > 0 ? totRow + 1 : 36;
                // 报价人扫描终止行在首台明细行上方
                int endScanQuoter = minDetRow > 0 && minDetRow != int.MaxValue ? minDetRow - 1 : startScanQuoter + 10;

                if (endScanQuoter >= startScanQuoter)
                {
                    try
                    {
                        // 规则 7: 内存二维数组读取 A 列至 B 列检索“报价人”关键字
                        dynamic qRng = catSheet.Range[catSheet.Cells[startScanQuoter, 1], catSheet.Cells[endScanQuoter, 2]];
                        object[,]? qArr = qRng.Value2 as object[,];
                        if (qArr != null)
                        {
                            // 遍历扫描区域行
                            int qRows = qArr.GetLength(0);
                            for (int qi = 1; qi <= qRows; qi++)
                            {
                                // 获取第 1 列和第 2 列文本
                                string c1 = Convert.ToString(qArr[qi, 1])?.Trim() ?? "";
                                string c2 = Convert.ToString(qArr[qi, 2])?.Trim() ?? "";
                                // 命中报价人关键字
                                if (c1.Contains("报价人") || c2.Contains("报价人"))
                                {
                                    quoterRow = startScanQuoter + qi - 1;
                                    break;
                                }
                            }
                        }
                    }
                    catch { }
                }

                // 若未在中间探测到，尝试在 minDetRow - 4 基准位置校验
                if (quoterRow <= 0 && minDetRow > 5)
                {
                    quoterRow = minDetRow - 4;
                }

                // 6. 若定位到有效报价人行，回填联动公式
                if (quoterRow > 0)
                {
                    try
                    {
                        // 报价人姓名连接公式
                        catSheet.Range[$"A{quoterRow}"].Formula = "=CONCATENATE(\"报价人：\",项目信息!B8)";
                        // 创建日期连接公式
                        catSheet.Range[$"H{quoterRow}"].Formula = "=项目信息!B9";
                        // 企业单位名称落款公式
                        catSheet.Range[$"A{quoterRow + 1}"].Formula = "=T(项目信息!$B$22)";
                        // 企业英文名称落款公式
                        catSheet.Range[$"A{quoterRow + 2}"].Formula = "=T(项目信息!$B$23)";
                    }
                    catch { }
                }
            }
            catch (Exception exAlignSheet)
            {
                // 记录自愈分类表自身公式异常日志
                LogHelper.WriteLog($"[AlignCategorySheetToProjectInfo] 异常: {exAlignSheet.Message}");
            }
        }

        /// <summary>
        /// 对齐单个分类工作表与【项目信息】主表汇总行
        /// 若在【项目信息】中未登记则在小计前插入新行并注册，若已登记则校准 A~H 公式及正反向超链接
        /// </summary>
        /// <param name="targetWb">目标工作簿 COM 实例</param>
        /// <param name="categorySheetName">分类工作表名称</param>
        public static void AlignProjectInfoCategory(dynamic targetWb, string categorySheetName, bool healColumnAStyles = false)
        {
            // 参数有效性校验
            if (targetWb == null || string.IsNullOrWhiteSpace(categorySheetName)) return;

            try
            {
                // 尝试提取【项目信息】工作表
                dynamic infoSheet = null;
                try { infoSheet = targetWb.Sheets["项目信息"]; } catch { }
                if (infoSheet == null) return;

                // 尝试提取目标分类工作表
                dynamic catSheet = null;
                try { catSheet = targetWb.Sheets[categorySheetName]; } catch { }
                if (catSheet == null) return;

                // 读取配置中分类汇总起始物理行号与最大扫描行数
                var cfg = ConfigManager.Instance.Current.Excel;
                int startRow = cfg.ProjectInfoCategorySummaryStartRow;
                int maxScan = cfg.ProjectInfoCategorySummaryMaxScanRows;
                int headerRowIndex = startRow - 1;

                // 寻找该分类表在【项目信息】中的对应行或空闲行
                int targetRow = -1;
                int subtotalRow = -1;

                // 扫描项目信息分类汇总区
                for (int r = startRow; r < startRow + maxScan; r++)
                {
                    // 读取 B 列单元格值与公式
                    string cellBVal = Convert.ToString(infoSheet.Cells[r, 2].Value)?.Trim() ?? "";
                    string cellBFormula = Convert.ToString(infoSheet.Cells[r, 2].Formula)?.Trim() ?? "";

                    // 若命中“小计”行，记录小计物理行号并终止向下扫描
                    if (cellBVal.Contains("小计"))
                    {
                        subtotalRow = r;
                        break;
                    }

                    // 1. 判断是否直接匹配分类名称
                    if (string.Equals(cellBVal, categorySheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        targetRow = r;
                        break;
                    }

                    // 2. 检查 A 列或 B 列超链接 SubAddress 是否指向该分类表
                    try
                    {
                        dynamic aCell = infoSheet.Cells[r, 1];
                        if (aCell.Hyperlinks != null && aCell.Hyperlinks.Count > 0)
                        {
                            string subAddr = Convert.ToString(aCell.Hyperlinks[1].SubAddress) ?? "";
                            if (subAddr.Contains($"'{categorySheetName}'") || subAddr.Contains($"{categorySheetName}!"))
                            {
                                targetRow = r;
                                break;
                            }
                        }
                    }
                    catch { }

                    // 3. 检查 B 列公式是否包含该表名
                    if (cellBFormula.Contains($"'{categorySheetName}'!") || cellBFormula.Contains($"{categorySheetName}!"))
                    {
                        targetRow = r;
                        break;
                    }

                    // 4. 若遇到空白行且尚无目标行，且未记录首个可用空白行
                    if (string.IsNullOrEmpty(cellBVal) && targetRow == -1)
                    {
                        // 预选该空白行
                        targetRow = r;
                    }
                }

                // 若未在既有行中找到，且已检测到小计行：在小计行前插入一行
                if (targetRow == -1 && subtotalRow > 0)
                {
                    // 在小计行前插入物理行
                    infoSheet.Rows[subtotalRow].Insert(-4121);
                    targetRow = subtotalRow;
                }
                else if (targetRow == -1)
                {
                    // 若连小计行都未探测到，直接采用 startRow 兜底
                    targetRow = startRow;
                }

                // 动态探测该分类表顶部汇总表的三元组行 (显式传 object 避免 DLR 动态分派)
                (int catSubtotalRow, int totRow, int minDetRow) = FindCategorySheetTopSummaryRows((object)catSheet);
                if (totRow <= 0)
                {
                    // 规则 9: 未探测到合计行直接前端报错提醒，杜绝假兜底导致公式引用错误
                    string errMsg = $"分类表【{categorySheetName}】顶部汇总区未找到【合计】行，无法计算并对齐主表公式！请先检查规范表格。";
                    LogHelper.WriteLog($"[AlignProjectInfoCategory] {errMsg}");
                    System.Windows.Forms.MessageBox.Show(errMsg, "分类表格式异常", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                // 1. 规范化 A 列：原地更新/挂载超链接指向分类表 A1，写入序号公式并保护居中与虚线边框
                try
                {
                    int styleTemplateRow = FindProjectInfoSummaryStyleTemplateRow(infoSheet, startRow, subtotalRow > startRow ? subtotalRow : startRow + maxScan, excludeRow: targetRow);
                    SetProjectInfoSummaryAHyperlink(infoSheet, targetRow, categorySheetName, headerRowIndex, styleTemplateRow);
                }
                catch { }

                // 2. 规范化 B 列：仅当存在残留超链接时删除，写入动态工作表名称公式
                try
                {
                    dynamic bCell = infoSheet.Range[$"B{targetRow}"];
                    if (bCell.Hyperlinks != null && bCell.Hyperlinks.Count > 0)
                    {
                        bCell.Hyperlinks.Delete();
                    }
                }
                catch { }
                // 写入动态工作表名公式 --硬编码: Excel公式函数名--
                infoSheet.Cells[targetRow, 2].Formula = $"=MID(CELL(\"filename\",'{categorySheetName}'!$A$1),FIND(\"]\",CELL(\"filename\",'{categorySheetName}'!$A$1))+1,31)";

                // 3. 规范化 C~H 列联动公式
                try
                {
                    // 确定小计行物理行号 (动态适配，若无小计行退至合计行)
                    int subRow = catSubtotalRow > 0 ? catSubtotalRow : totRow;
                    // C 列数量公式：动态直连 totRow 与 subRow
                    infoSheet.Cells[targetRow, 3].Formula = $"=IF(H{targetRow}=\"箱变\",'{categorySheetName}'!F{totRow},'{categorySheetName}'!F{subRow}*IF('{categorySheetName}'!F{totRow}=\"\",1,'{categorySheetName}'!F{totRow}))";
                    // D 列销售总价公式：动态直连 H{totRow}
                    infoSheet.Cells[targetRow, 4].Formula = $"=ROUND('{categorySheetName}'!H{totRow},2)";
                    // E 列成本总价公式：动态直连 J{totRow}
                    infoSheet.Cells[targetRow, 5].Formula = $"=ROUND('{categorySheetName}'!J{totRow},2)";
                    // F 列毛利公式
                    infoSheet.Cells[targetRow, 6].Formula = $"=ROUND((D{targetRow}-E{targetRow}),2)";
                    // G 列毛利率公式 (防除以 0 保护)
                    infoSheet.Cells[targetRow, 7].Formula = $"=IF(D{targetRow}=0,0,F{targetRow}/D{targetRow})";
                    // H 列属性判断公式 (箱变/常规)
                    infoSheet.Cells[targetRow, 8].Formula = $"=IF(OR(ISNUMBER(FIND(\"箱变\",B{targetRow}))=TRUE,ISNUMBER(FIND(\"欧变\",B{targetRow}))=TRUE,ISNUMBER(FIND(\"美变\",B{targetRow}))=TRUE,ISNUMBER(FIND(\"KVA\",UPPER(B{targetRow})))=TRUE,ISNUMBER(FIND(\"箱式变电\",B{targetRow}))=TRUE),\"箱变\",\"常规\")";
                }
                catch { }

                // 4. 双向自愈：同步规范化分类明细表内部关联【项目信息】的全部表头、合计行与表尾公式及反向超链接
                AlignCategorySheetToProjectInfo(targetWb, catSheet, categorySheetName, targetRow, totRow, minDetRow);

                // 4.5 仅在显式修复模式下，顺手治愈【项目信息】汇总区 A 列历史错乱的对齐与边框样式
                if (healColumnAStyles)
                {
                    int healEndRow = subtotalRow;
                    if (healEndRow <= startRow)
                    {
                        for (int r = startRow; r < startRow + maxScan; r++)
                        {
                            string cellBVal = Convert.ToString(infoSheet.Cells[r, 2].Value)?.Trim() ?? "";
                            string cellBText = "";
                            try { cellBText = Convert.ToString(infoSheet.Cells[r, 2].Text)?.Trim() ?? ""; } catch { }
                            if (cellBVal.Contains("小计") || cellBText.Contains("小计"))
                            {
                                healEndRow = r;
                                break;
                            }
                        }
                    }
                    if (healEndRow > startRow)
                    {
                        HealProjectInfoColumnAStyles(infoSheet, startRow, healEndRow);
                    }
                }

                // 5. 强制刷新项目分类白名单缓存
                Tool.InvalidateProjectCategorySheetCache();
            }
            catch (Exception ex)
            {
                // 记录对齐单表异常日志
                LogHelper.WriteLog($"[AlignProjectInfoCategory] 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 全量深度双向对齐【项目信息】主表与工作簿中的所有分类工作表
        /// 1. 扫描工作簿中所有非保留分类表
        /// 2. 识别并整行物理删除【项目信息】中的孤立死链残留行与 #REF! 错误行
        /// 3. 为未登记的有效分类表在小计前插入新行并注册
        /// 4. 全量规范化每一行的 A~H 公式、正向超链接与分类表 A5 反向超链接
        /// 5. 刷新小计行包裹范围与内存白名单缓存
        /// </summary>
        /// <param name="targetWb">目标工作簿 COM 实例</param>
        /// <returns>成功对齐的分类表总数</returns>
        public static int AlignProjectInfoAllCategories(dynamic targetWb, bool healColumnAStyles = false)
        {
            // 校验工作簿入参有效性
            if (targetWb == null) return 0;

            try
            {
                // 尝试获取【项目信息】工作表
                dynamic infoSheet = null;
                try { infoSheet = targetWb.Sheets["项目信息"]; } catch { }
                if (infoSheet == null) return 0;

                // 收集工作簿中现存的所有有效分类工作表 (按物理标签顺序，静默排除保留表、极深隐藏表及无顶部合计行的非分类表如 Sheet1)
                var validCategoryEntries = new List<(string SheetName, dynamic Sheet, int CatSubtotalRow, int TotRow, int MinDetRow)>();
                foreach (dynamic ws in targetWb.Worksheets)
                {
                    string wsName = Convert.ToString(ws.Name)?.Trim() ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(wsName) || Tool.IsReservedOrReportSheet(wsName)) continue;

                    // 排除极深隐藏模板表 (xlSheetVeryHidden = 2)
                    bool isVeryHidden = false;
                    try { isVeryHidden = Convert.ToInt32(ws.Visible) == 2; } catch { }
                    if (isVeryHidden) continue;

                    // 预检顶部汇总三元组：非分类表（如用户自建 Sheet1）静默跳过，绝不占行
                    (int catSubtotalRow, int totRow, int minDetRow) = FindCategorySheetTopSummaryRows((object)ws);
                    if (totRow <= 0) continue;

                    validCategoryEntries.Add((wsName, ws, catSubtotalRow, totRow, minDetRow));
                }

                // 读取配置中分类汇总起始物理行号与最大扫描数
                var cfg = ConfigManager.Instance.Current.Excel;
                int startRow = cfg.ProjectInfoCategorySummaryStartRow;
                int maxScan = cfg.ProjectInfoCategorySummaryMaxScanRows;
                int headerRowIndex = startRow - 1;

                // 第一阶段：扫描定位【小计】汇总行的物理行号 (杜绝误判死链删行)
                int currentSubtotalRow = -1;
                for (int r = startRow; r < startRow + maxScan; r++)
                {
                    string cellBVal = Convert.ToString(infoSheet.Cells[r, 2].Value)?.Trim() ?? "";
                    string cellBText = "";
                    try { cellBText = Convert.ToString(infoSheet.Cells[r, 2].Text)?.Trim() ?? ""; } catch { }
                    if (cellBVal.Contains("小计") || cellBText.Contains("小计"))
                    {
                        currentSubtotalRow = r;
                        break;
                    }
                }

                // 第二阶段：槽位容量保护，仅当有效分类表总数超出可用槽位时才在小计行前插入新行
                if (currentSubtotalRow > startRow)
                {
                    int availableSlots = currentSubtotalRow - startRow;
                    int neededSlots = validCategoryEntries.Count - availableSlots;
                    for (int i = 0; i < neededSlots; i++)
                    {
                        infoSheet.Rows[currentSubtotalRow].Insert(-4121);
                        currentSubtotalRow++;
                    }
                }

                // 寻找汇总区内样式完好的基准行（优先取未动过的预留空行或首行），用于保护 A 列居中与虚线边框
                int styleTemplateRow = FindProjectInfoSummaryStyleTemplateRow(infoSheet, startRow, currentSubtotalRow > startRow ? currentSubtotalRow : startRow + maxScan);

                // 第三阶段：全量紧凑格式化并对齐每一个有效分类汇总行
                int currentRow = startRow;
                int alignedCount = 0;
                foreach (var entry in validCategoryEntries)
                {
                    string sheetName = entry.SheetName;
                    dynamic catSheet = entry.Sheet;
                    int catSubtotalRow = entry.CatSubtotalRow;
                    int totRow = entry.TotRow;
                    int minDetRow = entry.MinDetRow;

                    // 1. 规范化 A 列序号公式与正向超链接（原地更新并保护居中与虚线边框）
                    try
                    {
                        SetProjectInfoSummaryAHyperlink(infoSheet, currentRow, sheetName, headerRowIndex, styleTemplateRow);
                    }
                    catch { }

                    // 2. 规范化 B 列工作表名动态公式 (仅存在超链接时清理)
                    try
                    {
                        dynamic bCell = infoSheet.Range[$"B{currentRow}"];
                        if (bCell.Hyperlinks != null && bCell.Hyperlinks.Count > 0)
                        {
                            bCell.Hyperlinks.Delete();
                        }
                    }
                    catch { }
                    infoSheet.Cells[currentRow, 2].Formula = $"=MID(CELL(\"filename\",'{sheetName}'!$A$1),FIND(\"]\",CELL(\"filename\",'{sheetName}'!$A$1))+1,31)";

                    // 3. 规范化 C~H 列动态联动公式
                    try
                    {
                        int subRow = catSubtotalRow > 0 ? catSubtotalRow : totRow;
                        infoSheet.Cells[currentRow, 3].Formula = $"=IF(H{currentRow}=\"箱变\",'{sheetName}'!F{totRow},'{sheetName}'!F{subRow}*IF('{sheetName}'!F{totRow}=\"\",1,'{sheetName}'!F{totRow}))";
                        infoSheet.Cells[currentRow, 4].Formula = $"=ROUND('{sheetName}'!H{totRow},2)";
                        infoSheet.Cells[currentRow, 5].Formula = $"=ROUND('{sheetName}'!J{totRow},2)";
                        infoSheet.Cells[currentRow, 6].Formula = $"=ROUND((D{currentRow}-E{currentRow}),2)";
                        infoSheet.Cells[currentRow, 7].Formula = $"=IF(D{currentRow}=0,0,F{currentRow}/D{currentRow})";
                        infoSheet.Cells[currentRow, 8].Formula = $"=IF(OR(ISNUMBER(FIND(\"箱变\",B{currentRow}))=TRUE,ISNUMBER(FIND(\"欧变\",B{currentRow}))=TRUE,ISNUMBER(FIND(\"美变\",B{currentRow}))=TRUE,ISNUMBER(FIND(\"KVA\",UPPER(B{currentRow})))=TRUE,ISNUMBER(FIND(\"箱式变电\",B{currentRow}))=TRUE),\"箱变\",\"常规\")";
                    }
                    catch { }

                    // 4. 双向自愈：同步规范化分类明细表内部关联【项目信息】的全部表头、合计行与表尾公式及反向超链接
                    AlignCategorySheetToProjectInfo(targetWb, catSheet, sheetName, currentRow, totRow, minDetRow);

                    currentRow++;
                    alignedCount++;
                }

                // 第四阶段：规范化并完整保留分类表后方直到小计行的预留空行 (杜绝删除空行，且仅在有超链接时清理并还原 A 列样式)
                if (currentSubtotalRow > currentRow)
                {
                    for (int r = currentRow; r < currentSubtotalRow; r++)
                    {
                        try
                        {
                            ClearProjectInfoSummaryRowPreserveStyle(infoSheet, r, headerRowIndex, styleTemplateRow, writeSeqFormula: true);
                        }
                        catch { }
                    }
                }

                // 第五阶段：仅在显式修复模式下，全量治愈汇总区所有行（含历史损坏旧行）的 A 列居中与虚线边框样式
                if (healColumnAStyles && currentSubtotalRow > startRow)
                {
                    HealProjectInfoColumnAStyles(infoSheet, startRow, currentSubtotalRow);
                }

                // 第六阶段：刷新项目分类工作表白名单缓存
                Tool.InvalidateProjectCategorySheetCache();

                return alignedCount;
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[AlignProjectInfoAllCategories] 全局对齐异常: {ex.Message}");
                return 0;
            }
        }

        /// <summary>
        /// 在【项目信息】分类汇总区寻找样式完好的基准行（优先取未挂载超链接且居中带下边框的预留空行，回退首行）
        /// </summary>
        private static int FindProjectInfoSummaryStyleTemplateRow(dynamic infoSheet, int startRow, int subtotalRow, int excludeRow = -1)
        {
            const int xlCenter = -4108;
            const int xlEdgeBottom = 9;
            const int xlLineStyleNone = -4142;

            try
            {
                int endRow = subtotalRow > startRow ? subtotalRow : startRow + 15;
                // 1. 优先从底部预留空行向上找：无超链接、居中且带底边框的行（最接近母版原貌）
                for (int r = endRow - 1; r >= startRow; r--)
                {
                    if (r == excludeRow) continue;
                    try
                    {
                        dynamic cellA = infoSheet.Cells[r, 1];
                        bool hasHl = cellA.Hyperlinks != null && cellA.Hyperlinks.Count > 0;
                        if (hasHl) continue;
                        int hAlign = Convert.ToInt32(cellA.HorizontalAlignment);
                        int bottomStyle = Convert.ToInt32(cellA.Borders[xlEdgeBottom].LineStyle);
                        if (hAlign == xlCenter && bottomStyle != xlLineStyleNone)
                        {
                            return r;
                        }
                    }
                    catch { }
                }

                // 2. 回退：查找任一居中且带底边框的行（如第 1 个分类行）
                for (int r = startRow; r < endRow; r++)
                {
                    if (r == excludeRow) continue;
                    try
                    {
                        dynamic cellA = infoSheet.Cells[r, 1];
                        int hAlign = Convert.ToInt32(cellA.HorizontalAlignment);
                        int bottomStyle = Convert.ToInt32(cellA.Borders[xlEdgeBottom].LineStyle);
                        if (hAlign == xlCenter && bottomStyle != xlLineStyleNone)
                        {
                            return r;
                        }
                    }
                    catch { }
                }

                // 3. 再回退：任一水平居中的行
                for (int r = startRow; r < endRow; r++)
                {
                    if (r == excludeRow) continue;
                    try
                    {
                        if (Convert.ToInt32(infoSheet.Cells[r, 1].HorizontalAlignment) == xlCenter)
                        {
                            return r;
                        }
                    }
                    catch { }
                }
            }
            catch { }

            return -1;
        }

        /// <summary>
        /// 捕获单个单元格的对齐与四边边框快照，用于在 Hyperlinks.Add/Delete 破坏样式后原地还原
        /// </summary>
        private sealed class CellBoxStyleSnapshot
        {
            public object? HorizontalAlignment;
            public object? VerticalAlignment;
            public (int Edge, object? LineStyle, object? Weight, object? Color)[] Borders = Array.Empty<(int, object?, object?, object?)>();
            public object? FontName;
            public object? FontSize;
            public object? FontColor;
            public bool FontBold;
            public bool SourceHasHyperlink;
        }

        private static CellBoxStyleSnapshot? CaptureCellBoxStyle(dynamic cell)
        {
            try
            {
                int[] edges = { 7, 8, 9, 10 }; // xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight
                var borders = new (int, object?, object?, object?)[edges.Length];
                for (int i = 0; i < edges.Length; i++)
                {
                    dynamic b = cell.Borders[edges[i]];
                    borders[i] = (edges[i], b.LineStyle, b.Weight, b.Color);
                }

                bool hasHl = false;
                try { hasHl = cell.Hyperlinks != null && cell.Hyperlinks.Count > 0; } catch { }

                return new CellBoxStyleSnapshot
                {
                    HorizontalAlignment = cell.HorizontalAlignment,
                    VerticalAlignment = cell.VerticalAlignment,
                    Borders = borders,
                    FontName = cell.Font.Name,
                    FontSize = cell.Font.Size,
                    FontColor = cell.Font.Color,
                    FontBold = Convert.ToBoolean(cell.Font.Bold),
                    SourceHasHyperlink = hasHl
                };
            }
            catch
            {
                return null;
            }
        }

        private static void RestoreCellBoxStyle(dynamic targetCell, CellBoxStyleSnapshot? snapshot, bool restorePlainFont)
        {
            const int xlCenter = -4108;
            const int xlLineStyleNone = -4142;
            const int xlUnderlineStyleNone = -4142;
            const int xlColorIndexAutomatic = -4105;

            try
            {
                if (snapshot != null)
                {
                    try { targetCell.HorizontalAlignment = snapshot.HorizontalAlignment; } catch { }
                    try { targetCell.VerticalAlignment = snapshot.VerticalAlignment; } catch { }

                    foreach (var (edge, lineStyle, weight, color) in snapshot.Borders)
                    {
                        try
                        {
                            dynamic b = targetCell.Borders[edge];
                            b.LineStyle = lineStyle;
                            if (lineStyle != null && Convert.ToInt32(lineStyle) != xlLineStyleNone)
                            {
                                if (weight != null) b.Weight = weight;
                                if (color != null) b.Color = color;
                            }
                        }
                        catch { }
                    }

                    if (restorePlainFont)
                    {
                        try
                        {
                            if (snapshot.FontName != null) targetCell.Font.Name = snapshot.FontName;
                            if (snapshot.FontSize != null) targetCell.Font.Size = snapshot.FontSize;
                            targetCell.Font.Bold = snapshot.FontBold;
                            targetCell.Font.Underline = xlUnderlineStyleNone;
                            if (!snapshot.SourceHasHyperlink && snapshot.FontColor != null)
                            {
                                targetCell.Font.Color = snapshot.FontColor;
                            }
                            else
                            {
                                targetCell.Font.ColorIndex = xlColorIndexAutomatic;
                            }
                        }
                        catch { }
                    }
                    else
                    {
                        // 保留超链接蓝字与下划线，但同步字号与字体名称，防止 Hyperlinks.Add 切换字体
                        try
                        {
                            if (snapshot.FontName != null) targetCell.Font.Name = snapshot.FontName;
                            if (snapshot.FontSize != null) targetCell.Font.Size = snapshot.FontSize;
                        }
                        catch { }
                    }
                }
                else
                {
                    // 兜底保障至少水平居中
                    try { targetCell.HorizontalAlignment = xlCenter; } catch { }
                    if (restorePlainFont)
                    {
                        try
                        {
                            targetCell.Font.Underline = xlUnderlineStyleNone;
                            targetCell.Font.ColorIndex = xlColorIndexAutomatic;
                        }
                        catch { }
                    }
                }
            }
            catch { }
        }

        /// <summary>
        /// 为【项目信息】汇总行 A 列设置/原地更新分类跳转超链接并写入序号公式，避免 Hyperlinks.Add 破坏居中与虚线边框
        /// </summary>
        private static void SetProjectInfoSummaryAHyperlink(dynamic infoSheet, int row, string categorySheetName, int headerRowIndex, int templateRow = -1)
        {
            dynamic aCell = infoSheet.Range[$"A{row}"];
            string subAddress = $"'{categorySheetName}'!A1";
            const string screenTip = "点击进入本分类报价清单";

            if (aCell.Hyperlinks != null && aCell.Hyperlinks.Count > 0)
            {
                // 已有超链接时直接原地更新 SubAddress，不触发 Excel 样式重置
                dynamic existingHl = aCell.Hyperlinks[1];
                existingHl.Address = "";
                existingHl.SubAddress = subAddress;
                existingHl.ScreenTip = screenTip;
            }
            else
            {
                // 新增超链接前优先抓取当前行（或模板行）的居中与边框快照，新增后立即还原
                CellBoxStyleSnapshot? snap = templateRow > 0
                    ? CaptureCellBoxStyle(infoSheet.Range[$"A{templateRow}"])
                    : CaptureCellBoxStyle(aCell);

                infoSheet.Hyperlinks.Add(
                    Anchor: aCell,
                    Address: "",
                    SubAddress: subAddress,
                    ScreenTip: screenTip
                );

                RestoreCellBoxStyle(aCell, snap, restorePlainFont: false);
            }

            infoSheet.Cells[row, 1].Formula = $"=ROW()-ROW(A${headerRowIndex})";
        }

        /// <summary>
        /// 清理【项目信息】汇总行内容与超链接，保护物理行并避免 Hyperlinks.Delete() 破坏 A 列居中与虚线边框
        /// </summary>
        private static void ClearProjectInfoSummaryRowPreserveStyle(dynamic infoSheet, int row, int headerRowIndex, int templateRow = -1, bool writeSeqFormula = false)
        {
            dynamic aCell = infoSheet.Range[$"A{row}"];
            bool aHasHyperlink = false;
            try { aHasHyperlink = aCell.Hyperlinks != null && aCell.Hyperlinks.Count > 0; } catch { }

            if (aHasHyperlink)
            {
                CellBoxStyleSnapshot? snap = templateRow > 0
                    ? CaptureCellBoxStyle(infoSheet.Range[$"A{templateRow}"])
                    : CaptureCellBoxStyle(aCell);

                aCell.Hyperlinks.Delete();
                RestoreCellBoxStyle(aCell, snap, restorePlainFont: true);
            }

            if (writeSeqFormula)
            {
                infoSheet.Cells[row, 1].Formula = $"=ROW()-ROW(A${headerRowIndex})";
            }

            // 清空 B~H 列内容，仅当存在残留超链接时才删除超链接，避免无谓触发样式重置
            dynamic bhRange = infoSheet.Range[$"B{row}:H{row}"];
            bhRange.ClearContents();
            try
            {
                if (bhRange.Hyperlinks != null && bhRange.Hyperlinks.Count > 0)
                {
                    bhRange.Hyperlinks.Delete();
                }
            }
            catch { }
        }

        /// <summary>
        /// 仅在显式修复模式下调用：以模板完好行为基准，全量治愈【项目信息】分类汇总区 A 列历史错乱的居中与虚线边框
        /// </summary>
        private static void HealProjectInfoColumnAStyles(dynamic infoSheet, int startRow, int subtotalRow)
        {
            if (infoSheet == null || subtotalRow <= startRow) return;

            try
            {
                int templateRow = FindProjectInfoSummaryStyleTemplateRow(infoSheet, startRow, subtotalRow);
                if (templateRow <= 0) return;

                CellBoxStyleSnapshot? snap = CaptureCellBoxStyle(infoSheet.Range[$"A{templateRow}"]);
                if (snap == null) return;

                for (int r = startRow; r < subtotalRow; r++)
                {
                    if (r == templateRow) continue;
                    try
                    {
                        dynamic aCell = infoSheet.Range[$"A{r}"];
                        bool hasHl = aCell.Hyperlinks != null && aCell.Hyperlinks.Count > 0;
                        RestoreCellBoxStyle(aCell, snap, restorePlainFont: !hasHl);
                    }
                    catch { }
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[HealProjectInfoColumnAStyles] 修复 A 列样式异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 公共通用方法：自愈并规范化【项目信息】工作表中的分类汇总超链接与公式结构
        /// 内部全量委托 AlignProjectInfoAllCategories 深度双向对齐
        /// </summary>
        /// <param name="targetWb">目标工作簿 COM 实例</param>
        public static void NormalizeCategorySummaryLinks(dynamic targetWb)
        {
            if (targetWb == null) return;
            // 全面调用全量双向对齐方法
            AlignProjectInfoAllCategories(targetWb);
        }

        /// <summary>
        /// 从超链接 SubAddress 字符串中安全提取匹配的工作表名称
        /// </summary>
        /// <param name="subAddr">超链接子地址</param>
        /// <param name="sheetNames">有效工作表名称集合</param>
        /// <returns>匹配的工作表名称</returns>
        private static string ExtractSheetNameFromSubAddress(string subAddr, List<string> sheetNames)
        {
            if (string.IsNullOrWhiteSpace(subAddr) || sheetNames == null) return string.Empty;
            // 常见格式: '分类1'!A1 或 分类1!A1
            string clean = subAddr.Split('!')[0].Trim('\'', ' ');
            return sheetNames.FirstOrDefault(s => string.Equals(s, clean, StringComparison.OrdinalIgnoreCase)) ?? string.Empty;
        }

        /// <summary>
        /// 选项 A: 为分类工作表的 A5 单元格 ("项目名称：") 挂载反向超链接，精准跳转回【项目信息】该分类对应的汇总行
        /// 具备就地更新与防空保护，杜绝重复创建导致的 COM 泄漏
        /// </summary>
        /// <param name="targetWb">目标工作簿 COM 实例</param>
        /// <param name="categorySheetName">分类工作表名称</param>
        /// <param name="targetInfoRow">【项目信息】中该分类对应的汇总行物理行号</param>
        public static void SetCategorySheetBackHyperlink(dynamic targetWb, string categorySheetName, int targetInfoRow)
        {
            // 校验工作簿与分类名称参数有效性
            if (targetWb == null || string.IsNullOrWhiteSpace(categorySheetName) || targetInfoRow <= 0) return;

            try
            {
                // 获取分类工作表 COM 实例
                dynamic catSheet = null;
                try { catSheet = targetWb.Sheets[categorySheetName]; } catch { }
                if (catSheet == null) return;

                // 提取 A5 单元格 (项目名称: 标签单元格)
                dynamic a5Cell = catSheet.Range["A5"];
                // 目标跳转子地址：指向【项目信息】中该分类对应的汇总行 A 列单元格
                string targetSubAddress = $"'项目信息'!A{targetInfoRow}";
                string screenTip = "点击返回【项目信息】汇总行"; // --硬编码: 屏幕提示文本--

                // 若 A5 单元格已存在超链接，就地更新 SubAddress 与 ScreenTip，保留已有样式与动态公式
                if (a5Cell.Hyperlinks != null && a5Cell.Hyperlinks.Count > 0)
                {
                    dynamic hl = a5Cell.Hyperlinks[1];
                    hl.SubAddress = targetSubAddress;
                    hl.ScreenTip = screenTip;
                    // 注意：绝不可赋值 hl.TextToDisplay，否则 Excel COM 会强制将单元格公式抹除为纯静态文本
                }
                else
                {
                    // 挂载新超链接（不传 TextToDisplay 参数，确保 100% 保护 A5 单元格原有的 CONCATENATE 动态公式）
                    catSheet.Hyperlinks.Add(
                        Anchor: a5Cell,
                        Address: "",
                        SubAddress: targetSubAddress,
                        ScreenTip: screenTip
                    );
                }
            }
            catch (Exception exLink)
            {
                // 记录反向超链接挂载异常日志
                LogHelper.WriteLog($"绑定分类表【{categorySheetName}】A5 反向超链接异常: {exLink.Message}");
            }
        }

        /// <summary>
        /// 供 Ribbon 菜单调用的“合并分类”弹窗入口 (基于 WebView2 + Vue 3 的非模态交互窗口)
        /// </summary>
        public static void ShowMergeCategoryDialog()
        {
            try
            {
                // 获取当前正在运行的 Excel Application 接口 (安全调用)
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                // 校验工作簿是否已打开
                if (app == null || app.ActiveWorkbook == null)
                {
                    // 提示用户必须先打开工作簿
                    System.Windows.Forms.MessageBox.Show(
                        "请先打开或新建一个报价项目工作簿！",
                        "系统提示",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Information);
                    return;
                }

                // 统一调用汇总展示分类明细方法统计有效分类工作表数量
                int catCount = GetCategorySheetsWithCabinetCount().Count;

                // 规则 9 守门：必须至少存在 2 个分类工作表才能进行合并
                if (catCount < 2)
                {
                    // 弹出拦截提示
                    System.Windows.Forms.MessageBox.Show(
                        "当前项目至少需要存在 2 个有效的分类工作表才能进行合并！",
                        "系统提示",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Warning);
                    return;
                }

                // 以统一非模态方式展示合并分类窗口
                ShowModelessForm(ref _mergeCategoryFormInstance, () => new Forms.MergeCategoryForm());
            }
            catch (Exception ex)
            {
                // 记录打开合并分类窗口异常日志
                LogHelper.WriteLog($"弹出合并分类窗口异常: {ex.Message}");
                // 弹出异常提示
                System.Windows.Forms.MessageBox.Show(
                    $"弹出合并分类窗口失败: {ex.Message}",
                    "系统提示",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 获取工作簿中所有有效分类的简要统计数据与推荐选项 (供前端合并界面渲染)
        /// </summary>
        /// <returns>合并分类初始化响应模型</returns>
        public static MergeCategoryInitResponse GetMergeCategoriesData()
        {
            // 初始化返回响应对象
            var response = new MergeCategoryInitResponse();

            try
            {
                // 获取 Excel COM Application 接口实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null || app.ActiveWorkbook == null) return response;

                dynamic wb = app.ActiveWorkbook;
                dynamic? activeSheet = app.ActiveSheet;
                string activeSheetName = Convert.ToString(activeSheet?.Name)?.Trim() ?? string.Empty;

                // 统一调用汇总展示分类明细方法获取全部有效分类工作表
                var summaryCategories = GetCategorySheetsWithCabinetCount();
                foreach (var cat in summaryCategories)
                {
                    string wsName = cat.SheetName?.Trim() ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(wsName)) continue;

                    // 按分类名定位工作表 COM 对象
                    dynamic? ws = null;
                    try { ws = wb.Worksheets[wsName]; } catch { }
                    if (ws == null) continue;

                    // 实例化单分类摘要 DTO
                    var item = new CategoryBriefSummaryDto
                    {
                        CategoryName = wsName
                    };

                    try
                    {
                        // 规则 8: 在操作/读取分类数据前，显式调用自愈函数纠正定义名称完整性
                        try { Tool.FixAndFillCabinetNamesForSheet(ws); } catch { }

                        // 获取工作表内所有有效箱柜分布集合
                        var validCabinets = Tool.GetSheetValidCabinets((object)ws, (object)wb);

                        // 规则 6 架构标准：直接从已识别的有效箱柜映射中提取物理汇总行号 (Cab_Sum_k 锚点)
                        // 彻底杜绝 minDetRow 猜测与 500 行硬编码截断，实现 100% 精确与箱柜一一对应
                        var orderedSumRows = validCabinets
                            .Select(c => c.Value.SumRow > 0 ? c.Value.SumRow : (c.Value.Sum != null ? Convert.ToInt32(c.Value.Sum.Row) : 0))
                            .Where(r => r >= 6)
                            .Distinct()
                            .OrderBy(r => r)
                            .ToList();

                        if (orderedSumRows.Count > 0)
                        {
                            // 确定顶部汇总物理行区间 (最小行至最大行)
                            int minSumRow = orderedSumRows.First();
                            int maxSumRow = orderedSumRows.Last();

                            // 规则 7: 根据实际箱柜汇总区间，一次性将 A 列至 H 列加载入内存二维数组 (0 次单格 COM 往返)
                            dynamic sumRange = ws.Range[$"A{minSumRow}:H{maxSumRow}"];
                            object[,] vals = (object[,])sumRange.Value2;

                            // 遍历每个箱柜的精准物理汇总行提取信息
                            foreach (int sRow in orderedSumRows)
                            {
                                int rIdx = sRow - minSumRow + 1;

                                // 提取 B 列(柜号) 与 C 列(设备名称)
                                string cabNo = Convert.ToString(vals[rIdx, 2])?.Trim() ?? "";
                                string cabName = Convert.ToString(vals[rIdx, 3])?.Trim() ?? "";

                                // 累加箱柜种类数 (每行代表一种箱柜型号)
                                item.CabinetTypeCount++;

                                // 提取 F 列台数数量 (若为空或非法数值默认按 1 台计)
                                double qty = 1.0;
                                try
                                {
                                    if (vals[rIdx, 6] != null)
                                    {
                                        double parsedQty = Convert.ToDouble(vals[rIdx, 6]);
                                        if (parsedQty > 0) qty = parsedQty;
                                    }
                                }
                                catch { }
                                // 累加设备总台数
                                item.TotalQuantity += qty;

                                // 提取柜号并追加至前端预览标签展示列表 (最多展示前 10 个)
                                string displayName = !string.IsNullOrWhiteSpace(cabNo) ? cabNo : cabName;
                                if (item.CabinetNames.Count < 10 && !string.IsNullOrWhiteSpace(displayName))
                                {
                                    item.CabinetNames.Add(displayName);
                                }

                                // 累计 H 列销售总价金额
                                try
                                {
                                    if (vals[rIdx, 8] != null) item.TotalPrice += Convert.ToDouble(vals[rIdx, 8]);
                                }
                                catch { }
                            }
                        }
                        else
                        {
                            // 兜底情况：若工作表尚未生成定义名称，从第 7 行开始向下扫描实质内容
                            dynamic used = ws.UsedRange;
                            int totalRows = used.Rows.Count;
                            if (totalRows >= 7)
                            {
                                dynamic scanRange = ws.Range[$"A7:H{Math.Min(totalRows, 300)}"];
                                object[,] vals = (object[,])scanRange.Value2;
                                int rowCount = vals.GetLength(0);
                                for (int r = 1; r <= rowCount; r++)
                                {
                                    string b = Convert.ToString(vals[r, 2])?.Trim() ?? "";
                                    string c = Convert.ToString(vals[r, 3])?.Trim() ?? "";
                                    if (string.IsNullOrWhiteSpace(b) && string.IsNullOrWhiteSpace(c)) continue;
                                    if (b.Contains("小计") || b.Contains("总计") || b.Contains("合计")) break;

                                    item.CabinetTypeCount++;
                                    double qty = 1.0;
                                    try { if (vals[r, 6] != null) qty = Convert.ToDouble(vals[r, 6]); } catch { }
                                    item.TotalQuantity += (qty > 0 ? qty : 1.0);
                                    if (item.CabinetNames.Count < 10) item.CabinetNames.Add(!string.IsNullOrWhiteSpace(b) ? b : c);
                                    try { if (vals[r, 8] != null) item.TotalPrice += Convert.ToDouble(vals[r, 8]); } catch { }
                                }
                            }
                        }

                        // 赋值兼顾兼容字段：若已统计出总台数则使用总台数，否则回退种类数
                        item.CabinetCount = item.TotalQuantity > 0 ? (int)Math.Round(item.TotalQuantity) : item.CabinetTypeCount;
                    }
                    catch (Exception exScan)
                    {
                        // 记录扫描单个分类异常容错日志
                        LogHelper.WriteLog($"扫描分类【{wsName}】摘要异常: {exScan.Message}");
                    }

                    // 加入分类列表集合
                    response.Categories.Add(item);
                }

                // 智能推导默认源分类与目标分类
                if (response.Categories.Count >= 2)
                {
                    // 若当前激活工作表在候选列表中，优先将其作为源分类
                    var matchedActive = response.Categories.FirstOrDefault(c => string.Equals(c.CategoryName, activeSheetName, StringComparison.OrdinalIgnoreCase));
                    if (matchedActive != null)
                    {
                        response.DefaultSourceCategory = matchedActive.CategoryName;
                        // 寻找除源分类外的第一个分类作为目标分类
                        var other = response.Categories.FirstOrDefault(c => !string.Equals(c.CategoryName, matchedActive.CategoryName, StringComparison.OrdinalIgnoreCase));
                        response.DefaultTargetCategory = other?.CategoryName ?? string.Empty;
                    }
                    else
                    {
                        // 默认取第 1 个作为源分类，第 2 个作为目标分类
                        response.DefaultSourceCategory = response.Categories[0].CategoryName;
                        response.DefaultTargetCategory = response.Categories[1].CategoryName;
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录数据提取异常日志
                LogHelper.WriteLog($"获取合并分类数据异常: {ex.Message}");
            }

            return response;
        }

        /// <summary>
        /// 核心业务引擎：执行合并分类 (将源分类工作表的所有箱柜明细追加合并到目标分类工作表末尾，并联动更新项目信息)
        /// </summary>
        /// <param name="request">合并分类请求参数</param>
        /// <param name="explicitApp">显式传递的 Excel COM Application 句柄 (可选)</param>
        /// <param name="progressCallback">进度更新委托回调 (百分比 0-100, 描述信息)</param>
        /// <returns>合并操作执行结果</returns>
        public static CategoryOperationResult MergeCategories(
            MergeCategoryRequest request,
            dynamic? explicitApp = null,
            Action<int, string>? progressCallback = null)
        {
            // 校验请求对象有效性
            if (request == null)
            {
                return new CategoryOperationResult { Success = false, Message = "合并分类请求参数不能为空！" };
            }

            string srcName = request.SourceCategoryName?.Trim() ?? string.Empty;
            string targetName = request.TargetCategoryName?.Trim() ?? string.Empty;

            // 规则 9 守门：参数非空与非同表校验
            if (string.IsNullOrWhiteSpace(srcName) || string.IsNullOrWhiteSpace(targetName))
            {
                return new CategoryOperationResult { Success = false, Message = "源分类与目标分类名称不能为空！" };
            }
            if (string.Equals(srcName, targetName, StringComparison.OrdinalIgnoreCase))
            {
                return new CategoryOperationResult { Success = false, Message = "源分类与目标分类不能是同一个工作表！" };
            }

            try
            {
                // 获取 Excel COM Application 接口实例
                dynamic? app = explicitApp ?? ExcelDnaSafeAccessor.GetApplication();
                if (app == null || app.ActiveWorkbook == null)
                {
                    return new CategoryOperationResult { Success = false, Message = "当前没有正在运行的项目工作簿！" };
                }

                dynamic wb = app.ActiveWorkbook;

                // 定位源分类工作表与目标分类工作表
                dynamic? srcSheet = null;
                dynamic? targetSheet = null;
                try { srcSheet = wb.Worksheets[srcName]; } catch { }
                try { targetSheet = wb.Worksheets[targetName]; } catch { }

                // 校验工作表真实存在性
                if (srcSheet == null)
                {
                    return new CategoryOperationResult { Success = false, Message = $"未找到源分类工作表【{srcName}】！" };
                }
                if (targetSheet == null)
                {
                    return new CategoryOperationResult { Success = false, Message = $"未找到目标分类工作表【{targetName}】！" };
                }

                int mergedCount = 0;

                // 统一接入 ExcelBatchScope（关闭屏幕刷新、告警、事件并切至手动计算，整次合并只在结束时触发 1 次全簿重算）
                using (new ExcelBatchScope((object)app, disableAlerts: true, manualCalculation: true))
                {
                    // 进度反馈：5% 开始预检
                    progressCallback?.Invoke(5, "正在校验分类工作表并执行规则自愈...");

                    // 1. 轻量预检：优先复用现有锚点，仅当未识别到箱柜时才执行全表自愈
                    var srcCabinets = Tool.GetSheetValidCabinets((object)srcSheet, (object)wb);
                    if (srcCabinets == null || srcCabinets.Count == 0)
                    {
                        Tool.FixAndFillCabinetNamesForSheet(srcSheet, forceRebuild: false);
                        Tool.PurgeGhostNamesForSheet(srcSheet);
                        Tool.InvalidateSheetCabinetsCache(srcName);
                        srcCabinets = Tool.GetSheetValidCabinets((object)srcSheet, (object)wb);
                    }

                    var targetValidCabinets = Tool.GetSheetValidCabinets((object)targetSheet, (object)wb);
                    if (targetValidCabinets == null || targetValidCabinets.Count == 0)
                    {
                        Tool.FixAndFillCabinetNamesForSheet(targetSheet, forceRebuild: false);
                        Tool.PurgeGhostNamesForSheet(targetSheet);
                        Tool.InvalidateSheetCabinetsCache(targetName);
                        targetValidCabinets = Tool.GetSheetValidCabinets((object)targetSheet, (object)wb);
                    }

                    // 2. 若源分类表完全为空 (无任何有效箱柜)
                    if (srcCabinets == null || srcCabinets.Count == 0)
                    {
                        if (request.DeleteSourceCategory)
                        {
                            RemoveProjectInfoCategorySummary(wb, srcName, normalizeAfter: false);
                            srcSheet.Delete();
                            NormalizeCategorySummaryLinks(wb);
                            Tool.InvalidateProjectCategorySheetCache();
                        }
                        progressCallback?.Invoke(100, "合并完成！");
                        return new CategoryOperationResult
                        {
                            Success = true,
                            Message = $"源分类【{srcName}】无任何箱柜明细，已完成合并处理！",
                            CategoryName = targetName
                        };
                    }

                    // 进度反馈：10% 读取数据
                    progressCallback?.Invoke(10, $"正在读取源分类【{srcName}】全部箱柜数据快照...");

                    // 3. 严格按源表物理汇总行顺序去重并排序
                    var orderedSrcCabinets = srcCabinets
                        .GroupBy(c => c.Value.SumRow > 0 ? c.Value.SumRow : (c.Value.Sum != null ? Convert.ToInt32(c.Value.Sum.Row) : 0))
                        .Where(g => g.Key > 0)
                        .Select(g => g.First())
                        .OrderBy(c => c.Value.SumRow > 0 ? c.Value.SumRow : (c.Value.Sum != null ? Convert.ToInt32(c.Value.Sum.Row) : 0))
                        .ToList();

                    // 4. 规则 7: 批量提取源表箱柜快照
                    var clips = new List<Models.CopiedCabinetContext>();
                    foreach (var pair in orderedSrcCabinets)
                    {
                        var clip = CaptureCabinetContext(app, srcSheet, wb, specificK: pair.Key, isCut: false);
                        if (clip != null)
                        {
                            clips.Add(clip);
                        }
                    }

                    if (clips.Count == 0)
                    {
                        return new CategoryOperationResult { Success = false, Message = $"从源分类【{srcName}】中未提取到有效的箱柜数据！" };
                    }

                    int totalClips = clips.Count;

                    // 5. 批量追加基线初始化
                    progressCallback?.Invoke(15, "正在准备目标分类表批量追加基准...");

                    var cfg = ConfigManager.Instance.Current.Excel;
                    CabinetPrefixConfig prefixes = cfg?.Prefixes ?? CabinetPrefixConfig.Default;
                    var (sumPrefix, detPrefix, subsumPrefix, tolsumPrefix) = prefixes;
                    int headerRows = cfg?.DetailHeaderRows > 0 ? cfg.DetailHeaderRows : 3;
                    int footerRows = cfg?.DetailFooterRows > 0 ? cfg.DetailFooterRows : 3;

                    int firstSumRow = DetermineTopSummaryInsertRow(app, targetSheet, targetValidCabinets ?? new List<KeyValuePair<int, Models.CabinetAnchorModel>>(), 0, appendToEnd: true);

                    int curInsertDetRow = Math.Max(1, (cfg?.CabDetRowIndex ?? 44) - headerRows);
                    var targetIndexes = Tool.FindStandardCategoryRowIndexes((object)targetSheet, -1);
                    if (targetIndexes.cabTolsumRow > 0 && targetIndexes.cabDetRow > 0)
                    {
                        curInsertDetRow = targetIndexes.cabTolsumRow + footerRows + 1;
                    }
                    else
                    {
                        int defDetRow = cfg?.CabDetRowIndex ?? 44;
                        curInsertDetRow = Math.Max(1, defDetRow - headerRows);
                    }

                    int startK = GetNextCabinetIndex(wb, targetSheet) - 1;
                    var newKs = new int[totalClips];
                    var keyMap = new Dictionary<int, int>();
                    for (int i = 0; i < totalClips; i++)
                    {
                        newKs[i] = ++startK;
                        if (clips[i].SourceCabinetK > 0 && clips[i].SourceCabinetK != newKs[i])
                        {
                            keyMap[clips[i].SourceCabinetK] = newKs[i];
                        }
                    }

                    // 6. 顶部汇总区：一次性插入全部 N 行（彻底消除循环内 N 次全表下推），并按连续段批量 Range.Copy 格式
                    progressCallback?.Invoke(25, $"正在批量插入 {totalClips} 行顶部汇总并复制格式...");
                    targetSheet.Rows[$"{firstSumRow}:{firstSumRow + totalClips - 1}"].Insert(-4121);
                    // 顶部一次性插入 totalClips 行后，底表明细基准指针一次性顺移 totalClips 行
                    curInsertDetRow += totalClips;

                    int runIdx = 0;
                    while (runIdx < totalClips)
                    {
                        int srcSumStart = clips[runIdx].SourceSumRow;
                        if (srcSumStart <= 0)
                        {
                            runIdx++;
                            continue;
                        }
                        int runEnd = runIdx;
                        while (runEnd + 1 < totalClips && clips[runEnd + 1].SourceSumRow == clips[runEnd].SourceSumRow + 1)
                        {
                            runEnd++;
                        }
                        try
                        {
                            dynamic srcSumBlock = srcSheet.Rows[$"{srcSumStart}:{clips[runEnd].SourceSumRow}"];
                            dynamic dstSumBlock = targetSheet.Rows[$"{firstSumRow + runIdx}:{firstSumRow + runEnd}"];
                            srcSumBlock.Copy(dstSumBlock);
                        }
                        catch (Exception exSumCopy)
                        {
                            LogHelper.WriteLog($"[MergeCategories] 批量复制汇总行格式异常: {exSumCopy.Message}");
                        }
                        runIdx = runEnd + 1;
                    }

                    // 单次二维数组清洗顶部新增汇总区公式
                    Tool.CleanRangeFormulasBatch(targetSheet.Rows[$"{firstSumRow}:{firstSumRow + totalClips - 1}"], srcName, keyMap);

                    // 单次二维数组批量回填顶部汇总区 A~F 列序号公式与箱柜基本属性
                    object[,] sumAF = new object[totalClips, 6];
                    for (int i = 0; i < totalClips; i++)
                    {
                        sumAF[i, 0] = "=ROW()-ROW(A$6)"; // --硬编码: 序号公式--
                        sumAF[i, 1] = clips[i].CabinetNo ?? "";
                        sumAF[i, 2] = clips[i].Name ?? "";
                        sumAF[i, 3] = clips[i].Model ?? "";
                        sumAF[i, 4] = clips[i].Unit ?? "";
                        sumAF[i, 5] = clips[i].Quantity;
                    }
                    targetSheet.Range[$"A{firstSumRow}:F{firstSumRow + totalClips - 1}"].Formula = sumAF;

                    // 7. 底表明细区：末尾追加免 Insert，按连续源明细块合并为极少次 Range.Copy 整块贴入
                    progressCallback?.Invoke(45, $"正在批量克隆 {totalClips} 台箱柜底表明细块...");
                    int firstDetRow = curInsertDetRow;
                    var dstDetStartRows = new int[totalClips];
                    var detailCopySucceeded = new bool[totalClips];

                    int detIdx = 0;
                    while (detIdx < totalClips)
                    {
                        var clip = clips[detIdx];
                        if (clip.Kind == Models.CabinetKind.NoDetail || clip.DetailBlockRowCount <= 0)
                        {
                            dstDetStartRows[detIdx] = 0;
                            detIdx++;
                            continue;
                        }

                        if (clip.SourceDetStartRow > 0 && clip.SourceDetEndRow >= clip.SourceDetStartRow)
                        {
                            int runStart = detIdx;
                            int runEnd = detIdx;
                            int runSrcStart = clip.SourceDetStartRow;
                            int runSrcEnd = clip.SourceDetEndRow;
                            int runDstStart = curInsertDetRow;

                            dstDetStartRows[runStart] = curInsertDetRow;
                            curInsertDetRow += clip.DetailBlockRowCount;

                            // 合并相邻且源行号连续的明细块，一次 Range.Copy 完成整段克隆
                            while (runEnd + 1 < totalClips)
                            {
                                var nextClip = clips[runEnd + 1];
                                if (nextClip.Kind == Models.CabinetKind.NoDetail || nextClip.DetailBlockRowCount <= 0) break;
                                if (nextClip.SourceDetStartRow != runSrcEnd + 1 || nextClip.SourceDetEndRow < nextClip.SourceDetStartRow) break;

                                runEnd++;
                                dstDetStartRows[runEnd] = curInsertDetRow;
                                runSrcEnd = nextClip.SourceDetEndRow;
                                curInsertDetRow += nextClip.DetailBlockRowCount;
                            }

                            try
                            {
                                dynamic srcDetailBlock = srcSheet.Rows[$"{runSrcStart}:{runSrcEnd}"];
                                dynamic dstDetailBlock = targetSheet.Rows[$"{runDstStart}:{curInsertDetRow - 1}"];
                                srcDetailBlock.Copy(dstDetailBlock);
                                for (int k = runStart; k <= runEnd; k++) detailCopySucceeded[k] = true;
                            }
                            catch (Exception exDetCopy)
                            {
                                LogHelper.WriteLog($"[MergeCategories] 批量 Range.Copy 明细块异常: {exDetCopy.Message}");
                            }

                            detIdx = runEnd + 1;
                        }
                        else
                        {
                            dstDetStartRows[detIdx] = curInsertDetRow;
                            curInsertDetRow += clip.DetailBlockRowCount;
                            detIdx++;
                        }
                    }

                    // 降级兜底：若有明细块复制失败，用快照数组补写
                    for (int i = 0; i < totalClips; i++)
                    {
                        var clip = clips[i];
                        if (clip.Kind == Models.CabinetKind.NoDetail || clip.DetailBlockRowCount <= 0) continue;
                        if (!detailCopySucceeded[i] && clip.DetailBlockValues != null && dstDetStartRows[i] > 0)
                        {
                            int rStart = dstDetStartRows[i];
                            int rEnd = rStart + clip.DetailBlockRowCount - 1;
                            dynamic detRange = targetSheet.Range[$"A{rStart}:Q{rEnd}"];
                            detRange.Value2 = clip.DetailBlockValues;
                            detRange.Formula = clip.DetailBlockFormulas;
                        }
                    }

                    // 单次二维数组批量清洗全部新增明细块公式（含跨表前缀剥离与全部旧 Key -> 新 Key 单遍映射）
                    if (curInsertDetRow > firstDetRow)
                    {
                        progressCallback?.Invoke(65, "正在批量清洗明细区公式引用...");
                        Tool.CleanRangeFormulasBatch(targetSheet.Rows[$"{firstDetRow}:{curInsertDetRow - 1}"], srcName, keyMap);
                    }

                    // 8. 逐台注册 4 个定义名称、原地更新双向超链接、刷新计费区及绑定汇总联动公式
                    progressCallback?.Invoke(75, "正在绑定箱柜定义名称与双向超链接...");
                    for (int i = 0; i < totalClips; i++)
                    {
                        var clip = clips[i];
                        int newK = newKs[i];
                        int cabSumRow = firstSumRow + i;
                        string newSumTag = $"{sumPrefix}{newK}";
                        Tool.SafeSetSheetName(targetSheet, targetName, newSumTag, cabSumRow);

                        if (clip.Kind == Models.CabinetKind.NoDetail || clip.DetailBlockRowCount <= 0)
                        {
                            object rawUnitPrice = (clip.SumRowValues != null && clip.SumRowValues.GetLength(1) >= 7) ? clip.SumRowValues[1, 7] : 0;
                            object rawCostPrice = (clip.SumRowValues != null && clip.SumRowValues.GetLength(1) >= 10) ? clip.SumRowValues[1, 10] : 0;

                            targetSheet.Range[$"G{cabSumRow}:H{cabSumRow}"].Formula = new object[,]
                            {
                                { rawUnitPrice, $"=F{cabSumRow}*G{cabSumRow}" }
                            };
                            targetSheet.Range[$"J{cabSumRow}:M{cabSumRow}"].Formula = new object[,]
                            {
                                { rawCostPrice, $"=F{cabSumRow}*J{cabSumRow}", $"=H{cabSumRow}-K{cabSumRow}", $"=IF(H{cabSumRow}=0,0,L{cabSumRow}/H{cabSumRow})" }
                            };
                        }
                        else
                        {
                            int dstStart = dstDetStartRows[i];
                            int srcStart = clip.SourceDetStartRow;
                            int newDetRow = dstStart + (clip.SourceDetRow - srcStart);
                            int newSubsumRow = dstStart + (clip.SourceSubsumRow - srcStart);
                            int newTolsumRow = dstStart + (clip.SourceTolsumRow - srcStart);

                            string newDetTag = $"{detPrefix}{newK}";
                            string newSubsumTag = $"{subsumPrefix}{newK}";
                            string newTolsumTag = $"{tolsumPrefix}{newK}";

                            Tool.SafeSetSheetName(targetSheet, targetName, newDetTag, newDetRow);
                            Tool.SafeSetSheetName(targetSheet, targetName, newSubsumTag, newSubsumRow);
                            Tool.SafeSetSheetName(targetSheet, targetName, newTolsumTag, newTolsumRow);

                            try
                            {
                                dynamic currentSumAnchor = targetSheet.Cells[cabSumRow, 1];
                                SetCabinetLinkInPlace(targetSheet, currentSumAnchor, $"'{targetName}'!{newDetTag}", "点击进入本箱柜明细表");
                                currentSumAnchor.Formula = "=ROW()-ROW(A$6)"; // --硬编码: 序号公式--
                                SetCabinetLinkInPlace(targetSheet, targetSheet.Cells[newDetRow, 1], $"'{targetName}'!{newSumTag}", "返回汇总行");
                            }
                            catch { }

                            targetSheet.Cells[newDetRow, 2].Value = clip.CabinetNo;
                            try { targetSheet.Cells[newDetRow + 1, 1].Formula = $"=\"序号\" & {newSumTag}"; } catch { }

                            int compStartRow = newDetRow + 2;
                            RefreshCabinetFeeAreaFormulas(targetSheet, newDetRow, compStartRow, newSubsumRow, newTolsumRow);

                            try
                            {
                                targetSheet.Cells[newTolsumRow, 6].Formula = $"=F{cabSumRow}";
                                targetSheet.Range[$"G{cabSumRow}:H{cabSumRow}"].Formula = new object[,]
                                {
                                    { $"=G{newTolsumRow}", $"=F{cabSumRow}*G{cabSumRow}" }
                                };
                                targetSheet.Range[$"J{cabSumRow}:L{cabSumRow}"].Formula = new object[,]
                                {
                                    { $"=K{newTolsumRow}", $"=H{cabSumRow}-J{cabSumRow}", $"=IF(H{cabSumRow}=0,0,K{cabSumRow}/H{cabSumRow})" }
                                };
                            }
                            catch { }
                        }

                        mergedCount++;
                    }

                    // 进度反馈：88% 清理幽灵名称并刷新缓存
                    progressCallback?.Invoke(88, "正在清理幽灵定义名称并刷新缓存...");
                    Tool.PurgeGhostNamesForSheet(targetSheet);
                    Tool.InvalidateSheetCabinetsCache(targetName);

                    // 进度反馈：92% 更新项目信息
                    progressCallback?.Invoke(92, "正在联动刷新【项目信息】设备汇总与超链接...");
                    UpdateProjectInfoCategorySummary(wb, targetName);

                    // 9. 处理源分类工作表生命周期 (根据用户勾选选项)
                    if (request.DeleteSourceCategory)
                    {
                        progressCallback?.Invoke(96, $"正在安全移除源分类【{srcName}】工作表...");

                        RemoveProjectInfoCategorySummary(wb, srcName, normalizeAfter: false);
                        srcSheet.Delete();

                        if (string.Equals(_copiedCategorySheetName, srcName, StringComparison.OrdinalIgnoreCase))
                        {
                            _copiedCategorySheetName = string.Empty;
                        }

                        NormalizeCategorySummaryLinks(wb);
                        Tool.InvalidateProjectCategorySheetCache();
                    }

                    progressCallback?.Invoke(100, "合并操作完成！");
                }

                // 11. 激活目标分类工作表，提供平滑的视觉反馈
                try
                {
                    targetSheet.Activate();
                }
                catch { }

                // 返回成功执行结果
                return new CategoryOperationResult
                {
                    Success = true,
                    Message = $"已成功将分类【{srcName}】的 {mergedCount} 台箱柜明细合并至【{targetName}】！",
                    CategoryName = targetName
                };
            }
            catch (Exception ex)
            {
                // 记录合并异常日志
                LogHelper.WriteLog($"[MergeCategories] 异常: {ex.Message}");
                return new CategoryOperationResult
                {
                    Success = false,
                    Message = $"合并分类失败: {ex.Message}"
                };
            }
        }
    }
}
