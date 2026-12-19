using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using ExcelAddInDemo.Models;
using static ExcelAddInDemo.Tool;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 业务服务分部类：新建箱柜与对象模型渲染
    /// </summary>
    public static partial class ExcelServices
    {
        /// <summary>
        /// 从模板 CabinetTemplate.xlsx 中直接复制第 41 行至 74 行（完整箱柜明细块），并在光标位置插入顶部汇总行
        /// 完整完成：顶部汇总行插入、公式联动、4 个定义名称注册及双向超链接绑定
        /// 根据规则与要求：不执行公式外部链接清洗
        /// </summary>
        /// <param name="targetSheet">目标工作表 COM 实例（为空时自动获取当前活动工作表）</param>
        /// <param name="targetStartRow">目标明细插入起始物理行号（大于0时生效，否则自动根据光标/末尾推导）</param>
        /// <param name="cabinetK">新箱柜序号 K（<=0 时自动计算下一个独立序号）</param>
        /// <param name="initialCabName">可选传入的初始箱柜名称（为空时默认为“箱柜K”）</param>
        /// <param name="explicitApp">可选传入的 Excel Application COM 实例</param>
        /// <param name="forceAppendToEnd">是否强制在工作表末尾顺次追加 (为 true 时彻底忽略光标位置，杜绝逆序插入)</param>
        /// <returns>新建/复制成功的箱柜行号信息对象（CabinetCreatedInfo），失败返回 null</returns>
        public static Models.CabinetCreatedInfo? CopyCabinetDetailFromTemplate(
            dynamic? targetSheet = null,
            int targetStartRow = 0,
            int cabinetK = 0,
            string? initialCabName = null,
            dynamic? explicitApp = null,
            bool forceAppendToEnd = false)
        {
            try
            {
                // 1. 获取当前 Excel 运行环境与上下文
                var context = Tool.GetActiveExcelContext(explicitApp, targetSheet);
                // 校验运行上下文有效性
                if (context == null) return null;
                // 提取 Excel COM 核心对象
                dynamic app = context.App;
                // 提取活动工作簿对象
                dynamic wb = context.Wb;
                // 提取目标工作表对象
                dynamic activeSheet = targetSheet ?? context.Sheet;

                // 2. 读取配置参数与前缀
                var cfg = ConfigManager.Instance.Current.Excel;
                // 读取箱柜定义名称前缀值对象 (零堆分配)
                var (sumPrefix, detPrefix, subsumPrefix, tolsumPrefix) = cfg.Prefixes;

                // 3. 修改任何表格或触发内部缓存前，预先捕获当前光标物理行号
                int cursorRow = 0;
                try
                {
                    // 提取当前焦点活动单元格物理行号
                    dynamic activeCell = app?.ActiveCell;
                    if (activeCell != null) cursorRow = Convert.ToInt32(activeCell.Row);
                }
                catch { }

                // 启用统一批量作用域（嵌套调用时安全维持外层状态，避免中途泄露恢复刷新）
                using (new ExcelBatchScope((object)app, disableAlerts: true, manualCalculation: true))
                {
                    // 4. 从工作簿常驻隐藏模板表获取克隆母版（未加载时按需载入一次）
                    dynamic? templateSheet = EnsureHiddenCabinetTemplateSheet(app, wb);
                    if (templateSheet == null)
                    {
                        // 模板获取失败时前置快速退出，绝不在当前表残留空白脏行
                        LogHelper.WriteLog("CopyCabinetDetailFromTemplate 失败: 无法加载工作簿隐藏模板工作表");
                        return null;
                    }

                    // 4.1 前置清理工作表中残留的损坏与孤立幽灵定义名称 (防止空白预留行残留旧名称导致误匹配)
                    Tool.PurgeGhostNamesForSheet(activeSheet);
                    // 提取工作表名称以刷新缓存
                    string sheetNameForCache = Convert.ToString(activeSheet.Name) ?? "";
                    // 清空当前工作表在内存中的有效箱柜映射短效缓存
                    Tool.InvalidateSheetCabinetsCache(sheetNameForCache);

                    // 5. 扫描当前工作表有效箱柜映射与末尾分布 (显式强类型接收，避免 dynamic 传染)
                    List<KeyValuePair<int, Models.CabinetAnchorModel>> validCabinets = Tool.GetSheetValidCabinets((object)activeSheet, (object)wb);
                    // 探测工作表基准/末尾行号分布
                    var lastIndexes = Tool.FindStandardCategoryRowIndexes((object)activeSheet, -1);

                    // 5.1 动态计算箱柜序号 K (若未显式传入)
                    if (cabinetK <= 0)
                    {
                        // 动态计算下一个可用独立序号
                        cabinetK = GetNextCabinetIndex(wb, activeSheet);
                    }

                    // 5.2 探测顶部汇总区已有箱柜的最大汇总物理行与最小明细行
                    int maxValidSumRow = 0;
                    // 初始化最小明细行
                    int minDetRow = int.MaxValue;
                    // 遍历所有已识别的有效箱柜
                    if (validCabinets != null && validCabinets.Count > 0)
                    {
                        // 循环比对每个箱柜的物理行分布
                        foreach (var pair in validCabinets)
                        {
                            // 优先读取缓存行号避免跨进程 COM 往返
                            int sR = pair.Value.SumRow > 0 ? pair.Value.SumRow : (pair.Value.Sum != null ? Convert.ToInt32(pair.Value.Sum.Row) : 0);
                            // 读取明细行物理行号
                            int dR = pair.Value.DetRow > 0 ? pair.Value.DetRow : (pair.Value.Det != null ? Convert.ToInt32(pair.Value.Det.Row) : 0);
                            // 记录有效最大汇总行号
                            if (sR > maxValidSumRow) maxValidSumRow = sR;
                            // 记录有效最小明细行号
                            if (dR > 0 && dR < minDetRow) minDetRow = dR;
                        }
                    }

                    // 5.3 核心状态判定：是否属于末尾追加
                    // 当显式指定 forceAppendToEnd 为 true 时强制末尾追加 (彻底杜绝程序化批处理时因活动选区光标导致逆序插入)；
                    // 否则当光标在表头(1-5行)、落在已有箱柜汇总行下方的空白区域(例如B9)、或全表尚无箱柜时，判定为末尾追加
                    bool isAppendToEnd = forceAppendToEnd ||
                                          (validCabinets == null || validCabinets.Count == 0 ||
                                           cursorRow < 6 ||
                                           (cursorRow > maxValidSumRow && cursorRow < minDetRow));

                    // 6. 智能识别当前光标命中的箱柜实体
                    // 核心防御：当明确处于末尾追加模式时，坚决禁止 fallbackSingle 回退已有箱柜，彻底杜绝空白处点击误判为选中已有箱柜
                    KeyValuePair<int, Models.CabinetAnchorModel>? activeCab = isAppendToEnd
                        ? null
                        : Tool.GetActiveCabinet((object)app, validCabinets, fallbackSingle: false);
                    // 提取源箱柜锚点
                    var srcCabAnchor = activeCab?.Value;

                    // 7. 定位顶部汇总行目标插入位置：统一调用 DetermineTopSummaryInsertRow 实现光标行上方插入或末尾追加且绝不越界
                    int insertSumRow = DetermineTopSummaryInsertRow(app, activeSheet, validCabinets, cursorRow, appendToEnd: isAppendToEnd);

                    // 检查汇总目标行 A 列与 B 列是否包含内容，防止覆盖已有行
                    string checkSumA = Convert.ToString(activeSheet.Cells[insertSumRow, 2].Value)?.Trim() ?? "";
                    // 获取目标行 C 列文本内容
                    string checkSumB = Convert.ToString(activeSheet.Cells[insertSumRow, 3].Value)?.Trim() ?? "";
                    // 判定是否需要物理向下插入汇总行
                    bool needInsertSumRow = !string.IsNullOrWhiteSpace(checkSumA) || !string.IsNullOrWhiteSpace(checkSumB);
                    // 记录是否实际执行了汇总插行
                    if (needInsertSumRow)
                    {
                        // 物理插入 1 行 (-4121 对应 xlShiftDown)
                        activeSheet.Rows[$"{insertSumRow}:{insertSumRow}"].Insert(-4121);
                    }

                    // 8. 定位底部明细块目标起始插入行
                    // 读取 Excel 配置参数中的表头表尾扩展行数与标准高度
                    int headerRows = cfg.DetailHeaderRows > 0 ? cfg.DetailHeaderRows : 3;
                    int footerRows = cfg.DetailFooterRows > 0 ? cfg.DetailFooterRows : 3;
                    int defDetRow = cfg.CabDetRowIndex > 0 ? cfg.CabDetRowIndex : 44;
                    // 从配置动态获取母版明细块总行数 (包含大标题与落款签名)
                    int copyRowCount = cfg.TemplateDetailBlockTotalRows;
                    // 默认使用传入的目标明细起始行号
                    int targetDetailStartRow = targetStartRow;
                    // 若未显式传入明细起始行，则智能计算
                    if (targetDetailStartRow <= 0)
                    {
                        // 目标箱柜明细行号初始置为 0
                        int targetDetRow = 0;
                        // 核心对齐准则：仅当明确非末尾追加且命中了有效箱柜时，才执行目标箱柜上方插入
                        if (!isAppendToEnd && activeCab != null && validCabinets != null && validCabinets.Count > 0)
                        {
                            // 锁定当前选中箱柜在有效集合中的索引
                            int activeIdx = -1;
                            // 提取当前命中的箱柜序号
                            int targetCabK = activeCab.Value.Key;
                            // 遍历匹配索引位置
                            for (int i = 0; i < validCabinets.Count; i++)
                            {
                                // 匹配序号相同项
                                if (validCabinets[i].Key == targetCabK)
                                {
                                    // 记录索引并跳出循环
                                    activeIdx = i;
                                    break;
                                }
                            }

                            // 从当前箱柜向后寻找首个拥有有效明细的箱柜 (当前柜有明细则直接命中当前柜)
                            for (int i = (activeIdx >= 0 ? activeIdx : 0); i < validCabinets.Count; i++)
                            {
                                // 获取候选箱柜锚点模型
                                var anc = validCabinets[i].Value;
                                if (anc != null)
                                {
                                    // 尝试从 COM Range 动态提取最新 Det 物理行号
                                    if (anc.Det != null)
                                    {
                                        try { targetDetRow = Convert.ToInt32(anc.Det.Row); } catch { }
                                    }
                                    // 若 COM 读取失败但模型有缓存行号
                                    if (targetDetRow <= 0 && anc.DetRow > 0)
                                    {
                                        // 若顶部汇总插行发生在明细之前，执行 1 行物理补偿
                                        targetDetRow = anc.DetRow + (needInsertSumRow && insertSumRow <= anc.DetRow ? 1 : 0);
                                    }
                                    // 只要找到首个有明细的箱柜即停止扫描
                                    if (targetDetRow > 0)
                                    {
                                        break;
                                    }
                                }
                            }
                        }

                        // 计算首个明细块理论最小起始行 (扣除表头大标题行数)
                        int minDetBlockStart = Math.Max(1, defDetRow - headerRows);

                        // 若找到了目标明细箱柜，插在其大标题行上方，确保新明细块排在该箱柜前方
                        if (targetDetRow > 0)
                        {
                            // 模板大标题在 Det 前 headerRows 行
                            targetDetailStartRow = Math.Max(minDetBlockStart, targetDetRow - headerRows);
                        }
                        else
                        {
                            // 全表末尾追加模式（末尾追加、或全表现存箱柜均无明细、或光标未命中特定箱柜）：重新动态嗅探工作表最新行号
                            var curIndexes = Tool.FindStandardCategoryRowIndexes((object)activeSheet, -1);
                            // 消除汇总插行偏差，紧随全表现存最后一个明细落款行后插入 (tolsum + footerRows + 1)
                            targetDetailStartRow = curIndexes.cabTolsumRow > 0 ? (curIndexes.cabTolsumRow + footerRows + 1) : minDetBlockStart;
                        }
                    }

                    // 9. 直接从工作簿隐藏模板表读取 Cab_Det_1、Cab_Subsum_1、Cab_Tolsum_1 实际行号（第二个参数传 null 防止误读工作簿其他表同名定义名称）
                    int tmplDetRow = Tool.GetDefinedNameRowFromTemplate(templateSheet, null, "Cab_Det_1", cfg.CabDetRowIndex > 0 ? cfg.CabDetRowIndex : 44);
                    // 动态读取模板中 Cab_Subsum_1 计费区起始行的实际行号
                    int tmplSubsumRow = Tool.GetDefinedNameRowFromTemplate(templateSheet, null, "Cab_Subsum_1", 64);
                    // 动态读取模板中 Cab_Tolsum_1 总计行的实际行号
                    int tmplTolsumRow = Tool.GetDefinedNameRowFromTemplate(templateSheet, null, "Cab_Tolsum_1", cfg.CabTolsumRowIndex > 0 ? cfg.CabTolsumRowIndex : 71);

                    // 动态计算模板明细块在模板中的起止行号与行数
                    int tmplStartRow = Math.Max(1, tmplDetRow - headerRows); // 模板大标题在 Det 前 headerRows 行
                    int tmplEndRow = tmplTolsumRow + footerRows;             // 模板总计行后附带 footerRows 行报价人与落款签名
                    copyRowCount = tmplEndRow - tmplStartRow + 1;

                    // 物理向下插入 copyRowCount 行空间 (-4121 对应 xlShiftDown)，确保后续内容与定义名称安全平移
                    activeSheet.Rows[$"{targetDetailStartRow}:{targetDetailStartRow + copyRowCount - 1}"].Insert(-4121);

                    // 提取隐藏模板源区域并一次性复制至目标位置（完整包含格式、公式与边框）
                    dynamic srcRange = templateSheet.Rows[$"{tmplStartRow}:{tmplEndRow}"];
                    dynamic dstRange = activeSheet.Rows[$"{targetDetailStartRow}:{targetDetailStartRow + copyRowCount - 1}"];
                    srcRange.Copy(dstRange);

                    // 11. 动态计算新复制箱柜明细的关键物理行号映射 (依据模板定义名称实际行号动态推导相对偏移，彻底消除硬编码)
                    int newDetRow = targetDetailStartRow + (tmplDetRow - tmplStartRow);
                    int newSubsumRow = targetDetailStartRow + (tmplSubsumRow - tmplStartRow);
                    int newTolsumRow = targetDetailStartRow + (tmplTolsumRow - tmplStartRow);

                    // 12. 注册当前工作表的 4 个定义名称 (规则 6)
                    string curSheetName = Convert.ToString(activeSheet.Name) ?? "";
                    // 注册 Cab_Sum_{K}
                    string sumNameTag = $"{sumPrefix}{cabinetK}";
                    Tool.SafeSetSheetName(activeSheet, curSheetName, sumNameTag, insertSumRow);

                    // 注册 Cab_Det_{K}
                    string detNameTag = $"{detPrefix}{cabinetK}";
                    Tool.SafeSetSheetName(activeSheet, curSheetName, detNameTag, newDetRow);

                    // 注册 Cab_Subsum_{K}
                    string subsumNameTag = $"{subsumPrefix}{cabinetK}";
                    Tool.SafeSetSheetName(activeSheet, curSheetName, subsumNameTag, newSubsumRow);

                    // 注册 Cab_Tolsum_{K}
                    string tolsumNameTag = $"{tolsumPrefix}{cabinetK}";
                    Tool.SafeSetSheetName(activeSheet, curSheetName, tolsumNameTag, newTolsumRow);

                    // 13. 建立汇总行与明细行之间的双向超链接绑定 (规则 6)
                    try
                    {
                        dynamic sumAnchorCell = activeSheet.Cells[insertSumRow, 1];
                        dynamic detAnchorCell = activeSheet.Cells[newDetRow, 1];

                        // 汇总行 A 列超链接跳转至明细行并设置屏幕提示
                        activeSheet.Hyperlinks.Add(
                            Anchor: sumAnchorCell,
                            Address: "",
                            SubAddress: $"'{curSheetName}'!{detNameTag}",
                            ScreenTip: "点击进入本箱柜明细表" // --硬编码: 屏幕提示文本--
                        );
                        // A 列序号写入自适应动态序号公式 =ROW()-ROW(A$6)，不再写死静态数字
                        sumAnchorCell.Formula = "=ROW()-ROW(A$6)"; // --硬编码: 公式表达式--

                        // 明细行 A 列超链接返回顶部汇总行
                        activeSheet.Hyperlinks.Add(
                            Anchor: detAnchorCell,
                            Address: "",
                            SubAddress: $"'{curSheetName}'!{sumNameTag}",
                            ScreenTip: "返回汇总行"
                        );

                        // 明细表头行 (detRow + 1) A 列动态引用汇总行序号动态公式
                        activeSheet.Cells[newDetRow + 1, 1].Formula = $"=\"序号\" & {sumNameTag}"; // --硬编码: 明细表头序号公式--
                    }
                    catch { }

                    // 14. 设置初始箱柜名称并绑定汇总行公式与清洗明细表头
                    string cabDisplayName = string.IsNullOrWhiteSpace(initialCabName) ? $"箱柜{cabinetK}" : initialCabName.Trim();
                    // 写入汇总行箱柜名称 (Cell B)
                    activeSheet.Cells[insertSumRow, 2].Value = cabDisplayName;
                    // 写入汇总行单位 (Cell E: 默认 "台") --硬编码: 箱柜单位--
                    activeSheet.Cells[insertSumRow, 5].Value = "台";
                    // 写入明细行箱柜名称 (Cell B)
                    activeSheet.Cells[newDetRow, 2].Value = cabDisplayName;
                    // 计算元器件起始物理行号 (规则 6: Cab_Det + 2)
                    int compStartRow = newDetRow + 2;
                    // 刷新明细块元器件 A 列序号(=ROW()-ROW(A${detRow+1}))、小计行公式与计费区域公式
                    RefreshCabinetFeeAreaFormulas(activeSheet, newDetRow, compStartRow, newSubsumRow, newTolsumRow);

                    // 保留明细表头 C 列静态标签(型号:)，清空明细表头备注旧数据 (Cell I)
                    activeSheet.Cells[newDetRow, 9].Value = string.Empty;
                    activeSheet.Cells[insertSumRow, 5].Formula = $"台";
                    // 写入汇总行数量 (F 列即第 6 列) --硬编码: 第 6 列为 F 列 (数量列)--
                    activeSheet.Cells[insertSumRow, 6].Value = 1;
                    // 在 tolsum 总计行 F 列自动绑定联动公式指向汇总行 F 列 (避免静态值丢失联动)
                    activeSheet.Cells[newTolsumRow, 6].Formula = $"=F{insertSumRow}";
                    // 汇总行公式绑定至明细总计行
                    // G 列单价公式指向明细总计行的单台单价 G 列 (方式 B 稳健绑定，避免数量二次相乘)
                    activeSheet.Cells[insertSumRow, 7].Formula = $"=G{newTolsumRow}";
                    // H 列总价公式 = 数量(F列) * 单价(G列)
                    activeSheet.Cells[insertSumRow, 8].Formula = $"=F{insertSumRow}*G{insertSumRow}";
                    // J 列成本总价公式指向明细总计行的成本总价 (K 列)
                    activeSheet.Cells[insertSumRow, 10].Formula = $"=K{newTolsumRow}";
                    // K 列毛利公式 = 总价 - 成本总价
                    activeSheet.Cells[insertSumRow, 11].Formula = $"=H{insertSumRow}-J{insertSumRow}";
                    // L 列毛利率公式
                    activeSheet.Cells[insertSumRow, 12].Formula = $"=IF(H{insertSumRow}=0,0,K{insertSumRow}/H{insertSumRow})";

                    // 15. 激活当前工作表并聚焦光标至新汇总行 B 列
                    activeSheet.Activate();
                    activeSheet.Cells[insertSumRow, 2].Select();

                    // 核心修复：新建箱柜成功后立即失效当前工作表箱柜映射缓存
                    // 彻底清除之前缓存的不含新箱柜的旧映射，确保后续立即删除、调价等操作能立即识别到新箱柜
                    Tool.InvalidateSheetCabinetsCache(curSheetName);

                    // 16. 返回新建箱柜的关键信息实体
                    return new Models.CabinetCreatedInfo
                    {
                        // 设置箱柜序号 K
                        CabinetK = cabinetK,
                        // 设置顶部汇总行号
                        SumRow = insertSumRow,
                        // 设置箱柜信息行号
                        DetRow = newDetRow,
                        // 设置小计行号
                        SubsumRow = newSubsumRow,
                        // 设置总计行号
                        TolsumRow = newTolsumRow
                    };
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"CopyCabinetDetailFromTemplate 异常: {ex.Message}");
                // 弹窗提示异常
                System.Windows.Forms.MessageBox.Show(
                    $"从模板复制箱柜明细异常: {ex.Message}",
                    "系统提示",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
                // 返回空对象
                return null;
            }
        }

        /// <summary>
        /// 供 Ribbon 菜单及右键快捷菜单调用的新建箱柜入口
        /// </summary>
        public static void CreateNewCabinetFromSelection()
        {
            CopyCabinetDetailFromTemplate();
            // 调度核心新建箱柜业务逻辑
            //CreateNewCabinet();
        }

        /// <summary>
        /// 供 Ribbon 菜单调用的删除箱柜入口
        /// 智能识别用户光标当前所在的箱柜或顶部汇总选中的多个箱柜，弹出确认提示后执行精准批量删除
        /// </summary>
        public static void DeleteCabinetFromSelection()
        {
            try
            {
                // 获取当前 Excel 活动运行上下文 (安全调用)
                var context = Tool.GetActiveExcelContext();
                if (context == null) return;
                dynamic app = context.App;
                dynamic activeWb = context.Wb;
                dynamic activeSheet = context.Sheet;

                // 构建当前工作表有效箱柜映射集合 (显式强类型接收，避免隐式 dynamic 传染)
                List<KeyValuePair<int, Models.CabinetAnchorModel>> validCabinets = Tool.GetSheetValidCabinets(activeSheet, activeWb);

                // 校验当前工作表是否存在有效箱柜
                if (validCabinets == null || validCabinets.Count == 0)
                {
                    // 弹出提示：未识别到箱柜
                    System.Windows.Forms.MessageBox.Show(
                        "当前工作表未识别到任何箱柜定义，无法执行删除操作。",
                        "删除箱柜提示",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Information);
                    return;
                }

                // 智能查找当前选区或光标命中的所有目标箱柜 (支持单选与多选)
                var selectedCabinets = Tool.GetSelectedCabinets(app, validCabinets, fallbackActiveCell: true, fallbackSingle: true);

                // 若未命中任何箱柜
                if (selectedCabinets == null || selectedCabinets.Count == 0)
                {
                    // 弹出友好提示引导用户点击或框选目标箱柜
                    System.Windows.Forms.MessageBox.Show(
                        "请先在工作表中将光标移至或框选要删除的箱柜汇总行或明细区域，然后再次点击【删除箱柜】。",
                        "删除箱柜提示",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Information);
                    return;
                }

                // 准备确认提示信息、删除后反馈文案与待删除的序号列表
                var targetKs = new List<int>();
                string confirmMsg = string.Empty;
                string successToastMsg = string.Empty;

                // 区分单选与多选交互场景
                if (selectedCabinets.Count == 1)
                {
                    // 单箱柜场景
                    var targetCab = selectedCabinets[0];
                    int targetK = targetCab.Key;
                    targetKs.Add(targetK);
                    var anchor = targetCab.Value;
                    // 核心防护：优先使用纯整数缓存行号，并在访问 COM 时增加安全保护，杜绝 0x800A01A8 异常
                    int sumRow = anchor.SumRow;
                    if (sumRow <= 0 && anchor.Sum != null) { try { sumRow = Convert.ToInt32(anchor.Sum.Row); } catch { } }
                    int detRow = anchor.DetRow;
                    if (detRow <= 0 && anchor.Det != null) { try { detRow = Convert.ToInt32(anchor.Det.Row); } catch { } }

                    // 读取箱柜名称 (优先从汇总行 B 列获取，回退从明细行 B 列获取)
                    string cabName = string.Empty;
                    if (sumRow > 0)
                    {
                        try { cabName = Convert.ToString(activeSheet.Cells[sumRow, 2].Value)?.Trim() ?? ""; } catch { }
                    }
                    if (string.IsNullOrWhiteSpace(cabName) && detRow > 0)
                    {
                        try { cabName = Convert.ToString(activeSheet.Cells[detRow, 2].Value)?.Trim() ?? ""; } catch { }
                    }
                    if (string.IsNullOrWhiteSpace(cabName)) cabName = $"箱柜{targetK}";

                    // 构造单箱柜提示语与成功反馈
                    if (validCabinets.Count > 1)
                    {
                        confirmMsg = $"确定要删除【{cabName}】(序号: {targetK}) 吗？\n\n此操作将删除该箱柜的顶部汇总行及底部完整明细区块，且不可恢复。";
                        successToastMsg = $"已删除箱柜【{cabName}】";
                    }
                    else
                    {
                        confirmMsg = $"当前分类表仅有 1 台箱柜【{cabName}】。\n\n确定要清空并重置该箱柜为初始空白状态吗？";
                        successToastMsg = $"已将箱柜【{cabName}】重置为初始空白状态";
                    }
                }
                else
                {
                    // 多箱柜批量场景：搜集所有选中箱柜的显示名称
                    var cabNames = new List<string>();
                    foreach (var cab in selectedCabinets)
                    {
                        targetKs.Add(cab.Key);
                        // 核心防护：优先使用纯整数缓存行号，杜绝 COM 悬空指针引发 0x800A01A8 报错
                        int sumRow = cab.Value.SumRow;
                        if (sumRow <= 0 && cab.Value.Sum != null) { try { sumRow = Convert.ToInt32(cab.Value.Sum.Row); } catch { } }
                        int detRow = cab.Value.DetRow;
                        if (detRow <= 0 && cab.Value.Det != null) { try { detRow = Convert.ToInt32(cab.Value.Det.Row); } catch { } }
                        string cabName = string.Empty;
                        if (sumRow > 0)
                        {
                            try { cabName = Convert.ToString(activeSheet.Cells[sumRow, 2].Value)?.Trim() ?? ""; } catch { }
                        }
                        if (string.IsNullOrWhiteSpace(cabName) && detRow > 0)
                        {
                            try { cabName = Convert.ToString(activeSheet.Cells[detRow, 2].Value)?.Trim() ?? ""; } catch { }
                        }
                        if (string.IsNullOrWhiteSpace(cabName)) cabName = $"箱柜{cab.Key}";
                        cabNames.Add($"【{cabName}】(序号: {cab.Key})");
                    }

                    // 拼接箱柜名称列表
                    string namesListStr = string.Join("\n", cabNames);

                    // 若全选了当前表的所有箱柜
                    if (selectedCabinets.Count >= validCabinets.Count)
                    {
                        confirmMsg = $"检测到您选中了当前工作表的全部 {selectedCabinets.Count} 台箱柜：\n\n{namesListStr}\n\n确定要清空并重置为初始的 1 台空白箱柜吗？";
                        successToastMsg = $"已清空全部 {selectedCabinets.Count} 台箱柜并重置为初始空白状态";
                    }
                    else
                    {
                        confirmMsg = $"确定要批量删除以下 {selectedCabinets.Count} 台箱柜吗？\n\n{namesListStr}\n\n此操作将删除所选箱柜的顶部汇总行及底部完整明细区块，且不可恢复。";
                        successToastMsg = $"已批量删除 {selectedCabinets.Count} 台箱柜";
                    }
                }

                // 弹出删除确认对话框
                var dialogRes = System.Windows.Forms.MessageBox.Show(
                    confirmMsg,
                    "删除箱柜确认",
                    System.Windows.Forms.MessageBoxButtons.YesNo,
                    System.Windows.Forms.MessageBoxIcon.Question);

                // 若用户取消则直接退出
                if (dialogRes != System.Windows.Forms.DialogResult.Yes) return;

                // 执行核心批量删除业务逻辑，成功后弹出无焦点 Toast 并同步底部状态栏
                if (DeleteCabinets(app, activeSheet, targetKs))
                {
                    ToastHelper.ShowSuccess(successToastMsg, app);
                }
            }
            catch (Exception ex)
            {
                // 弹出异常提示
                System.Windows.Forms.MessageBox.Show(
                    $"删除箱柜失败: {ex.Message}",
                    "系统提示",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 核心方法：在当前分类表中批量删除指定序号的箱柜集合
        /// 遵循方案 A（自底向上精准删除明细块与汇总行，清理 4 个定义名称，全删保护机制）
        /// 支持外部显式传入 Excel COM Application 与 Worksheet
        /// </summary>
        /// <param name="explicitApp">可选显式传入的 Excel COM Application 实例</param>
        /// <param name="explicitSheet">可选显式传入的 Worksheet 实例</param>
        /// <param name="cabinetKs">待删除的箱柜序号列表</param>
        /// <returns>删除是否成功</returns>
        public static bool DeleteCabinets(
            dynamic? explicitApp,
            dynamic? explicitSheet,
            List<int> cabinetKs,
            bool activateAndSelectAfter = true)
        {
            // 校验待删除序号列表有效性
            if (cabinetKs == null || cabinetKs.Count == 0) return false;

            try
            {
                // 获取当前运行的 Excel Application COM 接口实例与工作簿工作表 (复用 Tool 公共方法)
                var context = Tool.GetActiveExcelContext(explicitApp, explicitSheet);
                if (context == null) return false;
                dynamic app = context.App;
                dynamic wb = context.Wb;
                dynamic activeSheet = context.Sheet;

                // 读取箱柜定义名称前缀值对象 (零堆分配)
                var (sumPrefix, detPrefix, subsumPrefix, tolsumPrefix) = CabinetPrefixConfig.Current;

                // 统一使用 ExcelBatchScope（关闭屏幕刷新、弹窗、事件并切至手动计算，嵌套在剪切粘贴内时不会提前破坏外层作用域）
                using var batchScope = new ExcelBatchScope((object)app, disableAlerts: true, manualCalculation: true);

                // 提取当前工作表名称
                string sheetName = Convert.ToString(activeSheet.Name) ?? "";
                bool cacheUpdatedIncrementally = false;

                try
                {
                    var targetKSet = new HashSet<int>(cabinetKs);
                    var deleteBlocks = new List<CabinetDeleteInfo>();
                    var cfg = ConfigManager.Instance.Current.Excel;
                    int headerRows = cfg.DetailHeaderRows > 0 ? cfg.DetailHeaderRows : 3;
                    int footerRows = cfg.DetailFooterRows > 0 ? cfg.DetailFooterRows : 3;

                    // 极速通道：当工作表定义名称数量远大于本次待删除箱柜数（确保非全删）时，直接 O(1) 按名称精准定位待删箱柜，免除 632+ 名称全表扫描
                    bool usedFastPath = false;
                    int sheetNamesCount = 0;
                    try { sheetNamesCount = Convert.ToInt32(activeSheet.Names.Count); } catch { }
                    if (targetKSet.Count > 0 && sheetNamesCount > targetKSet.Count * 4 + 4)
                    {
                        bool allResolved = true;
                        var fastBlocks = new List<CabinetDeleteInfo>(targetKSet.Count);
                        foreach (int k in targetKSet)
                        {
                            int sumRow = Tool.ExtractRowFromDefinedName(Tool.SafeGetSheetName(activeSheet, $"{sumPrefix}{k}"));
                            if (sumRow <= 0)
                            {
                                allResolved = false;
                                break;
                            }
                            int detRow = Tool.ExtractRowFromDefinedName(Tool.SafeGetSheetName(activeSheet, $"{detPrefix}{k}"));
                            int tolsumRow = detRow > 0 ? Tool.ExtractRowFromDefinedName(Tool.SafeGetSheetName(activeSheet, $"{tolsumPrefix}{k}")) : 0;
                            if (detRow > 0 && tolsumRow <= 0) tolsumRow = detRow + 27;

                            int detailStartRow = 0;
                            int detailEndRow = 0;
                            if (detRow > 0)
                            {
                                detailStartRow = detRow - headerRows;
                                if (detailStartRow < 1) detailStartRow = detRow;
                                detailEndRow = tolsumRow + footerRows;
                                try
                                {
                                    string nextRowCellA = Convert.ToString(activeSheet.Cells[detailEndRow + 1, 1].Value) ?? "";
                                    string nextRowCellB = Convert.ToString(activeSheet.Cells[detailEndRow + 1, 2].Value) ?? "";
                                    if (string.IsNullOrWhiteSpace(nextRowCellA) && string.IsNullOrWhiteSpace(nextRowCellB))
                                    {
                                        detailEndRow += 1;
                                    }
                                }
                                catch { }
                            }

                            fastBlocks.Add(new CabinetDeleteInfo
                            {
                                CabinetK = k,
                                SumRow = sumRow,
                                DetailStartRow = detailStartRow,
                                DetailEndRow = detailEndRow
                            });
                        }

                        if (allResolved && fastBlocks.Count > 0)
                        {
                            deleteBlocks = fastBlocks;
                            usedFastPath = true;
                        }
                    }

                    if (!usedFastPath)
                    {
                        // 1. 常规通道：扫描当前工作表有效箱柜映射（优先命中内存缓存）
                        var validCabinets = Tool.GetSheetValidCabinets(activeSheet, wb);
                        if (validCabinets == null || validCabinets.Count == 0) return false;

                        var toDeleteList = new List<KeyValuePair<int, Models.CabinetAnchorModel>>();
                        foreach (var cab in validCabinets)
                        {
                            if (targetKSet.Contains(cab.Key))
                            {
                                toDeleteList.Add(cab);
                            }
                        }

                        if (toDeleteList.Count == 0) return false;

                        // 2. 特殊情况：若全选了所有箱柜（即删除后工作表将无箱柜），执行首台箱柜重置保护
                        if (toDeleteList.Count >= validCabinets.Count)
                        {
                            if (validCabinets.Count > 1)
                            {
                                var otherKs = new List<int>();
                                for (int i = 1; i < validCabinets.Count; i++)
                                {
                                    otherKs.Add(validCabinets[i].Key);
                                }
                                DeleteCabinets(app, activeSheet, otherKs, activateAndSelectAfter: false);
                            }

                            Tool.InvalidateSheetCabinetsCache(sheetName);
                            var remainingCabinets = Tool.GetSheetValidCabinets(activeSheet, wb);
                            if (remainingCabinets.Count > 0)
                            {
                                var firstCab = remainingCabinets[0];
                                var firstAnchor = firstCab.Value;
                                int sumR = firstAnchor.SumRow > 0 ? firstAnchor.SumRow : (firstAnchor.Sum != null ? Convert.ToInt32(firstAnchor.Sum.Row) : 0);
                                int detR = firstAnchor.DetRow > 0 ? firstAnchor.DetRow : (firstAnchor.Det != null ? Convert.ToInt32(firstAnchor.Det.Row) : 0);
                                int subsumR = firstAnchor.SubsumRow > 0 ? firstAnchor.SubsumRow : (firstAnchor.Subsum != null ? Convert.ToInt32(firstAnchor.Subsum.Row) : (detR + 24));

                                if (sumR > 0)
                                {
                                    activeSheet.Range[$"B{sumR}:F{sumR}"].Value2 = new object[,] { { "箱柜1", string.Empty, string.Empty, string.Empty, 1 } };
                                    activeSheet.Cells[sumR, 13].Value = string.Empty;
                                }

                                if (detR > 0)
                                {
                                    activeSheet.Cells[detR, 2].Value = "箱柜1";
                                    activeSheet.Cells[detR, 3].Value = string.Empty;
                                    activeSheet.Cells[detR, 9].Value = string.Empty;

                                    int compStartRow = detR + 2;
                                    int compEndRow = subsumR - 1;
                                    if (compEndRow >= compStartRow)
                                    {
                                        object[,] compMatrix = Tool.BuildComponentRowsMatrix(compStartRow, compEndRow, detR, 17);
                                        activeSheet.Range[$"A{compStartRow}:Q{compEndRow}"].Formula = compMatrix;
                                    }
                                }

                                if (activateAndSelectAfter)
                                {
                                    activeSheet.Activate();
                                    if (sumR > 0) activeSheet.Cells[sumR, 2].Select();
                                }
                            }
                            return true;
                        }

                        // 3. 部分删除模式：搜集每个待删除箱柜的物理行号范围
                        foreach (var cab in toDeleteList)
                        {
                            var anchor = cab.Value;
                            int sumRow = anchor.SumRow;
                            if (sumRow <= 0 && anchor.Sum != null) { try { sumRow = Convert.ToInt32(anchor.Sum.Row); } catch { } }
                            int detRow = anchor.DetRow;
                            if (detRow <= 0 && anchor.Det != null) { try { detRow = Convert.ToInt32(anchor.Det.Row); } catch { } }
                            int tolsumRow = anchor.TolsumRow;
                            if (tolsumRow <= 0 && anchor.Tolsum != null) { try { tolsumRow = Convert.ToInt32(anchor.Tolsum.Row); } catch { } }
                            if (tolsumRow <= 0) tolsumRow = detRow + 27;

                            int detailStartRow = 0;
                            int detailEndRow = 0;
                            if (detRow > 0)
                            {
                                detailStartRow = detRow - headerRows;
                                if (detailStartRow < 1) detailStartRow = detRow;
                                detailEndRow = tolsumRow + footerRows;

                                try
                                {
                                    string nextRowCellA = Convert.ToString(activeSheet.Cells[detailEndRow + 1, 1].Value) ?? "";
                                    string nextRowCellB = Convert.ToString(activeSheet.Cells[detailEndRow + 1, 2].Value) ?? "";
                                    if (string.IsNullOrWhiteSpace(nextRowCellA) && string.IsNullOrWhiteSpace(nextRowCellB))
                                    {
                                        detailEndRow += 1;
                                    }
                                }
                                catch { }
                            }

                            deleteBlocks.Add(new CabinetDeleteInfo
                            {
                                CabinetK = cab.Key,
                                SumRow = sumRow,
                                DetailStartRow = detailStartRow,
                                DetailEndRow = detailEndRow
                            });
                        }
                    }

                    // 4. 执行第一阶段：在物理整行删除前，O(1) 安全清理所有被删除箱柜的 4 个定义名称 (杜绝 #REF! 残留)
                    foreach (var block in deleteBlocks)
                    {
                        Tool.SafeDeleteName(activeSheet, wb, $"{sumPrefix}{block.CabinetK}");
                        Tool.SafeDeleteName(activeSheet, wb, $"{detPrefix}{block.CabinetK}");
                        Tool.SafeDeleteName(activeSheet, wb, $"{subsumPrefix}{block.CabinetK}");
                        Tool.SafeDeleteName(activeSheet, wb, $"{tolsumPrefix}{block.CabinetK}");
                    }

                    // 5. 执行物理删除第二阶段：按明细块起始行号降序（自底向上）删除所有明细区块
                    deleteBlocks.Sort((a, b) => b.DetailStartRow.CompareTo(a.DetailStartRow));
                    foreach (var block in deleteBlocks)
                    {
                        if (block.DetailStartRow > 0 && block.DetailEndRow >= block.DetailStartRow)
                        {
                            activeSheet.Rows[$"{block.DetailStartRow}:{block.DetailEndRow}"].Delete(-4162);
                        }
                    }

                    // 6. 执行物理删除第三阶段：按汇总行行号降序（自底向上）删除所有顶部汇总行
                    deleteBlocks.Sort((a, b) => b.SumRow.CompareTo(a.SumRow));
                    foreach (var block in deleteBlocks)
                    {
                        if (block.SumRow > 0)
                        {
                            activeSheet.Rows[$"{block.SumRow}:{block.SumRow}"].Delete(-4162);
                        }
                    }

                    // 7. 增量更新当前工作表箱柜内存缓存（免除连续剪切/删除后再次全表重扫 632+ 定义名称）
                    var deletedTuples = new List<(int SumRow, int DetailStartRow, int DetailEndRow)>(deleteBlocks.Count);
                    int minDeletedSumRow = int.MaxValue;
                    foreach (var blk in deleteBlocks)
                    {
                        deletedTuples.Add((blk.SumRow, blk.DetailStartRow, blk.DetailEndRow));
                        if (blk.SumRow > 0 && blk.SumRow < minDeletedSumRow) minDeletedSumRow = blk.SumRow;
                    }
                    Tool.UpdateCabinetCacheAfterDelete(wb, sheetName, targetKSet, deletedTuples);
                    cacheUpdatedIncrementally = true;

                    // 8. 仅在直接删除模式（非剪切内部调用）时激活当前工作表并将光标聚焦回顶部汇总区（零全表重扫）
                    if (activateAndSelectAfter)
                    {
                        activeSheet.Activate();
                        try
                        {
                            int cabSumStartRow = cfg.CabSumRowIndex > 0 ? cfg.CabSumRowIndex : 7;
                            int focusRow = (minDeletedSumRow != int.MaxValue && minDeletedSumRow >= cabSumStartRow)
                                ? minDeletedSumRow
                                : cabSumStartRow;
                            activeSheet.Cells[focusRow, 2].Select();
                        }
                        catch { }
                    }

                    return true;
                }
                finally
                {
                    if (!cacheUpdatedIncrementally)
                    {
                        Tool.InvalidateSheetCabinetsCache(sheetName);
                        InvalidateCategoryRowCache(sheetName);
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录日志并报错
                LogHelper.WriteLog($"DeleteCabinets 异常: {ex.Message}");
                System.Windows.Forms.MessageBox.Show(
                    $"批量删除箱柜发生异常: {ex.Message}",
                    "系统提示",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
                return false;
            }
        }

        /// <summary>
        /// 内部辅助结构：记录待删除箱柜的物理坐标与序号
        /// </summary>
        private struct CabinetDeleteInfo
        {
            public int CabinetK;
            public int SumRow;
            public int DetailStartRow;
            public int DetailEndRow;
        }

        /// <summary>
        /// 核心方法：在当前分类表中删除指定序号的箱柜
        /// 遵循方案 A（轻量精准删除，先删底部明细块再删顶部汇总行，清理 4 个定义名称）
        /// 支持外部显式传入 Excel COM Application 与 Worksheet
        /// </summary>
        /// <param name="explicitApp">可选显式传入的 Excel COM Application 实例</param>
        /// <param name="explicitSheet">可选显式传入的 Worksheet 实例</param>
        /// <param name="cabinetK">待删除的箱柜序号 K</param>
        /// <returns>删除是否成功</returns>
        public static bool DeleteCabinet(
            dynamic? explicitApp,
            dynamic? explicitSheet,
            int cabinetK)
        {
            // 重定向调用批量删除方法
            return DeleteCabinets(explicitApp, explicitSheet, new List<int> { cabinetK });
        }


        /// <summary>
        /// 核心方法：在当前分类表中新建箱柜
        /// 遵循规则 6（顶部汇总行、底部明细块、4 个定义名称及超链接）与规则 7（内存二维数组批量操作）
        /// 支持显式传入外部 COM Application 与 Worksheet（方便 AutoCAD / TuFan 等外部模块直接调用）
        /// </summary>
        /// <param name="explicitApp">可选显式传入的 Excel COM Application 实例</param>
        /// <param name="explicitSheet">可选显式传入的 Worksheet 实例</param>
        /// <param name="initialCabName">可选显式传入的箱柜名称</param>
        /// <returns>新建箱柜的核心行号及序号对象，失败返回 null</returns>
        public static Models.CabinetCreatedInfo? CreateNewCabinet(
            dynamic? explicitApp = null,
            dynamic? explicitSheet = null,
            string? initialCabName = null)
        {
            try
            {
                // 获取当前运行的 Excel Application COM 接口实例与工作簿工作表 (复用 Tool 公共方法)
                var context = Tool.GetActiveExcelContext(explicitApp, explicitSheet);
                if (context == null) return null;
                dynamic app = context.App;
                dynamic wb = context.Wb;
                dynamic activeSheet = context.Sheet;

                // 读取全局配置参数
                var cfg = ConfigManager.Instance.Current.Excel;
                // 读取箱柜定义名称前缀值对象 (零堆分配)
                var (sumPrefix, detPrefix, subsumPrefix, tolsumPrefix) = cfg.Prefixes;

                // 关闭屏幕刷新与系统弹窗以提升执行性能
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;

                int insertRow = 0;
                try
                {
                    // 1. 扫描当前工作表有效箱柜映射 (复用 Tool 公共方法)
                    var validCabinets = Tool.GetSheetValidCabinets(activeSheet, wb);

                    // 探测工作表末尾箱柜行号分布 (传入 -1 显式表示获取当前表中最后一个箱柜分布)
                    var lastIndexes = Tool.FindStandardCategoryRowIndexes((object)activeSheet, -1);


                    // 2. 动态计算下一个全新的独立箱柜序号 K
                    int cabinetK = GetNextCabinetIndex(wb, activeSheet);

                    // 3. 根据当前光标/选区所在行直接获取选中的箱柜实体 (显式强类型接收，避免 dynamic 运行时推导)
                    KeyValuePair<int, Models.CabinetAnchorModel>? activeCab = Tool.GetActiveCabinet((object)app, validCabinets, fallbackSingle: true);
                    // 提取目标源箱柜锚点 (优先使用当前选中的箱柜，未命中且有多台时回退取最后一个有效箱柜)
                    var srcCabAnchor = activeCab?.Value ?? (validCabinets.Count > 0 ? validCabinets[validCabinets.Count - 1].Value : null);

                    // 定位顶部汇总行目标插入位置 (紧随选中箱柜的汇总行之后插入，未命中则紧随基准起始行)
                    if (srcCabAnchor?.Sum != null)
                    {
                        // 插入在选中箱柜的汇总行下一行
                        insertRow = Convert.ToInt32(srcCabAnchor.Sum.Row) + 1;
                    }
                    else
                    {
                        // 首个箱柜使用基准起始行
                        insertRow = lastIndexes.cabSumRow + 1;
                    }

                    // 检查目标行 A 列与 B 列是否包含内容或公式，防止误覆盖“合计”行或下部表头
                    string checkCellValA = Convert.ToString(activeSheet.Cells[insertRow, 2].Value)?.Trim() ?? "";
                    // 获取 B 列单元格纯文本
                    string checkCellValB = Convert.ToString(activeSheet.Cells[insertRow, 3].Value)?.Trim() ?? "";
                    // 只要 A 列或 B 列有内容则判定需要物理插入行
                    bool needInsertSumRow = !string.IsNullOrWhiteSpace(checkCellValA) || !string.IsNullOrWhiteSpace(checkCellValB);

                    // 记录顶部汇总行是否触发了物理插行
                    bool didInsertSumRow = false;
                    // 若需要插行则调用 Excel COM API 插入整行
                    if (needInsertSumRow)
                    {
                        // 物理插入 1 行 (-4121 对应 xlShiftDown)
                        activeSheet.Rows[$"{insertRow}:{insertRow}"].Insert(-4121);
                        // 标记已执行物理插行
                        didInsertSumRow = true;
                    }

                    // 4. 定位源箱柜（当前行所在箱柜/上一个箱柜）的标准行号分布与末尾插入位置
                    // 提取源箱柜序号 K (未命中时取末尾箱柜 -1)
                    int srcK = activeCab?.Key ?? (validCabinets.Count > 0 ? validCabinets[validCabinets.Count - 1].Key : -1);
                    // 根据源箱柜序号获取其标准行号分布 (复用 Tool 公共方法)
                    var srcIndexes = Tool.FindStandardCategoryRowIndexes((object)activeSheet, srcK);
                    int srcDetRow = srcIndexes.cabDetRow;
                    int srcSubsumRow = srcIndexes.cabSubsumRow;
                    int srcTolsumRow = srcIndexes.cabTolsumRow;

                    // 若顶部汇总行执行了物理插入，下方原本扫描到的所有源箱柜明细与总计行号均已在 Excel 中物理下移 1 行，执行同步补偿
                    if (didInsertSumRow)
                    {
                        // 补偿源箱柜信息行号
                        srcDetRow += 1;
                        // 补偿源箱柜小计行号
                        srcSubsumRow += 1;
                        // 补偿源箱柜总计行号
                        srcTolsumRow += 1;
                    }

                    // 动态获取源箱柜计费区域跨度 (从 Cab_Subsum 到 Cab_Tolsum 的总行数，包含小计与总计行)
                    int feeSpan = srcTolsumRow - srcSubsumRow + 1;
                    // 兜底校验计费区域跨度有效性 --硬编码--
                    if (feeSpan < 2) feeSpan = 6;

                    // 获取源箱柜元器件实际行数
                    int srcCompStart = srcDetRow + 2;
                    int srcCompEnd = srcSubsumRow - 1;
                    int srcCompRows = Math.Max(0, srcCompEnd - srcCompStart + 1);

                    // 动态推导标准元器件行数 (基于 appsettings.json 基础行号)
                    // 配置文件硬编码: CabDetRowIndex (基准明细行44), CabTolsumRowIndex (基准总计行71) --硬编码--
                    int cfgDet = cfg.CabDetRowIndex > 0 ? cfg.CabDetRowIndex : 44;
                    int cfgTol = cfg.CabTolsumRowIndex > 0 ? cfg.CabTolsumRowIndex : 71;
                    // 计算标准明细块从 Det 到 Tolsum 的总跨度 (默认 71-44+1 = 28)
                    int standardTotalSpan = cfgTol - cfgDet + 1;
                    // 动态推导标准元器件行数: 标准总跨度 - 表头2行(Det行+列标题行) - 动态计费跨度(feeSpan)
                    int standardCompRows = standardTotalSpan - 2 - feeSpan;
                    // 兜底保护标准元器件行数 --硬编码--
                    if (standardCompRows <= 0) standardCompRows = 19;

                    // 动态计算源明细块大标题物理行与完整结束行 (包含总计行下方落款签名)
                    int copyStartRow = srcDetRow - cfg.DetailHeaderRows;
                    int copyEndRow = srcTolsumRow + cfg.DetailFooterRows;
                    // 计算待复制的明细块总行数
                    int copyRowCount = copyEndRow - copyStartRow + 1;
                    // 异常兜底校验行数有效性 (使用配置的明细块总行数)
                    if (copyRowCount <= 0) copyRowCount = cfg.TemplateDetailBlockTotalRows;

                    // 5. 根据汇总行所选中的源箱柜，定位新明细块的目标起始行 (紧随源箱柜明细块的结束行之后)
                    int newDetailStartRow = copyEndRow + 1;

                    // 物理向下插入 copyRowCount 行空间 (-4121 对应 xlShiftDown)，确保后续已存在的箱柜明细块安全下移不被覆盖
                    activeSheet.Rows[$"{newDetailStartRow}:{newDetailStartRow + copyRowCount - 1}"].Insert(-4121);

                    // 提取源明细块区域与目标插入区域
                    dynamic copyRange = activeSheet.Rows[$"{copyStartRow}:{copyEndRow}"];
                    // 提取目标写入区域范围
                    dynamic targetRange = activeSheet.Rows[$"{newDetailStartRow}:{newDetailStartRow + copyRowCount - 1}"];
                    // 将包含完整格式、公式、边框与报价人信息的明细区块完整复制到新插入的区域
                    copyRange.Copy(targetRange);

                    // 清洗复制公式中的外部工作簿文件路径引用 (显式跳过 A 列以保护定义名称与超链接)
                    Tool.CleanRangeFormulas(targetRange);

                    // 6. 计算新箱柜的关键行号初始映射 (大标题下方加上配置的顶部扩展行即为 Det 行)
                    int newDetRow = newDetailStartRow + cfg.DetailHeaderRows;
                    int newCompStartRow = newDetRow + 2;   // 元器件起始行 (规则 6: Cab_Det + 2)
                    int newSubsumRow = newDetailStartRow + (srcSubsumRow - copyStartRow); // 初始小计行
                    int newTolsumRow = newDetailStartRow + (srcTolsumRow - copyStartRow); // 初始总计行

                    // 计算被复制箱柜中多余的元器件行数
                    int extraRows = srcCompRows - standardCompRows;
                    // 若被复制箱柜元器件行数超出标准行数，物理删除多余行
                    if (extraRows > 0)
                    {
                        // 确定待删除多余行的物理起始与终止行号 (在元器件区域末尾删除)
                        int delStartRow = newCompStartRow + standardCompRows;
                        int delEndRow = newSubsumRow - 1;
                        // 执行物理向上删除多余行 (-4162 对应 xlShiftUp)
                        activeSheet.Rows[$"{delStartRow}:{delEndRow}"].Delete(-4162);

                        // 删行后，下方的小计行、总计行及报价人信息行号均同步向上偏移 extraRows
                        newSubsumRow -= extraRows;
                        newTolsumRow -= extraRows;
                    }

                    // 最终计算确立元器件终止行 (规则 6: Cab_Subsum - 1)
                    int newCompEndRow = newSubsumRow - 1;

                    // 7. 规则 7: 调用公共方法一次性批量重写新箱柜的元器件区域 (覆盖 A~Q 列自适应空行公式)
                    if (newCompEndRow >= newCompStartRow)
                    {
                        // 内存构建标准纯净的二维元器件数据与公式矩阵
                        object[,] compMatrix = Tool.BuildComponentRowsMatrix(newCompStartRow, newCompEndRow, newDetRow, 17);
                        // 一次性批量写回工作表
                        activeSheet.Range[$"A{newCompStartRow}:Q{newCompEndRow}"].Formula = compMatrix;
                    }

                    // 9. 注册规则 6 要求的 4 个定义名称
                    string sumNameTag = $"{sumPrefix}{cabinetK}";
                    string detNameTag = $"{detPrefix}{cabinetK}";
                    string subsumNameTag = $"{subsumPrefix}{cabinetK}";
                    string tolsumNameTag = $"{tolsumPrefix}{cabinetK}";
                    string curSheetName = Convert.ToString(activeSheet.Name) ?? "";

                    dynamic sumAnchorCell = activeSheet.Cells[insertRow, 1];
                    dynamic detAnchorCell = activeSheet.Cells[newDetRow, 1];
                    dynamic subsumAnchorCell = activeSheet.Cells[newSubsumRow, 1];
                    dynamic tolsumAnchorCell = activeSheet.Cells[newTolsumRow, 1];

                    // 注册工作表级别的 4 个定义名称锚点 (规则 6)
                    // 设置箱柜汇总行定义名称
                    Tool.SafeSetSheetName(activeSheet, curSheetName, sumNameTag, insertRow);
                    // 设置箱柜信息行定义名称
                    Tool.SafeSetSheetName(activeSheet, curSheetName, detNameTag, newDetRow);
                    // 设置箱柜小计行定义名称
                    Tool.SafeSetSheetName(activeSheet, curSheetName, subsumNameTag, newSubsumRow);
                    // 设置箱柜总计行定义名称
                    Tool.SafeSetSheetName(activeSheet, curSheetName, tolsumNameTag, newTolsumRow);

                    // 10. 建立双向超链接绑定 (规则 6)
                    try
                    {
                        // 汇总行 A 列超链接跳转至明细行并设置屏幕提示
                        activeSheet.Hyperlinks.Add(
                            Anchor: sumAnchorCell,
                            Address: "",
                            SubAddress: $"'{curSheetName}'!{detNameTag}",
                            ScreenTip: "点击进入本箱柜明细表" // --硬编码: 屏幕提示文本--
                        );
                        // A 列序号写入自适应动态序号公式 =ROW()-ROW(A$6)，不再写死静态数字
                        sumAnchorCell.Formula = "=ROW()-ROW(A$6)"; // --硬编码: 公式表达式--

                        // 明细行 A 列超链接返回顶部汇总行
                        activeSheet.Hyperlinks.Add(
                            Anchor: detAnchorCell,
                            Address: "",
                            SubAddress: $"'{curSheetName}'!{sumNameTag}",
                            ScreenTip: "返回汇总行"
                        );

                        // 明细表头行 (detRow + 1) A 列动态引用汇总行序号动态公式
                        activeSheet.Cells[newDetRow + 1, 1].Formula = $"=\"序号\" & {sumNameTag}"; // --硬编码: 明细表头序号公式--
                    }
                    catch { }

                    // 11. 写入初始箱柜名称并同步公式与清洗明细表头旧数据
                    // 设置初始箱柜名称 (优先使用传入的名称)
                    string cabDisplayName = string.IsNullOrWhiteSpace(initialCabName) ? $"箱柜{cabinetK}" : initialCabName.Trim();
                    // 写入汇总行箱柜名称
                    activeSheet.Cells[insertRow, 2].Value = cabDisplayName;
                    activeSheet.Cells[insertRow, 5].Value = "台";
                    // 写入明细行箱柜名称

                    // 仅刷新计费区域 A 列序号公式 (元器件区已在上一步由 BuildComponentRowsMatrix 完整写入)
                    RefreshCabinetFeeAreaFormulas(activeSheet, newDetRow, newCompStartRow, newSubsumRow, newTolsumRow, skipComponentArea: true);
                    // 保留明细表头 C 列静态标签(型号:)，清空明细表头备注旧数据
                    activeSheet.Cells[newDetRow, 9].Value = string.Empty;

                    // 汇总行公式绑定至明细总计行
                    // G 列单价公式指向明细总计行的单台单价 G 列 (方式 B 稳健绑定，避免数量二次相乘)
                    activeSheet.Cells[insertRow, 7].Formula = $"=G{newTolsumRow}";
                    // H 列总价公式 = 数量(F列) * 单价(G列)
                    activeSheet.Cells[insertRow, 8].Formula = $"=F{insertRow}*G{insertRow}";
                    // J 列成本总价公式指向明细总计行的成本总价 (K 列)
                    activeSheet.Cells[insertRow, 10].Formula = $"=K{newTolsumRow}";
                    // K 列毛利公式 = 总价 - 成本总价
                    activeSheet.Cells[insertRow, 11].Formula = $"=H{insertRow}-J{insertRow}";
                    // L 列毛利率公式
                    activeSheet.Cells[insertRow, 12].Formula = $"=IF(H{insertRow}=0,0,K{insertRow}/H{insertRow})";

                    // 12. 激活原工作表并选中新插入的汇总行
                    activeSheet.Activate();
                    activeSheet.Cells[insertRow, 2].Select();

                    // 返回新建箱柜的关键信息实体对象
                    return new Models.CabinetCreatedInfo
                    {
                        CabinetK = cabinetK,
                        SumRow = insertRow,
                        DetRow = newDetRow,
                        SubsumRow = newSubsumRow,
                        TolsumRow = newTolsumRow
                    };
                }
                finally
                {
                    // 恢复屏幕刷新与系统事件响应
                    app.ScreenUpdating = true;
                    app.DisplayAlerts = true;
                    app.EnableEvents = true;
                }
            }
            catch (Exception ex)
            {
                // 弹出异常提示
                System.Windows.Forms.MessageBox.Show($"新建箱柜异常: {ex.Message}", "系统提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
                return null;
            }
        }

        /// <summary>
        /// 动态计算下一个全新的独立箱柜序号 K，保障所有已存在的定义名称 100% 完整保留不被覆盖
        /// </summary>
        private static int GetNextCabinetIndex(dynamic? targetWb, dynamic? activeSheet)
        {
            int maxK = 0;

            // 读取箱柜定义名称前缀值对象 (零堆分配)
            var (sumPrefix, detPrefix, subsumPrefix, tolsumPrefix) = CabinetPrefixConfig.Current;

            try
            {
                // 1. 优先扫描当前工作表中所有的工作表级定义名称，提取当前表最大序号 K
                if (activeSheet != null && activeSheet.Names != null)
                {
                    foreach (dynamic n in activeSheet.Names)
                    {
                        try
                        {
                            // 提取定义名称字符串
                            string nName = Convert.ToString(n.Name) ?? "";
                            // 解析其中的数字序号
                            int k = ExtractIndexFromName(nName, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);
                            // 更新当前表最大序号
                            if (k > maxK) maxK = k;
                        }
                        catch { }
                    }
                }

                // 2. 兼容扫描历史残留的工作簿级全局定义名称（跳过含 '!' 的工作表级名称并用纯文本 RefersTo 校验，绝不调用 RefersToRange）
                if (targetWb != null && targetWb.Names != null)
                {
                    string currentSheetName = Convert.ToString(activeSheet?.Name) ?? "";
                    foreach (dynamic n in targetWb.Names)
                    {
                        try
                        {
                            string nName = Convert.ToString(n.Name) ?? "";
                            // 含 '!' 的为工作表级名称（当前表已在上方 activeSheet.Names 扫描过），直接跳过
                            if (nName.Contains("!")) continue;

                            int k = ExtractIndexFromName(nName, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);
                            if (k <= maxK) continue;

                            string refersTo = Convert.ToString(n.RefersTo) ?? "";
                            if (string.IsNullOrEmpty(currentSheetName) ||
                                refersTo.IndexOf($"'{currentSheetName}'!", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                refersTo.IndexOf($"{currentSheetName}!", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                maxK = k;
                            }
                        }
                        catch { }
                    }
                }
            }
            catch { }
            return maxK + 1;
        }

        /// <summary>
        /// 基于已有有效箱柜缓存 O(1) 分配下一个唯一递增序号 K（并校验目标表无同名幽灵名称碰撞），彻底消除全簿定义名称遍历
        /// </summary>
        private static int GetNextCabinetIndexFromCache(
            dynamic? targetWb,
            dynamic? targetSheet,
            List<KeyValuePair<int, Models.CabinetAnchorModel>>? validCabinets)
        {
            if (validCabinets == null || validCabinets.Count == 0)
            {
                return GetNextCabinetIndex(targetWb, targetSheet);
            }

            int maxK = 0;
            foreach (var kv in validCabinets)
            {
                if (kv.Key > maxK) maxK = kv.Key;
            }

            int candidate = maxK + 1;
            var (sumPrefix, detPrefix, _, _) = CabinetPrefixConfig.Current;
            // O(1) 碰撞探查：若存在未进缓存的幽灵名称占用该序号则顺延
            while (targetSheet != null)
            {
                bool exists = false;
                try { exists = targetSheet.Names.Item($"{sumPrefix}{candidate}") != null; } catch { }
                if (!exists)
                {
                    try { exists = targetSheet.Names.Item($"{detPrefix}{candidate}") != null; } catch { }
                }
                if (!exists) break;
                candidate++;
            }
            return candidate;
        }


        /// <summary>
        /// 从 Excel 工作表中反向解析指定箱柜的 CabinetObject 实体数据模型
        /// </summary>
        public static Models.CabinetObject? ParseCabinetObjectFromSheet(dynamic sheet, int cabinetIndex)
        {
            if (sheet == null || cabinetIndex <= 0) return null;

            try
            {
                // 读取箱柜定义名称前缀值对象 (零堆分配)
                var prefixes = CabinetPrefixConfig.Current;
                // 获取明细信息行定义名称
                string detTagName = prefixes.GetDetName(cabinetIndex);
                // 获取汇总行定义名称
                string sumTagName = prefixes.GetSumName(cabinetIndex);

                dynamic sumRange = null;
                dynamic detRange = null;

                // 遍历寻找箱柜对应的定义名称锚点
                foreach (dynamic name in sheet.Names)
                {
                    string clean = ExtractCleanNameStr(name.Name);
                    if (string.Equals(clean, detTagName, StringComparison.OrdinalIgnoreCase)) detRange = name.RefersToRange;
                    else if (string.Equals(clean, sumTagName, StringComparison.OrdinalIgnoreCase)) sumRange = name.RefersToRange;
                }

                if (detRange == null || sumRange == null) return null;

                int detAnchorRow = detRange.Row;
                int sumAnchorRow = sumRange.Row;

                var cab = new Models.CabinetObject
                {
                    CabinetIndex = cabinetIndex,
                    DetAnchorRow = detAnchorRow,
                    SumAnchorRow = sumAnchorRow
                };

                // 反向解析 Header 表头
                int headerRow = detAnchorRow + 3;
                cab.Header.CabinetNo = Convert.ToString(sheet.Cells[headerRow, 2].Value) ?? $"箱柜{cabinetIndex}";
                cab.Header.Model = Convert.ToString(sheet.Cells[headerRow, 3].Value) ?? string.Empty;

                // 反向解析元器件列表
                int compStartRow = detAnchorRow + 5;
                int compEndRow = detAnchorRow + 26;
                int subIndex = 1;

                for (int r = compStartRow; r <= compEndRow; r++)
                {
                    string compName = Convert.ToString(sheet.Cells[r, 2].Value) ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(compName)) continue;

                    var item = new Models.ComponentItem
                    {
                        Index = subIndex++,
                        Name = compName,
                        Specification = Convert.ToString(sheet.Cells[r, 3].Value) ?? string.Empty,
                        Manufacturer = Convert.ToString(sheet.Cells[r, 4].Value) ?? string.Empty,
                        Unit = Convert.ToString(sheet.Cells[r, 5].Value) ?? string.Empty
                    };

                    if (decimal.TryParse(Convert.ToString(sheet.Cells[r, 6].Value), out decimal qty)) item.Quantity = qty;
                    if (decimal.TryParse(Convert.ToString(sheet.Cells[r, 7].Value), out decimal price)) item.UnitPrice = price;
                    if (decimal.TryParse(Convert.ToString(sheet.Cells[r, 10].Value), out decimal costPrice)) item.CostUnitPrice = costPrice;

                    cab.Components.Add(item);
                }

                return cab;
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"反向解析箱柜{cabinetIndex}对象失败: {ex.Message}");
                return null;
            }
        }

        // 工作簿常驻隐藏模板工作表名称及磁盘时间戳属性键名 --硬编码: 隐藏模板工作表及自定义属性标识--
        private const string HiddenCabinetTemplateSheetName = "_CabinetTemplate_";
        private const string HiddenTemplateTicksPropName = "TmplTicks";

        /// <summary>
        /// 确保当前工作簿中常驻极速隐藏模板工作表 (_CabinetTemplate_)，实现 0ms 纯内表克隆（维度 1 优化）
        /// 整个工作簿生命周期内仅在首次或磁盘模板变更时载入一次，后续完全无需 Workbooks.Open 外部文件
        /// </summary>
        /// <param name="app">Excel Application 实例</param>
        /// <param name="activeWb">当前活动工作簿实例</param>
        /// <returns>隐藏模板工作表 COM 实例，若加载失败返回 null</returns>
        public static dynamic? EnsureHiddenCabinetTemplateSheet(dynamic app, dynamic activeWb)
        {
            // 校验核心入参有效性（使用 is null 兼顾编译器可空流分析）
            if (app is null || activeWb is null) return null;

            try
            {
                // 1. 解析磁盘模板路径并提取当前修改时间戳（用于感知模板更新失效）
                string templatePath = Controllers.ProjectController.EnsureCabinetTemplate(app);
                string diskTicks = (!string.IsNullOrWhiteSpace(templatePath) && System.IO.File.Exists(templatePath))
                    ? System.IO.File.GetLastWriteTimeUtc(templatePath).Ticks.ToString()
                    : string.Empty;

                // 2. 尝试从当前活动工作簿中检索已缓存的隐藏模板工作表
                dynamic? existingSheet = null;
                try { existingSheet = activeWb.Sheets[HiddenCabinetTemplateSheetName]; } catch { }

                if (existingSheet is not null)
                {
                    // 读取隐藏表中保存的磁盘模板时间戳属性
                    string cachedTicks = string.Empty;
                    try
                    {
                        foreach (dynamic prop in existingSheet.CustomProperties)
                        {
                            if (string.Equals(Convert.ToString(prop.Name), HiddenTemplateTicksPropName, StringComparison.Ordinal))
                            {
                                cachedTicks = Convert.ToString(prop.Value) ?? string.Empty;
                                break;
                            }
                        }
                    }
                    catch { }

                    // 若磁盘时间戳一致（或磁盘模板不可探测）直接 0ms 复用缓存表
                    if (string.IsNullOrEmpty(diskTicks) || string.Equals(cachedTicks, diskTicks, StringComparison.Ordinal))
                    {
                        return existingSheet;
                    }
                }

                // 3. 进入清理过期缓存与重新加载流程前，先校验外部模板文件是否存在
                if (existingSheet is null && (string.IsNullOrWhiteSpace(templatePath) || !System.IO.File.Exists(templatePath)))
                {
                    return null;
                }

                // 记录加载前活动工作表及 Excel 三件套环境状态，避免切表闪烁或误触事件
                dynamic? prevActiveSheet = null;
                bool prevScreenUpdating = true;
                bool prevAlerts = true;
                bool prevEnableEvents = true;
                try { prevActiveSheet = activeWb.ActiveSheet; } catch { }
                try { prevScreenUpdating = Convert.ToBoolean(app.ScreenUpdating); } catch { }
                try { prevAlerts = Convert.ToBoolean(app.DisplayAlerts); } catch { }
                try { prevEnableEvents = Convert.ToBoolean(app.EnableEvents); } catch { }

                // 临时屏蔽屏幕刷新、弹窗与事件调度
                try { app.ScreenUpdating = false; } catch { }
                try { app.DisplayAlerts = false; } catch { }
                try { app.EnableEvents = false; } catch { }

                try
                {
                    // 若存在过期隐藏模板缓存，必须先设为可见再删除（Excel 禁止直接删除 VeryHidden 工作表）
                    if (existingSheet is not null)
                    {
                        try
                        {
                            // 先恢复为普通可见状态（xlSheetVisible = -1）后再执行删除
                            existingSheet.Visible = -1;
                            existingSheet.Delete();
                        }
                        catch (Exception exDel)
                        {
                            // 删除失败时记录明确日志并中止后续拷贝，防止重命名冲突或遗留孤儿表
                            LogHelper.WriteLog($"[EnsureHiddenCabinetTemplateSheet] 删除过期隐藏模板表失败: {exDel.Message}");
                            return null;
                        }
                    }

                    // 再次校验外部模板文件物理是否存在
                    if (string.IsNullOrWhiteSpace(templatePath) || !System.IO.File.Exists(templatePath))
                    {
                        return null;
                    }

                    // 以只读且禁用链接更新方式临时打开外部标准模板工作簿
                    dynamic templateWb = app.Workbooks.Open(templatePath, UpdateLinks: 0, ReadOnly: true);
                    dynamic? clonedSheet = null;
                    bool succeeded = false;
                    try
                    {
                        // 按配置名称选取分类明细模板表并拷贝至当前活动工作簿末尾
                        dynamic templateSheet = ResolveTemplateCategorySheet(templateWb);
                        templateSheet.Copy(After: activeWb.Sheets[activeWb.Sheets.Count]);
                        clonedSheet = activeWb.Sheets[activeWb.Sheets.Count];

                        // 统一重命名并一次性清洗可能残留的外部工作簿链接公式
                        clonedSheet.Name = HiddenCabinetTemplateSheetName;
                        Tool.CleanRangeFormulas(clonedSheet.UsedRange);

                        // 写入当前磁盘模板修改时间戳自定义属性，便于后续更新检测
                        try { clonedSheet.CustomProperties.Add(HiddenTemplateTicksPropName, diskTicks); } catch { }

                        // 设置为极深隐藏模式 (xlSheetVeryHidden = 2，界面右键不可见)
                        try { clonedSheet.Visible = 2; } catch { clonedSheet.Visible = 0; }
                        succeeded = true;
                        return clonedSheet;
                    }
                    finally
                    {
                        // 若拷贝或重命名阶段异常中断，安全清理半成品工作表防止工作簿残留多余分类1
                        if (!succeeded && clonedSheet is not null)
                        {
                            try
                            {
                                // 清理前先确保工作表可见再删除
                                clonedSheet.Visible = -1;
                                clonedSheet.Delete();
                            }
                            catch { }
                        }

                        // 立即关闭外部模板文件，并还原调用前的活动工作表激活状态
                        try { templateWb.Close(false); } catch { }
                        try { prevActiveSheet?.Activate(); } catch { }
                    }
                }
                finally
                {
                    // 按规范还原进入前的活动工作表与 Excel 三件套环境状态
                    try { prevActiveSheet?.Activate(); } catch { }
                    try { app.EnableEvents = prevEnableEvents; } catch { }
                    try { app.DisplayAlerts = prevAlerts; } catch { }
                    try { app.ScreenUpdating = prevScreenUpdating; } catch { }
                }
            }
            catch (Exception ex)
            {
                // 记录载入常驻模板异常日志
                LogHelper.WriteLog($"[EnsureHiddenCabinetTemplateSheet] 载入常驻隐藏模板异常: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 主动失效并清理当前 Excel 实例下所有已打开工作簿中的常驻隐藏模板表缓存
        /// 用于默认模板公式修改等场景，促使下次新建箱柜或分类时重新载入最新模板
        /// </summary>
        /// <param name="app">Excel Application 实例</param>
        public static void InvalidateHiddenCabinetTemplateSheets(dynamic? app)
        {
            // 空实例直接跳过清理（使用 is null 缩窄可空状态）
            if (app is null) return;

            // 临时保存屏幕刷新、弹窗与事件开关状态
            bool prevScreenUpdating = true;
            bool prevAlerts = true;
            bool prevEnableEvents = true;
            try { prevScreenUpdating = Convert.ToBoolean(app.ScreenUpdating); } catch { }
            try { prevAlerts = Convert.ToBoolean(app.DisplayAlerts); } catch { }
            try { prevEnableEvents = Convert.ToBoolean(app.EnableEvents); } catch { }

            try
            {
                // 统一关闭刷新、弹窗与事件，避免清理时出现闪烁或触发误事件
                try { app.ScreenUpdating = false; } catch { }
                try { app.DisplayAlerts = false; } catch { }
                try { app.EnableEvents = false; } catch { }

                // 遍历当前 Excel 会话中的所有已打开工作簿
                foreach (dynamic wb in app.Workbooks)
                {
                    // 记录当前工作簿的活动工作表以便删表后还原焦点
                    dynamic? wbPrevActiveSheet = null;
                    try { wbPrevActiveSheet = wb.ActiveSheet; } catch { }

                    try
                    {
                        // 查找并移除工作簿内缓存的隐藏模板工作表
                        dynamic? tmplSheet = null;
                        try { tmplSheet = wb.Sheets[HiddenCabinetTemplateSheetName]; } catch { }
                        if (tmplSheet is not null && Convert.ToInt32(wb.Sheets.Count) > 1)
                        {
                            // 先恢复为可见状态后再删除（Excel 禁止直接删除 VeryHidden 工作表）
                            tmplSheet.Visible = -1;
                            tmplSheet.Delete();
                            try { wbPrevActiveSheet?.Activate(); } catch { }
                        }
                    }
                    catch (Exception exWb)
                    {
                        // 记录单个工作簿清理失败日志，避免静默吞掉异常
                        LogHelper.WriteLog($"[InvalidateHiddenCabinetTemplateSheets] 清理工作簿隐藏模板失败: {exWb.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录清理缓存模板异常日志
                LogHelper.WriteLog($"[InvalidateHiddenCabinetTemplateSheets] 清理隐藏模板缓存异常: {ex.Message}");
            }
            finally
            {
                // 安全逐项恢复 Excel 环境状态
                try { app.EnableEvents = prevEnableEvents; } catch { }
                try { app.DisplayAlerts = prevAlerts; } catch { }
                try { app.ScreenUpdating = prevScreenUpdating; } catch { }
            }
        }

        /// <summary>
        /// 单台箱柜极速直通导出核心服务（针对 CAD 抓系统图及右键快速新建量身定制）
        /// 严格践行 3 大黄金维度：
        /// 维度 1: 内存/内表常驻模板复制，0 外部文件磁盘 IO
        /// 维度 2: 单台极速直通专线，0 临时母版，0 物理删行，0 多余平移
        /// 维度 3: 精确返回物理行号，直接支持 CAD 视口 0ms 瞬间对焦，彻底废除全表定义名称扫描
        /// </summary>
        /// <param name="explicitApp">Excel Application COM 接口实例（可选）</param>
        /// <param name="cab">待创建的箱柜业务对象</param>
        /// <returns>包含精确关键行号的导出结果模型</returns>
        public static Models.CabinetExportResult ExportSingleCabinetDirect(dynamic? explicitApp, Models.CabinetObject cab)
        {
            // 校验待导出箱柜实体有效性
            if (cab == null || cab.Header == null)
            {
                // 返回参数为空失败结果
                return new Models.CabinetExportResult { Success = false, ErrorMessage = "待导出箱柜参数为空" };
            }

            // 1. 获取 Excel COM Application 句柄
            dynamic? app = explicitApp;
            if (app == null)
            {
                try
                {
                    // 从 ROT 注册表中提取运行中的 Excel 实例
                    app = System.Runtime.InteropServices.Marshal.GetActiveObject("Excel.Application");
                }
                catch { }
            }
            if (app == null)
            {
                // 回退 ExcelDna 访问器
                app = ExcelDnaSafeAccessor.GetApplication();
            }
            if (app == null)
            {
                // 无法连接 Excel 实例
                return new Models.CabinetExportResult { Success = false, ErrorMessage = "未检测到运行中的 Excel 实例" };
            }

            // 获取当前活动工作簿
            dynamic? activeWb = null;
            try { activeWb = app.ActiveWorkbook; } catch { }
            if (activeWb == null)
            {
                // 工作簿为空直接返回
                return new Models.CabinetExportResult { Success = false, ErrorMessage = "当前没有活动的 Excel 工作簿" };
            }

            // 获取当前活动工作表
            dynamic? sheet = null;
            try { sheet = app.ActiveSheet; } catch { }
            if (sheet == null)
            {
                // 活动工作表为空返回
                return new Models.CabinetExportResult { Success = false, ErrorMessage = "当前没有活动的工作表" };
            }

            // 临时保存 Excel 原始系统环境以便后续恢复
            bool prevUpdating = true;
            bool prevAlerts = true;
            bool prevEvents = true;
            int prevCalculation = -4105;
            try { prevUpdating = app.ScreenUpdating; } catch { }
            try { prevAlerts = app.DisplayAlerts; } catch { }
            try { prevEvents = app.EnableEvents; } catch { }
            try { prevCalculation = Convert.ToInt32(app.Calculation); } catch { }

            try
            {
                // 2. 关闭屏幕刷新、弹窗与事件，锁定手动计算实现极速写入
                try { app.ScreenUpdating = false; } catch { }
                try { app.DisplayAlerts = false; } catch { }
                try { app.EnableEvents = false; } catch { }
                try { app.Calculation = -4135; /* xlCalculationManual */ } catch { }

                // 提取当前工作表纯文本名称
                string sheetName = Convert.ToString(sheet.Name) ?? string.Empty;

                // 3. 优先尝试复用 60 秒内存缓存并做 1 次 COM 轻量健康核验，避免每次抓系统图都重复全表遍历 Names
                var validCabinets = Tool.GetSheetValidCabinets((object)sheet, (object)activeWb);
                bool needRebuildOrScan = (validCabinets == null || validCabinets.Count == 0);
                if (!needRebuildOrScan)
                {
                    try
                    {
                        // 仅用 4~5 次轻量 COM 读取核对“首台表头 + 末台表头/总计 + 汇总尾行”，防中间插删行/删柜导致缓存错位
                        var firstCab = validCabinets![0].Value;
                        int chkDetRow = firstCab.DetRow > 0 ? firstCab.DetRow : (firstCab.Det != null ? Convert.ToInt32(firstCab.Det.Row) : 0);

                        // 查找缓存中物理行号最靠后的箱柜（末台）及最大汇总行
                        Models.CabinetAnchorModel? lastCab = null;
                        int maxChkTolRow = 0;
                        int maxChkSumRow = 0;
                        foreach (var kv in validCabinets)
                        {
                            var anc = kv.Value;
                            int sR = anc.SumRow > 0 ? anc.SumRow : (anc.Sum != null ? Convert.ToInt32(anc.Sum.Row) : 0);
                            int tR = anc.TolsumRow > 0 ? anc.TolsumRow : (anc.Tolsum != null ? Convert.ToInt32(anc.Tolsum.Row) : 0);
                            if (sR > maxChkSumRow) maxChkSumRow = sR;
                            if (tR >= maxChkTolRow)
                            {
                                maxChkTolRow = tR;
                                lastCab = anc;
                            }
                        }

                        // 1. 核对首台箱柜表头行
                        if (chkDetRow <= 0 || !string.Equals(Convert.ToString(sheet.Cells[chkDetRow + 1, 1].Value2)?.Trim() ?? string.Empty, "序号", StringComparison.OrdinalIgnoreCase))
                        {
                            needRebuildOrScan = true;
                        }

                        // 2. 核对末台箱柜表头行与总计行（任意中间箱柜增删行均会导致末台行号偏移从而被拦截）
                        if (!needRebuildOrScan && lastCab != null)
                        {
                            int lastDetRow = lastCab.DetRow > 0 ? lastCab.DetRow : (lastCab.Det != null ? Convert.ToInt32(lastCab.Det.Row) : 0);
                            if (lastDetRow <= 0 || !string.Equals(Convert.ToString(sheet.Cells[lastDetRow + 1, 1].Value2)?.Trim() ?? string.Empty, "序号", StringComparison.OrdinalIgnoreCase))
                            {
                                needRebuildOrScan = true;
                            }
                            if (!needRebuildOrScan && maxChkTolRow > 0)
                            {
                                string tolB = Convert.ToString(sheet.Cells[maxChkTolRow, 2].Value2)?.Trim() ?? string.Empty;
                                string tolC = Convert.ToString(sheet.Cells[maxChkTolRow, 3].Value2)?.Trim() ?? string.Empty;
                                if (!tolB.Contains("总计") && !tolC.Contains("总计"))
                                {
                                    needRebuildOrScan = true;
                                }
                            }
                        }

                        // 3. 核对汇总表末尾行：当前末行应有箱柜名称，且紧随下一行应为空或小计/总计（防手动增删汇总行）
                        if (!needRebuildOrScan && maxChkSumRow > 0)
                        {
                            string lastSumName = Convert.ToString(sheet.Cells[maxChkSumRow, 2].Value2)?.Trim() ?? string.Empty;
                            string nextSumName = Convert.ToString(sheet.Cells[maxChkSumRow + 1, 2].Value2)?.Trim() ?? string.Empty;
                            if (string.IsNullOrEmpty(lastSumName) || (!string.IsNullOrEmpty(nextSumName) && !nextSumName.Contains("小计") && !nextSumName.Contains("总计")))
                            {
                                needRebuildOrScan = true;
                            }
                        }
                    }
                    catch
                    {
                        needRebuildOrScan = true;
                    }
                }

                if (needRebuildOrScan)
                {
                    // 缓存未命中或物理行已变动时，才失效缓存并执行规则 8 定义名称自愈与全表扫描
                    Tool.InvalidateSheetCabinetsCache(sheetName);
                    Tool.FixAndFillCabinetNamesForSheet(sheet, forceRebuild: false);
                    validCabinets = Tool.GetSheetValidCabinets((object)sheet, (object)activeWb);
                }
                bool isNewSheet = (validCabinets == null || validCabinets.Count == 0);

                // 计算新箱柜序号标识 K (从 1 起始或最大序号 + 1)
                int nextCabinetK = 1;
                if (!isNewSheet)
                {
                    // 提取已有最大箱柜序号
                    nextCabinetK = validCabinets.Max(kvp => kvp.Key) + 1;
                }

                // 读取 Excel 配置参数中的表头表尾扩展行数与基准行
                var cfg = AppConfig.Instance.Excel;
                int headerRows = cfg.DetailHeaderRows > 0 ? cfg.DetailHeaderRows : 3;
                int footerRows = cfg.DetailFooterRows > 0 ? cfg.DetailFooterRows : 3;

                int sumRow = cfg.CabSumRowIndex > 0 ? cfg.CabSumRowIndex : 7; // 首台汇总行默认基准
                // 首台明细块默认基准行：取配置基准行扣除表头大标题行数
                int detailStartRow = Math.Max(1, (cfg.CabDetRowIndex > 0 ? cfg.CabDetRowIndex : 44) - headerRows);
                int firstDetRow = 0;

                Models.CabinetAnchorModel? sourceCab = null;
                int srcDetRow = 0;
                int srcSubsumRow = 0;
                int srcTolsumRow = 0;

                // 缓存常驻隐藏模板表引用，避免同一方法中重复检索
                dynamic? tmplSheet = null;

                // 4. 计算物理插入行（维度 2：单台专线，零临时母版，零物理删行）
                if (!isNewSheet)
                {
                    int maxSumRow = 0;
                    int maxTolsumRow = 0;

                    // 选取当前工作表已有箱柜中第一台箱柜作为克隆源母版
                    var firstPair = validCabinets.OrderBy(kvp => kvp.Key).First();
                    sourceCab = firstPair.Value;

                    // 遍历统计最大汇总行与最大总计行 (优先使用纯内存缓存行号，零跨进程 COM 耗时)
                    foreach (var pair in validCabinets)
                    {
                        var anc = pair.Value;
                        int r = anc.SumRow > 0 ? anc.SumRow : (anc.Sum != null ? Convert.ToInt32(anc.Sum.Row) : 0);
                        if (r > maxSumRow) maxSumRow = r;

                        int tr = anc.TolsumRow > 0 ? anc.TolsumRow : (anc.Tolsum != null ? Convert.ToInt32(anc.Tolsum.Row) : 0);
                        if (tr > maxTolsumRow) maxTolsumRow = tr;
                    }

                    // 新箱柜汇总行位于已有汇总表最末行下方
                    sumRow = maxSumRow + 1;
                    // 在汇总表末尾插入 1 行
                    sheet.Rows[sumRow].Insert(-4121 /* xlShiftDown */);

                    // 汇总行插入后，其下方所有明细表物理行号顺延下移 1 行
                    maxTolsumRow += 1;

                    // 从源箱柜模型提取插行前的基准行号
                    int rawDetRow = sourceCab.DetRow > 0 ? sourceCab.DetRow : (sourceCab.Det != null ? Convert.ToInt32(sourceCab.Det.Row) : 0);
                    // 提取源箱柜插行前的小计行号
                    int rawSubsumRow = sourceCab.SubsumRow > 0 ? sourceCab.SubsumRow : (sourceCab.Subsum != null ? Convert.ToInt32(sourceCab.Subsum.Row) : 0);
                    // 提取源箱柜插行前的总计行号
                    int rawTolsumRow = sourceCab.TolsumRow > 0 ? sourceCab.TolsumRow : (sourceCab.Tolsum != null ? Convert.ToInt32(sourceCab.Tolsum.Row) : 0);

                    // 关键修复：因顶部汇总表插入 1 行，下方所有明细行在物理表格中必须同步顺延加 1
                    srcDetRow = rawDetRow + 1;
                    // 同步顺延小计行物理行号
                    srcSubsumRow = rawSubsumRow + 1;
                    // 同步顺延总计行物理行号
                    srcTolsumRow = rawTolsumRow + 1;

                    // 新箱柜明细块直接位于整张表最后一个总计行下方 (顺延落款行 footerRows 及 1 行间隙)
                    detailStartRow = maxTolsumRow + footerRows + 1;
                }
                else
                {
                    // 全新空表：从常驻隐藏模板表获取克隆母版（第二个参数传 null 仅读取隐藏表自身定义名称）
                    tmplSheet = EnsureHiddenCabinetTemplateSheet(app, activeWb);
                    if (tmplSheet != null)
                    {
                        // 动态安全提取模板中的 Cab_Det_1 行号 (兜底 44)
                        srcDetRow = Tool.GetDefinedNameRowFromTemplate(tmplSheet, null, "Cab_Det_1", cfg.CabDetRowIndex > 0 ? cfg.CabDetRowIndex : 44);
                        // 动态安全提取模板中的 Cab_Subsum_1 行号 (计费区起始行，兜底 64)
                        srcSubsumRow = Tool.GetDefinedNameRowFromTemplate(tmplSheet, null, "Cab_Subsum_1", 64);
                        // 动态安全提取模板中的 Cab_Tolsum_1 行号 (兜底 71)
                        srcTolsumRow = Tool.GetDefinedNameRowFromTemplate(tmplSheet, null, "Cab_Tolsum_1", cfg.CabTolsumRowIndex > 0 ? cfg.CabTolsumRowIndex : 71);
                    }
                }

                // 5. 按照成套电气规则 6，动态从源定义名称的 Row 推导各区域真实行数
                // 规则 6: Cab_Det.row + 2 为元器件起始行，Cab_Subsum.row - 1 为元器件终止行
                // Cab_Subsum.row 到 Cab_Tolsum.row - 1 为计费区域 (计费区不是固定的，动态计算差额)
                int headerOffset = headerRows; // 明细大标题到 Det 行的间距 (标题、表头、空行，从配置读取)
                int footerOffset = footerRows; // 总计行下方的签名落款行数 (编制、审核、批准，从配置读取)

                // 安全兜底校验：若源定义名称读取异常，提供基础兜底
                if (srcDetRow <= 0) srcDetRow = cfg.CabDetRowIndex > 0 ? cfg.CabDetRowIndex : 44;
                if (srcSubsumRow <= srcDetRow) srcSubsumRow = srcDetRow + 22; // 兜底源Subsum行
                if (srcTolsumRow <= srcSubsumRow) srcTolsumRow = srcSubsumRow + 5; // 兜底源Tolsum行

                // 动态计算源箱柜的元器件行数（初始容量）
                int srcCompCapacity = (srcSubsumRow - 1) - (srcDetRow + 2) + 1;
                // 动态计算源箱柜计费区域的真实行数（不固定，支持用户自定义替换计费区）
                int srcFeeAreaCount = (srcTolsumRow - 1) - srcSubsumRow + 1;

                // 动态计算源箱柜明细块物理起止行与总行数（彻底消除 34 行硬编码）
                int srcBlockStart = srcDetRow - headerOffset;
                int srcBlockEnd = srcTolsumRow + footerOffset;
                int copyRowCount = srcBlockEnd - srcBlockStart + 1;

                // 6. 执行明细模板块整体复制 (维度 1：优先内表就地克隆，全新表复用已缓存的隐藏模板表)
                dynamic? srcRange = null;
                if (!isNewSheet)
                {
                    // 场景 A（就地克隆）：直接复制当前表首台箱柜动态计算的完整明细块
                    srcRange = sheet.Rows[$"{srcBlockStart}:{srcBlockEnd}"];
                }
                else if (tmplSheet != null)
                {
                    // 场景 B（全新空表）：直接复用前面已获取的工作簿常驻隐藏模板表 Range
                    srcRange = tmplSheet.Rows[$"{srcBlockStart}:{srcBlockEnd}"];
                }

                // 若源模板有效执行一次性复制
                if (srcRange != null)
                {
                    // 复制明细块到表尾目标起始位置
                    dynamic dstRange = sheet.Rows[$"{detailStartRow}:{detailStartRow + copyRowCount - 1}"];
                    srcRange.Copy(dstRange);
                }

                // 7. 映射新箱柜的定义名称关键行号（完全由动态相对偏移确定）
                int detRow = detailStartRow + headerOffset;
                int compStartRow = detRow + 2; // 规则 6: Cab_Det.row + 2 为元器件起始行
                int subsumRow = compStartRow + srcCompCapacity; // 新箱柜复制后的初始小计行
                int tolsumRow = subsumRow + srcFeeAreaCount; // 新箱柜复制后的初始总计行
                int defaultCompCapacity = srcCompCapacity; // 初始元器件容量与源母版严格保持一致

                int actualCompCount = cab.Components != null ? cab.Components.Count : 0;

                // 若元件总数超出源母版容量，在小计行前执行规则 6 动态扩容
                if (actualCompCount > defaultCompCapacity)
                {
                    // 计算需要扩充的差额行数
                    int insertCount = actualCompCount - defaultCompCapacity;
                    int insertStart = compStartRow + defaultCompCapacity; // 恰好在当前小计行 subsumRow 处
                    // 在小计行前插入行
                    sheet.Rows[$"{insertStart}:{insertStart + insertCount - 1}"].Insert(-4121 /* xlShiftDown */);
                    // 顺延更新小计与总计行号（计费区域随之整体下移，计费区行数 srcFeeAreaCount 严格保持不变）
                    subsumRow += insertCount;
                    tolsumRow += insertCount;
                }

                int compEndRow = subsumRow - 1; // 元器件终止物理行号 (规则 6: Cab_Subsum.row - 1)

                // 7. 规则 7：二维数据矩阵单次批量写入元器件 A~Y 列 (含 W 电流、X 极数、Y 脱扣方式) 及 AD 列句柄
                if (compEndRow >= compStartRow)
                {
                    // 构造 25 列元器件业务数据矩阵 (全量覆盖 A~Y 列，空行自动注入自适应公式，省去 ClearContents 与二次重写)
                    object[,] compMatrix = Tool.BuildComponentRowsMatrix(compStartRow, compEndRow, detRow, 25, cab.Components);
                    sheet.Range[$"A{compStartRow}:Y{compEndRow}"].Formula = compMatrix;

                    // 构造 CAD 图元句柄矩阵
                    int rowSpan = compEndRow - compStartRow + 1;
                    object[,] handleMatrix = new object[rowSpan, 1];
                    for (int r = 0; r < rowSpan; r++)
                    {
                        if (cab.Components != null && r < cab.Components.Count && !string.IsNullOrWhiteSpace(cab.Components[r].Handle))
                        {
                            // 填入 CAD 实体句柄
                            handleMatrix[r, 0] = cab.Components[r].Handle;
                        }
                        else
                        {
                            // 空句柄占位
                            handleMatrix[r, 0] = string.Empty;
                        }
                    }
                    // 获取待写入 CAD 句柄的目标 AD 列区域 (第 30 列)
                    dynamic adCompRange = sheet.Range[$"AD{compStartRow}:AD{compEndRow}"];
                    // 强制将 AD 列格式设置为文本类型 "@"，彻底杜绝 26E8 等十六进制 handle 被 Excel 误解析为科学计数法数值 (如 2600000000)
                    adCompRange.NumberFormatLocal = "@";
                    // 单次写入 AD 列 CAD 句柄扩展列 (第 30 列) --硬编码: AD列--
                    adCompRange.Value2 = handleMatrix;
                }

                // 8. 规则 7：构造并单次批量写入汇总行 1 行 13 列数据矩阵
                string safeBoxName = string.IsNullOrWhiteSpace(cab.Header.Name)
                    ? (string.IsNullOrWhiteSpace(cab.Header.CabinetNo) ? $"箱柜{nextCabinetK}" : cab.Header.CabinetNo)
                    : cab.Header.Name.Trim();
                string installMode = string.IsNullOrWhiteSpace(cab.Header.InstallMode)
                    ? (cab.Header.Remark ?? string.Empty)
                    : cab.Header.InstallMode.Trim();
                int cabQty = cab.Header.Quantity > 0 ? cab.Header.Quantity : 1;
                // 提取箱柜计量单位
                string cabUnit = !string.IsNullOrWhiteSpace(cab.Header.Unit) ? cab.Header.Unit : "台"; // --硬编码: 单位名称--

                // 计算重名区分标记：若未预置，则自动探测当前表中已有的同名箱柜数量
                string dupTag = cab.Header.DuplicateTag ?? string.Empty;
                // 规则 7 优化：单次批量读取顶部汇总表 B 列已有箱柜名称数组，将 N 次跨进程 COM 调用降为 1 次
                int baseSumStartRow = cfg.CabSumRowIndex > 0 ? cfg.CabSumRowIndex : 7;
                if (string.IsNullOrEmpty(dupTag) && !isNewSheet && sumRow > baseSumStartRow)
                {
                    // 计数已有同名箱柜总数
                    int existingSameNameCount = 0;
                    try
                    {
                        // 一次性读取已有汇总行 B 列区域
                        object rawNames = sheet.Range[$"B{baseSumStartRow}:B{sumRow - 1}"].Value2;
                        if (rawNames is object[,] nameArr)
                        {
                            // 遍历内存二维数组比对名称
                            int rLen = nameArr.GetLength(0);
                            for (int r = 1; r <= rLen; r++)
                            {
                                string exName = Convert.ToString(nameArr[r, 1])?.Trim() ?? string.Empty;
                                if (string.Equals(exName, safeBoxName, StringComparison.OrdinalIgnoreCase))
                                {
                                    existingSameNameCount++;
                                }
                            }
                        }
                        else if (rawNames != null)
                        {
                            // 单行标量容错比对
                            string exName = Convert.ToString(rawNames)?.Trim() ?? string.Empty;
                            if (string.Equals(exName, safeBoxName, StringComparison.OrdinalIgnoreCase))
                            {
                                existingSameNameCount++;
                            }
                        }
                    }
                    catch { }
                    // 若存在同名箱柜，新箱柜按格式 1 追加 (N+1) 标记
                    if (existingSameNameCount > 0)
                    {
                        dupTag = $"({existingSameNameCount + 1})";
                    }
                }

                // 提取基础备注/位置信息 (不按位置分表时 Header.Remark 存放了布置位置)
                string baseRemark = (cab.Header.Remark ?? string.Empty).Trim();
                // 最终备注列内容：位置与重名标记以空格组合（如 "一层配电房 (2)"，无标记时为 "一层配电房"，无位置时为 "(2)"）
                string finalRemark = string.Empty;
                if (!string.IsNullOrEmpty(baseRemark) && !string.IsNullOrEmpty(dupTag))
                {
                    finalRemark = $"{baseRemark} {dupTag}";
                }
                else if (!string.IsNullOrEmpty(baseRemark))
                {
                    finalRemark = baseRemark;
                }
                else if (!string.IsNullOrEmpty(dupTag))
                {
                    finalRemark = dupTag;
                }

                object[,] sumRowMatrix = new object[1, 13];
                // A 列写入自适应序号公式
                sumRowMatrix[0, 0] = "=ROW()-ROW(A$6)"; // A 列序号公式 --硬编码--
                // B 列写入箱柜名称 (柜号)
                sumRowMatrix[0, 1] = safeBoxName;      // B 列箱柜名称 (柜号)
                // C 列写入型号
                sumRowMatrix[0, 2] = string.IsNullOrWhiteSpace(cab.Header.Model) ? safeBoxName : cab.Header.Model; // C 列型号
                // D 列写入安装方式 (用户需求：将原 M 列安装方式调整至 D 列)
                sumRowMatrix[0, 3] = installMode;     // D 列: 安装方式
                // E 列写入单位
                sumRowMatrix[0, 4] = cabUnit;          // E 列单位
                // F 列写入台数
                sumRowMatrix[0, 5] = cabQty;           // F 列台数
                // G 列单价公式指向总计行
                sumRowMatrix[0, 6] = $"=G{tolsumRow}"; // G 列单台单价公式指向总计行
                // H 列合价公式
                sumRowMatrix[0, 7] = $"=F{sumRow}*G{sumRow}"; // H 列合价公式
                // I 列写入备注内容 (不按位置分表时为位置，同名时附加 (2), (3)... 标记)
                sumRowMatrix[0, 8] = finalRemark;     // I 列: 备注（位置 + 重名标记）
                // J 列成本合价公式指向总计行
                sumRowMatrix[0, 9] = $"=K{tolsumRow}"; // J 列成本合价公式
                // K 列毛利公式
                sumRowMatrix[0, 10] = $"=H{sumRow}-J{sumRow}"; // K 列毛利公式
                // L 列毛利率公式
                sumRowMatrix[0, 11] = $"=IF(H{sumRow}=0,0,K{sumRow}/H{sumRow})"; // L 列毛利率公式
                // M 列用户要求留空 (原安装方式已挪至 D 列)
                sumRowMatrix[0, 12] = string.Empty;   // M 列: 留空
                // 批量一次性写入顶部汇总行 A~M 列公式与数据矩阵
                sheet.Range[$"A{sumRow}:M{sumRow}"].Formula = sumRowMatrix;

                // 9. 规则 6 架构规范：注册工作表级 4 个定义名称 (全新递增序号直接添加，免除跨进程 Item 异常试探)
                string sumNameTag = $"Cab_Sum_{nextCabinetK}";
                string detNameTag = $"Cab_Det_{nextCabinetK}";
                string subsumNameTag = $"Cab_Subsum_{nextCabinetK}";
                string tolsumNameTag = $"Cab_Tolsum_{nextCabinetK}";

                // 规范注册工作表级 4 个定义名称 (规则 6)
                Tool.SafeSetSheetName(sheet, sheetName, sumNameTag, sumRow, isBrandNew: true);
                Tool.SafeSetSheetName(sheet, sheetName, detNameTag, detRow, isBrandNew: true);
                Tool.SafeSetSheetName(sheet, sheetName, subsumNameTag, subsumRow, isBrandNew: true);
                Tool.SafeSetSheetName(sheet, sheetName, tolsumNameTag, tolsumRow, isBrandNew: true);

                // 10. 挂载双向超链接跳转 (规则 6)
                try
                {
                    dynamic sumAnchor = sheet.Cells[sumRow, 1];
                    dynamic detAnchor = sheet.Cells[detRow, 1];
                    // 汇总行跳转明细行
                    sheet.Hyperlinks.Add(Anchor: sumAnchor, Address: "", SubAddress: $"'{sheetName}'!{detNameTag}", TextToDisplay: Convert.ToString(nextCabinetK));
                    // 明细行返回汇总行
                    sheet.Hyperlinks.Add(Anchor: detAnchor, Address: "", SubAddress: $"'{sheetName}'!{sumNameTag}", ScreenTip: "返回汇总行"); // --硬编码: 屏幕提示文本--
                }
                catch { }

                // 11. 写入明细行表头属性 (B列名称、I列重名区分标记、AD列CAD坐标范围)
                // 写入明细行箱柜名称至 B 列
                sheet.Cells[detRow, 2].Value2 = safeBoxName;
                // 写入备注内容至 I 列 (包含位置与重名标记，与顶部汇总行保持完全同步一致)
                sheet.Cells[detRow, 9].Value2 = finalRemark;
                if (cab.Header.MinMaxPoints != null && cab.Header.MinMaxPoints.Count > 0)
                {
                    // 提取表头坐标单元格并设为文本格式
                    dynamic adHeaderCell = sheet.Cells[detRow, 30];
                    // 强制设置单元格格式为文本类型 "@"
                    adHeaderCell.NumberFormatLocal = "@";
                    // 记录图纸范围坐标至 AD 列 (第 30 列)
                    adHeaderCell.Value2 = string.Join("-", cab.Header.MinMaxPoints);
                }
                // 若包含跨图源图纸与坐标元数据则写入 AE 列 (第 31 列) --硬编码: AE列索引31--
                if (!string.IsNullOrWhiteSpace(cab.Header.SourceDwgPath))
                {
                    // 提取 AE 列表头单元格
                    dynamic aeHeaderCell = sheet.Cells[detRow, 31]; // --硬编码: AE列索引31--
                    // 强制设置单元格格式为文本类型 "@"
                    aeHeaderCell.NumberFormatLocal = "@"; // --硬编码: 文本格式符--
                    // 写入源图纸路径及包围盒元数据
                    aeHeaderCell.Value2 = cab.Header.SourceDwgPath;
                }

                // 12. 刷新小计求和、计费区序号与总计行数量联动 (跳过已全新写入的元器件区，省去重复读写)
                RefreshCabinetFeeAreaFormulas(sheet, detRow, compStartRow, subsumRow, tolsumRow, skipComponentArea: true);
                sheet.Cells[tolsumRow, 6].Formula = $"=F{sumRow}";

                // 13. 局部精准计算（代替沉重的全局 app.Calculate）
                try
                {
                    // 仅计算新增的汇总行与新明细块
                    sheet.Range[$"A{sumRow}:M{sumRow}"].Calculate();
                    sheet.Range[$"A{detailStartRow}:AD{tolsumRow}"].Calculate();
                }
                catch { }

                // 14. 增量更新箱柜内存缓存并静默对焦视口，确保后续连续抓系统图与选行 0ms 内存命中
                Tool.AppendCabinetToCacheAfterDirectInsert(sheet, activeWb, sheetName, nextCabinetK, sumRow, detRow, subsumRow, tolsumRow, insertedSummaryRow: !isNewSheet);
                AppendActiveCabinetToSheetCache(sheetName, detRow, tolsumRow, safeBoxName, cab.Header.SourceDwgPath ?? string.Empty, insertedSummaryRow: !isNewSheet, newSumRow: sumRow);
                InvalidateCategoryRowCache(sheetName);

                // 在 EnableEvents = false 保护期内直接完成滚动与 B 列选中，彻底规避触发 OnSheetSelectionChange 事件风暴与 C 列浮窗
                try
                {
                    // 选中新箱柜元器件起始行 B 列（避开 C 列型号浮窗触发列） --硬编码: B列索引2--
                    int focusRow = compStartRow > 0 ? compStartRow : detRow;
                    sheet.Cells[focusRow, 2].Select();
                    if (app.ActiveWindow != null && detRow > 0)
                    {
                        // 滚动视口使新箱柜明细表头位于视野顶部
                        app.ActiveWindow.ScrollRow = detRow;
                    }
                }
                catch { }

                // 15. 返回成功结果（维度 3：携带精确物理行号，彻底免除二次全表重新扫描）
                return new Models.CabinetExportResult
                {
                    Success = true,
                    CabinetName = safeBoxName,
                    CabinetK = nextCabinetK,
                    SumRow = sumRow,
                    DetRow = detRow,
                    CompStartRow = compStartRow,
                    CompEndRow = compEndRow,
                    SubsumRow = subsumRow,
                    TolsumRow = tolsumRow
                };
            }
            catch (Exception ex)
            {
                // 记录单台直通导出异常日志
                LogHelper.WriteLog($"[ExportSingleCabinetDirect] 异常: {ex.Message}");
                return new Models.CabinetExportResult { Success = false, ErrorMessage = ex.Message };
            }
            finally
            {
                // 恢复 Excel 原始运行环境
                try { app.Calculation = prevCalculation; } catch { }
                try { app.ScreenUpdating = prevUpdating; } catch { }
                try { app.DisplayAlerts = prevAlerts; } catch { }
                try { app.EnableEvents = prevEvents; } catch { }
            }
        }

        /// <summary>
        /// 核心公共方法：批量创建/导出箱柜列表并写入活动 Excel 工作簿
        /// 支持跨分类表自动路由（基于 Category 新建或切换分类表）、箱柜插入、17列公式矩阵批量回写及定义名称管理
        /// 严格遵循规则 6（4个定义名称及超链接）与规则 7（内存二维数组批量操作）
        /// </summary>
        /// <summary>
        /// 批量导入/导出箱柜集合至 Excel 活动工作簿 (极速优化版)
        /// 支持跨分类表自动路由（基于 Category 新建或切换分类表）、箱柜插入、17列公式矩阵批量回写及定义名称管理
        /// 严格遵循规则 6（4个定义名称及超链接）与规则 7（内存二维数组批量操作）
        /// </summary>
        /// <param name="explicitApp">Excel Application COM 接口实例（可选，为空时回退 ExcelDnaUtil）</param>
        /// <param name="cabinets">待导出的箱柜对象集合</param>
        /// <param name="progressCallback">进度回调 (progressPercentage, cabinetName)</param>
        /// <returns>成功导出的箱柜总数</returns>
        public static int BatchExportCabinets(
            dynamic? explicitApp,
            List<Models.CabinetObject> cabinets,
            Action<int, string>? progressCallback = null)
        {
            // 记录批量导出入口日志及箱柜总数
            LogHelper.WriteLog($"[BatchExport] 开始批量导出，传入待导出箱柜总数: {cabinets?.Count ?? 0}");

            // 校验待导出集合是否有效
            if (cabinets == null || cabinets.Count == 0)
            {
                // 记录入参为空警告日志
                LogHelper.WriteLog("[BatchExport] 待导出箱柜列表为空，终止导出流程");
                return 0;
            }

            // 获取 Excel COM Application 接口 (带存活探测与自动重连保护)
            dynamic? app = null;
            if (explicitApp != null)
            {
                try
                {
                    // 探测传入的 COM 句柄是否依然存活有效
                    var _ = explicitApp.Version;
                    app = explicitApp;
                }
                catch
                {
                    // 记录传入句柄断开日志
                    LogHelper.WriteLog("[BatchExport] 传入的 explicitApp COM 句柄已断开(0x80010114)，尝试重新获取当前运行中的 Excel 实例");
                }
            }
            if (app == null)
            {
                try
                {
                    // 重新从 ROT 获取活动 Excel 实例
                    app = System.Runtime.InteropServices.Marshal.GetActiveObject("Excel.Application");
                }
                catch { }
            }
            if (app == null)
            {
                // 回退 ExcelDnaSafeAccessor
                app = ExcelDnaSafeAccessor.GetApplication();
            }

            if (app == null)
            {
                // 记录获取 Excel Application 失败日志
                LogHelper.WriteLog("[BatchExport] 获取 Excel Application COM 实例失败，终止导出");
                return 0;
            }

            // 获取活动工作簿
            dynamic? activeWb = null;
            try
            {
                activeWb = app.ActiveWorkbook;
            }
            catch (Exception exWb)
            {
                LogHelper.WriteLog($"[BatchExport] 获取 ActiveWorkbook 异常: {exWb.Message}");
            }

            if (activeWb == null)
            {
                // 记录获取活动工作簿失败日志
                LogHelper.WriteLog("[BatchExport] 获取活动工作簿 ActiveWorkbook 失败，终止导出");
                return 0;
            }

            // 1. 前向填充空白 Category，确保子箱柜准确继承父分类工作表名称
            string runningCategory = string.Empty;
            foreach (var c in cabinets)
            {
                if (c?.Header == null) continue;
                if (!string.IsNullOrWhiteSpace(c.Header.Category))
                {
                    runningCategory = c.Header.Category.Trim();
                }
                else
                {
                    c.Header.Category = runningCategory;
                }
            }

            // 临时保存 Excel 环境状态以支持还原
            bool prevUpdating = true;
            bool prevAlerts = true;
            bool prevEvents = true;
            int prevCalculation = -4105; // 默认 xlCalculationAutomatic (-4105)
            try { prevUpdating = app.ScreenUpdating; } catch { }
            try { prevAlerts = app.DisplayAlerts; } catch { }
            try { prevEvents = app.EnableEvents; } catch { }
            try { prevCalculation = Convert.ToInt32(app.Calculation); } catch { }

            int successCount = 0;
            // 提升各分类工作表状态字典作用域，供 finally 仅对受影响表局部重算
            var sheetContextMap = new Dictionary<string, BatchCategorySheetContext>(StringComparer.OrdinalIgnoreCase);

            try
            {
                // 2. 关闭屏幕刷新与事件调度，锁定手动计算模式以大幅提升批量写入性能
                try { app.ScreenUpdating = false; } catch { }
                try { app.DisplayAlerts = false; } catch { }
                try { app.EnableEvents = false; } catch { }
                try { app.Calculation = -4135; /* xlCalculationManual */ } catch { }

                // 3. 按 Category 分组处理箱柜列表，消除工作表频繁交替切换开销
                var categoryGroups = cabinets
                    .GroupBy(c => string.IsNullOrWhiteSpace(c.Header.Category) ? string.Empty : c.Header.Category.Trim())
                    .ToList();
                string lastSheetName = string.Empty;
                dynamic? lastSheet = null;
                int totalProcessed = 0;

                // 4. 遍历所有分类分组
                foreach (var grp in categoryGroups)
                {
                    string targetCategory = grp.Key;
                    var cabListInGroup = grp.ToList();
                    int cabCountInGroup = cabListInGroup.Count;
                    if (cabCountInGroup == 0) continue;

                    // 分类表路由与新建：智能获取已有表或新建分类工作表
                    dynamic? currentSheet = ResolveCategorySheet(app, activeWb, targetCategory, lastSheetName, ref lastSheetName);
                    if (currentSheet == null)
                    {
                        // 记录解析工作表失败日志
                        LogHelper.WriteLog($"[BatchExport] 分类【{targetCategory}】解析工作表失败，跳过该分类下 {cabCountInGroup} 个箱柜");
                        continue;
                    }
                    lastSheet = currentSheet;

                    // 再次强制静默 Excel 运行环境，防止路由表或模板初始化意外开启了事件
                    try { app.EnableEvents = false; } catch { }
                    try { app.ScreenUpdating = false; } catch { }

                    // 获取或初始化该分类工作表的内存状态上下文
                    string actualSheetName = Convert.ToString(currentSheet.Name) ?? lastSheetName;
                    if (!sheetContextMap.TryGetValue(actualSheetName, out var sheetCtx))
                    {
                        // 首次进入该分类表，初始化纯净母版与预扩容
                        sheetCtx = InitCategorySheetContext(app, activeWb, currentSheet, actualSheetName, cabCountInGroup);
                        sheetContextMap[actualSheetName] = sheetCtx;
                    }

                    // 统计当前分类分组中各箱柜名称的总出现频次，以精准识别唯一箱柜与重名箱柜
                    var nameTotalCounts = cabListInGroup
                        .GroupBy(c => c?.Header?.Name?.Trim() ?? string.Empty, StringComparer.OrdinalIgnoreCase)
                        .ToDictionary(g => g.Key, g => g.Count(), StringComparer.OrdinalIgnoreCase);
                    // 维护当前分类分组中各箱柜名称出现序号计数器
                    var nameCounter = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

                    // 5. 顺序遍历写入当前分类下的所有箱柜
                    for (int gIdx = 0; gIdx < cabListInGroup.Count; gIdx++)
                    {
                        var cab = cabListInGroup[gIdx];
                        // 提取纯净箱柜名称
                        string cleanName = cab?.Header?.Name?.Trim() ?? string.Empty;

                        // 若未预置重名标记，依据当前分类分组统计自动计算格式 1 标记
                        if (string.IsNullOrEmpty(cab.Header.DuplicateTag))
                        {
                            // 查询当前名称在该分类中的总数量
                            int total = nameTotalCounts.TryGetValue(cleanName, out int cnt) ? cnt : 1;
                            // 若总数大于 1 说明存在同名箱柜
                            if (total > 1)
                            {
                                // 递增当前名称的出现频次
                                if (!nameCounter.TryGetValue(cleanName, out int currOccur))
                                {
                                    currOccur = 1;
                                }
                                else
                                {
                                    currOccur++;
                                }
                                nameCounter[cleanName] = currOccur;

                                // 格式 1 规范：首台同名箱柜保持完全空白，第 2 台及以上写入 (2), (3)...
                                cab.Header.DuplicateTag = (currOccur == 1) ? string.Empty : $"({currOccur})";
                            }
                            else
                            {
                                // 唯一箱柜保持完全空白
                                cab.Header.DuplicateTag = string.Empty;
                            }
                        }

                        totalProcessed++;
                        // 触发进度回调通知
                        int progress = (int)(totalProcessed * 100.0 / cabinets.Count);
                        progressCallback?.Invoke(progress, cab.Header.Name);

                        // 调用纯净母版克隆版写入单个箱柜
                        bool ok = ExportSingleCabinetOptimized(
                            app,
                            activeWb,
                            currentSheet,
                            cab,
                            sheetCtx);

                        if (ok) successCount++;
                        else
                        {
                            // 记录单箱柜导出失败日志
                            LogHelper.WriteLog($"[BatchExport] 箱柜【{cab.Header.Name}】写入失败，分类【{actualSheetName}】");
                        }
                    }
                }

                // 6. 统一静默清理各分类工作表中的纯净母版占位 (自底向上物理删除，触发 Excel 自动平移无缝对接)
                foreach (var kvp in sheetContextMap)
                {
                    var sheetCtx = kvp.Value;
                    if (sheetCtx == null || !sheetCtx.HasTemplateToClean) continue;

                    dynamic ws = sheetCtx.Sheet;
                    try
                    {
                        // 先删除纯净母表明细块 (根据配置动态计算总行数)
                        int tmplDetStart = sheetCtx.TemplateDetailBlockStartRow;
                        // 读取母版实际明细行数或配置标准行数
                        int tmplDetCount = sheetCtx.TemplateDetailBlockRowCount > 0 ? sheetCtx.TemplateDetailBlockRowCount : AppConfig.Instance.Excel.TemplateDetailBlockTotalRows;
                        ws.Rows[$"{tmplDetStart}:{tmplDetStart + tmplDetCount - 1}"].Delete(-4119); // -4119 对应 xlShiftUp

                        // 若存在母版汇总行 (全新表场景)，再删除母版汇总行 (1 行)
                        if (sheetCtx.TemplateSumRow > 0)
                        {
                            int tmplSumRow = sheetCtx.TemplateSumRow;
                            ws.Rows[$"{tmplSumRow}:{tmplSumRow}"].Delete(-4119); // -4119 对应 xlShiftUp
                        }
                    }
                    catch (Exception exClean)
                    {
                        // 记录清理母版异常日志
                        LogHelper.WriteLog($"[BatchExport] 清理分类【{kvp.Key}】临时母版异常: {exClean.Message}");
                    }
                }

                // 激活最终操作的分类工作表
                if (lastSheet != null)
                {
                    try { lastSheet.Activate(); } catch { }
                }

                // 记录批量导出完成汇总日志
                LogHelper.WriteLog($"[BatchExport] 极速批量导出全部完成，成功导出 {successCount}/{cabinets.Count} 个箱柜");
            }
            catch (Exception ex)
            {
                // 记录批量导出异常日志
                LogHelper.WriteLog($"[BatchExport] BatchExportCabinets 异常: {ex.Message}");
            }
            finally
            {
                // 7. 仅对本次导出写入过的分类工作表执行局部重算，避免无关表全量重算
                foreach (var ctx in sheetContextMap.Values)
                {
                    try { ctx?.Sheet?.Calculate(); } catch { }
                }
                try { app.Calculation = prevCalculation; } catch { }
                try { app.ScreenUpdating = prevUpdating; } catch { }
                try { app.DisplayAlerts = prevAlerts; } catch { }
                try { app.EnableEvents = prevEvents; } catch { }
            }

            // 返回成功导出的箱柜数量
            return successCount;
        }

        /// <summary>
        /// 批量导入分类工作表内存状态上下文模型
        /// </summary>
        private class BatchCategorySheetContext
        {
            // 目标工作表 COM 引用
            public dynamic Sheet { get; set; }
            // 工作表名称
            public string SheetName { get; set; } = string.Empty;
            // 汇总表插入下一行的物理行号
            public int NextSumRow { get; set; }
            // 底部明细块下一行的起始物理行号
            public int NextDetailStartRow { get; set; }
            // 纯净母版明细块的起始物理行号 (由配置动态计算基准行扣除表头大标题行)
            public int TemplateDetailBlockStartRow { get; set; } = Math.Max(1, AppConfig.Instance.Excel.CabDetRowIndex - AppConfig.Instance.Excel.DetailHeaderRows);
            // 纯净母版明细块的物理总行数 (包含表头大标题与落款签名)
            public int TemplateDetailBlockRowCount { get; set; } = AppConfig.Instance.Excel.TemplateDetailBlockTotalRows;
            // 纯净母版汇总行的物理行号 (<=0 表示无母版汇总行)
            public int TemplateSumRow { get; set; } = 0;
            // 是否有纯净母版需要在批量导出完成后统一物理删除
            public bool HasTemplateToClean { get; set; }
            // 下一个递增箱柜序号 K
            public int NextCabinetK { get; set; }

            public BatchCategorySheetContext(dynamic sheet, string sheetName)
            {
                Sheet = sheet;
                SheetName = sheetName;
            }
        }

        /// <summary>
        /// 从外部模板工作簿中精确解析标准分类模板工作表
        /// 优先按名称匹配（避免因工作表顺序变化导致索引越位误取【项目信息】等非分类表）
        /// </summary>
        private static dynamic ResolveTemplateCategorySheet(dynamic templateWb, string? preferredSheetName = null)
        {
            // 读取配置默认分类模板表名，未指定时回退标准名 "分类1" --硬编码: 默认分类模板表名--
            string targetName = !string.IsNullOrWhiteSpace(preferredSheetName)
                ? preferredSheetName.Trim()
                : (ConfigManager.Instance.Current.Excel.DefaultTemplateSheet ?? "分类1");

            // 1. 优先按配置指定名称精确获取工作表
            try
            {
                return templateWb.Sheets[targetName];
            }
            catch { }

            // 2. 若配置名称未命中，尝试标准名称 "分类1" --硬编码: 标准分类模板表名--
            if (!string.Equals(targetName, "分类1", StringComparison.OrdinalIgnoreCase))
            {
                try
                {
                    return templateWb.Sheets["分类1"];
                }
                catch { }
            }

            // 3. 遍历工作表集合，查找名称包含“分类”的工作表
            int count = Convert.ToInt32(templateWb.Sheets.Count);
            for (int i = 1; i <= count; i++)
            {
                // 获取当前索引工作表名称
                dynamic ws = templateWb.Sheets[i];
                string wsName = Convert.ToString(ws.Name) ?? string.Empty;
                if (wsName.Contains("分类")) return ws;
            }

            // 4. 最终兜底：优先第 3 张（CabinetTemplate 标准分类位置），其次第 2 或第 1 张
            return count >= 3 ? templateWb.Sheets[3] : (count >= 2 ? templateWb.Sheets[2] : templateWb.Sheets[1]);
        }

        /// <summary>
        /// 首次进入分类工作表时初始化内存状态上下文
        /// 严格实施“纯净母版槽位隔离”策略：首槽位绝不填写数据，专供克隆，导出完毕后统一物理清除
        /// </summary>
        private static BatchCategorySheetContext InitCategorySheetContext(
            dynamic app,
            dynamic activeWb,
            dynamic sheet,
            string sheetName,
            int cabCountInGroup)
        {
            var ctx = new BatchCategorySheetContext(sheet, sheetName);

            // 智能探测当前分类表的基准行号分布
            var baseIndexes = Tool.FindStandardCategoryRowIndexes((object)sheet);
            int baseSumRow = baseIndexes.cabSumRow;
            int baseDetRow = baseIndexes.cabDetRow;
            int baseTolsumRow = baseIndexes.cabTolsumRow;

            // 读取首台箱柜汇总行与明细行名称及首行元件，精准判定首个槽位是否为未使用的空白预留位置
            string sumBText = Convert.ToString(sheet.Cells[baseSumRow, 2].Value)?.Trim() ?? "";
            string detBText = Convert.ToString(sheet.Cells[baseDetRow, 2].Value)?.Trim() ?? "";
            string comp1BText = Convert.ToString(sheet.Cells[baseDetRow + 2, 2].Value)?.Trim() ?? "";
            string comp1CText = Convert.ToString(sheet.Cells[baseDetRow + 2, 3].Value)?.Trim() ?? "";

            // 首个槽位已被占用的判定条件：元器件首行有数据，或者箱柜名已非空且不为纯模板占位
            bool isFirstSlotOccupied = (!string.IsNullOrWhiteSpace(comp1BText) || !string.IsNullOrWhiteSpace(comp1CText))
                || (!string.IsNullOrWhiteSpace(sumBText) && sumBText != "箱柜1")
                || (!string.IsNullOrWhiteSpace(detBText) && detBText != "箱柜1");

            // 读取全局 Excel 关键行与扩展行配置
            var cfg = ConfigManager.Instance.Current.Excel;
            int headerRows = cfg.DetailHeaderRows > 0 ? cfg.DetailHeaderRows : 3;
            int footerRows = cfg.DetailFooterRows > 0 ? cfg.DetailFooterRows : 3;
            int blockTotalRows = cfg.TemplateDetailBlockTotalRows;
            int defaultDetRow = cfg.CabDetRowIndex > 0 ? cfg.CabDetRowIndex : 44;

            if (!isFirstSlotOccupied)
            {
                // 【场景 1：全新工作表或首槽位为空】
                // 保留汇总与明细作为纯净母版，绝不直接在上面写入数据
                ctx.HasTemplateToClean = true;
                ctx.TemplateSumRow = baseSumRow;
                // 设置纯净母表明细起始行与总行数
                ctx.TemplateDetailBlockStartRow = Math.Max(1, (baseDetRow > 0 ? baseDetRow : defaultDetRow) - headerRows);
                ctx.TemplateDetailBlockRowCount = blockTotalRows;
                ctx.NextCabinetK = 1;

                // 汇总区一次性批量预扩容 N 行（插入在母版汇总行下方）
                if (cabCountInGroup > 0)
                {
                    int insertStart = baseSumRow + 1;
                    sheet.Rows[$"{insertStart}:{insertStart + cabCountInGroup - 1}"].Insert(-4121);
                    // 汇总区扩容后，下方的母版明细块整体平移 cabCountInGroup 行
                    ctx.TemplateDetailBlockStartRow += cabCountInGroup;
                }

                // 真实箱柜的汇总行起始位置：母版汇总行下方
                ctx.NextSumRow = baseSumRow + 1;
                // 真实箱柜的明细块起始位置：母版明细块下方 (平移完整明细块行数)
                ctx.NextDetailStartRow = ctx.TemplateDetailBlockStartRow + blockTotalRows;
            }
            else
            {
                // 【场景 2：已有数据的旧分类表】
                // 扫描末尾有效箱柜以确定插入点
                var lastIndexes = Tool.FindStandardCategoryRowIndexes((object)sheet, -1);
                int lastSumRow = lastIndexes.cabSumRow;
                int lastTolsumRow = lastIndexes.cabTolsumRow > 0 ? lastIndexes.cabTolsumRow : 71;

                // 核心防御：必须先在表尾成功准备好临时纯净母版，然后再扩容汇总区，杜绝异常时在 Excel 遗留空行脏数据
                // 当前未扩容状态下表尾明细预备位置 (总计行 + footerRows 行签名 + 1)
                int preTemplatePos = lastTolsumRow + footerRows + 1;
                bool templateReady = false;

                // 通道 A：优先从工作簿常驻隐藏模板表复制标准明细块（避免重复打开外部文件）
                try
                {
                    // 获取或按需载入工作簿常驻隐藏模板表
                    dynamic? templateSheet = EnsureHiddenCabinetTemplateSheet(app, activeWb);
                    if (templateSheet != null)
                    {
                        // 动态计算模板明细块物理行范围并复制到目标位置
                        int tmplDet = cfg.CabDetRowIndex > 0 ? cfg.CabDetRowIndex : 44;
                        int tmplTol = cfg.CabTolsumRowIndex > 0 ? cfg.CabTolsumRowIndex : 71;
                        int tmplStart = tmplDet - headerRows;
                        int tmplEnd = tmplTol + footerRows;
                        dynamic srcTmplRange = templateSheet.Rows[$"{tmplStart}:{tmplEnd}"];
                        dynamic dstTmplRange = sheet.Rows[$"{preTemplatePos}:{preTemplatePos + blockTotalRows - 1}"];
                        srcTmplRange.Copy(dstTmplRange);
                        templateReady = true;
                    }
                }
                catch (Exception exTmpl)
                {
                    // 记录通道 A 异常日志
                    LogHelper.WriteLog($"[InitCategorySheetContext] 隐藏模板克隆异常: {exTmpl.Message}，尝试启动通道 B 本地自愈克隆");
                }

                // 通道 B：本地容灾自愈降级 (若外部模板不可用，直接克隆当前表首台已有箱柜结构并清空元器件行)
                if (!templateReady)
                {
                    try
                    {
                        // 获取当前工作表首台箱柜基准行号
                        int firstDetRow = baseDetRow > 0 ? baseDetRow : defaultDetRow;
                        // 首台箱柜明细块起始行 (detRow - headerRows)
                        int firstDetBlockStart = firstDetRow - headerRows;
                        // 复制完整明细块已有结构至表尾临时母版位置
                        dynamic srcExistingRange = sheet.Rows[$"{firstDetBlockStart}:{firstDetBlockStart + blockTotalRows - 1}"];
                        dynamic dstExistingRange = sheet.Rows[$"{preTemplatePos}:{preTemplatePos + blockTotalRows - 1}"];
                        srcExistingRange.Copy(dstExistingRange);

                        // 纯净化临时母版：清空元器件区域内容，保留表头和底部计费公式
                        int compCleanStart = preTemplatePos + headerRows + 2; // 即 detRow + 2
                        int compCleanEnd = preTemplatePos + 24;  // 即 subsumRow - 1
                        sheet.Range[$"A{compCleanStart}:U{compCleanEnd}"].ClearContents();
                        sheet.Range[$"AD{compCleanStart}:AD{compCleanEnd}"].ClearContents();
                        templateReady = true;
                        LogHelper.WriteLog($"[InitCategorySheetContext] 通道 B 本地自愈克隆成功，母版放置在 Row {preTemplatePos}");
                    }
                    catch (Exception exLocal)
                    {
                        LogHelper.WriteLog($"[InitCategorySheetContext] 通道 B 本地自愈克隆失败: {exLocal.Message}");
                    }
                }

                // 只有母版成功放置后，才对顶部汇总区执行一次性预扩容插行 (防脏数据核心守门)
                int insertSumStart = lastSumRow + 1;
                if (cabCountInGroup > 0)
                {
                    sheet.Rows[$"{insertSumStart}:{insertSumStart + cabCountInGroup - 1}"].Insert(-4121);
                }

                ctx.NextSumRow = insertSumStart;
                ctx.TemplateSumRow = 0; // 旧表无需删除母版汇总行

                // 汇总区扩容后，表尾母版位置顺移 cabCountInGroup 行
                int finalTemplatePos = preTemplatePos + cabCountInGroup;
                ctx.HasTemplateToClean = templateReady;
                // 设置表尾母表明细起始物理行
                ctx.TemplateDetailBlockStartRow = finalTemplatePos;
                // 登记表尾母表明细物理总行数
                ctx.TemplateDetailBlockRowCount = blockTotalRows;
                ctx.NextDetailStartRow = finalTemplatePos + blockTotalRows;
                ctx.NextCabinetK = GetNextCabinetIndex(activeWb, sheet);
            }

            return ctx;
        }

        /// <summary>
        /// 极致极速版：在指定的分类工作表中渲染并写入单个箱柜对象（纯净母版直拷 + 内存推导 + 二维数组批量写入）
        /// </summary>
        private static bool ExportSingleCabinetOptimized(
            dynamic app,
            dynamic targetWb,
            dynamic sheet,
            Models.CabinetObject cab,
            BatchCategorySheetContext ctx)
        {
            if (sheet == null || cab == null || ctx == null) return false;

            try
            {
                string sheetName = ctx.SheetName;
                string safeBoxName = string.IsNullOrWhiteSpace(cab.Header.Name)
                    ? (string.IsNullOrWhiteSpace(cab.Header.CabinetNo) ? "箱柜" : cab.Header.CabinetNo)
                    : cab.Header.Name.Trim();

                // 提取安装方式 (优先读取 InstallMode，回退 Remark)
                string installMode = string.IsNullOrWhiteSpace(cab.Header.InstallMode)
                    ? (cab.Header.Remark ?? string.Empty)
                    : cab.Header.InstallMode.Trim();

                // 读取配置中顶部大标题与底部落款行数
                var cfg = ConfigManager.Instance.Current.Excel;
                int headerRows = cfg.DetailHeaderRows > 0 ? cfg.DetailHeaderRows : 3;
                int footerRows = cfg.DetailFooterRows > 0 ? cfg.DetailFooterRows : 3;
                int blockTotalRows = cfg.TemplateDetailBlockTotalRows;

                // 1. 为新箱柜分配独立序号与物理行
                int cabinetK = ctx.NextCabinetK++;
                int sumRow = ctx.NextSumRow++;
                int targetDetailStartRow = ctx.NextDetailStartRow;

                // 2. 纯净模板直拷：从纯净母版明细块复制完整块到表尾目标区 (零平移开销，结构 100% 完整纯净)
                int copyRowCount = blockTotalRows;
                int srcStart = ctx.TemplateDetailBlockStartRow;
                dynamic srcRange = sheet.Rows[$"{srcStart}:{srcStart + copyRowCount - 1}"];
                dynamic dstRange = sheet.Rows[$"{targetDetailStartRow}:{targetDetailStartRow + copyRowCount - 1}"];
                srcRange.Copy(dstRange);

                // 计算新建箱柜的关键行号映射
                int detRow = targetDetailStartRow + headerRows;
                int subsumRow = detRow + 22; // --硬编码--
                int tolsumRow = detRow + 27; // --硬编码--

                // 3. 计算元器件容量并根据规则 6 处理差额行
                int compStartRow = detRow + 2;
                int defaultCompCount = subsumRow - compStartRow;
                int actualCompCount = cab.Components != null ? cab.Components.Count : 0;

                if (actualCompCount > defaultCompCount)
                {
                    // 计算需要物理插入的差额行数
                    int insertCount = actualCompCount - defaultCompCount;
                    int insertRowStart = compStartRow + defaultCompCount;

                    // 执行批量物理插行 (仅影响当前箱柜自身明细及后续，绝不影响上方的母版)
                    sheet.Rows[$"{insertRowStart}:{insertRowStart + insertCount - 1}"].Insert(-4121);

                    // 更新行号偏移
                    subsumRow += insertCount;
                    tolsumRow += insertCount;
                }

                // 更新上下文中的下一明细块起始物理行号 (总计行 + footerRows行报价人 + 1)
                ctx.NextDetailStartRow = tolsumRow + footerRows + 1;
                int compEndRow = subsumRow - 1;

                // 4. 规则 7：调用 Tool.BuildComponentRowsMatrix 一次性批量生成并写入 17 列元器件矩阵
                if (compEndRow >= compStartRow)
                {
                    // 生成 17 列包含自适应公式与元件属性的二维矩阵
                    object[,] compMatrix = Tool.BuildComponentRowsMatrix(compStartRow, compEndRow, detRow, 21, cab.Components);
                    // 批量写入元器件完整区域
                    sheet.Range[$"A{compStartRow}:U{compEndRow}"].Formula = compMatrix;

                    // 批量写入 AD 列 CAD 句柄扩展列 (原 AA 列)
                    int rowCount = compEndRow - compStartRow + 1;
                    // 初始化单列二维句柄矩阵
                    object[,] handleMatrix = new object[rowCount, 1];
                    for (int r = 0; r < rowCount; r++)
                    {
                        if (cab.Components != null && r < cab.Components.Count && !string.IsNullOrWhiteSpace(cab.Components[r].Handle))
                        {
                            // 填充 CAD 实体句柄
                            handleMatrix[r, 0] = cab.Components[r].Handle;
                        }
                        else
                        {
                            // 空句柄占位
                            handleMatrix[r, 0] = string.Empty;
                        }
                    }
                    // 获取待写入 CAD 句柄的目标 AD 列区域 (第 30 列)
                    dynamic adCompRange = sheet.Range[$"AD{compStartRow}:AD{compEndRow}"];
                    // 强制将 AD 列格式设置为文本类型 "@"，彻底杜绝 26E8 等十六进制 handle 被 Excel 误解析为科学计数法数值 (如 2600000000)
                    adCompRange.NumberFormatLocal = "@";
                    // 一次性批量写入 AD 列 CAD 句柄
                    adCompRange.Value2 = handleMatrix;
                }

                // 5. 批量组装汇总行 1 行 13 列数据矩阵 (A~M 列一次性单次 Range 批量写入)
                // 提取箱柜有效数量 (最小为 1)
                int cabQty = cab.Header.Quantity > 0 ? cab.Header.Quantity : 1;
                // 提取箱柜单位 (优先读取 Header.Unit，若空则默认为"台") --硬编码: 箱柜单位--
                // 提取箱柜单位 (优先读取 Header.Unit，若空则默认为"台") --硬编码: 箱柜单位--
                string cabUnit = !string.IsNullOrWhiteSpace(cab.Header.Unit) ? cab.Header.Unit : "台";

                // 提取重名区分标记 (如: (2), (3)，唯一或首台为空)
                string dupTag = (cab.Header.DuplicateTag ?? string.Empty).Trim();
                // 提取基础备注/位置信息 (不按位置分表时 Header.Remark 存放了布置位置)
                string baseRemark = (cab.Header.Remark ?? string.Empty).Trim();

                // 最终备注列内容：位置与重名标记以空格组合（如 "一层配电房 (2)"，无标记时为 "一层配电房"，无位置时为 "(2)"）
                string finalRemark = string.Empty;
                if (!string.IsNullOrEmpty(baseRemark) && !string.IsNullOrEmpty(dupTag))
                {
                    finalRemark = $"{baseRemark} {dupTag}";
                }
                else if (!string.IsNullOrEmpty(baseRemark))
                {
                    finalRemark = baseRemark;
                }
                else if (!string.IsNullOrEmpty(dupTag))
                {
                    finalRemark = dupTag;
                }

                object[,] sumRowMatrix = new object[1, 13];
                // A 列写入自适应序号公式
                sumRowMatrix[0, 0] = "=ROW()-ROW(A$6)"; // A 列: 序号 --硬编码--
                // B 列写入箱柜名称 (柜号)
                sumRowMatrix[0, 1] = safeBoxName; // B 列: 箱柜名称 (柜号)
                // C 列写入型号/名称
                sumRowMatrix[0, 2] = string.IsNullOrWhiteSpace(cab.Header.Model) ? safeBoxName : cab.Header.Model; // C 列: 型号/名称
                // D 列写入安装方式 (用户需求：将原 M 列安装方式调整至 D 列)
                sumRowMatrix[0, 3] = installMode; // D 列: 安装方式
                // E 列写入单位
                sumRowMatrix[0, 4] = cabUnit; // E 列: 单位 (顶部箱柜默认写入"台") --硬编码: 单位名称--
                // F 列写入数量
                sumRowMatrix[0, 5] = cabQty; // F 列: 数量 (使用提取的有效数量)
                // G 列单价公式指向明细总计行单台单价 G 列
                sumRowMatrix[0, 6] = $"=G{tolsumRow}";
                // H 列总价公式
                sumRowMatrix[0, 7] = $"=F{sumRow}*G{sumRow}"; // H 列: 总价公式
                // I 列写入备注内容 (不按位置分表时为位置，同名时附加 (2), (3)... 标记)
                sumRowMatrix[0, 8] = finalRemark; // I 列: 备注（位置 + 重名标记）
                // J 列成本总价公式指向总计行
                sumRowMatrix[0, 9] = $"=K{tolsumRow}"; // J 列: 成本总价公式 (指向总计行)
                // K 列毛利公式
                sumRowMatrix[0, 10] = $"=H{sumRow}-J{sumRow}"; // K 列: 毛利公式
                // L 列毛利率公式
                sumRowMatrix[0, 11] = $"=IF(H{sumRow}=0,0,K{sumRow}/H{sumRow})"; // L 列: 毛利率公式
                // M 列用户要求留空 (原安装方式已挪至 D 列)
                sumRowMatrix[0, 12] = string.Empty; // M 列: 留空
                // 单次 COM 批量写入汇总行
                sheet.Range[$"A{sumRow}:M{sumRow}"].Formula = sumRowMatrix;

                // 6. 极致加速：规范注册当前箱柜的 4 个工作表级定义名称 (使用 SafeSetSheetName 避免同名残留冲突)
                string sumNameTag = $"Cab_Sum_{cabinetK}";
                string detNameTag = $"Cab_Det_{cabinetK}";
                string subsumNameTag = $"Cab_Subsum_{cabinetK}";
                string tolsumNameTag = $"Cab_Tolsum_{cabinetK}";

                // 统一通过 SafeSetSheetName 注册工作表级定义名称锚点 (规则 6 规范)
                Tool.SafeSetSheetName(sheet, sheetName, sumNameTag, sumRow);
                Tool.SafeSetSheetName(sheet, sheetName, detNameTag, detRow);
                Tool.SafeSetSheetName(sheet, sheetName, subsumNameTag, subsumRow);
                Tool.SafeSetSheetName(sheet, sheetName, tolsumNameTag, tolsumRow);

                // 7. 建立双向超链接绑定 (规则 6，在写入表头属性前完成绑定，杜绝旧链接残留导致的反向覆盖)
                try
                {
                    // 汇总行 A 列单元格句柄
                    dynamic sumAnchorCell = sheet.Cells[sumRow, 1];
                    // 明细行 A 列单元格句柄
                    dynamic detAnchorCell = sheet.Cells[detRow, 1];

                    // 汇总行 A 列超链接：若已存在就地更新，不存在则挂载新链接
                    if (sumAnchorCell.Hyperlinks != null && sumAnchorCell.Hyperlinks.Count > 0)
                    {
                        // 就地更新目标地址与序号文本
                        dynamic hl = sumAnchorCell.Hyperlinks[1];
                        hl.SubAddress = $"'{sheetName}'!{detNameTag}";
                        hl.TextToDisplay = Convert.ToString(cabinetK);
                    }
                    else
                    {
                        // 挂载汇总行超链接并显示箱柜序号
                        sheet.Hyperlinks.Add(
                            Anchor: sumAnchorCell,
                            Address: "",
                            SubAddress: $"'{sheetName}'!{detNameTag}",
                            TextToDisplay: Convert.ToString(cabinetK)
                        );
                    }

                    // 明细行 A 列超链接：若从母版克隆后已有超链接，必须就地更新，避免直接 Add 抛出 COM 异常被静默忽略
                    if (detAnchorCell.Hyperlinks != null && detAnchorCell.Hyperlinks.Count > 0)
                    {
                        // 就地更新返回汇总行子地址与屏幕提示
                        dynamic hl = detAnchorCell.Hyperlinks[1];
                        hl.SubAddress = $"'{sheetName}'!{sumNameTag}";
                        hl.ScreenTip = "返回汇总行"; // --硬编码: 屏幕提示文本--
                    }
                    else
                    {
                        // 挂载明细行返回顶部汇总行超链接
                        sheet.Hyperlinks.Add(
                            Anchor: detAnchorCell,
                            Address: "",
                            SubAddress: $"'{sheetName}'!{sumNameTag}",
                            ScreenTip: "返回汇总行" // --硬编码: 屏幕提示文本--
                        );
                    }
                }
                catch { }

                // 8. 写入明细信息行表头属性 (B列名称、I列备注与重名区分标记、AD列CAD坐标范围)
                sheet.Cells[detRow, 2].Value2 = safeBoxName;
                // I 列写入备注内容 (包含位置与重名标记，与顶部汇总行保持完全同步一致)
                sheet.Cells[detRow, 9].Value2 = finalRemark;
                if (cab.Header.MinMaxPoints != null && cab.Header.MinMaxPoints.Count > 0)
                {
                    // 提取表头坐标单元格并设为文本格式
                    dynamic adHeaderCell = sheet.Cells[detRow, 30];
                    // 强制设置单元格格式为文本类型 "@"
                    adHeaderCell.NumberFormatLocal = "@";
                    // 记录图纸范围坐标至 AD 列 (第 30 列)
                    adHeaderCell.Value2 = string.Join("-", cab.Header.MinMaxPoints);
                }
                // 若包含跨图源图纸与坐标元数据则写入 AE 列 (第 31 列) --硬编码: AE列索引31--
                if (!string.IsNullOrWhiteSpace(cab.Header.SourceDwgPath))
                {
                    // 提取 AE 列表头单元格
                    dynamic aeHeaderCell = sheet.Cells[detRow, 31]; // --硬编码: AE列索引31--
                    // 强制设置单元格格式为文本类型 "@"
                    aeHeaderCell.NumberFormatLocal = "@"; // --硬编码: 文本格式符--
                    // 写入源图纸路径及包围盒元数据
                    aeHeaderCell.Value2 = cab.Header.SourceDwgPath;
                }

                // 规则：明细表头行 (detRow + 1) A 列动态自适应绑定当前箱柜汇总行序号动态公式
                // 确保新克隆箱柜明细表头绑定 Cab_Sum_{cabinetK} 而非母版的 Cab_Sum_1
                sheet.Cells[detRow + 1, 1].Formula = $"=\"序号\" & {sumNameTag}"; // --硬编码: 明细表头序号公式--

                // 9. 仅刷新计费区域 A 列序号公式 (元器件区已在步骤 4 完整写入，跳过重复读写与小计覆写)
                RefreshCabinetFeeAreaFormulas(sheet, detRow, compStartRow, subsumRow, tolsumRow, skipComponentArea: true);

                // 10. 用户需求：在 tolsum 行 (总计行) 的 F 列 (第 6 列) 自动绑定动态联动公式指向顶部汇总行
                // 保证底表明细总计行数量与顶部汇总行 F 列双向自适应联动，修改顶部台数时底表明细自动生效
                sheet.Cells[tolsumRow, 6].Formula = $"=F{sumRow}";

                return true;
            }
            catch (Exception ex)
            {
                // 记录单箱柜导出异常日志
                LogHelper.WriteLog($"ExportSingleCabinetOptimized 异常: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 刷新箱柜计费区域自适应求和公式与 A 列序号 (规则 6 & 规则 7)
        /// 包含:
        /// 1. 小计行自适应求和公式 (H 列销售总价与 K 列成本总价)
        /// 2. 计费区域 (subsumRow 到 tolsumRow - 1) A 列智能适配 (用户定义[序号]或空则动态自适应，其他内容则原样保留)
        /// 3. 总计行 A 列显式设为“总计”
        /// </summary>
        /// <param name="sheet">目标工作表 COM 实例</param>
        /// <param name="detRow">明细表头行号 (基准公式为 detRow + 1)</param>
        /// <param name="compStartRow">元器件起始物理行号</param>
        /// <param name="subsumRow">明细小计物理行号</param>
        /// <param name="tolsumRow">明细总计物理行号</param>
        /// <summary>
        /// 规则 6、7 自愈刷新单台箱柜底部明细区域的元器件行公式、小计求和公式与计费区序号
        /// </summary>
        /// <param name="sheet">目标工作表 COM 句柄</param>
        /// <param name="detRow">箱柜信息行号 (Cab_Det)</param>
        /// <param name="compStartRow">元器件起始物理行号</param>
        /// <param name="subsumRow">明细小计物理行号 (Cab_Subsum)</param>
        /// <param name="tolsumRow">明细总计物理行号 (Cab_Tolsum)</param>
        /// <param name="skipComponentArea">是否跳过元器件区自愈（当刚由 BuildComponentRowsMatrix 全新写入后设为 true 以免重复读写）</param>
        /// <param name="repairSubtotalIfBroken">仅当为 true 且小计行公式缺失或报错时才补齐小计公式（默认 false 不覆写）</param>
        /// <returns>修复/刷新的元器件总行数</returns>
        public static int RefreshCabinetFeeAreaFormulas(
            dynamic sheet,
            int detRow,
            int compStartRow,
            int subsumRow,
            int tolsumRow,
            bool skipComponentArea = false,
            bool repairSubtotalIfBroken = false)
        {
            // 校验工作表与行号有效性
            if (sheet == null || tolsumRow <= subsumRow) return 0;
            // 记录当前箱柜修复的元器件总行数
            int fixedCompCount = 0;

            try
            {
                // 1. 刷新元器件区域 (compStartRow 至 subsumRow - 1) 的 A 列动态自适应序号公式及 G/H/J/K 列联动计算公式
                int compEndRow = subsumRow - 1;
                // 明细表头行号即 detRow + 1 (例如 det 为 296 时，表头为 297)
                int headerRow = detRow + 1;
                if (!skipComponentArea && compEndRow >= compStartRow)
                {
                    // 计算元器件区域总行数
                    int compRowCount = compEndRow - compStartRow + 1;
                    // 标记本次处理的元器件行数
                    fixedCompCount = compRowCount;
                    // 获取元器件区域 A 到 Q 列 (覆盖 17 列标准明细字段)
                    dynamic compRange = sheet.Range[$"A{compStartRow}:Q{compEndRow}"];
                    // 规则 7: 内存 2D 数组一次性读取既有公式与既有数值
                    object[,]? rawFormulas = null;
                    try { rawFormulas = compRange.Formula as object[,]; } catch { }
                    object[,]? rawValues = null;
                    try { rawValues = compRange.Value2 as object[,]; } catch { }

                    // 构建待批量回写的公式矩阵 (行数 compRowCount, 列数 17)
                    object[,] compMatrix = new object[compRowCount, 17];

                    // 遍历元器件区域的每一行
                    for (int c = 0; c < compRowCount; c++)
                    {
                        // 计算当前元器件在工作表中的实际物理行号
                        int physRow = compStartRow + c;
                        // 数组当前行的 1-based 索引
                        int rIdx = c + 1;

                        // A 列 (索引 0): 始终赋予标准自适应序号公式 =ROW()-ROW(A${headerRow}) --硬编码: 序号公式模板--
                        compMatrix[c, 0] = $"=ROW()-ROW(A${headerRow})";

                        // 先复制其他所有 16 列的原始公式或原始值，确保非公式字段完全原样保留
                        for (int col = 2; col <= 17; col++)
                        {
                            object? cellF = rawFormulas != null && rIdx <= rawFormulas.GetLength(0) && col <= rawFormulas.GetLength(1) ? rawFormulas[rIdx, col] : null;
                            object? cellV = rawValues != null && rIdx <= rawValues.GetLength(0) && col <= rawValues.GetLength(1) ? rawValues[rIdx, col] : null;
                            // 优先保留已有公式，若无公式则保留已有数值
                            compMatrix[c, col - 1] = (cellF != null && Convert.ToString(cellF)?.Trim()?.StartsWith("=") == true) ? cellF : cellV;
                        }

                        // 提取当前行 B 列元件名称与 C 列规格型号 (用于判空)
                        string bName = Convert.ToString(compMatrix[c, 1])?.Trim() ?? "";
                        string cModel = Convert.ToString(compMatrix[c, 2])?.Trim() ?? "";
                        // 提取当前行 G 列既有单价公式与数值
                        string gFormula = Convert.ToString(compMatrix[c, 6])?.Trim() ?? "";

                        // G 列 (索引 6): 校验单价公式是否缺失、损坏 (#REF!/#VALUE!)、跨表污染或引用错行
                        bool isGBroken = !gFormula.StartsWith("=") ||
                                         gFormula.Contains("#REF") ||
                                         gFormula.Contains("#VALUE") ||
                                         gFormula.Contains("#NAME?") ||
                                         gFormula.Contains("#N/A") ||
                                         gFormula.Contains("[") ||
                                         !gFormula.Contains($"M{physRow}");

                        // 无论 G 列是否损坏，均独立检查并补齐 L 列 (报出系数，索引 11) 默认公式
                        string lVal = Convert.ToString(compMatrix[c, 11])?.Trim() ?? "";
                        if (string.IsNullOrWhiteSpace(lVal))
                        {
                            // 默认赋予自适应系数公式: 判空则空，否则为 1 --硬编码: 加价系数公式--
                            compMatrix[c, 11] = $"=IF(AND(B{physRow}=\"\",C{physRow}=\"\"),\"\",1)";
                        }

                        // 无论 G 列是否损坏，均独立检查并补齐 N 列 (折扣系数，索引 13) 默认公式
                        string nVal = Convert.ToString(compMatrix[c, 13])?.Trim() ?? "";
                        if (string.IsNullOrWhiteSpace(nVal))
                        {
                            // 默认赋予自适应折扣公式: 判空则空，否则为 1 --硬编码: 采购折扣公式--
                            compMatrix[c, 13] = $"=IF(AND(B{physRow}=\"\",C{physRow}=\"\"),\"\",1)";
                        }

                        if (isGBroken)
                        {
                            // 若 G 列存有静态单价数值，且 M 列表价 (索引 12) 为空，则自动将静态单价平移沉淀至 M 列表价
                            string mVal = Convert.ToString(compMatrix[c, 12])?.Trim() ?? "";
                            if (!gFormula.StartsWith("=") && !string.IsNullOrWhiteSpace(gFormula) && string.IsNullOrWhiteSpace(mVal))
                            {
                                // 平移保存单价值至 M 列表价，确保手填价格不丢失
                                compMatrix[c, 12] = gFormula;
                            }

                            // 将 G 列强力恢复为模板标准动态联动单价公式 (由 M*L*N 组装) --硬编码: 单价标准公式--
                            compMatrix[c, 6] = $"=IF(AND(B{physRow}=\"\",C{physRow}=\"\"),\"\",ROUND(M{physRow}*L{physRow}*N{physRow},2))";
                        }

                        // H 列 (索引 7): 销售总价公式自愈 =IF(AND(B="",C=""),"",ROUND(F*G, 2))
                        string hFormula = Convert.ToString(compMatrix[c, 7])?.Trim() ?? "";
                        bool isHBroken = !hFormula.StartsWith("=") ||
                                         hFormula.Contains("#REF") ||
                                         hFormula.Contains("#VALUE") ||
                                         hFormula.Contains("#NAME?") ||
                                         hFormula.Contains("#N/A") ||
                                         hFormula.Contains("[") ||
                                         !hFormula.Contains($"F{physRow}") ||
                                         !hFormula.Contains($"G{physRow}");

                        if (isHBroken)
                        {
                            // 恢复标准销售总价联动公式 --硬编码: 销售总价公式--
                            compMatrix[c, 7] = $"=IF(AND(B{physRow}=\"\",C{physRow}=\"\"),\"\",ROUND(F{physRow}*G{physRow},2))";
                        }

                        // J 列 (索引 9): 成本单价公式自愈 =IF(AND(B="",C=""),"",ROUND(M*N, 2))
                        string jFormula = Convert.ToString(compMatrix[c, 9])?.Trim() ?? "";
                        bool isJBroken = !jFormula.StartsWith("=") ||
                                         jFormula.Contains("#REF") ||
                                         jFormula.Contains("#VALUE") ||
                                         jFormula.Contains("#NAME?") ||
                                         jFormula.Contains("#N/A") ||
                                         jFormula.Contains("[") ||
                                         !jFormula.Contains($"M{physRow}") ||
                                         !jFormula.Contains($"N{physRow}");

                        if (isJBroken)
                        {
                            // 恢复标准成本单价联动公式 --硬编码: 成本单价公式--
                            compMatrix[c, 9] = $"=IF(AND(B{physRow}=\"\",C{physRow}=\"\"),\"\",ROUND(M{physRow}*N{physRow},2))";
                        }

                        // K 列 (索引 10): 成本总价公式自愈 =IF(AND(B="",C=""),"",ROUND(J*F, 2))
                        string kFormula = Convert.ToString(compMatrix[c, 10])?.Trim() ?? "";
                        bool isKBroken = !kFormula.StartsWith("=") ||
                                         kFormula.Contains("#REF") ||
                                         kFormula.Contains("#VALUE") ||
                                         kFormula.Contains("#NAME?") ||
                                         kFormula.Contains("#N/A") ||
                                         kFormula.Contains("[") ||
                                         !kFormula.Contains($"J{physRow}") ||
                                         !kFormula.Contains($"F{physRow}");

                        if (isKBroken)
                        {
                            // 恢复标准成本总价联动公式 --硬编码: 成本总价公式--
                            compMatrix[c, 10] = $"=IF(AND(B{physRow}=\"\",C{physRow}=\"\"),\"\",ROUND(J{physRow}*F{physRow},2))";
                        }
                    }

                    // 规则 7: 内存单列批量写回，解耦公式列与型号/文本列，彻底杜绝包含 -/+ 字符的型号在 put_Formula 时崩溃
                    object[,] colA = new object[compRowCount, 1];
                    // G 列单价公式矩阵
                    object[,] colG = new object[compRowCount, 1];
                    // H 列总价公式矩阵
                    object[,] colH = new object[compRowCount, 1];
                    // J 列成本单价公式矩阵
                    object[,] colJ = new object[compRowCount, 1];
                    // K 列成本总价公式矩阵
                    object[,] colK = new object[compRowCount, 1];
                    // L 列报出系数公式矩阵
                    object[,] colL = new object[compRowCount, 1];
                    // M 列表价纯数值矩阵
                    object[,] colM = new object[compRowCount, 1];
                    // N 列采购折扣公式矩阵
                    object[,] colN = new object[compRowCount, 1];

                    // 批量提取各列数据
                    for (int c = 0; c < compRowCount; c++)
                    {
                        colA[c, 0] = compMatrix[c, 0];
                        colG[c, 0] = compMatrix[c, 6];
                        colH[c, 0] = compMatrix[c, 7];
                        colJ[c, 0] = compMatrix[c, 9];
                        colK[c, 0] = compMatrix[c, 10];
                        colL[c, 0] = compMatrix[c, 11];
                        colM[c, 0] = compMatrix[c, 12];
                        colN[c, 0] = compMatrix[c, 13];
                    }

                    // A 列序号公式批量安全写入
                    sheet.Range[$"A{compStartRow}:A{compEndRow}"].Formula = colA;
                    // G 列销售单价公式批量安全写入
                    sheet.Range[$"G{compStartRow}:G{compEndRow}"].Formula = colG;
                    // H 列销售总价公式批量安全写入
                    sheet.Range[$"H{compStartRow}:H{compEndRow}"].Formula = colH;
                    // J 列成本单价公式批量安全写入
                    sheet.Range[$"J{compStartRow}:J{compEndRow}"].Formula = colJ;
                    // K 列成本总价公式批量安全写入
                    sheet.Range[$"K{compStartRow}:K{compEndRow}"].Formula = colK;
                    // L 列报出系数公式/数值批量安全写入
                    sheet.Range[$"L{compStartRow}:L{compEndRow}"].Formula = colL;
                    // M 列表价数值使用 Value2 安全赋值 (杜绝公式解析干扰)
                    sheet.Range[$"M{compStartRow}:M{compEndRow}"].Value2 = colM;
                    // N 列采购折扣公式/数值批量安全写入
                    sheet.Range[$"N{compStartRow}:N{compEndRow}"].Formula = colN;
                }

                // 2. 规则 7：一次性提取计费区域 A 列公式与数值，仅修正 A 列序号公式（默认不覆写小计 H/K 公式）
                int feeRowCount = tolsumRow - subsumRow;
                if (feeRowCount > 0)
                {
                    // 单次读取计费区域 A 列范围
                    dynamic feeRangeA = sheet.Range[$"A{subsumRow}:A{tolsumRow - 1}"];
                    // 兼容单行 COM 标量与多行二维数组的本地读取器
                    object? rawFormulasObj = null;
                    object? rawValuesObj = null;
                    try { rawFormulasObj = feeRangeA.Formula; } catch { }
                    try { rawValuesObj = feeRangeA.Value2; } catch { }

                    // 从二维数组或单行标量中提取单元格文本
                    string ReadSingleColCell(object? raw, int rowIdx)
                    {
                        if (raw is object[,] arr)
                            return rowIdx <= arr.GetLength(0) ? (Convert.ToString(arr[rowIdx, 1])?.Trim() ?? "") : "";
                        // 单行区域 Excel COM 直接返回标量值
                        return rowIdx == 1 ? (Convert.ToString(raw)?.Trim() ?? "") : "";
                    }

                    // 构建最终待回写的 A 列序号矩阵 (规则 7: 数组批量写回)
                    object[,] feeSeqMatrix = new object[feeRowCount, 1];
                    for (int f = 0; f < feeRowCount; f++)
                    {
                        // 提取当前行对应的原始公式文本与显示文本
                        string fFormula = ReadSingleColCell(rawFormulasObj, f + 1);
                        string fValue = ReadSingleColCell(rawValuesObj, f + 1);

                        // 用户自定义为[序号]、原公式包含ROW(、或文本留空时，才动态生成序号公式
                        if (fValue == "[序号]" || fFormula == "[序号]" || fFormula.IndexOf("ROW(", StringComparison.OrdinalIgnoreCase) >= 0 || (string.IsNullOrWhiteSpace(fFormula) && string.IsNullOrWhiteSpace(fValue)))
                        {
                            // 动态序号公式指向当前箱柜自身明细表头行 (detRow + 1) --硬编码: 序号公式模板--
                            feeSeqMatrix[f, 0] = $"=ROW()-ROW(A${detRow + 1})";
                        }
                        // 若用户自定义了非 ROW 的特定公式
                        else if (fFormula.StartsWith("="))
                        {
                            // 原样保留用户自定义的公式表达式
                            feeSeqMatrix[f, 0] = fFormula;
                        }
                        // 若用户定义为其他文本或特定编号内容 (如 "1", "-", "一" 等)
                        else
                        {
                            // 严格遵循用户定义内容，原样回填
                            feeSeqMatrix[f, 0] = !string.IsNullOrEmpty(fValue) ? fValue : fFormula;
                        }
                    }
                    // 一次性批量写回计费区域 A 列
                    feeRangeA.Formula = feeSeqMatrix;

                    // 3. 仅在显式要求自愈（如强制全量修复定义名称）时，才检查并补齐已损坏的小计公式
                    if (repairSubtotalIfBroken)
                    {
                        // 默认定位在计费首行，优先按 B 列“小计”关键字精确锁定
                        int actualSubsumRow = subsumRow;
                        object? rawBObj = null;
                        try { rawBObj = sheet.Range[$"B{subsumRow}:B{tolsumRow - 1}"].Value2; } catch { }
                        for (int f = 0; f < feeRowCount; f++)
                        {
                            // 兼容单行标量与多行数组读取 B 列项目名称
                            string bVal = ReadSingleColCell(rawBObj, f + 1);
                            if (bVal.Contains("小计"))
                            {
                                // 锁定真实小计行并退出扫描
                                actualSubsumRow = subsumRow + f;
                                break;
                            }
                        }

                        // 判断公式是否缺失或已损坏（绝不覆盖健康公式）
                        bool IsBrokenFormula(string? f) =>
                            string.IsNullOrWhiteSpace(f) || !f.StartsWith("=") ||
                            f.Contains("#REF") || f.Contains("#VALUE") || f.Contains("#NAME?") || f.Contains("#N/A");

                        // 分别检查 H 列销售总价与 K 列成本总价小计公式
                        string curH = Convert.ToString(sheet.Cells[actualSubsumRow, 8].Formula)?.Trim() ?? "";
                        string curK = Convert.ToString(sheet.Cells[actualSubsumRow, 11].Formula)?.Trim() ?? "";
                        if (IsBrokenFormula(curH))
                        {
                            // H 列损坏时补齐自表头总价行起的自适应求和公式
                            sheet.Cells[actualSubsumRow, 8].Formula = $"=ROUND(SUM(H{compStartRow - 1}:INDEX(H:H,ROW()-1)),2)";
                        }
                        if (IsBrokenFormula(curK))
                        {
                            // K 列损坏时补齐自表头总价行起的自适应求和公式
                            sheet.Cells[actualSubsumRow, 11].Formula = $"=ROUND(SUM(K{compStartRow - 1}:INDEX(K:K,ROW()-1)),2)";
                        }
                    }
                }

                // 4. 确保总计行 A 列显式设为“总计”
                sheet.Cells[tolsumRow, 1].Value2 = "总计"; // --硬编码: 总计行标签--

                // 返回本次自愈修复的元器件行总数
                return fixedCompCount;
            }
            catch (Exception ex)
            {
                // 记录刷新计费区域公式异常日志
                LogHelper.WriteLog($"RefreshCabinetFeeAreaFormulas 异常: {ex.Message}");
                return 0;
            }
        }

        /// <summary>
        /// 根据目标分类名称获取已有分类工作表或新建标准分类表
        /// </summary>
        private static dynamic? ResolveCategorySheet(
            dynamic app,
            dynamic activeWb,
            string targetCategory,
            string lastSheetName,
            ref string updatedSheetName)
        {
            // 若未填写分类名称，优先沿用上一个工作表或当前活动表
            if (string.IsNullOrWhiteSpace(targetCategory))
            {
                // 若上一个表名有效且存在
                if (!string.IsNullOrWhiteSpace(lastSheetName))
                {
                    try { return activeWb.Worksheets[lastSheetName]; } catch { }
                }

                // 否则获取当前活动工作表
                dynamic? activeSheet = activeWb.ActiveSheet;
                if (activeSheet != null)
                {
                    // 记录表名并返回
                    updatedSheetName = Convert.ToString(activeSheet.Name) ?? "";
                    return activeSheet;
                }

                // 若均无则返回第一个工作表
                dynamic firstWs = activeWb.Worksheets[1];
                updatedSheetName = Convert.ToString(firstWs.Name) ?? "";
                return firstWs;
            }

            // 若与上一个箱柜分类名称相同，直接复用上一个工作表
            if (string.Equals(targetCategory, lastSheetName, StringComparison.OrdinalIgnoreCase))
            {
                try { return activeWb.Worksheets[lastSheetName]; } catch { }
            }

            // 检查工作簿中是否已经存在同名工作表
            foreach (dynamic ws in activeWb.Worksheets)
            {
                // 忽略大小写比对表名
                if (string.Equals(Convert.ToString(ws.Name)?.Trim(), targetCategory, StringComparison.OrdinalIgnoreCase))
                {
                    // 找到了同名分类表，直接激活并复用
                    ws.Activate();
                    updatedSheetName = Convert.ToString(ws.Name) ?? "";
                    return ws;
                }
            }

            // 工作簿中不存在该分类表，调用统一创建分类表接口
            var createReq = new Models.CreateCategoryRequest
            {
                CategoryName = targetCategory,
                InitialCabinetName = "箱柜1"
            };

            // 执行新建分类表与联动项目信息表
            var res = CreateNewCategory(createReq, app);
            if (res != null && res.Success)
            {
                try
                {
                    // 获取新建的分类工作表
                    dynamic newWs = activeWb.Worksheets[targetCategory];
                    updatedSheetName = Convert.ToString(newWs.Name) ?? "";
                    return newWs;
                }
                catch { }
            }

            // 若新建失败则回退当前活动工作表
            dynamic? fallback = activeWb.ActiveSheet;
            if (fallback != null) updatedSheetName = Convert.ToString(fallback.Name) ?? "";
            return fallback;
        }

        /// <summary>
        /// 根据当前工作表及物理行号，智能解析获取该行所属的箱柜名称（柜号）
        /// 支持从汇总行 (Cab_Sum)、明细信息行 (Cab_Det) 及明细元器件行反查所属箱柜
        /// </summary>
        /// <param name="sheet">Excel 工作表 COM 对象</param>
        // 多工作表箱柜区间与名称高速内存缓存 (零 COM 耗时，毫秒级瞬发)
        // Key: 工作表名称，Value: (缓存产生时间戳, 该表所有箱柜的 (明细起始行, 明细终止行, 汇总行, 箱柜名称, 源图纸路径) 列表)
        private static readonly Dictionary<string, (DateTime CacheTime, List<(int StartRow, int EndRow, int SumRow, string CabName, string SourceDwg)> Cabinets)> _activeCabinetSheetCache =
            new Dictionary<string, (DateTime, List<(int, int, int, string, string)>)>(StringComparer.OrdinalIgnoreCase);

        // 缓存有效期设为 5 分钟 (单元格高频切换时 100% 内存瞬发命中)
        private static readonly TimeSpan ActiveCabinetCacheExpiry = TimeSpan.FromMinutes(5);

        /// <summary>
        /// 清空箱柜名称缓存 (当新建箱柜、插入行或刷新表格时调用)
        /// </summary>
        public static void InvalidateActiveCabinetCache(string? sheetName = null)
        {
            // 校验是否指定了特定工作表
            if (string.IsNullOrEmpty(sheetName))
            {
                // 清空全簿所有工作表缓存
                _activeCabinetSheetCache.Clear();
            }
            else
            {
                // 仅移除指定工作表缓存
                _activeCabinetSheetCache.Remove(sheetName);
            }

            // 同步清空 Tool 中的工作表有效箱柜映射短效缓存
            Tool.InvalidateSheetCabinetsCache(sheetName);
        }

        /// <summary>
        /// 单台新建箱柜后，增量更新 _activeCabinetSheetCache 内存缓存（避免清空 Tool._sheetValidCabinetsCache 造成重复全表扫描）
        /// </summary>
        internal static void AppendActiveCabinetToSheetCache(
            string sheetName,
            int newDetRow,
            int newTolsumRow,
            string cabName,
            string sourceDwg,
            bool insertedSummaryRow,
            int newSumRow = 0)
        {
            // 校验工作表名称与行号有效性
            if (string.IsNullOrEmpty(sheetName) || newDetRow <= 0) return;

            // 若当前工作表已存在缓存列表，则顺延已有明细行 (+1) 并追加新箱柜区间
            if (_activeCabinetSheetCache.TryGetValue(sheetName, out var cached) && cached.Cabinets != null)
            {
                var updatedList = new List<(int StartRow, int EndRow, int SumRow, string CabName, string SourceDwg)>(cached.Cabinets.Count + 1);
                foreach (var item in cached.Cabinets)
                {
                    // 若顶部汇总表插入了 1 行，下方已有明细起止行同步 +1，原有汇总行保持不变
                    int sRow = insertedSummaryRow ? item.StartRow + 1 : item.StartRow;
                    int eRow = insertedSummaryRow ? item.EndRow + 1 : item.EndRow;
                    updatedList.Add((sRow, eRow, item.SumRow, item.CabName, item.SourceDwg));
                }
                // 追加本次新建的箱柜区间（含汇总行行号）
                updatedList.Add((newDetRow, Math.Max(newDetRow, newTolsumRow), newSumRow, cabName ?? string.Empty, sourceDwg ?? string.Empty));
                _activeCabinetSheetCache[sheetName] = (DateTime.UtcNow, updatedList);
            }
        }

        /// <summary>
        /// 根据当前单元格物理行号，智能逆向解析提取其归属的箱柜名称 (柜号)
        /// 具备两级加速：超链接短路 (0ms) + 全表箱柜内存缓存 (0ms)，绝不阻塞主线程
        /// </summary>
        /// <param name="sheet">活动工作表 COM 实例</param>
        /// <param name="row">物理行号</param>
        /// <returns>箱柜名称，若未识别或不在箱柜区域则返回空字符串</returns>
        public static string GetActiveCabinetName(dynamic? sheet, int row)
        {
            // 校验工作表与行号有效性
            if (sheet == null || row <= 0) return string.Empty;

            try
            {
                // 获取当前工作表纯文本名称
                string sheetName = Convert.ToString(sheet.Name)?.Trim() ?? string.Empty;
                // 排除空表名或系统保留/报表工作表
                if (string.IsNullOrEmpty(sheetName) || Tool.IsReservedOrReportSheet(sheetName))
                {
                    // 非箱柜分类明细表直接返回空
                    return string.Empty;
                }

                var now = DateTime.UtcNow;

                // 0. 【高速内存缓存命中 (0ms 纯内存)】：若在有效期内直接比对内存区间（含顶部汇总行 SumRow）
                if (_activeCabinetSheetCache.TryGetValue(sheetName, out var cachedEntry) &&
                    (now - cachedEntry.CacheTime) < ActiveCabinetCacheExpiry)
                {
                    // 纯内存遍历快速比对
                    foreach (var cab in cachedEntry.Cabinets)
                    {
                        // 若命中顶部汇总行或底部箱柜明细与计费区间，直接返回箱柜名称
                        if ((cab.SumRow > 0 && row == cab.SumRow) || (row >= cab.StartRow && row <= cab.EndRow))
                        {
                            return cab.CabName;
                        }
                    }
                    // 在有效缓存期内若未落在任何箱柜区间，说明在空行或表头，直接返回空
                    return string.Empty;
                }

                // 读取全局配置的定义名称前缀
                var (sumPrefix, detPrefix, _, _) = CabinetPrefixConfig.Current;

                // 1. 【极速短路 (0ms)】：检查当前行 A 列是否具备超链接（快速命中 Sum 汇总行或 Det 明细行）
                try
                {
                    // 获取当前行 A 列单元格
                    dynamic aCell = sheet.Cells[row, 1];
                    // 判断是否存在超链接对象
                    if (aCell != null && aCell.Hyperlinks != null && aCell.Hyperlinks.Count > 0)
                    {
                        // 提取超链接子地址文本
                        string subAddr = Convert.ToString(aCell.Hyperlinks[1].SubAddress) ?? string.Empty;
                        // 若超链接指向明细行或汇总行，说明当前行本身即为箱柜关键行
                        if (subAddr.Contains(detPrefix) || subAddr.Contains(sumPrefix))
                        {
                            // 直接读取当前行 B 列（第 2 列）的箱柜名称
                            string directName = Convert.ToString(sheet.Cells[row, 2].Value2)?.Trim() ?? string.Empty;
                            // 若名称有效直接返回
                            if (!string.IsNullOrEmpty(directName))
                            {
                                return directName;
                            }
                        }
                    }
                }
                catch { }

                // 2. 【扫描映射并建立全表箱柜内存缓存】：当前行非 Sum/Det 锚点行，一次性检索有效箱柜映射
                var validCabinets = Tool.GetSheetValidCabinets((object)sheet);
                // 校验箱柜列表有效性
                if (validCabinets == null || validCabinets.Count == 0) return string.Empty;

                // 一次性构建全表所有箱柜的物理范围、汇总行与名称并存入内存缓存
                var cabinetList = new List<(int StartRow, int EndRow, int SumRow, string CabName, string SourceDwg)>();
                string resultName = string.Empty;

                // 遍历解析全表箱柜 (优先使用纯整数缓存行号 DetRow / TolsumRow / SubsumRow / SumRow，避免跨进程 COM 调用及 Det 为 null 漏匹配)
                foreach (var kvp in validCabinets)
                {
                    var anchor = kvp.Value;
                    int startR = anchor.DetRow > 0 ? anchor.DetRow : (anchor.Det != null ? Convert.ToInt32(anchor.Det.Row) : 0);
                    int endR = anchor.TolsumRow > 0 ? anchor.TolsumRow : (anchor.Tolsum != null ? Convert.ToInt32(anchor.Tolsum.Row) : 0);
                    int sumR = anchor.SumRow > 0 ? anchor.SumRow : (anchor.Sum != null ? Convert.ToInt32(anchor.Sum.Row) : 0);
                    // 必须包含有效明细行
                    if (startR > 0)
                    {
                        // 若 Tolsum 为 0 容错以 Subsum + 10 作为区间上限
                        if (endR <= 0)
                        {
                            int subR = anchor.SubsumRow > 0 ? anchor.SubsumRow : (anchor.Subsum != null ? Convert.ToInt32(anchor.Subsum.Row) : 0);
                            if (subR > 0) endR = subR + 10;
                        }
                        // 从明细行读取箱柜名称
                        string cName = Convert.ToString(sheet.Cells[startR, 2].Value2)?.Trim() ?? string.Empty;
                        // 兜底从汇总行读取箱柜名称
                        if (string.IsNullOrEmpty(cName) && sumR > 0)
                        {
                            cName = Convert.ToString(sheet.Cells[sumR, 2].Value2)?.Trim() ?? string.Empty;
                        }
                        // 从明细信息行 AE 列 (第 31 列) 提取源 DWG 图纸完整路径 --硬编码: AE列索引31--
                        string srcDwg = Convert.ToString(sheet.Cells[startR, 31].Value2)?.Trim() ?? string.Empty;

                        // 登记有效箱柜区间
                        if (!string.IsNullOrEmpty(cName))
                        {
                            // 将箱柜起止行、汇总行、名称及源图纸路径存入列表
                            cabinetList.Add((startR, Math.Max(startR, endR), sumR, cName, srcDwg));
                            // 若当前正在查询的行刚好落在汇总行或明细区间，记录结果
                            if (((sumR > 0 && row == sumR) || (row >= startR && row <= Math.Max(startR, endR))) && string.IsNullOrEmpty(resultName))
                            {
                                resultName = cName;
                            }
                        }
                    }
                }

                // 写入静态缓存供后续几十次/几百次按键与单元格切换 0ms 瞬间直出
                _activeCabinetSheetCache[sheetName] = (now, cabinetList);

                return resultName;
            }
            catch
            {
                // 异常静默返回空字符串
            }

            // 最终未识别返回空
            return string.Empty;
        }

        /// <summary>
        /// 根据当前单元格物理行号，智能解析获取其归属箱柜的源 DWG 图纸物理路径 (从 Cab_Det 行 AE 列提取)
        /// 优先走 _activeCabinetSheetCache 0ms 内存命中，支持顶部 Cab_Sum 行与底部明细行双向反查
        /// </summary>
        /// <param name="sheet">活动工作表 COM 实例</param>
        /// <param name="row">物理行号</param>
        /// <returns>源 DWG 文件路径，若未记录则返回空字符串</returns>
        public static string GetActiveCabinetSourceDwg(dynamic? sheet, int row)
        {
            // 校验工作表与行号有效性
            if (sheet == null || row <= 0) return string.Empty;

            try
            {
                // 获取当前工作表名称
                string sheetName = Convert.ToString(sheet.Name)?.Trim() ?? string.Empty;
                // 排除空表名或系统保留工作表
                if (string.IsNullOrEmpty(sheetName) || Tool.IsReservedOrReportSheet(sheetName))
                {
                    // 非分类表直接返回空
                    return string.Empty;
                }

                // 先确保全表缓存已构建或命中
                _ = GetActiveCabinetName(sheet, row);

                // 1. 优先从内存缓存区间比对 (0ms，同时支持顶部 SumRow 与底部明细区间精准命中)
                if (_activeCabinetSheetCache.TryGetValue(sheetName, out var cachedEntry))
                {
                    // 遍历当前工作表缓存的箱柜区间
                    foreach (var cab in cachedEntry.Cabinets)
                    {
                        // 命中顶部汇总行或底部明细区间直接返回源 DWG 路径（避免同名箱柜串图）
                        if ((cab.SumRow > 0 && row == cab.SumRow) || (row >= cab.StartRow && row <= cab.EndRow))
                        {
                            return cab.SourceDwg;
                        }
                    }
                }

                // 2. 若用户点击的是顶部汇总行 (Cab_Sum)，通过 A 列超链接反查对应的 Cab_Det 行或按箱柜名匹配
                string rowCabName = Convert.ToString(sheet.Cells[row, 2].Value2)?.Trim() ?? string.Empty;
                // 若 B 列存在箱柜名且缓存中存在同名箱柜则直接返回其 SourceDwg
                if (!string.IsNullOrEmpty(rowCabName) && _activeCabinetSheetCache.TryGetValue(sheetName, out var cachedForSum))
                {
                    // 在缓存中查找同名箱柜
                    var matched = cachedForSum.Cabinets.FirstOrDefault(c => string.Equals(c.CabName, rowCabName, StringComparison.OrdinalIgnoreCase));
                    // 命中则返回其源图纸路径
                    if (!string.IsNullOrEmpty(matched.SourceDwg))
                    {
                        return matched.SourceDwg;
                    }
                }
            }
            catch
            {
                // 忽略解析异常
            }

            // 未命中返回空字符串
            return string.Empty;
        }

        /// <summary>
        /// 精确判断指定行是否为顶部汇总行 (Cab_Sum_*)，并返回其对应的明细信息行 (Cab_Det_*)、箱柜名称与源 DWG 路径
        /// 优先走 _activeCabinetSheetCache 0ms 内存命中，避免按同名箱柜模糊匹配串图
        /// </summary>
        /// <param name="sheet">活动工作表 COM 实例</param>
        /// <param name="row">待检测的物理行号</param>
        /// <param name="detRow">输出对应的 Cab_Det_* 明细信息行号</param>
        /// <param name="cabName">输出对应的箱柜名称</param>
        /// <param name="sourceDwg">输出对应的源 DWG 文件路径</param>
        /// <returns>命中顶部汇总行返回 true，否则返回 false</returns>
        public static bool TryGetSummaryRowCabinetLink(
            dynamic? sheet,
            int row,
            out int detRow,
            out string cabName,
            out string sourceDwg)
        {
            detRow = 0;
            cabName = string.Empty;
            sourceDwg = string.Empty;

            // 校验工作表与行号有效性
            if (sheet == null || row <= 0) return false;

            try
            {
                // 获取当前工作表纯文本名称并排除系统保留表
                string sheetName = Convert.ToString(sheet.Name)?.Trim() ?? string.Empty;
                if (string.IsNullOrEmpty(sheetName) || Tool.IsReservedOrReportSheet(sheetName))
                {
                    return false;
                }

                // 若当前工作表尚未建立缓存或缓存已过期，触发一次全表缓存构建
                var now = DateTime.UtcNow;
                if (!_activeCabinetSheetCache.TryGetValue(sheetName, out var cachedEntry) ||
                    (now - cachedEntry.CacheTime) >= ActiveCabinetCacheExpiry)
                {
                    // 调用 GetActiveCabinetName 建立最新内存缓存
                    _ = GetActiveCabinetName(sheet, row);
                    if (!_activeCabinetSheetCache.TryGetValue(sheetName, out cachedEntry))
                    {
                        return false;
                    }
                }

                // 遍历内存缓存按 SumRow 精确匹配顶部汇总行（0ms 纯内存）
                foreach (var cab in cachedEntry.Cabinets)
                {
                    if (cab.SumRow > 0 && row == cab.SumRow)
                    {
                        // 输出关联的明细行号、箱柜名称与源 DWG 路径
                        detRow = cab.StartRow;
                        cabName = cab.CabName;
                        sourceDwg = cab.SourceDwg;
                        return detRow > 0;
                    }
                }
            }
            catch
            {
                // 解析异常时返回未命中
            }

            return false;
        }

    }
}
