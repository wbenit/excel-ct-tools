using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using ExcelDna.Integration;
using ExcelAddInDemo.Models;
using static ExcelAddInDemo.Tool;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 业务服务分部类：常规样式甲方投标报表生成与导出
    /// </summary>
    public static partial class ExcelServices
    {
        // 投标报表导出窗口静态单例引用 (可空)
        private static Forms.TenderReportRegularForm? _tenderReportRegularForm;

        /// <summary>
        /// 启动并弹出基于 WebView2 + Vue 3 的“常规样式投标报表”导出向导窗口 (非模态，可编辑 Excel)
        /// </summary>
        public static void ShowTenderReportRegularDialog()
        {
            try
            {
                // 以非模态方式展示常规报表窗口，保持 Excel 处于可交互编辑状态
                ShowModelessForm(ref _tenderReportRegularForm, () => new Forms.TenderReportRegularForm());
            }
            catch (Exception ex)
            {
                // 弹出异常提示信息
                System.Windows.Forms.MessageBox.Show($"弹出常规样式投标报表窗口失败: {ex.Message}", "错误提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 扫描当前活动工作簿，抓取项目基础信息及所有分类工作表中的箱柜统计
        /// </summary>
        /// <returns>工程信息与分类概况列表元组</returns>
        public static (TenderReportProjectInfo ProjectInfo, List<TenderReportCategoryGroup> Categories) GetTenderReportInitialData()
        {
            // 初始化返回的工程基础信息对象
            var projectInfo = new TenderReportProjectInfo();
            // 初始化返回的分类工作表概况列表
            var categories = new List<TenderReportCategoryGroup>();

            try
            {
                // 安全获取当前 Excel 宿主应用程序 COM 实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return (projectInfo, categories);

                // 获取当前活动工作簿
                dynamic activeWb = app.ActiveWorkbook;
                if (activeWb == null) return (projectInfo, categories);

                // 默认使用工作簿文件名作为项目备用名称
                string wbName = Path.GetFileNameWithoutExtension(Convert.ToString(activeWb.Name) ?? "");
                projectInfo.ProjectName = wbName;
                projectInfo.QuotationDate = DateTime.Now.ToString("yyyy-MM-dd");

                // 1. 尝试从【项目信息】工作表一次性读取工程与客户信息
                try
                {
                    dynamic? infoSheet = null;
                    try { infoSheet = activeWb.Sheets["项目信息"]; } catch { }

                    if (infoSheet != null)
                    {
                        // 一次性读取项目信息工作表 A1:C30 区域至内存二维数组 (规则 7 / 规则 12)
                        dynamic infoRange = infoSheet.Range["A1:C30"];
                        object[,] infoMatrix = (object[,])infoRange.Value2;

                        // 提取工程名称 (Cell B5)
                        string pName = Convert.ToString(infoMatrix[5, 2]) ?? "";
                        if (!string.IsNullOrWhiteSpace(pName)) projectInfo.ProjectName = pName;

                        // 提取报价文件编号 / 单号 (Cell B7)
                        projectInfo.QuotationNumber = Convert.ToString(infoMatrix[7, 2]) ?? "";
                        // 提取报价编制人 (Cell B8)
                        projectInfo.Bidder = Convert.ToString(infoMatrix[8, 2]) ?? "";
                        // 提取报价日期 (Cell B9)
                        string pDate = Convert.ToString(infoMatrix[9, 2]) ?? "";
                        if (!string.IsNullOrWhiteSpace(pDate)) projectInfo.QuotationDate = pDate;
                        // 提取项目描述 / 备注 (Cell B12)
                        projectInfo.ProjectRemark = Convert.ToString(infoMatrix[12, 2]) ?? "";

                        // 提取客户甲方单位名称 (Cell B14)
                        projectInfo.CustomerName = Convert.ToString(infoMatrix[14, 2]) ?? "";
                        // 提取客户联系人 (Cell B15)
                        projectInfo.CustomerContact = Convert.ToString(infoMatrix[15, 2]) ?? "";
                        // 提取客户联系电话 (Cell B16)
                        projectInfo.CustomerPhone = Convert.ToString(infoMatrix[16, 2]) ?? "";

                        // 提取供货单位本单位名称 (Cell B22 或 Cell B1)
                        string fName = Convert.ToString(infoMatrix[22, 2]) ?? Convert.ToString(infoMatrix[1, 2]) ?? "";
                        projectInfo.FactoryName = fName;
                        // 提取供货单位联系人 (Cell B24)
                        projectInfo.FactoryContact = Convert.ToString(infoMatrix[24, 2]) ?? "";
                        // 提取供货单位电话 (Cell B25)
                        projectInfo.FactoryPhone = Convert.ToString(infoMatrix[25, 2]) ?? "";
                    }
                }
                catch (Exception exInfo)
                {
                    // 记录读取项目信息异常
                    LogHelper.WriteLog($"[TenderReport] 读取项目信息工作表异常: {exInfo.Message}");
                }

                // 2. 遍历所有工作表，提取有效分类及箱柜基础台数统计
                foreach (dynamic sheet in activeWb.Worksheets)
                {
                    string sheetName = Convert.ToString(sheet.Name) ?? string.Empty;
                    string trimmedName = sheetName.Trim();

                    // 过滤已知的系统非分类辅助表 --硬编码--
                    if (string.Equals(trimmedName, "项目信息", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(trimmedName, "元件汇总表", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(trimmedName, "汇总调价表", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(trimmedName, "封面", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(trimmedName, "屏柜汇总表", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(trimmedName, "屏柜分项表", StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    // 调用全局通用工具方法提取当前表的有效箱柜锚点 (规则 6 / 规则 11)
                    var validCabinets = Tool.GetSheetValidCabinets(sheet, activeWb);

                    int cabTotalQty = 0;
                    decimal cabTotalAmount = 0;
                    var cabinetList = new List<TenderReportCabinetItem>();

                    if (validCabinets.Count > 0)
                    {
                        // 扫描每个箱柜的汇总行或信息行进行汇总计算
                        for (int i = 0; i < validCabinets.Count; i++)
                        {
                            var cab = validCabinets[i];
                            int cabQty = 1;
                            decimal cabPrice = 0;
                            string cabNo = "";
                            string cabName = "";
                            string cabModel = "";
                            string cabRemark = "";

                            try
                            {
                                // 若具备顶部汇总行锚点，直接读取汇总行数据
                                if (cab.Value.Sum != null)
                                {
                                    int sumRow = Convert.ToInt32(cab.Value.Sum.Row);
                                    // 一次性读取汇总行 A 列到 J 列数据数组 (规则 12)
                                    dynamic sumRange = sheet.Range[sheet.Cells[sumRow, 1], sheet.Cells[sumRow, 10]];
                                    object[,] sumMatrix = (object[,])sumRange.Value2;

                                    cabNo = Convert.ToString(sumMatrix[1, 2]) ?? "";      // 柜号 (Col 2)
                                    cabName = Convert.ToString(sumMatrix[1, 3]) ?? "";    // 箱柜名称 (Col 3)
                                    cabModel = Convert.ToString(sumMatrix[1, 4]) ?? "";   // 箱柜型号 (Col 4)

                                    // 读取箱柜数量 (优先 Col 6，兜底 Col 5)
                                    object qVal = sumMatrix[1, 6] ?? sumMatrix[1, 5];
                                    if (qVal != null && int.TryParse(Convert.ToString(qVal), out int parsedQ) && parsedQ > 0)
                                    {
                                        cabQty = parsedQ;
                                    }

                                    // 读取单价与总价 (Col 7 单价，Col 8 总价)
                                    object pVal = sumMatrix[1, 7];
                                    if (pVal != null && decimal.TryParse(Convert.ToString(pVal), out decimal parsedP))
                                    {
                                        cabPrice = parsedP;
                                    }

                                    cabRemark = Convert.ToString(sumMatrix[1, 9]) ?? "";  // 备注 (Col 9)
                                }
                                else if (cab.Value.Det != null)
                                {
                                    // 兜底从明细信息行读取
                                    int detRow = Convert.ToInt32(cab.Value.Det.Row);
                                    cabNo = Convert.ToString(sheet.Cells[detRow, 2].Value2) ?? "";
                                    cabName = Convert.ToString(sheet.Cells[detRow, 8].Value2) ?? "";
                                    cabModel = Convert.ToString(sheet.Cells[detRow, 4].Value2) ?? "";
                                }
                            }
                            catch { }

                            cabTotalQty += cabQty;
                            cabTotalAmount += (cabPrice * cabQty);

                            // 构建箱柜简要项加入分类
                            cabinetList.Add(new TenderReportCabinetItem
                            {
                                Index = i + 1,
                                CabinetNo = cabNo,
                                CabinetName = cabName,
                                CabinetModel = cabModel,
                                Quantity = cabQty,
                                UnitPrice = cabPrice,
                                TotalPrice = cabPrice * cabQty,
                                // 依据是否存在明细锚点标记是否为无明细箱柜
                                IsNoDetail = (cab.Value.Det == null),
                                Remark = cabRemark
                            });
                        }
                    }

                    // 记录该工作表的扫描详情日志
                    LogHelper.WriteLog($"[TenderReport] 扫描工作表 [{sheetName}]: 锚点数={validCabinets.Count}, 箱柜台数={cabTotalQty}, 合价={cabTotalAmount}");

                    // 仅当扫描到有效箱柜时纳入分类工作表导出候选
                    if (validCabinets.Count > 0 || cabinetList.Count > 0)
                    {
                        // 添加分类分组
                        categories.Add(new TenderReportCategoryGroup
                        {
                            CategoryName = sheetName,
                            TotalCabinetCount = cabTotalQty,
                            TotalAmount = cabTotalAmount,
                            IsSelected = true,
                            Cabinets = cabinetList
                        });
                    }
                    else
                    {
                        // 若未扫描到锚点但不是系统表，保留作为候选分类 (台数0) 供用户按需选勾
                        categories.Add(new TenderReportCategoryGroup
                        {
                            CategoryName = sheetName,
                            TotalCabinetCount = 0,
                            TotalAmount = 0,
                            IsSelected = true,
                            Cabinets = cabinetList
                        });
                    }
                }
            }
            catch (Exception ex)
            {
                // 全局捕获异常记录日志
                LogHelper.WriteLog($"[TenderReport] 抓取初始报表数据异常: {ex.Message}");
            }

            // 返回提取的项目信息与分类列表
            return (projectInfo, categories);
        }

        /// <summary>
        /// 核心生成引擎：执行常规样式投标报表导出并输出为全新独立的 Excel 工作簿
        /// </summary>
        /// <param name="config">前端确认提交的导出参数配置</param>
        /// <returns>包含成功状态与文件路径的导出结果</returns>
        public static TenderReportExportResult ExportTenderReportRegular(TenderReportExportConfig config)
        {
            var result = new TenderReportExportResult();

            if (config == null)
            {
                result.Message = "导出配置对象为空，无法执行报表导出";
                return result;
            }

            try
            {
                // 记录进入常规报表导出引擎日志
                LogHelper.WriteLog($"[TenderReport] 开始执行导出: 工程=[{config.ProjectInfo?.ProjectName}], 选中分类数={config.SelectedCategories?.Count ?? 0}");

                // 获取 Excel 宿主应用程序实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null)
                {
                    result.Message = "无法连接至 Excel 宿主应用程序";
                    LogHelper.WriteLog($"[TenderReport] 导出终止: {result.Message}");
                    return result;
                }

                // 获取当前活动算价工作簿
                dynamic activeWb = app.ActiveWorkbook;
                if (activeWb == null)
                {
                    result.Message = "当前没有打开的活动算价工作簿";
                    LogHelper.WriteLog($"[TenderReport] 导出终止: {result.Message}");
                    return result;
                }

                // 1. 定位常规样式报表模板文件全路径 (Resources\TenderReport_Regular.xlsx)
                string appDir = Tool.GetAppDirectory();
                string templatePath = Path.Combine(appDir, "Resources", "TenderReport_Regular.xlsx");

                // 若首选路径不存在，尝试从基目录或当前目录检索兜底
                if (!File.Exists(templatePath))
                {
                    templatePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Resources", "TenderReport_Regular.xlsx");
                }

                // 再次校验模板文件是否存在
                if (!File.Exists(templatePath))
                {
                    result.Message = $"未找到常规样式报表模板文件: {templatePath}";
                    LogHelper.WriteLog($"[TenderReport] 导出终止: {result.Message}");
                    return result;
                }

                LogHelper.WriteLog($"[TenderReport] 报表模板定位成功: {templatePath}");

                // 2. 深度采集选中分类中的完整箱柜及元器件明细数据 (内存全量提取，无频繁 COM 穿梭)
                List<TenderReportCategoryGroup> exportCategories = CollectFullCategoryDetails((object)activeWb, config.SelectedCategories);
                int totalCabs = exportCategories.Sum(c => c.TotalCabinetCount);
                LogHelper.WriteLog($"[TenderReport] 分类数据提取完成: 分类组数={exportCategories.Count}, 总箱柜台数={totalCabs}");

                if (exportCategories.Count == 0)
                {
                    result.Message = "选中的分类中未找到有效的箱柜或元器件数据，已终止导出";
                    LogHelper.WriteLog($"[TenderReport] 导出终止: {result.Message}");
                    return result;
                }

                // 3. 计算生成目标文件路径
                string targetPath = config.TargetFilePath;
                if (string.IsNullOrWhiteSpace(targetPath))
                {
                    // 默认生成在工程同级目录下，按项目名称及时间戳命名
                    string activeWbDir = "";
                    try { activeWbDir = activeWb.Path; } catch { }
                    if (string.IsNullOrWhiteSpace(activeWbDir))
                    {
                        activeWbDir = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                    }

                    string safeProjName = string.IsNullOrWhiteSpace(config.ProjectInfo.ProjectName) ? "工程" : config.ProjectInfo.ProjectName;
                    // 过滤文件名中的非法字符
                    foreach (char invalidChar in Path.GetInvalidFileNameChars())
                    {
                        safeProjName = safeProjName.Replace(invalidChar, '_');
                    }

                    string fileName = $"{safeProjName}_甲方投标报表_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx";
                    targetPath = Path.Combine(activeWbDir, fileName);
                }

                // 临时拷贝模板作为全新的目标报表工作簿物理文件
                File.Copy(templatePath, targetPath, true);

                // 通过 Excel COM 打开该目标工作簿进行全量数据填充
                dynamic reportWb = app.Workbooks.Open(targetPath);
                if (reportWb == null)
                {
                    result.Message = "打开目标报表工作簿失败";
                    return result;
                }

                // 临时挂起屏幕刷新、事件响应与自动计算提升填充性能
                app.ScreenUpdating = false;
                app.EnableEvents = false;
                app.Calculation = -4135; // xlCalculationManual 手动重算

                try
                {
                    // 提取用户前端提交的高级偏好配置
                    var settings = config.Settings ?? new TenderReportSettings();

                    // 3.5 依据用户勾选的“明细归并与脱敏选项”，执行内存级数据合并与辅材累加 (金额绝对守恒)
                    ApplyAuxMerge(exportCategories, settings);

                    // 3.6 依据用户勾选的“合并【铜排】(保留一行)”，执行内存级多规格铜排归并（累加总重量，型号TMY）
                    ApplyCopperBarsMerge(exportCategories, settings);

                    // 4. 填充《封面》工作表
                    PopulateCoverWorksheet(reportWb, config.ProjectInfo, config.IncludeCover);

                    // 5. 填充《屏柜汇总表》工作表 (记录各箱柜在汇总表的物理行，用于一键定位双向跳转)
                    Dictionary<int, int> cabSumRowMap = PopulateSummaryWorksheet(reportWb, config.ProjectInfo, exportCategories, config.IncludeSummary, settings);

                    // 6. 填充《屏柜分项表》工作表 (支持按分类独立分 Sheet 与单表输出两种模式，收集各箱柜单价单元格)
                    var cabPriceRefMap = PopulateDetailWorksheets(reportWb, config.ProjectInfo, exportCategories, config.IncludeDetail, settings, cabSumRowMap);

                    // 6.1 链接屏柜汇总表箱柜单价至分项表单台合计单元格，打通全表联动调价公式链
                    if (settings.TotalWithFormula && cabPriceRefMap != null && cabPriceRefMap.Count > 0)
                    {
                        LinkSummaryCabinetPricesToDetail(reportWb, cabSumRowMap, cabPriceRefMap, settings);
                    }

                    // 6.5 全量替换导出报表中的企业 Logo 图片 (重点闭环：导出报表 logo 100% 生效)
                    try
                    {
                        // 同步从本地企业设置中加载当前生效的数据 (零死锁风险)
                        var entSettings = Controllers.EnterpriseSettingsController.LoadSettingsDirect();
                        // 提取有效 Logo (若本地未配置，尝试从当前活动工程的项目信息主表获取)
                        string targetLogo = entSettings?.LogoBase64 ?? string.Empty;

                        // 校验 Logo 数据有效性
                        if (!string.IsNullOrWhiteSpace(targetLogo))
                        {
                            // 遍历导出目标报表中的所有工作表 (覆盖《封面》、《屏柜汇总表》及各《屏柜分项表》)
                            foreach (dynamic repWs in reportWb.Worksheets)
                            {
                                try
                                {
                                    // 将企业 Logo 替换写入每一个报表工作表表头
                                    SyncLogoImageToSheet(repWs, targetLogo);
                                }
                                catch (Exception exRepWs)
                                {
                                    // 记录单个报表工作表 Logo 替换日志
                                    LogHelper.WriteLog($"[TenderReport] 替换报表工作表 [{repWs?.Name}] Logo 异常: {exRepWs.Message}");
                                }
                            }
                        }
                    }
                    catch (Exception exReportLogo)
                    {
                        // 记录报表 Logo 替换全局异常
                        LogHelper.WriteLog($"[TenderReport] 导出报表全局同步 Logo 异常: {exReportLogo.Message}");
                    }

                    // 恢复自动计算并执行一次全局重算（调用 Application.Calculate 避免 COM 动态调度异常）
                    app.Calculation = -4105; // xlCalculationAutomatic
                    try { app.Calculate(); } catch { }

                    // 激活首选可见工作表
                    ActivateFirstVisibleSheet(reportWb);

                    // 保存填充完成的目标工作簿
                    reportWb.Save();

                    // 汇总统计输出结果指标
                    result.Success = true;
                    result.OutputFilePath = targetPath;
                    result.ExportedCategoryCount = exportCategories.Count;
                    result.ExportedCabinetCount = exportCategories.Sum(c => c.TotalCabinetCount);
                    result.ExportedTotalAmount = exportCategories.Sum(c => c.TotalAmount);
                    result.Message = $"常规样式投标报表导出成功！共导出 {result.ExportedCategoryCount} 个分类，{result.ExportedCabinetCount} 台箱柜。";

                    // 7. 若勾选自动展示且工作簿已存在，切换至前台展示
                    if (config.AutoOpen)
                    {
                        reportWb.Activate();
                    }
                    else
                    {
                        // 若未勾选自动展示，静默关闭已保存的工作簿
                        reportWb.Close(false);
                    }
                }
                finally
                {
                    // 恢复 Excel 全局事件响应机制
                    try { app.EnableEvents = true; } catch { }
                    // 恢复屏幕刷新
                    try { app.ScreenUpdating = true; } catch { }
                }
            }
            catch (Exception ex)
            {
                result.Success = false;
                result.Message = $"报表生成失败: {ex.Message}";
                LogHelper.WriteLog($"[TenderReport] 导出常规投标报表失败: {ex.ToString()}");
            }

            return result;
        }

        /// <summary>
        /// 深度提取选中分类工作表中的所有箱柜及内部元器件明细（采用二维数组一次性读取，严格遵循规则 7 / 规则 12）
        /// </summary>
        private static List<TenderReportCategoryGroup> CollectFullCategoryDetails(dynamic activeWb, List<string> selectedCategoryNames)
        {
            var result = new List<TenderReportCategoryGroup>();
            var targetNameSet = new HashSet<string>(selectedCategoryNames ?? new List<string>(), StringComparer.OrdinalIgnoreCase);

            foreach (dynamic sheet in activeWb.Worksheets)
            {
                string sName = Convert.ToString(sheet.Name) ?? "";
                // 排除系统保留表与报表表，严禁作为分类提取
                if (Tool.IsReservedOrReportSheet(sName))
                {
                    continue;
                }
                if (targetNameSet.Count > 0 && !targetNameSet.Contains(sName))
                {
                    continue;
                }

                // 规则 8: 在操作 Excel 提取前执行 FixAndFillCabinetNamesForSheet 确保规则 6 定义名称与计费起止行正确
                try
                {
                    Tool.FixAndFillCabinetNamesForSheet(sheet);
                }
                catch (Exception exFix)
                {
                    LogHelper.WriteLog($"[TenderReport] 表 [{sName}] 自愈探测安全跳过: {exFix.Message}");
                }

                // 获取有效箱柜列表 (规则 6 / 规则 11)
                var validCabinets = Tool.GetSheetValidCabinets(sheet, activeWb);
                if (validCabinets.Count == 0) continue;

                var categoryGroup = new TenderReportCategoryGroup
                {
                    CategoryName = sName,
                    IsSelected = true
                };

                for (int i = 0; i < validCabinets.Count; i++)
                {
                    var cabAnchor = validCabinets[i].Value;
                    // 依据是否存在明细锚点判定是否为无明细箱柜
                    var cabinetItem = new TenderReportCabinetItem
                    {
                        Index = i + 1,
                        IsNoDetail = (cabAnchor.Det == null)
                    };

                    // 1. 提取箱柜基础汇总属性 (柜号、名称、型号、台数、单价、合价、备注)
                    if (cabAnchor.Sum != null)
                    {
                        int sumRow = Convert.ToInt32(cabAnchor.Sum.Row);
                        // 一次性读取汇总行 1 到 10 列数组 (规则 12)
                        dynamic sumRange = sheet.Range[sheet.Cells[sumRow, 1], sheet.Cells[sumRow, 10]];
                        object[,]? sumMatrix = null;
                        try { sumMatrix = sumRange.Value2 as object[,]; } catch { }

                        if (sumMatrix != null && sumMatrix.GetLength(0) >= 1 && sumMatrix.GetLength(1) >= 7)
                        {
                            int cols = sumMatrix.GetLength(1);
                            cabinetItem.CabinetNo = Convert.ToString(sumMatrix[1, 2]) ?? "";
                            cabinetItem.CabinetName = Convert.ToString(sumMatrix[1, 3]) ?? "";
                            cabinetItem.CabinetModel = Convert.ToString(sumMatrix[1, 4]) ?? "";

                            object qVal = cols >= 6 ? (sumMatrix[1, 6] ?? sumMatrix[1, 5]) : sumMatrix[1, 5];
                            if (qVal != null && int.TryParse(Convert.ToString(qVal), out int q) && q > 0)
                            {
                                cabinetItem.Quantity = q;
                            }

                            object pVal = sumMatrix[1, 7];
                            if (pVal != null && decimal.TryParse(Convert.ToString(pVal), out decimal p))
                            {
                                cabinetItem.UnitPrice = p;
                            }

                            cabinetItem.TotalPrice = cabinetItem.UnitPrice * cabinetItem.Quantity;
                            cabinetItem.Remark = cols >= 9 ? (Convert.ToString(sumMatrix[1, 9]) ?? "") : "";
                        }
                    }

                    // 2. 提取明细箱柜信息行属性 (尺寸、图号)
                    if (cabAnchor.Det != null)
                    {
                        int detRow = Convert.ToInt32(cabAnchor.Det.Row);
                        try
                        {
                            // 读取明细行尺寸与图号
                            cabinetItem.Size = Convert.ToString(sheet.Cells[detRow, 5].Value2) ?? "";
                            cabinetItem.CadDrawingNo = Convert.ToString(sheet.Cells[detRow, 10].Value2) ?? "";
                        }
                        catch { }

                        // 3. 提取元器件明细列表 (起点 detRow+2，终点 subsumRow-1，规则 6 / 规则 11)
                        if (cabAnchor.Subsum != null)
                        {
                            int subsumRow = Convert.ToInt32(cabAnchor.Subsum.Row);
                            int startCompRow = detRow + 2;
                            int endCompRow = subsumRow - 1;

                            if (endCompRow >= startCompRow)
                            {
                                int compRowCount = endCompRow - startCompRow + 1;
                                // 一次性将元器件整块区域 A 列至 AB 列 (共 28 列) 读入内存二维数组 (规则 7 / 规则 12)
                                dynamic compRange = sheet.Range[sheet.Cells[startCompRow, 1], sheet.Cells[endCompRow, 28]];
                                object[,]? compMatrix = null;
                                try { compMatrix = compRange.Value2 as object[,]; } catch { }

                                if (compMatrix != null)
                                {
                                    int matrixRows = compMatrix.GetLength(0);
                                    int matrixCols = compMatrix.GetLength(1);

                                    int compSeq = 1;
                                    for (int r = 1; r <= Math.Min(compRowCount, matrixRows); r++)
                                    {
                                        string compName = Convert.ToString(compMatrix[r, 2]) ?? "";
                                        string compModel = Convert.ToString(compMatrix[r, 3]) ?? "";

                                        // 过滤空行与空白无效行
                                        if (string.IsNullOrWhiteSpace(compName) && string.IsNullOrWhiteSpace(compModel))
                                        {
                                            continue;
                                        }

                                        string compManufacturer = Convert.ToString(compMatrix[r, 4]) ?? "";
                                        string compUnit = Convert.ToString(compMatrix[r, 5]) ?? "台";

                                        decimal compQty = 1;
                                        object cQVal = compMatrix[r, 6];
                                        if (cQVal != null && decimal.TryParse(Convert.ToString(cQVal), out decimal cq))
                                        {
                                            compQty = cq;
                                        }

                                        decimal compPrice = 0;
                                        object cPVal = compMatrix[r, 7];
                                        if (cPVal != null && decimal.TryParse(Convert.ToString(cPVal), out decimal cp))
                                        {
                                            compPrice = cp;
                                        }

                                        decimal compTotal = compQty * compPrice;
                                        object cTVal = compMatrix[r, 8];
                                        if (cTVal != null && decimal.TryParse(Convert.ToString(cTVal), out decimal ct) && ct > 0)
                                        {
                                            compTotal = ct;
                                        }

                                        string compRemark = Convert.ToString(compMatrix[r, 9]) ?? "";

                                        // 提取 Q 列 (第 17 列) 物料类别与 AB 列 (第 28 列) 二次组标记
                                        string compCategory = matrixCols >= 17 ? (Convert.ToString(compMatrix[r, 17])?.Trim() ?? "") : "";
                                        string compGroupTag = matrixCols >= 28 ? (Convert.ToString(compMatrix[r, 28])?.Trim() ?? "") : "";

                                        // 铜排特征判定 (名称为铜排、型号以 TMY 开头，或类别为材料且包含铜排)
                                        bool isCopper = compName.Equals("铜排", StringComparison.OrdinalIgnoreCase) ||
                                                        compName.Contains("铜排") ||
                                                        compModel.StartsWith("TMY", StringComparison.OrdinalIgnoreCase) ||
                                                        (string.Equals(compCategory, "材料", StringComparison.OrdinalIgnoreCase) && compName.Contains("铜"));

                                        // 配线/电线特征判定 (名称为电线、类别为电线、备注包含配线，或型号以常见线缆开头)
                                        bool isWire = compName.Equals("电线", StringComparison.OrdinalIgnoreCase) ||
                                                      string.Equals(compCategory, "电线", StringComparison.OrdinalIgnoreCase) ||
                                                      compRemark.Contains("配线") ||
                                                      compRemark.Contains("一次线") ||
                                                      compRemark.Contains("二次线") ||
                                                      compModel.StartsWith("BV-", StringComparison.OrdinalIgnoreCase) ||
                                                      compModel.StartsWith("BVR-", StringComparison.OrdinalIgnoreCase) ||
                                                      compModel.StartsWith("RV-", StringComparison.OrdinalIgnoreCase) ||
                                                      compModel.StartsWith("RVV-", StringComparison.OrdinalIgnoreCase) ||
                                                      compModel.StartsWith("WDZ-", StringComparison.OrdinalIgnoreCase);

                                        // 元件组/方案特征判定 (二次组标记、名称包含二次组/元件组，或备注包含二次组/方案)
                                        bool isComponentGroup = compGroupTag.Contains("二次组") ||
                                                                compName.Contains("二次组") ||
                                                                compName.Contains("元件组") ||
                                                                compRemark.Contains("二次组") ||
                                                                compRemark.Contains("方案");

                                        cabinetItem.Components.Add(new TenderReportComponentItem
                                        {
                                            Index = compSeq++,
                                            Name = compName,
                                            Model = compModel,
                                            Manufacturer = compManufacturer,
                                            Unit = string.IsNullOrWhiteSpace(compUnit) ? "台" : compUnit,
                                            Quantity = compQty,
                                            UnitPrice = compPrice,
                                            TotalPrice = compTotal,
                                            Remark = compRemark,
                                            IsCopper = isCopper,
                                            IsWire = isWire,
                                            IsComponentGroup = isComponentGroup,
                                            Category = compCategory
                                        });
                                    }
                                }
                            }

                            // 4. 提取计费区域费用项清单 (起点 subsumRow，终点 tolsumRow-1，规则 6 / 规则 7)
                            int tolsumRow = cabAnchor.Tolsum != null ? Convert.ToInt32(cabAnchor.Tolsum.Row) : 0;
                            // 若 Tolsum 未直接锁定，容错探测向下寻找总计行
                            if (tolsumRow == 0)
                            {
                                int maxScan = Math.Min(subsumRow + 20, (int)sheet.UsedRange.Rows.Count);
                                for (int r = subsumRow + 1; r <= maxScan; r++)
                                {
                                    string aText = Convert.ToString(sheet.Cells[r, 1].Value2) ?? "";
                                    string bText = Convert.ToString(sheet.Cells[r, 2].Value2) ?? "";
                                    if (aText.Contains("总计") || bText.Contains("总计") || aText.StartsWith("Cab_Det_"))
                                    {
                                        tolsumRow = r;
                                        break;
                                    }
                                }
                            }

                            // 记录原分类表中小计行与总计行的物理行号 (用于计费区域公式动态映射)
                            cabinetItem.OriginalSubsumRow = subsumRow;
                            cabinetItem.OriginalTolsumRow = tolsumRow;

                            // 计算计费区域起止行号 (规则 6: subsumRow 至 tolsumRow - 1)
                            int startFeeRow = subsumRow;
                            int endFeeRow = tolsumRow > 0 ? tolsumRow - 1 : subsumRow;

                            if (endFeeRow >= startFeeRow)
                            {
                                int feeRowCount = endFeeRow - startFeeRow + 1;
                                // 一次性读取计费区域 A 列至 I 列二维数组 (规则 7 / 规则 12)
                                dynamic feeRange = sheet.Range[sheet.Cells[startFeeRow, 1], sheet.Cells[endFeeRow, 9]];
                                object[,]? feeMatrix = null;
                                // 同时一次性读取计费区域公式矩阵，支持保留同列引用公式
                                object[,]? feeFormulaMatrix = null;
                                try { feeMatrix = feeRange.Value2 as object[,]; } catch { }
                                try { feeFormulaMatrix = feeRange.Formula as object[,]; } catch { }

                                if (feeMatrix != null)
                                {
                                    int matrixRows = feeMatrix.GetLength(0);
                                    int feeSeq = 1;
                                    for (int r = 1; r <= Math.Min(feeRowCount, matrixRows); r++)
                                    {
                                        string feeName = Convert.ToString(feeMatrix[r, 2]) ?? "";
                                        // 规则 6: 计费区域不能有空行，跳过名称为空的无效行
                                        if (string.IsNullOrWhiteSpace(feeName)) continue;

                                        string feeModel = Convert.ToString(feeMatrix[r, 3]) ?? "";
                                        string feeMfr = Convert.ToString(feeMatrix[r, 4]) ?? "";
                                        string feeUnit = Convert.ToString(feeMatrix[r, 5]) ?? "";

                                        decimal feeQty = 0;
                                        object fqVal = feeMatrix[r, 6];
                                        if (fqVal != null && decimal.TryParse(Convert.ToString(fqVal), out decimal fq) && fq > 0)
                                        {
                                            feeQty = fq;
                                        }

                                        decimal feePrice = 0;
                                        object fpVal = feeMatrix[r, 7];
                                        if (fpVal != null && decimal.TryParse(Convert.ToString(fpVal), out decimal fp) && fp > 0)
                                        {
                                            feePrice = fp;
                                        }

                                        decimal feeTotal = 0;
                                        object ftVal = feeMatrix[r, 8];
                                        if (ftVal != null && decimal.TryParse(Convert.ToString(ftVal), out decimal ft))
                                        {
                                            feeTotal = ft;
                                        }
                                        else if (feeQty > 0 && feePrice > 0)
                                        {
                                            feeTotal = feeQty * feePrice;
                                        }

                                        string feeRemark = Convert.ToString(feeMatrix[r, 9]) ?? "";

                                        // 提取该费用项在原分类表中的物理行号与第 8 列 (合价列) 原始公式
                                        int origFeePhysicalRow = startFeeRow + r - 1;
                                        string origFeeFormula = "";
                                        if (feeFormulaMatrix != null && feeFormulaMatrix.GetLength(1) >= 8)
                                        {
                                            origFeeFormula = Convert.ToString(feeFormulaMatrix[r, 8]) ?? "";
                                        }

                                        // 加入计费项集合，完整保存物理行号与原公式
                                        cabinetItem.FeeItems.Add(new TenderReportComponentItem
                                        {
                                            Index = feeSeq++,
                                            Name = feeName,
                                            Model = feeModel,
                                            Manufacturer = feeMfr,
                                            Unit = feeUnit,
                                            Quantity = feeQty,
                                            UnitPrice = feePrice,
                                            TotalPrice = feeTotal,
                                            Remark = feeRemark,
                                            OriginalRow = origFeePhysicalRow,
                                            OriginalFormula = origFeeFormula
                                        });
                                    }
                                }
                            }
                        }
                    }

                    categoryGroup.Cabinets.Add(cabinetItem);
                }

                categoryGroup.TotalCabinetCount = categoryGroup.Cabinets.Sum(c => c.Quantity);
                categoryGroup.TotalAmount = categoryGroup.Cabinets.Sum(c => c.TotalPrice);
                result.Add(categoryGroup);
            }

            return result;
        }

        /// <summary>
        /// 依据用户勾选的“明细归并与脱敏选项”，在内存中将选中的【元件组】、【电线】、【铜排】合并至计费区【辅材】
        /// 确保元器件列表重新连续自增编号、计费区辅材累加、小计扣减、整柜与报表总金额绝对守恒
        /// </summary>
        /// <param name="categories">待导出的分类与箱柜元器件数据集合</param>
        /// <param name="settings">用户高级偏好设置</param>
        private static void ApplyAuxMerge(List<TenderReportCategoryGroup> categories, TenderReportSettings settings)
        {
            // 校验输入对象有效性
            if (categories == null || categories.Count == 0 || settings == null) return;

            // 提取 3 个维度的合并开关配置
            bool mergeCompGroup = settings.MergeComponentGroupToAux;
            bool mergeWire = settings.MergeWireToAux;
            bool mergeCopper = settings.MergeCopperToAux;

            // 若用户未勾选任何合并项，直接返回不作任何内存变动
            if (!mergeCompGroup && !mergeWire && !mergeCopper) return;

            try
            {
                int mergedCabCount = 0;
                decimal grandMergedAmount = 0;

                // 遍历所有待导出的分类工作表数据
                foreach (var cat in categories)
                {
                    if (cat?.Cabinets == null || cat.Cabinets.Count == 0) continue;

                    // 遍历分类下的每台箱柜
                    foreach (var cab in cat.Cabinets)
                    {
                        if (cab?.Components == null || cab.Components.Count == 0) continue;

                        // 1. 筛选被合并元器件与保留元器件
                        var toMergeList = new List<TenderReportComponentItem>();
                        var keepList = new List<TenderReportComponentItem>();

                        foreach (var comp in cab.Components)
                        {
                            if (comp == null) continue;

                            // 综合判定是否命中用户勾选的合并条件
                            bool shouldMerge = (mergeCopper && comp.IsCopper) ||
                                               (mergeWire && comp.IsWire) ||
                                               (mergeCompGroup && comp.IsComponentGroup);

                            if (shouldMerge)
                            {
                                toMergeList.Add(comp);
                            }
                            else
                            {
                                keepList.Add(comp);
                            }
                        }

                        // 若当前箱柜无符合合并条件的物料项，跳过该柜
                        if (toMergeList.Count == 0) continue;

                        // 2. 统计被合并物料项的总合价与明细分类标签
                        decimal mergedTotalAmount = toMergeList.Sum(x => x.TotalPrice);
                        mergedCabCount++;
                        grandMergedAmount += mergedTotalAmount;

                        var mergedTagList = new List<string>();
                        if (toMergeList.Any(x => x.IsCopper)) mergedTagList.Add("铜排");
                        if (toMergeList.Any(x => x.IsWire)) mergedTagList.Add("电线");
                        if (toMergeList.Any(x => x.IsComponentGroup)) mergedTagList.Add("元件组");
                        string mergedDesc = string.Join("、", mergedTagList);

                        // 3. 重新编排保留元器件的连续自增序号 (1, 2, 3...)
                        for (int idx = 0; idx < keepList.Count; idx++)
                        {
                            keepList[idx].Index = idx + 1;
                        }
                        cab.Components = keepList;

                        // 4. 维护计费区域费用项 (确保小计扣减、辅材累加、金额绝对守恒)
                        if (cab.FeeItems == null) cab.FeeItems = new List<TenderReportComponentItem>();

                        // 4.1 寻找小计/元器件小计行 (通常包含“小计”字样，防止 Name 为 null)
                        var subtotalFee = cab.FeeItems.FirstOrDefault(f => (f?.Name ?? "").Contains("小计"));
                        if (subtotalFee != null)
                        {
                            // 小计金额扣减合并项金额，保持与上方保留元器件列表合价完全一致
                            decimal remainingCompTotal = keepList.Sum(c => c.TotalPrice);
                            subtotalFee.TotalPrice = remainingCompTotal;
                            if (subtotalFee.UnitPrice > 0 || subtotalFee.Quantity <= 1)
                            {
                                subtotalFee.UnitPrice = remainingCompTotal;
                            }
                        }

                        // 4.2 寻找计费区“辅材”行 (若无则动态插入)
                        var auxFee = cab.FeeItems.FirstOrDefault(f => (f?.Name ?? "").Contains("辅材"));
                        if (auxFee != null)
                        {
                            // 累加辅材合价
                            auxFee.TotalPrice += mergedTotalAmount;
                            if (auxFee.Quantity > 0)
                            {
                                auxFee.UnitPrice = auxFee.TotalPrice / auxFee.Quantity;
                            }
                            else
                            {
                                auxFee.UnitPrice = auxFee.TotalPrice;
                                auxFee.Quantity = 1;
                            }

                            // 若配置开启在辅材备注注明包含项
                            if (settings.AuxRemarkShowMergedDetails && !string.IsNullOrWhiteSpace(mergedDesc))
                            {
                                if (string.IsNullOrWhiteSpace(auxFee.Remark))
                                {
                                    auxFee.Remark = $"含{mergedDesc}"; // --硬编码: 辅材包含说明--
                                }
                                else if (!auxFee.Remark.Contains(mergedDesc))
                                {
                                    auxFee.Remark = $"{auxFee.Remark}（含{mergedDesc}）"; // --硬编码: 辅材包含说明--
                                }
                            }
                        }
                        else
                        {
                            // 若原计费区域无辅材项，动态构建全新辅材费用项并插入
                            var newAux = new TenderReportComponentItem
                            {
                                Name = "辅材", // --硬编码: 计费辅材名称--
                                Model = string.Empty,
                                Unit = "项", // --硬编码: 计费辅材单位--
                                Quantity = 1,
                                UnitPrice = mergedTotalAmount,
                                TotalPrice = mergedTotalAmount,
                                Manufacturer = string.Empty,
                                Remark = (settings.AuxRemarkShowMergedDetails && !string.IsNullOrWhiteSpace(mergedDesc)) ? $"含{mergedDesc}" : string.Empty // --硬编码: 辅材包含说明--
                            };

                            // 确定插入位置：优先插入在“小计”行下一行，其次插入在“单台合计”前，否则追加至末尾
                            int insertIndex = -1;
                            if (subtotalFee != null)
                            {
                                insertIndex = cab.FeeItems.IndexOf(subtotalFee) + 1;
                            }
                            else
                            {
                                int singleTotalIndex = cab.FeeItems.FindIndex(f => (f?.Name ?? "").Contains("单台合计") || (f?.Name ?? "").Contains("单台总计"));
                                if (singleTotalIndex >= 0) insertIndex = singleTotalIndex;
                            }

                            if (insertIndex >= 0 && insertIndex <= cab.FeeItems.Count)
                            {
                                cab.FeeItems.Insert(insertIndex, newAux);
                            }
                            else
                            {
                                cab.FeeItems.Add(newAux);
                            }
                        }

                        // 4.3 刷新计费项序列号 (紧接元器件末尾自增)
                        for (int fi = 0; fi < cab.FeeItems.Count; fi++)
                        {
                            cab.FeeItems[fi].Index = keepList.Count + fi + 1;
                        }
                    }
                }

                LogHelper.WriteLog($"[TenderReport] ApplyAuxMerge 完成: 共归并 {mergedCabCount} 台箱柜物料, 累加金额={grandMergedAmount:F2}");
            }
            catch (Exception exMerge)
            {
                LogHelper.WriteLog($"[TenderReport] ApplyAuxMerge 异常: {exMerge}");
            }
        }

        /// <summary>
        /// 依据用户勾选的“合并【铜排】(保留一行)”，在内存中将箱柜内的多规格铜排归并为单行展示
        /// 累加总重量，综合单价采用加权平均单价（保留 2 位小数），型号统一显示为 TMY，重新自增元器件编号
        /// </summary>
        /// <param name="categories">待导出的分类与箱柜元器件数据集合</param>
        /// <param name="settings">用户报表导出配置</param>
        private static void ApplyCopperBarsMerge(List<TenderReportCategoryGroup> categories, TenderReportSettings settings)
        {
            // 校验输入集合及用户偏好设置有效性
            if (categories == null || categories.Count == 0 || settings == null) return;

            // 若用户未启用合并铜排，或已勾选合并铜排到辅材，则无需执行多排合并
            if (!settings.MergeCopperBars || settings.MergeCopperToAux) return;

            try
            {
                // 记录成功合并铜排的箱柜计数
                int mergedCabinetCount = 0;

                // 遍历所有待导出的分类工作表
                foreach (var cat in categories)
                {
                    // 若当前分类无箱柜数据则跳过
                    if (cat?.Cabinets == null || cat.Cabinets.Count == 0) continue;

                    // 遍历当前分类下的每台箱柜
                    foreach (var cab in cat.Cabinets)
                    {
                        // 若箱柜内无元器件明细项则跳过
                        if (cab?.Components == null || cab.Components.Count == 0) continue;

                        // 筛选当前箱柜中所有属于铜排的元器件项
                        var copperItems = cab.Components.Where(c => c != null && c.IsCopper).ToList();

                        // 若铜排项小于 2 行，无需执行合并，保持原样展示
                        if (copperItems.Count < 2) continue;

                        // 累加所有铜排行的总重量 (数量)
                        decimal totalWeight = copperItems.Sum(c => c.Quantity);

                        // 累加所有铜排行的总合价 (优先取 TotalPrice，若为 0 则通过单价*数量计算)
                        decimal totalAmount = copperItems.Sum(c => c.TotalPrice > 0 ? c.TotalPrice : (c.Quantity * c.UnitPrice));

                        // 计算加权平均综合单价并保留 2 位小数 (允许重新计算)
                        decimal avgUnitPrice = totalWeight > 0 ? Math.Round(totalAmount / totalWeight, 2) : 0;

                        // 依据重新计算后的综合单价与总重量推导最终合价
                        decimal recomputedTotal = Math.Round(totalWeight * avgUnitPrice, 2);

                        // 寻找首个铜排项在列表中的位置
                        int firstCopperIdx = cab.Components.FindIndex(c => c != null && c.IsCopper);
                        var firstCopper = cab.Components[firstCopperIdx];

                        // 将首个铜排项原地重塑为合并后的唯一样式
                        firstCopper.Name = "铜排"; // --硬编码: 归并后标准铜排名称--
                        // 型号按照业务决策统一约定为 TMY
                        firstCopper.Model = "TMY"; // --硬编码: 归并后标准铜排型号--
                        // 单位统一按重量单位公斤设定
                        firstCopper.Unit = "kg"; // --硬编码: 统一铜排重量单位--
                        firstCopper.Quantity = totalWeight;
                        firstCopper.UnitPrice = avgUnitPrice;
                        firstCopper.TotalPrice = recomputedTotal;

                        // 重新构建该箱柜的元器件明细列表 (保留首行铜排，移除其余多余铜排)
                        var newComponents = new List<TenderReportComponentItem>();
                        bool keptFirst = false;

                        // 遍历原有元器件进行重组
                        foreach (var comp in cab.Components)
                        {
                            if (comp == null) continue;
                            if (comp.IsCopper)
                            {
                                // 仅保留首个铜排合并项
                                if (!keptFirst)
                                {
                                    newComponents.Add(firstCopper);
                                    keptFirst = true;
                                }
                            }
                            else
                            {
                                // 非铜排元器件按原样保留
                                newComponents.Add(comp);
                            }
                        }

                        // 对保留的元器件列表重新连续自增编号 (1, 2, 3...)
                        for (int idx = 0; idx < newComponents.Count; idx++)
                        {
                            newComponents[idx].Index = idx + 1;
                        }
                        cab.Components = newComponents;

                        // 联动维护计费区域的小计金额与序号，确保数据自洽
                        if (cab.FeeItems != null && cab.FeeItems.Count > 0)
                        {
                            // 查找小计行对象
                            var subtotalFee = cab.FeeItems.FirstOrDefault(f => (f?.Name ?? "").Contains("小计"));
                            if (subtotalFee != null)
                            {
                                // 重新计算当前所有元器件的合价值
                                decimal currentCompTotal = newComponents.Sum(c => c.TotalPrice);
                                subtotalFee.TotalPrice = currentCompTotal;
                                if (subtotalFee.UnitPrice > 0 || subtotalFee.Quantity <= 1)
                                {
                                    subtotalFee.UnitPrice = currentCompTotal;
                                }
                            }

                            // 刷新计费项序列号紧随元器件自增
                            for (int fi = 0; fi < cab.FeeItems.Count; fi++)
                            {
                                cab.FeeItems[fi].Index = newComponents.Count + fi + 1;
                            }
                        }

                        mergedCabinetCount++;
                    }
                }

                // 输出铜排归并调试日志
                LogHelper.WriteLog($"[TenderReport] ApplyCopperBarsMerge 完成: 共归并 {mergedCabinetCount} 台箱柜的多规格铜排为单行 TMY");
            }
            catch (Exception exCopperMerge)
            {
                // 记录异常日志防止中断导出
                LogHelper.WriteLog($"[TenderReport] ApplyCopperBarsMerge 异常: {exCopperMerge}");
            }
        }

        /// <summary>
        /// 填充《封面》工作表占位符
        /// </summary>
        private static void PopulateCoverWorksheet(dynamic reportWb, TenderReportProjectInfo proj, bool includeCover)
        {
            dynamic? coverSheet = null;
            try { coverSheet = reportWb.Sheets["封面"]; } catch { }
            if (coverSheet == null) return;

            // 若用户未勾选导出封面，直接删除封面工作表
            if (!includeCover)
            {
                try { coverSheet.Delete(); } catch { }
                return;
            }

            try
            {
                // 一次性读取 A1:K45 区域公式与内容数组 (规则 12)
                dynamic coverRange = coverSheet.Range["A1:K45"];
                object[,] matrix = (object[,])coverRange.Value2;

                int rowCount = matrix.GetLength(0);
                int colCount = matrix.GetLength(1);

                // 内存遍历并精准替换占位符
                for (int r = 1; r <= rowCount; r++)
                {
                    for (int c = 1; c <= colCount; c++)
                    {
                        string val = Convert.ToString(matrix[r, c]) ?? "";
                        if (string.IsNullOrWhiteSpace(val)) continue;

                        bool changed = false;
                        if (val.Contains("[项目名称]")) { val = val.Replace("[项目名称]", proj.ProjectName); changed = true; }
                        if (val.Contains("[报价日期]")) { val = val.Replace("[报价日期]", proj.QuotationDate); changed = true; }
                        if (val.Contains("[报价单号]")) { val = val.Replace("[报价单号]", proj.QuotationNumber); changed = true; }
                        if (val.Contains("[本单位名称]")) { val = val.Replace("[本单位名称]", proj.FactoryName); changed = true; }
                        if (val.Contains("[客户单位]")) { val = val.Replace("[客户单位]", proj.CustomerName); changed = true; }
                        if (val.Contains("[本单位联系人]")) { val = val.Replace("[本单位联系人]", proj.FactoryContact); changed = true; }
                        if (val.Contains("[本单位电话]")) { val = val.Replace("[本单位电话]", proj.FactoryPhone); changed = true; }
                        if (val.Contains("[报价人]")) { val = val.Replace("[报价人]", proj.Bidder); changed = true; }

                        if (changed)
                        {
                            matrix[r, c] = val;
                        }
                    }
                }

                // 一次性将替换后的结果回写至 Excel 区域 (规则 12)
                coverRange.Value2 = matrix;
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[TenderReport] 填充封面工作表异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 填充《屏柜汇总表》工作表，并返回箱柜在汇总表中的物理行号映射字典
        /// </summary>
        /// <param name="reportWb">目标报表 Excel 工作簿</param>
        /// <param name="proj">项目基础信息</param>
        /// <param name="categories">分类与箱柜数据列表</param>
        /// <param name="includeSummary">是否输出汇总表</param>
        /// <param name="settings">用户自由配置偏好设置</param>
        /// <returns>箱柜全局索引到汇总表物理行号的映射字典</returns>
        private static Dictionary<int, int> PopulateSummaryWorksheet(
            dynamic reportWb,
            TenderReportProjectInfo proj,
            List<TenderReportCategoryGroup> categories,
            bool includeSummary,
            TenderReportSettings settings)
        {
            // 初始化箱柜全局索引到汇总表真实行号的映射字典
            var cabSumRowMap = new Dictionary<int, int>();

            dynamic? sumSheet = null;
            try { sumSheet = reportWb.Sheets["屏柜汇总表"]; } catch { }
            if (sumSheet == null) return cabSumRowMap;

            // 若用户未勾选导出汇总表，直接安全删除该工作表
            if (!includeSummary)
            {
                try { sumSheet.Delete(); } catch { }
                return cabSumRowMap;
            }

            try
            {
                // 1. 替换表头工程与供需信息 (Row 1 至 Row 10)
                dynamic headRange = sumSheet.Range["A1:I10"];
                object[,] headMatrix = (object[,])headRange.Value2;

                for (int r = 1; r <= 10; r++)
                {
                    for (int c = 1; c <= 9; c++)
                    {
                        string val = Convert.ToString(headMatrix[r, c]) ?? "";
                        if (string.IsNullOrWhiteSpace(val)) continue;

                        bool changed = false;
                        if (val.Contains("[项目名称]")) { val = val.Replace("[项目名称]", proj.ProjectName); changed = true; }
                        if (val.Contains("[报价日期]")) { val = val.Replace("[报价日期]", proj.QuotationDate); changed = true; }
                        if (val.Contains("[报价单号]")) { val = val.Replace("[报价单号]", proj.QuotationNumber); changed = true; }
                        if (val.Contains("[本单位名称]")) { val = val.Replace("[本单位名称]", proj.FactoryName); changed = true; }
                        if (val.Contains("[客户单位]")) { val = val.Replace("[客户单位]", proj.CustomerName); changed = true; }
                        if (val.Contains("[本单位联系人]")) { val = val.Replace("[本单位联系人]", proj.FactoryContact); changed = true; }
                        if (val.Contains("[本单位电话]")) { val = val.Replace("[本单位电话]", proj.FactoryPhone); changed = true; }

                        if (changed) { headMatrix[r, c] = val; }
                    }
                }
                headRange.Value2 = headMatrix;

                // 2. 创建临时工作表，暂存母版行（格式、字体、背景色与单元格合并）
                dynamic app = reportWb.Application;
                // 新建临时母版工作表用于存放纯净母版格式
                dynamic tempWs = reportWb.Worksheets.Add();
                // 确保临时工作表删除时不被警告弹窗打扰 --硬编码--
                try { app.DisplayAlerts = false; } catch { }

                try
                {
                    // 模板原结构：
                    // Row 11: 分类标题行 [分类名称] (绿色底色)
                    sumSheet.Rows[11].Copy(tempWs.Rows[1]);
                    // Row 12: 分类表头行 (灰底带边框)
                    sumSheet.Rows[12].Copy(tempWs.Rows[2]);
                    // Row 13: 箱柜数据模板行 (白底细网格边框，包含各字段占位符)
                    sumSheet.Rows[13].Copy(tempWs.Rows[3]);
                    // Row 14: 分类合计行 (浅绿底色，包含 [分类台数]、[分类总价])
                    sumSheet.Rows[14].Copy(tempWs.Rows[4]);
                    // Row 15: 项目总计行 (深绿底色，包含 [项目总价]、[项目台数]、[项目总价大写])
                    sumSheet.Rows[15].Copy(tempWs.Rows[5]);
                    // Row 16: 报价说明标签
                    sumSheet.Rows[16].Copy(tempWs.Rows[6]);
                    // Row 17: 报价说明内容 ([报价说明])
                    sumSheet.Rows[17].Copy(tempWs.Rows[7]);
                    // Row 18: 签名落款行 ([报价人]、[报价日期])
                    sumSheet.Rows[18].Copy(tempWs.Rows[8]);

                    // 清空 Row 11 及以后的全部旧行内容与格式，避免原有文字残留错位
                    sumSheet.Range["A11:Z1000"].Clear();

                    // 【核心机制：占位符动态列映射】：扫描母版数据行，自动识别字段对应物理列号
                    dynamic tplRowRange = tempWs.Range["A3:Z3"];
                    object[,] tplRowMatrix = (object[,])tplRowRange.Value2;
                    int maxCol = Math.Max(9, tplRowMatrix.GetLength(1));

                    // 默认兜底列号 (1-based)
                    int colCabSeq = 1;     // [箱柜序号]
                    int colCabNo = 2;      // [箱柜柜号] / [柜号]
                    int colCabName = 3;    // [箱柜名称]
                    int colCabModel = 4;   // [箱柜型号]
                    int colCabUnit = 5;    // [单位]
                    int colCabQty = 6;     // [数量]
                    int colCabPrice = 7;   // [箱柜单价] / [单价]
                    int colCabTotal = 8;   // [箱柜总价] / [总价]
                    int colCabRemark = 9;  // [备注]

                    // 遍历母版数据行，依据单元格中的占位符标签自适应解析列号
                    for (int c = 1; c <= maxCol; c++)
                    {
                        string tag = Convert.ToString(tplRowMatrix[1, c]) ?? "";
                        if (string.IsNullOrWhiteSpace(tag)) continue;
                        if (tag.Contains("[箱柜序号]") || tag.Contains("[序号]")) colCabSeq = c;
                        else if (tag.Contains("[箱柜柜号]") || tag.Contains("[柜号]")) colCabNo = c;
                        else if (tag.Contains("[箱柜名称]")) colCabName = c;
                        else if (tag.Contains("[箱柜型号]")) colCabModel = c;
                        else if (tag.Contains("[单位]")) colCabUnit = c;
                        else if (tag.Contains("[数量]")) colCabQty = c;
                        else if (tag.Contains("[箱柜单价]") || tag.Contains("[单价]")) colCabPrice = c;
                        else if (tag.Contains("[箱柜总价]") || tag.Contains("[总价]")) colCabTotal = c;
                        else if (tag.Contains("[备注]")) colCabRemark = c;
                    }

                    // 动态计算数量与单价所在的 Excel 列字母 (例如 F 列、G 列、H 列)
                    string qtyColLetter = GetExcelColumnLetter(colCabQty);
                    string priceColLetter = GetExcelColumnLetter(colCabPrice);
                    string totalColLetter = GetExcelColumnLetter(colCabTotal);

                    // 记录所有生成的小计行行号，用于项目总计求和
                    var subtotalRows = new List<int>();
                    // 当前行游标，从第 11 行开始自顶向下单向克隆
                    int currentRow = 11;
                    // 全局箱柜序号计数器
                    int globalIndex = 1;

                    // 循环填充各个分类块
                    for (int catIdx = 0; catIdx < categories.Count; catIdx++)
                    {
                        var cat = categories[catIdx];

                        // ① 克隆分类标题行 (浅绿底色)
                        tempWs.Rows[1].Copy(sumSheet.Rows[currentRow]);
                        // 自适应替换单元格中的 [分类名称] 占位符
                        ReplaceRowPlaceholders(sumSheet.Range[$"A{currentRow}:Z{currentRow}"], new Dictionary<string, string>
                        {
                            { "[分类名称]", $"分类：{cat.CategoryName}" }
                        }, fallbackCol: 1, fallbackValue: $"分类：{cat.CategoryName}");
                        currentRow++;

                        // ② 克隆表头行 (灰底)
                        tempWs.Rows[2].Copy(sumSheet.Rows[currentRow]);
                        currentRow++;

                        // 记录当前分类数据起始行号
                        int catDataStartRow = currentRow;
                        int catItemCount = cat.Cabinets.Count;

                        if (catItemCount > 0)
                        {
                            // 批量复制母版数据行格式至目标多行区域 (继承白底与细网格线)
                            dynamic targetDataRange = sumSheet.Range[sumSheet.Rows[currentRow], sumSheet.Rows[currentRow + catItemCount - 1]];
                            tempWs.Rows[3].Copy();
                            // 复制母版行的单元格样式、边框与对齐方式 --硬编码--
                            targetDataRange.PasteSpecial(-4104);
                            try { app.CutCopyMode = false; } catch { }

                            // 准备二维数组批量灌入当前分类的全部箱柜行 (规则 7 / 规则 12)
                            object[,] catMatrix = new object[catItemCount, maxCol];
                            for (int k = 0; k < catItemCount; k++)
                            {
                                var cab = cat.Cabinets[k];
                                int realRow = currentRow + k;

                                // 记录当前箱柜全局序号到汇总表物理行的映射，供分项表双向超链接跳转
                                cabSumRowMap[globalIndex] = realRow;

                                // 智能清洗前缀，杜绝重复叠加
                                string cleanCabNo = System.Text.RegularExpressions.Regex.Replace(cab.CabinetNo ?? "", @"^柜号[:：]\s*", "");
                                string cleanModel = System.Text.RegularExpressions.Regex.Replace(cab.CabinetModel ?? "", @"^型号[:：]\s*", "");
                                string cleanName = System.Text.RegularExpressions.Regex.Replace(cab.CabinetName ?? "", @"^名称[:：]\s*", "");
                                string cleanRemark = System.Text.RegularExpressions.Regex.Replace(cab.Remark ?? "", @"^备注[:：]\s*", "");

                                // 处理箱柜单价与总价取整到元配置
                                decimal cabPrice = settings.RoundCabinetUnitPrice ? Math.Round(cab.UnitPrice, 0) : cab.UnitPrice;

                                // 严格根据自适应扫描到的列号灌入数据 (0-based)
                                if (colCabSeq > 0) catMatrix[k, colCabSeq - 1] = globalIndex;
                                if (colCabNo > 0) catMatrix[k, colCabNo - 1] = cleanCabNo;
                                if (colCabName > 0) catMatrix[k, colCabName - 1] = cleanName;
                                if (colCabModel > 0) catMatrix[k, colCabModel - 1] = cleanModel;
                                if (colCabUnit > 0) catMatrix[k, colCabUnit - 1] = string.IsNullOrWhiteSpace(cab.Unit) ? "台" : cab.Unit;
                                if (colCabQty > 0) catMatrix[k, colCabQty - 1] = cab.Quantity;
                                if (colCabPrice > 0) catMatrix[k, colCabPrice - 1] = cabPrice;

                                // 总价公式或纯数值判定
                                if (colCabTotal > 0)
                                {
                                    if (settings.TotalWithFormula)
                                    {
                                        // 若带公式且勾选取整到元，使用 ROUND(..., 0)
                                        int totalDecimals = settings.RoundCabinetTotal ? 0 : 2;
                                        catMatrix[k, colCabTotal - 1] = $"=ROUND({qtyColLetter}{realRow}*{priceColLetter}{realRow}, {totalDecimals})";
                                    }
                                    else
                                    {
                                        // 若不带公式，直接写入计算好的纯数值
                                        decimal totalVal = cabPrice * cab.Quantity;
                                        catMatrix[k, colCabTotal - 1] = settings.RoundCabinetTotal ? Math.Round(totalVal, 0) : Math.Round(totalVal, 2);
                                    }
                                }
                                if (colCabRemark > 0) catMatrix[k, colCabRemark - 1] = cleanRemark;

                                globalIndex++;
                            }

                            // 批量写入数据区域 (规则 12)
                            dynamic dataRange = sumSheet.Range[sumSheet.Cells[currentRow, 1], sumSheet.Cells[currentRow + catItemCount - 1, maxCol]];
                            dataRange.Value2 = catMatrix;

                            // 若开启文字自动换行
                            if (settings.TextAutoWrap)
                            {
                                try { dataRange.WrapText = true; } catch { }
                            }

                            // 若开启一键定位：仅对存在明细块的箱柜绑定跳转到分项表对应箱柜定义名称的超链接
                            if (settings.EnableOneKeyLocate)
                            {
                                int tempStartGlobal = globalIndex - catItemCount;
                                for (int k = 0; k < catItemCount; k++)
                                {
                                    // 无明细箱柜在分项表中无对应明细块，跳过超链接绑定避免无效跳转
                                    if (cat.Cabinets[k].IsNoDetail) continue;

                                    int curGlobal = tempStartGlobal + k;
                                    int curRow = currentRow + k;
                                    try
                                    {
                                        // 汇总表跳转至分项表对应箱柜定义名称 CabDetRef_{curGlobal}
                                        sumSheet.Hyperlinks.Add(
                                            Anchor: sumSheet.Cells[curRow, colCabSeq],
                                            Address: "",
                                            SubAddress: $"CabDetRef_{curGlobal}",
                                            ScreenTip: "点击跳转至该柜分项明细",
                                            TextToDisplay: curGlobal.ToString());
                                    }
                                    catch { }
                                }
                            }

                            currentRow += catItemCount;
                        }

                        // 记录当前分类数据终止行号
                        int catDataEndRow = currentRow - 1;

                        // ③ 克隆分类合计行 (浅绿底色)
                        tempWs.Rows[4].Copy(sumSheet.Rows[currentRow]);
                        dynamic subtotalRange = sumSheet.Range[$"A{currentRow}:Z{currentRow}"];
                        object[,] subtotalMatrix = (object[,])subtotalRange.Value2;

                        string catQtyFormula = catDataEndRow >= catDataStartRow ? $"=SUM({qtyColLetter}{catDataStartRow}:{qtyColLetter}{catDataEndRow})" : "0";
                        string catTotalFormula = catDataEndRow >= catDataStartRow
                            ? (settings.RoundCabinetTotal
                                ? $"=ROUND(SUM({totalColLetter}{catDataStartRow}:{totalColLetter}{catDataEndRow}), 0)"
                                : $"=SUM({totalColLetter}{catDataStartRow}:{totalColLetter}{catDataEndRow})")
                            : "0";

                        // 遍历合计行单元格，依据占位符自适应注入公式或纯数值
                        for (int sc = 1; sc <= maxCol; sc++)
                        {
                            string sVal = Convert.ToString(subtotalMatrix[1, sc]) ?? "";
                            if (sVal.Contains("[分类台数]") || sVal.Contains("[台数]") || (sc == colCabQty && sVal.Contains("[")))
                            {
                                subtotalRange.Cells[1, sc].Formula = catQtyFormula;
                            }
                            else if (sVal.Contains("[分类总价]") || sVal.Contains("[总价]") || (sc == colCabTotal && sVal.Contains("[")))
                            {
                                if (settings.TotalWithFormula)
                                {
                                    subtotalRange.Cells[1, sc].Formula = catTotalFormula;
                                }
                                else
                                {
                                    // 纯数值输出分类合计金额
                                    decimal catTotalVal = cat.TotalAmount;
                                    subtotalRange.Cells[1, sc].Value2 = settings.RoundCabinetTotal ? Math.Round(catTotalVal, 0) : Math.Round(catTotalVal, 2);
                                }
                            }
                        }

                        // 记录该小计行行号，用于汇总最终总计
                        subtotalRows.Add(currentRow);
                        currentRow++;
                    }

                    // 3. 写入项目总计行 (克隆深绿底色母版)
                    int grandTotalRow = currentRow;
                    tempWs.Rows[5].Copy(sumSheet.Rows[grandTotalRow]);
                    dynamic grandRange = sumSheet.Range[$"A{grandTotalRow}:Z{grandTotalRow}"];
                    object[,] grandMatrix = (object[,])grandRange.Value2;

                    string qtySumFormula = subtotalRows.Count > 0 ? "=" + string.Join("+", subtotalRows.Select(r => $"{qtyColLetter}{r}")) : "0";
                    string amtSumFormula = subtotalRows.Count > 0 ? "=" + string.Join("+", subtotalRows.Select(r => $"{totalColLetter}{r}")) : "0";
                    decimal grandTotalAmount = categories.Sum(c => c.TotalAmount);
                    // 人民币大写金额转换 (若取整到元则先截断四舍五入)
                    decimal dispGrandAmount = settings.RoundProjectTotal ? Math.Round(grandTotalAmount, 0) : grandTotalAmount;
                    string upperAmount = ConvertAmountToChineseUpper(dispGrandAmount);

                    // 遍历总计行单元格，依据占位符自适应填充
                    for (int gc = 1; gc <= maxCol; gc++)
                    {
                        string gVal = Convert.ToString(grandMatrix[1, gc]) ?? "";
                        if (gVal.Contains("[项目台数]") || gVal.Contains("[总台数]"))
                        {
                            grandRange.Cells[1, gc].Formula = qtySumFormula;
                        }
                        else if (gVal.Contains("[项目总价大写]") || gVal.Contains("[大写]"))
                        {
                            grandRange.Cells[1, gc].Value2 = upperAmount;
                        }
                        else if (gVal.Contains("[项目总价]") || gVal.Contains("[总金额]"))
                        {
                            if (settings.TotalWithFormula)
                            {
                                grandRange.Cells[1, gc].Formula = amtSumFormula;
                            }
                            else
                            {
                                // 纯数值输出项目总价
                                grandRange.Cells[1, gc].Value2 = dispGrandAmount;
                            }
                        }
                    }
                    currentRow++;

                    // 4. 写入报价说明与签名尾栏 (受 settings.OutputNotesInSummary 控制)
                    if (settings.OutputNotesInSummary)
                    {
                        // 复制报价说明标签行
                        tempWs.Rows[6].Copy(sumSheet.Rows[currentRow]);
                        currentRow++;

                        // 复制报价说明内容行
                        tempWs.Rows[7].Copy(sumSheet.Rows[currentRow]);

                        // 读取企业设置中配置的报价说明多行文本，若为空则回退取工程备注
                        string quoteDesc = string.Empty;
                        try
                        {
                            // 从本地控制器同步加载最新的企业设置数据 (零死锁风险)
                            var entSettings = Controllers.EnterpriseSettingsController.LoadSettingsDirect();
                            if (entSettings != null && !string.IsNullOrWhiteSpace(entSettings.QuoteDescription))
                            {
                                // 获取用户配置的说明内容
                                quoteDesc = entSettings.QuoteDescription;
                            }
                        }
                        catch { }

                        // 若企业设置未配置则兜底使用项目描述
                        if (string.IsNullOrWhiteSpace(quoteDesc))
                        {
                            // 使用工程备注兜底
                            quoteDesc = !string.IsNullOrWhiteSpace(proj.ProjectRemark)
                                ? proj.ProjectRemark
                                : "1. 本项目报价包含[箱柜数量]台成套设备，项目总价：[项目总价]元（大写：[大写总价]）。\n2. 报价依据设计图纸及技术规范配置核算，主要元器件：[器件名称]，厂家采用[器件厂家]。";
                        }

                        // 计算项目总箱柜数量 (优先累加各箱柜台数，兜底统计箱柜物理条目数)
                        int totalCabinetQty = categories.Sum(c => c.Cabinets != null ? c.Cabinets.Sum(cab => cab.Quantity > 0 ? cab.Quantity : 1) : 0);
                        if (totalCabinetQty <= 0) totalCabinetQty = categories.Sum(c => c.Cabinets?.Count ?? 0);

                        // 聚合提取主要元器件名称与生产厂家 (去重取前数项)
                        string compNames = string.Empty;
                        string compMfrs = string.Empty;
                        try
                        {
                            // 提取元器件名称列表
                            compNames = string.Join("、", categories.SelectMany(c => c.Cabinets ?? new List<Models.TenderReportCabinetItem>())
                                .SelectMany(cab => cab.Components ?? new List<Models.TenderReportComponentItem>())
                                .Select(comp => comp.Name)
                                .Where(n => !string.IsNullOrWhiteSpace(n))
                                .Distinct().Take(5));

                            // 提取元器件厂家列表
                            compMfrs = string.Join("、", categories.SelectMany(c => c.Cabinets ?? new List<Models.TenderReportCabinetItem>())
                                .SelectMany(cab => cab.Components ?? new List<Models.TenderReportComponentItem>())
                                .Select(comp => comp.Manufacturer)
                                .Where(m => !string.IsNullOrWhiteSpace(m))
                                .Distinct().Take(4));
                        }
                        catch { }

                        // 若提取为空则赋缺省工业通用称谓
                        if (string.IsNullOrWhiteSpace(compNames)) compNames = "成套电气元器件";
                        if (string.IsNullOrWhiteSpace(compMfrs)) compMfrs = "原厂正品标准件";

                        // VIP 可用参数动态解析替换：将占位符替换为当前工程真实核算值
                        quoteDesc = quoteDesc.Replace("[整柜数量]", totalCabinetQty.ToString())
                                             .Replace("[箱柜数量]", totalCabinetQty.ToString())
                                             .Replace("[项目总价]", dispGrandAmount.ToString("N2"))
                                             .Replace("[大写总价]", upperAmount)
                                             .Replace("[器件名称]", compNames)
                                             .Replace("[器件厂家]", compMfrs);

                        // 将替换后的实际报价说明写回总表单元格中
                        ReplaceRowPlaceholders(sumSheet.Range[$"A{currentRow}:Z{currentRow}"], new Dictionary<string, string>
                        {
                            { "[报价说明]", quoteDesc }
                        }, fallbackCol: 2, fallbackValue: quoteDesc);

                        // 若开启报价说明自动行高
                        if (settings.NotesAutoFitRowHeight)
                        {
                            try { sumSheet.Rows[currentRow].AutoFit(); } catch { }
                        }
                        currentRow++;

                        // 空一行留出视觉间距
                        currentRow++;
                    }

                    // 复制签名落款行
                    tempWs.Rows[8].Copy(sumSheet.Rows[currentRow]);
                    ReplaceRowPlaceholders(sumSheet.Range[$"A{currentRow}:Z{currentRow}"], new Dictionary<string, string>
                    {
                        { "[报价人]", proj.Bidder },
                        { "[报价日期]", proj.QuotationDate }
                    });
                }
                finally
                {
                    // 安全移除临时母版工作表，防止残留工作簿
                    try
                    {
                        tempWs.Delete();
                        app.DisplayAlerts = true;
                    }
                    catch { }
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[TenderReport] 填充屏柜汇总表异常: {ex.Message}");
            }

            // 返回全局箱柜行号映射
            return cabSumRowMap;
        }

        /// <summary>
        /// 调度生成《屏柜分项表》工作表 (支持按“分类工作表”分别输出独立 Sheet 与单个分项表两种模式)
        /// </summary>
        /// <param name="reportWb">目标报表 Excel 工作簿</param>
        /// <param name="proj">项目基础信息</param>
        /// <param name="categories">分类与箱柜元器件数据列表</param>
        /// <param name="includeDetail">是否输出分项明细表</param>
        /// <param name="settings">用户配置偏好设置</param>
        /// <param name="cabSumRowMap">箱柜在汇总表中的物理行号映射字典</param>
        /// <returns>各箱柜在分项表中的单价单元格映射字典 (globalCabIndex -> (SheetName, CellRef))</returns>
        private static Dictionary<int, (string SheetName, string CellRef)> PopulateDetailWorksheets(
            dynamic reportWb,
            TenderReportProjectInfo proj,
            List<TenderReportCategoryGroup> categories,
            bool includeDetail,
            TenderReportSettings settings,
            Dictionary<int, int> cabSumRowMap)
        {
            // 初始化返回的箱柜单价单元格引用字典
            var cabPriceRefMap = new Dictionary<int, (string SheetName, string CellRef)>();

            // 若用户未勾选导出分项明细表，或所有分类均无有明细箱柜，安全删除模板表后返回
            bool hasAnyDetailCab = categories != null && categories.Any(c => c.Cabinets != null && c.Cabinets.Any(cab => !cab.IsNoDetail));
            if (!includeDetail || !hasAnyDetailCab)
            {
                try { reportWb.Sheets["屏柜分项表"].Delete(); } catch { }
                return cabPriceRefMap;
            }

            dynamic? templateDetSheet = null;
            try { templateDetSheet = reportWb.Sheets["屏柜分项表"]; } catch { }
            if (templateDetSheet == null) return cabPriceRefMap;

            dynamic app = reportWb.Application;
            int runningGlobalCabIndex = 1;

            // 核心判定：是否启用按“分类工作表”分别输出独立 Sheet
            bool splitBySheet = settings.SplitDetailBySheet && categories.Count > 0;

            if (splitBySheet)
            {
                // 筛选包含有效箱柜的分类
                var validCats = categories.Where(c => c.Cabinets != null && c.Cabinets.Count > 0).ToList();
                if (validCats.Count == 0)
                {
                    validCats = categories;
                }

                // 遍历每个分类，独立克隆一份分项明细 Sheet
                for (int i = 0; i < validCats.Count; i++)
                {
                    var cat = validCats[i];
                    // 若该分类下全部为无明细箱柜，跳过生成分项 Sheet 并推进全局序号以保持与汇总表对齐
                    if (cat.Cabinets == null || !cat.Cabinets.Any(cab => !cab.IsNoDetail))
                    {
                        runningGlobalCabIndex += (cat.Cabinets?.Count ?? 0);
                        continue;
                    }

                    // 从模板克隆工作表至末尾
                    templateDetSheet.Copy(After: reportWb.Sheets[reportWb.Sheets.Count]);
                    dynamic catSheet = reportWb.Sheets[reportWb.Sheets.Count];

                    // 规范化 Sheet 名称，剔除 Excel 不支持的特殊字符 \ / ? * : [ ]
                    string safeCatName = cat.CategoryName ?? "分项表";
                    foreach (char invalidChar in new char[] { '\\', '/', '?', '*', ':', '[', ']' })
                    {
                        safeCatName = safeCatName.Replace(invalidChar, '_');
                    }
                    if (safeCatName.Length > 25) safeCatName = safeCatName.Substring(0, 25);
                    string finalSheetName = safeCatName;
                    int dupIndex = 1;
                    // 防止工作表重名报错
                    while (SheetExists(reportWb, finalSheetName))
                    {
                        finalSheetName = $"{safeCatName}_{dupIndex++}";
                    }
                    catSheet.Name = finalSheetName;

                    // 填充该独立分类工作表并收集单价单元格
                    PopulateSingleDetailSheet(reportWb, catSheet, proj, new List<TenderReportCategoryGroup> { cat }, settings, cabSumRowMap, ref runningGlobalCabIndex, cabPriceRefMap);
                }

                // 所有独立 Sheet 生成完毕后，安全移除原模板工作表
                try
                {
                    app.DisplayAlerts = false;
                    templateDetSheet.Delete();
                    app.DisplayAlerts = true;
                }
                catch { }
            }
            else
            {
                // 单表模式：所有分类输出在同一个《屏柜分项表》中并收集单价单元格
                PopulateSingleDetailSheet(reportWb, templateDetSheet, proj, categories, settings, cabSumRowMap, ref runningGlobalCabIndex, cabPriceRefMap);
            }

            // 返回收集完成的单台单价映射字典
            return cabPriceRefMap;
        }

        /// <summary>
        /// 填充单张分项明细工作表的核心数据生成引擎
        /// </summary>
        private static void PopulateSingleDetailSheet(
            dynamic reportWb,
            dynamic detSheet,
            TenderReportProjectInfo proj,
            List<TenderReportCategoryGroup> categories,
            TenderReportSettings settings,
            Dictionary<int, int> cabSumRowMap,
            ref int globalCabIndex,
            Dictionary<int, (string SheetName, string CellRef)> cabPriceRefMap)
        {
            try
            {
                // 1. 替换表头工程与供需信息 (Row 1 至 Row 10)
                dynamic headRange = detSheet.Range["A1:I10"];
                object[,] headMatrix = (object[,])headRange.Value2;

                for (int r = 1; r <= 10; r++)
                {
                    for (int c = 1; c <= 9; c++)
                    {
                        string val = Convert.ToString(headMatrix[r, c]) ?? "";
                        if (string.IsNullOrWhiteSpace(val)) continue;

                        bool changed = false;
                        if (val.Contains("[项目名称]")) { val = val.Replace("[项目名称]", proj.ProjectName); changed = true; }
                        if (val.Contains("[报价日期]")) { val = val.Replace("[报价日期]", proj.QuotationDate); changed = true; }
                        if (val.Contains("[报价单号]")) { val = val.Replace("[报价单号]", proj.QuotationNumber); changed = true; }
                        if (val.Contains("[本单位名称]")) { val = val.Replace("[本单位名称]", proj.FactoryName); changed = true; }
                        if (val.Contains("[客户单位]")) { val = val.Replace("[客户单位]", proj.CustomerName); changed = true; }
                        if (val.Contains("[本单位联系人]")) { val = val.Replace("[本单位联系人]", proj.FactoryContact); changed = true; }
                        if (val.Contains("[本单位电话]")) { val = val.Replace("[本单位电话]", proj.FactoryPhone); changed = true; }

                        if (changed) { headMatrix[r, c] = val; }
                    }
                }
                headRange.Value2 = headMatrix;

                // 2. 创建临时工作表，暂存母版行 (浅蓝柜头/灰底表头/白底元件行/橙底总计行)
                dynamic app = reportWb.Application;
                // 新建临时母版工作表用于存放明细表纯净母版格式
                dynamic tempWs = reportWb.Worksheets.Add();
                // 确保临时工作表删除时不被警告弹窗打扰 --硬编码--
                try { app.DisplayAlerts = false; } catch { }

                try
                {
                    // 模板原结构：
                    // Row 11: 箱柜信息行 (浅蓝底色与单元格合并，包含 柜号：[柜号]、型号：[箱柜型号] 等)
                    detSheet.Rows[11].Copy(tempWs.Rows[1]);
                    // Row 12: 元件表头行 (灰底带边框)
                    detSheet.Rows[12].Copy(tempWs.Rows[2]);
                    // Row 13: 元件明细行模板 (白底细网格边框，包含各元件占位符)
                    detSheet.Rows[13].Copy(tempWs.Rows[3]);
                    // Row 14: 箱柜总计行 (橙底加粗带边框，包含 [箱柜数量]、[箱柜总价])
                    detSheet.Rows[14].Copy(tempWs.Rows[4]);

                    // 清空 Row 11 及以后的全部旧行内容与格式，防止残留
                    detSheet.Range["A11:Z10000"].Clear();

                    // 【核心机制：占位符动态列映射】：扫描第 3 行母版数据行，自适应识别各列号
                    dynamic tplCompRange = tempWs.Range["A3:Z3"];
                    object[,] tplCompMatrix = (object[,])tplCompRange.Value2;
                    int maxCompCol = Math.Max(9, tplCompMatrix.GetLength(1));

                    // 默认兜底列号 (1-based)
                    int colCompSeq = 1;     // [元件序号] / [序号]
                    int colCompName = 2;    // [元件名称]
                    int colCompModel = 3;   // [元件型号]
                    int colCompUnit = 4;    // [元件单位] / [单位]
                    int colCompQty = 5;     // [元件数量] / [数量]
                    int colCompPrice = 6;   // [元件单价] / [单价]
                    int colCompTotal = 7;   // [元件总价] / [总价]
                    int colCompMfr = 8;     // [生产厂家] / [厂家]
                    int colCompRemark = 9;  // [元件备注] / [备注]

                    // 遍历母版元件行，依据占位符自适应锁定列号
                    for (int c = 1; c <= maxCompCol; c++)
                    {
                        string tag = Convert.ToString(tplCompMatrix[1, c]) ?? "";
                        if (string.IsNullOrWhiteSpace(tag)) continue;
                        if (tag.Contains("[元件序号]") || tag.Contains("[序号]")) colCompSeq = c;
                        else if (tag.Contains("[元件名称]")) colCompName = c;
                        else if (tag.Contains("[元件型号]")) colCompModel = c;
                        else if (tag.Contains("[元件单位]") || tag.Contains("[单位]")) colCompUnit = c;
                        else if (tag.Contains("[元件数量]") || tag.Contains("[数量]")) colCompQty = c;
                        else if (tag.Contains("[元件单价]") || tag.Contains("[单价]")) colCompPrice = c;
                        else if (tag.Contains("[元件总价]") || tag.Contains("[总价]")) colCompTotal = c;
                        else if (tag.Contains("[生产厂家]") || tag.Contains("[厂家]")) colCompMfr = c;
                        else if (tag.Contains("[元件备注]") || tag.Contains("[备注]")) colCompRemark = c;
                    }

                    // 动态计算元件数量与单价、总价的 Excel 列字母
                    string compQtyColLetter = GetExcelColumnLetter(colCompQty);
                    string compPriceColLetter = GetExcelColumnLetter(colCompPrice);
                    string compTotalColLetter = GetExcelColumnLetter(colCompTotal);

                    // 当前行游标，从第 11 行开始自顶向下单向克隆
                    int currentRow = 11;
                    // 标记当前工作表是否已写入至少一台有明细箱柜，用于控制分页符位置
                    bool hasWrittenDetailCab = false;

                    // 循环每个分类中的每个箱柜进行展开
                    for (int cIdx = 0; cIdx < categories.Count; cIdx++)
                    {
                        var cat = categories[cIdx];

                        for (int cabIdx = 0; cabIdx < cat.Cabinets.Count; cabIdx++)
                        {
                            var cab = cat.Cabinets[cabIdx];
                            // 无明细箱柜不生成分项明细块，仅递增全局序号保持与汇总表 1:1 对齐
                            if (cab.IsNoDetail)
                            {
                                globalCabIndex++;
                                continue;
                            }

                            // 打印设置：每台箱柜分页打印 (在上一台有明细箱柜之后、当前箱柜起始行之前插入水平分页符)
                            if (hasWrittenDetailCab && settings.PrintSetting == "Paginated")
                            {
                                try
                                {
                                    // 在当前箱柜的起始位置插入水平分页符
                                    detSheet.HPageBreaks.Add(detSheet.Cells[currentRow, 1]);
                                }
                                catch { }
                            }

                            int thisCabStartRow = currentRow;

                            // ① 克隆箱柜信息栏 (浅蓝底色与单元格合并)
                            tempWs.Rows[1].Copy(detSheet.Rows[currentRow]);

                            // 为该箱柜顶部行在工作簿中定义名称 CabDetRef_{globalCabIndex}，供汇总表精准直达跳转
                            try
                            {
                                reportWb.Names.Add($"CabDetRef_{globalCabIndex}", detSheet.Cells[currentRow, 1]);
                            }
                            catch { }

                            // 智能清洗源数据可能自带的重复前缀
                            string cleanCabNo = System.Text.RegularExpressions.Regex.Replace(cab.CabinetNo ?? "", @"^柜号[:：]\s*", "");
                            string cleanCabModel = System.Text.RegularExpressions.Regex.Replace(cab.CabinetModel ?? "", @"^型号[:：]\s*", "");
                            string cleanCabName = System.Text.RegularExpressions.Regex.Replace(cab.CabinetName ?? "", @"^名称[:：]\s*", "");
                            string cleanCabRemark = System.Text.RegularExpressions.Regex.Replace(cab.Remark ?? "", @"^备注[:：]\s*", "");

                            // 【核心机制：占位符自适应替换】：整行按占位符自然替换
                            ReplaceRowPlaceholders(detSheet.Range[$"A{currentRow}:Z{currentRow}"], new Dictionary<string, string>
                            {
                                { "[箱柜序号]", globalCabIndex.ToString() },
                                { "[柜号]", cleanCabNo },
                                { "[箱柜型号]", cleanCabModel },
                                { "[箱柜名称]", cleanCabName },
                                { "[箱柜备注]", cleanCabRemark }
                            });

                            // 若开启“一键定位”：在箱柜信息栏绑定返回汇总表的超链接
                            if (settings.EnableOneKeyLocate && cabSumRowMap.TryGetValue(globalCabIndex, out int sumRow))
                            {
                                try
                                {
                                    // 给箱柜信息行第 1 个单元格添加反向跳转超链接
                                    detSheet.Hyperlinks.Add(
                                        Anchor: detSheet.Cells[currentRow, 1],
                                        Address: "",
                                        SubAddress: $"'屏柜汇总表'!A{sumRow}",
                                        ScreenTip: "点击返回汇总表该柜所在行",
                                        TextToDisplay: Convert.ToString(detSheet.Cells[currentRow, 1].Value2));
                                }
                                catch { }
                            }

                            // 仅向下移动行游标至表头栏，绝不可在此处提前递增 globalCabIndex
                            // 必须保持当前箱柜全局序号贯穿其所有明细与总计栏，防止单价映射错位
                            currentRow++;

                            // ② 克隆元件表头栏 (灰底)
                            tempWs.Rows[2].Copy(detSheet.Rows[currentRow]);
                            currentRow++;

                            // ③ 批量写入元器件与计费区域明细行 (白底细网格，费用项紧随元器件尾部输出)
                            int compCount = cab.Components.Count;
                            int feeCount = cab.FeeItems.Count;
                            int totalDetailCount = compCount + feeCount;
                            int detailStartRow = currentRow;
                            int singleTotalRow = 0;
                            int subtotalRow = 0;

                            if (totalDetailCount > 0)
                            {
                                // 批量复制母版数据行格式至目标多行区域 (继承白色底与细网格线)
                                dynamic compTargetRange = detSheet.Range[detSheet.Rows[currentRow], detSheet.Rows[currentRow + totalDetailCount - 1]];
                                tempWs.Rows[3].Copy();
                                // 复制母版行的单元格样式与边框 --硬编码--
                                compTargetRange.PasteSpecial(-4104);
                                try { app.CutCopyMode = false; } catch { }

                                // 准备二维数组一次性回写 (规则 7 / 规则 12)
                                object[,] detailMatrix = new object[totalDetailCount, maxCompCol];

                                // 3.1 写入元器件明细行
                                for (int ci = 0; ci < compCount; ci++)
                                {
                                    var item = cab.Components[ci];
                                    int realRow = currentRow + ci;

                                    // 单价取整到元控制
                                    decimal compPrice = settings.RoundDetailUnitPriceTotal ? Math.Round(item.UnitPrice, 0) : item.UnitPrice;

                                    if (colCompSeq > 0) detailMatrix[ci, colCompSeq - 1] = item.Index;
                                    if (colCompName > 0) detailMatrix[ci, colCompName - 1] = item.Name;
                                    if (colCompModel > 0) detailMatrix[ci, colCompModel - 1] = item.Model;
                                    if (colCompUnit > 0) detailMatrix[ci, colCompUnit - 1] = item.Unit;
                                    if (colCompQty > 0) detailMatrix[ci, colCompQty - 1] = item.Quantity;
                                    if (colCompPrice > 0) detailMatrix[ci, colCompPrice - 1] = compPrice;

                                    // 元器件总价公式或纯数值判定
                                    if (colCompTotal > 0)
                                    {
                                        if (settings.TotalWithFormula)
                                        {
                                            // 带公式输出：若勾选取整到元使用 0 位小数
                                            int compDecimals = settings.RoundDetailUnitPriceTotal ? 0 : 2;
                                            detailMatrix[ci, colCompTotal - 1] = $"=ROUND({compQtyColLetter}{realRow}*{compPriceColLetter}{realRow}, {compDecimals})";
                                        }
                                        else
                                        {
                                            // 纯数值输出
                                            decimal compTotalVal = item.Quantity * compPrice;
                                            detailMatrix[ci, colCompTotal - 1] = settings.RoundDetailUnitPriceTotal ? Math.Round(compTotalVal, 0) : Math.Round(compTotalVal, 2);
                                        }
                                    }
                                    if (colCompMfr > 0) detailMatrix[ci, colCompMfr - 1] = item.Manufacturer;
                                    if (colCompRemark > 0) detailMatrix[ci, colCompRemark - 1] = item.Remark;
                                }

                                // 提前建立当前箱柜计费区域原物理行号至目标新物理行号的映射字典
                                var origRowToNewRowMap = new Dictionary<int, int>();
                                // 预先建立映射关系并锁定小计与单台合计的目标物理行号
                                for (int fi = 0; fi < feeCount; fi++)
                                {
                                    var fItem = cab.FeeItems[fi];
                                    int fRealRow = currentRow + compCount + fi;
                                    // 登记原表行号到目标分项表行号映射
                                    if (fItem.OriginalRow > 0)
                                    {
                                        origRowToNewRowMap[fItem.OriginalRow] = fRealRow;
                                    }
                                    // 预识别小计物理行号
                                    if (fItem.Name.Contains("小计") && subtotalRow == 0)
                                    {
                                        subtotalRow = fRealRow;
                                    }
                                    // 预识别单台合计物理行号
                                    else if (fItem.Name.Contains("单台合计") || fItem.Name.Contains("单台总计"))
                                    {
                                        singleTotalRow = fRealRow;
                                    }
                                }
                                // 若箱柜明确记录了 OriginalSubsumRow 且未加入字典，将其映射至 subtotalRow
                                if (cab.OriginalSubsumRow > 0 && subtotalRow > 0 && !origRowToNewRowMap.ContainsKey(cab.OriginalSubsumRow))
                                {
                                    origRowToNewRowMap[cab.OriginalSubsumRow] = subtotalRow;
                                }

                                // 3.2 写入计费区域费用项 (明细尾部输出，动态注入联动公式以保障后续调价)
                                for (int fi = 0; fi < feeCount; fi++)
                                {
                                    var fee = cab.FeeItems[fi];
                                    int mIdx = compCount + fi;
                                    int realRow = currentRow + mIdx;

                                    // 识别“单台合计”或“小计”物理行号用于总计公式联动
                                    bool isSubtotal = fee.Name.Contains("小计");
                                    bool isSingleTotal = fee.Name.Contains("单台合计") || fee.Name.Contains("单台总计");

                                    if (isSingleTotal)
                                    {
                                        singleTotalRow = realRow;
                                    }
                                    else if (isSubtotal && subtotalRow == 0)
                                    {
                                        subtotalRow = realRow;
                                    }

                                    // 费用项取整控制
                                    int compDecimals = settings.RoundDetailUnitPriceTotal ? 0 : 2;
                                    decimal feeTotalVal = settings.RoundDetailUnitPriceTotal ? Math.Round(fee.TotalPrice, 0) : Math.Round(fee.TotalPrice, 2);

                                    if (colCompSeq > 0) detailMatrix[mIdx, colCompSeq - 1] = compCount + fi + 1;
                                    if (colCompName > 0) detailMatrix[mIdx, colCompName - 1] = fee.Name;
                                    if (colCompModel > 0) detailMatrix[mIdx, colCompModel - 1] = fee.Model;
                                    if (colCompUnit > 0) detailMatrix[mIdx, colCompUnit - 1] = fee.Unit;
                                    if (colCompQty > 0) detailMatrix[mIdx, colCompQty - 1] = fee.Quantity > 0 ? (object)fee.Quantity : "";
                                    if (colCompPrice > 0) detailMatrix[mIdx, colCompPrice - 1] = fee.UnitPrice > 0 ? (object)fee.UnitPrice : "";

                                    // 【核心逻辑】：总价公式联动 (小计行严格为 realRow - 1，常规费用项保留同列引用公式)
                                    if (colCompTotal > 0)
                                    {
                                        if (settings.TotalWithFormula)
                                        {
                                            if (isSubtotal)
                                            {
                                                // 模式 A: 小计行公式 = SUM(明细起始行至小计行上一行)
                                                // 依据用户规范：小计行求和的最终行必须严格为 小计行 - 1 行 (realRow - 1)
                                                int subtotalEndRow = realRow - 1;
                                                if (subtotalEndRow >= detailStartRow)
                                                {
                                                    detailMatrix[mIdx, colCompTotal - 1] = settings.RoundDetailUnitPriceTotal
                                                        ? $"=ROUND(SUM({compTotalColLetter}{detailStartRow}:{compTotalColLetter}{subtotalEndRow}), 0)"
                                                        : $"=SUM({compTotalColLetter}{detailStartRow}:{compTotalColLetter}{subtotalEndRow})";
                                                }
                                                else
                                                {
                                                    detailMatrix[mIdx, colCompTotal - 1] = feeTotalVal;
                                                }
                                            }
                                            else if (isSingleTotal)
                                            {
                                                // 模式 B: 单台合计行公式 = 小计行至单台合计前一行之和 (小计+各项费用)
                                                int sumStartRow = subtotalRow > 0 ? subtotalRow : detailStartRow;
                                                int sumEndRow = realRow - 1;
                                                if (sumEndRow >= sumStartRow)
                                                {
                                                    detailMatrix[mIdx, colCompTotal - 1] = settings.RoundDetailUnitPriceTotal
                                                        ? $"=ROUND(SUM({compTotalColLetter}{sumStartRow}:{compTotalColLetter}{sumEndRow}), 0)"
                                                        : $"=SUM({compTotalColLetter}{sumStartRow}:{compTotalColLetter}{sumEndRow})";
                                                }
                                                else
                                                {
                                                    detailMatrix[mIdx, colCompTotal - 1] = feeTotalVal;
                                                }
                                            }
                                            else
                                            {
                                                // 模式 C: 其它常规费用项 (工时费、调试费、辅材等)
                                                // 核心机制：优先尝试平移保留原分类表中的同列引用公式 (例如: =ROUND(H25*0.05, 0))
                                                string translatedFormula = string.Empty;
                                                bool hasSameColFormula = !string.IsNullOrWhiteSpace(fee.OriginalFormula) &&
                                                    TryTranslateSameColumnFormula(fee.OriginalFormula, "H", compTotalColLetter, origRowToNewRowMap, out translatedFormula);

                                                if (hasSameColFormula)
                                                {
                                                    // 写入保留并平移后的同列动态公式
                                                    detailMatrix[mIdx, colCompTotal - 1] = translatedFormula;
                                                }
                                                // 若用户取消了“费用项不带公式”且具备数量单价，注入乘积公式
                                                else if (!settings.FeeItemWithoutFormula && fee.Quantity > 0 && fee.UnitPrice > 0)
                                                {
                                                    detailMatrix[mIdx, colCompTotal - 1] = $"=ROUND({compQtyColLetter}{realRow}*{compPriceColLetter}{realRow}, {compDecimals})";
                                                }
                                                else
                                                {
                                                    // 兜底写入纯数值，支持用户在单元格直接改动金额
                                                    detailMatrix[mIdx, colCompTotal - 1] = feeTotalVal;
                                                }
                                            }
                                        }
                                        else
                                        {
                                            // 纯数值输出
                                            detailMatrix[mIdx, colCompTotal - 1] = feeTotalVal;
                                        }
                                    }
                                    if (colCompMfr > 0) detailMatrix[mIdx, colCompMfr - 1] = fee.Manufacturer;
                                    if (colCompRemark > 0) detailMatrix[mIdx, colCompRemark - 1] = fee.Remark;
                                }

                                dynamic detailRange = detSheet.Range[detSheet.Cells[currentRow, 1], detSheet.Cells[currentRow + totalDetailCount - 1, maxCompCol]];
                                // 使用 Formula 属性兼顾公式解析与数值存入
                                detailRange.Formula = detailMatrix;

                                // 文字自动换行支持
                                if (settings.TextAutoWrap)
                                {
                                    try { detailRange.WrapText = true; } catch { }
                                }

                                currentRow += totalDetailCount;
                            }

                            int detailEndRow = currentRow - 1;

                            // ④ 克隆箱柜总计栏 (橙底加粗带边框)
                            tempWs.Rows[4].Copy(detSheet.Rows[currentRow]);
                            dynamic cabTotalRange = detSheet.Range[$"A{currentRow}:Z{currentRow}"];
                            object[,] cabTotalMatrix = (object[,])cabTotalRange.Value2;

                            // 动态识别总计行中的数量列字母
                            string cabQtyColLetter = compQtyColLetter;
                            for (int tc = 1; tc <= maxCompCol; tc++)
                            {
                                string tVal = Convert.ToString(cabTotalMatrix[1, tc]) ?? "";
                                if (tVal.Contains("[箱柜数量]") || tVal.Contains("[数量]"))
                                {
                                    cabQtyColLetter = GetExcelColumnLetter(tc);
                                    cabTotalRange.Cells[1, tc].Value2 = cab.Quantity;
                                }
                            }

                            // 动态识别总计行中的总价列并写入求和/联动计算公式或数值
                            int cabTotalDecimals = settings.RoundCabinetTotal ? 0 : 2;
                            for (int tc = 1; tc <= maxCompCol; tc++)
                            {
                                string tVal = Convert.ToString(cabTotalMatrix[1, tc]) ?? "";
                                if (tVal.Contains("[箱柜总价]") || tVal.Contains("[总价]"))
                                {
                                    if (settings.TotalWithFormula)
                                    {
                                        if (singleTotalRow > 0)
                                        {
                                            // 模式 1：存在“单台合计”行，总价公式 = 单台合计 * 箱柜数量
                                            cabTotalRange.Cells[1, tc].Formula = $"=ROUND({compTotalColLetter}{singleTotalRow}*{cabQtyColLetter}{currentRow}, {cabTotalDecimals})";
                                        }
                                        else if (subtotalRow > 0 && feeCount > 1)
                                        {
                                            // 模式 2：存在“小计”行与费用项，总价公式 = (小计至最后一项费用之和) * 箱柜数量
                                            cabTotalRange.Cells[1, tc].Formula = $"=ROUND(SUM({compTotalColLetter}{subtotalRow}:{compTotalColLetter}{detailEndRow})*{cabQtyColLetter}{currentRow}, {cabTotalDecimals})";
                                        }
                                        else if (totalDetailCount > 0)
                                        {
                                            // 模式 3：无单台合计/小计，全明细求和 * 箱柜数量
                                            cabTotalRange.Cells[1, tc].Formula = $"=ROUND(SUM({compTotalColLetter}{detailStartRow}:{compTotalColLetter}{detailEndRow})*{cabQtyColLetter}{currentRow}, {cabTotalDecimals})";
                                        }
                                        else
                                        {
                                            // 模式 4：兜底保底，直接填入箱柜总价数值
                                            cabTotalRange.Cells[1, tc].Value2 = settings.RoundCabinetTotal ? Math.Round(cab.TotalPrice, 0) : Math.Round(cab.TotalPrice, 2);
                                        }
                                    }
                                    else
                                    {
                                        // 若不带公式，直接写入计算好的纯数值
                                        cabTotalRange.Cells[1, tc].Value2 = settings.RoundCabinetTotal ? Math.Round(cab.TotalPrice, 0) : Math.Round(cab.TotalPrice, 2);
                                    }
                                }
                            }

                            // 记录当前箱柜单台单价单元格引用，支持汇总表跨表回填单价公式
                            if (globalCabIndex > 0)
                            {
                                int targetPriceRow = singleTotalRow > 0 ? singleTotalRow : (subtotalRow > 0 ? subtotalRow : detailEndRow);
                                cabPriceRefMap[globalCabIndex] = (detSheet.Name, $"{compTotalColLetter}{targetPriceRow}");
                            }

                            currentRow++;

                            // 标记本工作表已写入有明细箱柜，并空出一行保持美观间距
                            hasWrittenDetailCab = true;
                            currentRow++;

                            // 当前箱柜整块数据（信息栏、表头栏、元器件、费用项及总计行）全部生成完毕后
                            // 递增全局箱柜计数器，保证汇总表与分项表箱柜单价及序号 1:1 严格对齐
                            globalCabIndex++;
                        }
                    }
                }
                finally
                {
                    // 安全移除临时母版工作表，防止残留工作簿
                    try
                    {
                        tempWs.Delete();
                        app.DisplayAlerts = true;
                    }
                    catch { }
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[TenderReport] 填充屏柜分项表异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 检查工作簿中是否存在指定名称的工作表
        /// </summary>
        /// <param name="wb">Excel 工作簿实例</param>
        /// <param name="sheetName">待检测的工作表名称</param>
        /// <returns>存在返回 true，否则 false</returns>
        private static bool SheetExists(dynamic wb, string sheetName)
        {
            try
            {
                foreach (dynamic ws in wb.Worksheets)
                {
                    if (string.Equals(ws.Name, sheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
            }
            catch { }
            return false;
        }

        /// <summary>
        /// 将 1-based 数字列号转换为标准 Excel 列字母 (例如 1->A, 2->B, 26->Z, 27->AA)
        /// </summary>
        /// <param name="colIndex">1-based 数字列号</param>
        /// <returns>Excel 列字母大写字符串</returns>
        internal static string GetExcelColumnLetter(int colIndex)
        {
            // 兜底防御，若列号非法默认返回首列 A --硬编码--
            if (colIndex <= 0) return "A";
            int div = colIndex;
            string colLetter = string.Empty;

            // 循环整除 26 进制基数
            while (div > 0)
            {
                // 计算当前位对应的 ASCII 字母
                int mod = (div - 1) % 26;
                colLetter = (char)('A' + mod) + colLetter;
                // 计算下一位商
                div = (div - mod) / 26;
            }

            // 返回最终计算出的列英文字母
            return colLetter;
        }

        /// <summary>
        /// 在指定单行区域内自适应匹配并替换占位符文本 (保留模板原汁原味的排版、前缀与格式)
        /// </summary>
        /// <param name="rowRange">目标单行 Excel 区域 (如 A11:Z11)</param>
        /// <param name="replacements">占位符与目标值映射字典 (例如 ["[柜号]"] = "SW-APKT")</param>
        /// <param name="fallbackCol">兜底列号 (可选，若整行未找到占位符时兜底写入的列号)</param>
        /// <param name="fallbackValue">兜底写入内容 (可选)</param>
        private static void ReplaceRowPlaceholders(
            dynamic rowRange,
            Dictionary<string, string> replacements,
            int fallbackCol = 0,
            string fallbackValue = "")
        {
            try
            {
                // 一次性将该单行读入内存二维数组 (规则 7 / 规则 12)
                object[,] matrix = (object[,])rowRange.Value2;
                int cols = matrix.GetLength(1);
                bool matchedAny = false;

                // 遍历每个单元格，执行占位符精准替换
                for (int c = 1; c <= cols; c++)
                {
                    string cellText = Convert.ToString(matrix[1, c]) ?? "";
                    if (string.IsNullOrWhiteSpace(cellText)) continue;

                    bool changed = false;
                    foreach (var kv in replacements)
                    {
                        // 若单元格内容包含当前占位符
                        if (cellText.Contains(kv.Key))
                        {
                            // 执行自适应原地字符串替换
                            cellText = cellText.Replace(kv.Key, kv.Value ?? "");
                            changed = true;
                            matchedAny = true;
                        }
                    }

                    if (changed)
                    {
                        // 单元格值发生变更，回写到对应单元格
                        rowRange.Cells[1, c].Value2 = cellText;
                    }
                }

                // 若整行均未命中且提供了兜底列号，执行安全回退写入
                if (!matchedAny && fallbackCol > 0 && !string.IsNullOrWhiteSpace(fallbackValue))
                {
                    rowRange.Cells[1, fallbackCol].Value2 = fallbackValue;
                }
            }
            catch (Exception ex)
            {
                // 捕获异常记录日志
                LogHelper.WriteLog($"[TenderReport] 替换单行占位符异常: {ex.Message}");
            }
        }
        /// 激活工作簿中第一个可见工作表
        /// </summary>
        private static void ActivateFirstVisibleSheet(dynamic wb)
        {
            try
            {
                foreach (dynamic ws in wb.Worksheets)
                {
                    if (ws.Visible == -1) // xlSheetVisible
                    {
                        ws.Activate();
                        break;
                    }
                }
            }
            catch { }
        }

        /// <summary>
        /// 人民币金额数值转换为标准中文大写金额字符串 (如: 1250.50 -> 壹仟贰佰伍拾元伍角整)
        /// </summary>
        public static string ConvertAmountToChineseUpper(decimal amount)
        {
            if (amount == 0) return "零元整";

            var digits = new[] { "零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖" };
            var radices = new[] { "", "拾", "佰", "仟" };
            var bigRadices = new[] { "", "万", "亿", "兆" };

            string sign = amount < 0 ? "负" : "";
            amount = Math.Abs(amount);

            long integral = (long)Math.Truncate(amount);
            int decimalPart = (int)Math.Round((amount - integral) * 100);

            var sb = new StringBuilder();
            sb.Append(sign);

            // 整数部分转换
            if (integral > 0)
            {
                string intStr = integral.ToString();
                int len = intStr.Length;
                bool zero = false;

                for (int i = 0; i < len; i++)
                {
                    int n = intStr[i] - '0';
                    int p = len - i - 1;
                    int bigIndex = p / 4;
                    int subIndex = p % 4;

                    if (n != 0)
                    {
                        if (zero)
                        {
                            sb.Append("零");
                            zero = false;
                        }
                        sb.Append(digits[n]);
                        sb.Append(radices[subIndex]);
                    }
                    else
                    {
                        if (subIndex == 0 && bigIndex > 0)
                        {
                            // 跨万级或亿级处理
                        }
                        else
                        {
                            zero = true;
                        }
                    }

                    if (subIndex == 0 && bigIndex < bigRadices.Length)
                    {
                        sb.Append(bigRadices[bigIndex]);
                        zero = false;
                    }
                }

                sb.Append("元");
            }

            // 小数部分转换 (角、分)
            if (decimalPart == 0)
            {
                sb.Append("整");
            }
            else
            {
                int jiao = decimalPart / 10;
                int fen = decimalPart % 10;

                if (jiao > 0)
                {
                    sb.Append(digits[jiao] + "角");
                }
                else if (integral > 0)
                {
                    sb.Append("零");
                }

                if (fen > 0)
                {
                    sb.Append(digits[fen] + "分");
                }
            }

            return sb.ToString();
        }

        /// <summary>
        /// 将《屏柜汇总表》中的各箱柜单价单元格回填为跨表引用公式 (指向《屏柜分项表》对应的单台合计单元格)，打通全链路调价联动
        /// </summary>
        /// <param name="reportWb">报表工作簿对象</param>
        /// <param name="cabSumRowMap">汇总表物理行号映射字典</param>
        /// <param name="cabPriceRefMap">分项表单价单元格映射字典</param>
        /// <param name="settings">报表导出偏好配置</param>
        private static void LinkSummaryCabinetPricesToDetail(
            dynamic reportWb,
            Dictionary<int, int> cabSumRowMap,
            Dictionary<int, (string SheetName, string CellRef)> cabPriceRefMap,
            TenderReportSettings settings)
        {
            try
            {
                // 获取屏柜汇总表工作表对象
                dynamic? sumSheet = null;
                try { sumSheet = reportWb.Sheets["屏柜汇总表"]; } catch { }
                // 校验工作表与数据有效性
                if (sumSheet == null || cabSumRowMap == null || cabSumRowMap.Count == 0 || cabPriceRefMap == null || cabPriceRefMap.Count == 0)
                {
                    return;
                }

                // 1. 自适应探测汇总表的箱柜单价列号 (扫描表头第 12 行，默认兜底第 7 列 G 列)
                int colCabPrice = 7;
                try
                {
                    // 读取表头行 A12:Z12
                    dynamic headerRange = sumSheet.Range["A12:Z12"];
                    object[,] headerMatrix = (object[,])headerRange.Value2;
                    int colCount = headerMatrix.GetLength(1);
                    // 遍历各列识别包含“单价”且不包含“总价”的列
                    for (int c = 1; c <= colCount; c++)
                    {
                        string text = Convert.ToString(headerMatrix[1, c]) ?? "";
                        if (text.Contains("单价") && !text.Contains("总价"))
                        {
                            colCabPrice = c;
                            break;
                        }
                    }
                }
                catch { }

                // 2. 遍历各箱柜回填单价跨表公式
                foreach (var kvp in cabSumRowMap)
                {
                    int globalIndex = kvp.Key;
                    int sumRow = kvp.Value;

                    // 检索当前箱柜在分项表中的单台单价单元格
                    if (cabPriceRefMap.TryGetValue(globalIndex, out var priceTarget))
                    {
                        // 对工作表名称进行安全转义 (防止包含单引号报错)
                        string safeSheetName = priceTarget.SheetName.Replace("'", "''");

                        // 依据用户设置的箱柜单价取整模式构造公式
                        string formulaStr = settings.RoundCabinetUnitPrice
                            ? $"=ROUND('{safeSheetName}'!{priceTarget.CellRef}, 0)"
                            : $"='{safeSheetName}'!{priceTarget.CellRef}";

                        try
                        {
                            // 赋值跨表动态公式，彻底打通单价联动链条
                            sumSheet.Cells[sumRow, colCabPrice].Formula = formulaStr;
                        }
                        catch (Exception exCell)
                        {
                            // 记录单格回填公式异常日志
                            LogHelper.WriteLog($"[TenderReport] 汇总表第 {sumRow} 行回填单价跨表公式异常: {exCell.Message}");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录全局链接单价公式异常
                LogHelper.WriteLog($"[TenderReport] 链接汇总表与分项表单价公式异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 尝试将原分类表中计费区域总价列的公式平移转换为目标报表总价列的公式 (仅当公式引用的所有单元格都在同列时保留)
        /// </summary>
        /// <param name="rawFormula">原分类表总价列公式字符串 (如 "=ROUND(H25*0.05, 0)")</param>
        /// <param name="origTotalColLetter">原分类表总价列字母 (默认 "H")</param>
        /// <param name="targetTotalColLetter">目标报表总价列字母 (如 "G")</param>
        /// <param name="origRowToNewRowMap">原物理行号到目标分项表物理行号的映射字典</param>
        /// <param name="translatedFormula">转换后的目标公式字符串</param>
        /// <returns>若符合同列纵向计算且所有引用的行号均成功映射则返回 true，否则返回 false</returns>
        private static bool TryTranslateSameColumnFormula(
            string rawFormula,
            string origTotalColLetter,
            string targetTotalColLetter,
            Dictionary<int, int> origRowToNewRowMap,
            out string translatedFormula)
        {
            // 初始化输出公式字符串
            translatedFormula = string.Empty;
            // 校验原始公式字符串有效性，必须以等号开头
            if (string.IsNullOrWhiteSpace(rawFormula) || !rawFormula.StartsWith("="))
            {
                return false;
            }

            // 若包含跨表引用符号 "!"，为防止跨工作簿或断链错误，直接放弃平移
            if (rawFormula.Contains("!"))
            {
                return false;
            }

            // 正则匹配 Excel 单元格坐标: 可选 $ + 1~3 位列字母 + 可选 $ + 1~7 位行号
            var cellRegex = new System.Text.RegularExpressions.Regex(@"\$?([A-Za-z]{1,3})\$?(\d+)");
            // 获取公式中包含的所有单元格坐标匹配集合
            var matches = cellRegex.Matches(rawFormula);

            // 若公式中不含任何单元格坐标 (例如纯常量运算 "=100+200")，直接保留原公式
            if (matches.Count == 0)
            {
                translatedFormula = rawFormula;
                return true;
            }

            // 预先校验：公式引用的每一个单元格，必须全部满足同列且存在目标行映射
            foreach (System.Text.RegularExpressions.Match match in matches)
            {
                // 提取引用单元格的列字母并转为大写
                string colLetter = match.Groups[1].Value.ToUpper();
                // 校验引用的列是否为总价列 (同列纵向引用判断)
                if (colLetter != origTotalColLetter.ToUpper())
                {
                    // 引用了其它列 (非纯同列计算)，放弃平移
                    return false;
                }

                // 提取并解析引用的行号
                if (!int.TryParse(match.Groups[2].Value, out int origRow))
                {
                    // 行号无法解析为整数，放弃平移
                    return false;
                }

                // 校验引用的行号是否存在于当前箱柜的行号映射字典中
                if (!origRowToNewRowMap.ContainsKey(origRow))
                {
                    // 引用的行号脱离当前箱柜计费/小计范围，放弃平移
                    return false;
                }
            }

            // 全部单元格坐标校验通过，执行安全平移替换：替换为目标列字母与新行号
            translatedFormula = cellRegex.Replace(rawFormula, match =>
            {
                // 提取原单元格引用的物理行号
                int origRow = int.Parse(match.Groups[2].Value);
                // 从映射字典中获取该行在目标分项表中的新物理行号
                int newRow = origRowToNewRowMap[origRow];
                // 返回目标列字母与新物理行号组合的相对引用坐标
                return $"{targetTotalColLetter}{newRow}";
            });

            // 成功完成公式平移映射
            return true;
        }
    }
}
