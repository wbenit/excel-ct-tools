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
        /// <summary>
        /// 执行常规样式甲方投标报表导出，支持全链路批处理加速与实时进度回调
        /// </summary>
        /// <param name="config">前端提交的导出配置对象</param>
        /// <param name="onProgress">可选的进度通知回调 (百分比, 阶段描述)</param>
        /// <returns>报表导出结果对象</returns>
        public static TenderReportExportResult ExportTenderReportRegular(TenderReportExportConfig config, Action<int, string>? onProgress = null)
        {
            var result = new TenderReportExportResult();

            if (config == null)
            {
                result.Message = "导出配置对象为空，无法执行报表导出";
                return result;
            }

            // 声明宿主 COM 实例及需要恢复的全局开关状态
            dynamic? app = null;
            bool prevScreenUpdating = true;
            bool prevEnableEvents = true;
            int prevCalculation = -4105; // xlCalculationAutomatic --硬编码--
            bool hasCapturedAppState = false;

            try
            {
                // 推送初始环境检查进度
                onProgress?.Invoke(5, "正在校验活动工作簿与报表模板...");
                LogHelper.WriteLog($"[TenderReport] 开始执行导出: 工程=[{config.ProjectInfo?.ProjectName}], 选中分类数={config.SelectedCategories?.Count ?? 0}");

                // 获取 Excel 宿主应用程序实例
                app = ExcelDnaSafeAccessor.GetApplication();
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

                // 提前挂起屏幕刷新、事件响应与自动计算，保护源表采集阶段免受 Excel 重算拖慢 --硬编码--
                try
                {
                    prevScreenUpdating = Convert.ToBoolean(app.ScreenUpdating);
                    prevEnableEvents = Convert.ToBoolean(app.EnableEvents);
                    prevCalculation = Convert.ToInt32(app.Calculation);
                    hasCapturedAppState = true;
                }
                catch { }
                // 强制关闭屏幕刷新、全局事件并切换为手动计算模式 (-4135) --硬编码--
                try { app.ScreenUpdating = false; } catch { }
                try { app.EnableEvents = false; } catch { }
                try { app.Calculation = -4135; } catch { }

                // 2. 深度采集选中分类中的完整箱柜及元器件明细数据 (每表仅 2 次整表数组读取)
                List<TenderReportCategoryGroup> exportCategories = CollectFullCategoryDetails((object)activeWb, config.SelectedCategories, onProgress);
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

                // 提取用户前端提交的高级偏好配置
                var settings = config.Settings ?? new TenderReportSettings();

                // 3.5 依据用户勾选的“明细归并与脱敏选项”，执行内存级数据合并与辅材累加 (金额绝对守恒)
                onProgress?.Invoke(36, "正在执行辅材与铜排数据归并...");
                ApplyAuxMerge(exportCategories, settings);

                // 3.6 依据用户勾选的“合并【铜排】(保留一行)”，执行内存级多规格铜排归并（累加总重量，型号TMY）
                ApplyCopperBarsMerge(exportCategories, settings);

                // 临时拷贝模板作为全新的目标报表工作簿物理文件
                onProgress?.Invoke(42, "正在创建目标报表并同步企业 Logo...");
                File.Copy(templatePath, targetPath, true);

                // 通过 Excel COM 打开该目标工作簿进行全量数据填充
                dynamic reportWb = app.Workbooks.Open(targetPath);
                if (reportWb == null)
                {
                    result.Message = "打开目标报表工作簿失败";
                    return result;
                }

                // 切断所有模板工作表的分页符实时重算，避免大批量复制格式时频繁访问打印机驱动
                foreach (dynamic initWs in reportWb.Worksheets)
                {
                    try { initWs.DisplayPageBreaks = false; } catch { }
                }

                // 3.8 在克隆分项表之前前置同步企业 Logo，使分 Sheet 克隆后的工作表天然继承 Logo，避免重复插图
                try
                {
                    // 同步从本地企业设置中加载当前生效的数据 (零死锁风险)
                    var entSettings = Controllers.EnterpriseSettingsController.LoadSettingsDirect();
                    string targetLogo = entSettings?.LogoBase64 ?? string.Empty;

                    // 校验 Logo 数据有效性并按实际保留的模板表写入
                    if (!string.IsNullOrWhiteSpace(targetLogo))
                    {
                        foreach (dynamic repWs in reportWb.Worksheets)
                        {
                            try
                            {
                                string repWsName = Convert.ToString(repWs.Name) ?? "";
                                // 跳过本次明确不导出的工作表，减少无谓图形操作
                                if (!config.IncludeCover && string.Equals(repWsName, "封面", StringComparison.OrdinalIgnoreCase)) continue;
                                if (!config.IncludeSummary && string.Equals(repWsName, "屏柜汇总表", StringComparison.OrdinalIgnoreCase)) continue;
                                if (!config.IncludeDetail && string.Equals(repWsName, "屏柜分项表", StringComparison.OrdinalIgnoreCase)) continue;
                                SyncLogoImageToSheet(repWs, targetLogo);
                            }
                            catch (Exception exRepWs)
                            {
                                LogHelper.WriteLog($"[TenderReport] 替换报表工作表 [{repWs?.Name}] Logo 异常: {exRepWs.Message}");
                            }
                        }
                    }
                }
                catch (Exception exReportLogo)
                {
                    LogHelper.WriteLog($"[TenderReport] 导出报表全局同步 Logo 异常: {exReportLogo.Message}");
                }

                // 4. 填充《封面》工作表
                onProgress?.Invoke(50, "正在填充《封面》工作表...");
                PopulateCoverWorksheet(reportWb, config.ProjectInfo, config.IncludeCover);

                // 5. 纯内存预计算《屏柜汇总表》各箱柜物理行号，供分项表反向定位超链接一步写入
                Dictionary<int, int> cabSumRowMap = PrecalculateSummaryRowMap(exportCategories, config.IncludeSummary);

                // 6. 填充《屏柜分项表》工作表 (整表矩阵一次落盘，返回各箱柜在分项表中的单价行与标题行坐标)
                onProgress?.Invoke(55, "正在生成《屏柜分项表》...");
                var cabDetailMap = PopulateDetailWorksheets(reportWb, config.ProjectInfo, exportCategories, config.IncludeDetail, settings, cabSumRowMap, onProgress);

                // 7. 填充《屏柜汇总表》工作表 (一步写入汇总行、跨表单价公式与超链接，零二次逐格回填)
                onProgress?.Invoke(88, "正在生成《屏柜汇总表》并关联联动公式...");
                PopulateSummaryWorksheet(reportWb, config.ProjectInfo, exportCategories, config.IncludeSummary, settings, cabDetailMap);

                // 8. 恢复自动计算并执行一次全局重算
                onProgress?.Invoke(95, "正在执行全局公式重算并保存报表文件...");
                try { app.Calculation = -4105; } catch { } // xlCalculationAutomatic --硬编码--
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

                // 推送 100% 完成状态
                onProgress?.Invoke(100, "常规样式投标报表生成完成！");

                // 9. 若勾选自动展示且工作簿已存在，切换至前台展示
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
            catch (Exception ex)
            {
                result.Success = false;
                result.Message = $"报表生成失败: {ex.Message}";
                LogHelper.WriteLog($"[TenderReport] 导出常规投标报表失败: {ex.ToString()}");
            }
            finally
            {
                // 确保无论正常结束还是异常早退，均安全恢复 Excel 宿主全局计算模式、事件与屏幕刷新
                if (app != null)
                {
                    if (hasCapturedAppState)
                    {
                        try { app.Calculation = prevCalculation; } catch { }
                        try { app.EnableEvents = prevEnableEvents; } catch { }
                        try { app.ScreenUpdating = prevScreenUpdating; } catch { }
                    }
                    else
                    {
                        try { app.Calculation = -4105; } catch { } // --硬编码--
                        try { app.EnableEvents = true; } catch { }
                        try { app.ScreenUpdating = true; } catch { }
                    }
                }
            }

            return result;
        }

        /// <summary>
        /// 深度提取选中分类工作表中的所有箱柜及内部元器件明细（整表仅执行 2 次二维数组读取，严格遵循规则 7 / 规则 12）
        /// </summary>
        /// <param name="activeWb">当前活动算价工作簿</param>
        /// <param name="selectedCategoryNames">用户勾选的分类工作表名称列表</param>
        /// <param name="onProgress">可选的进度通知回调</param>
        /// <returns>按分类分组的完整箱柜与明细列表</returns>
        private static List<TenderReportCategoryGroup> CollectFullCategoryDetails(
            dynamic activeWb,
            List<string>? selectedCategoryNames,
            Action<int, string>? onProgress = null)
        {
            var result = new List<TenderReportCategoryGroup>();
            var targetNameSet = new HashSet<string>(selectedCategoryNames ?? new List<string>(), StringComparer.OrdinalIgnoreCase);

            // 预筛选待提取的分类工作表列表，便于精确计算采集阶段进度百分比
            var targetSheets = new List<(dynamic Sheet, string Name)>();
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
                targetSheets.Add((sheet, sName));
            }

            // 逐个分类表进行整表内存数组读取与解析
            int totalSheets = targetSheets.Count;
            for (int sheetIdx = 0; sheetIdx < totalSheets; sheetIdx++)
            {
                dynamic sheet = targetSheets[sheetIdx].Sheet;
                string sName = targetSheets[sheetIdx].Name;

                // 推送 8%~32% 区间的分类采集进度
                int collectPercent = 8 + (int)Math.Round(((sheetIdx + 1) * 24.0) / Math.Max(1, totalSheets));
                onProgress?.Invoke(collectPercent, $"正在采集分类表 [{sName}] ({sheetIdx + 1}/{totalSheets})...");

                // 优先读取已有有效箱柜（允许在空时自动重建），避免对健康工作表重复执行全表自愈扫描
                var validCabinets = Tool.GetSheetValidCabinets((object)sheet, (object)activeWb, allowAutoRebuild: true);
                bool hasBrokenDetAnchor = false;
                foreach (var kvCheck in validCabinets)
                {
                    // 检查是否存在有明细行但缺失小计锚点的残缺箱柜
                    if (kvCheck.Value.Det != null && kvCheck.Value.Subsum == null)
                    {
                        hasBrokenDetAnchor = true;
                        break;
                    }
                }
                if (validCabinets.Count == 0 || hasBrokenDetAnchor)
                {
                    // 仅当未命中或存在残缺明细锚点时触发规则 8 自愈
                    try
                    {
                        Tool.FixAndFillCabinetNamesForSheet(sheet);
                        validCabinets = Tool.GetSheetValidCabinets((object)sheet, (object)activeWb, allowAutoRebuild: false);
                    }
                    catch (Exception exFix)
                    {
                        LogHelper.WriteLog($"[TenderReport] 表 [{sName}] 自愈探测安全跳过: {exFix.Message}");
                    }
                }
                if (validCabinets.Count == 0) continue;

                // 预先计算当前分类表需读取的最大物理行号，以便整表仅读取 1 次值矩阵 + 1 次 H 列公式矩阵
                int maxSheetRow = 0;
                foreach (var kv in validCabinets)
                {
                    var anc = kv.Value;
                    if (anc.Sum != null) maxSheetRow = Math.Max(maxSheetRow, Convert.ToInt32(anc.Sum.Row));
                    if (anc.Det != null) maxSheetRow = Math.Max(maxSheetRow, Convert.ToInt32(anc.Det.Row));
                    if (anc.Subsum != null)
                    {
                        int subRow = Convert.ToInt32(anc.Subsum.Row);
                        maxSheetRow = Math.Max(maxSheetRow, anc.Tolsum == null ? subRow + 25 : subRow); // --硬编码: 无总计锚点时预留25行探测窗口--
                    }
                    if (anc.Tolsum != null) maxSheetRow = Math.Max(maxSheetRow, Convert.ToInt32(anc.Tolsum.Row));
                }
                if (maxSheetRow <= 0) continue;

                // 第 1 次 COM 读取：一次性把整表 1..maxSheetRow 的 A~AB 列 (共 28 列) 读入内存二维数组 (规则 12) --硬编码--
                object[,]? sheetValMatrix = null;
                try
                {
                    dynamic fullValRange = sheet.Range[sheet.Cells[1, 1], sheet.Cells[maxSheetRow, 28]];
                    sheetValMatrix = fullValRange.Value2 as object[,];
                }
                catch { }
                if (sheetValMatrix == null) continue;

                // 第 2 次 COM 读取：一次性读取计费区域合价所在 H 列公式数组 (用于保留同列引用公式)
                object[,]? sheetHFormulaMatrix = null;
                try
                {
                    dynamic fullFormulaRange = sheet.Range[$"H1:H{maxSheetRow}"];
                    sheetHFormulaMatrix = fullFormulaRange.Formula as object[,];
                }
                catch { }

                int matrixMaxRow = sheetValMatrix.GetLength(0);
                int matrixMaxCol = sheetValMatrix.GetLength(1);
                int formulaMaxRow = sheetHFormulaMatrix != null ? sheetHFormulaMatrix.GetLength(0) : 0;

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

                    // 1. 从整表内存数组提取箱柜基础汇总属性 (柜号、名称、型号、台数、单价、合价、备注)
                    if (cabAnchor.Sum != null)
                    {
                        int sumRow = Convert.ToInt32(cabAnchor.Sum.Row);
                        if (sumRow >= 1 && sumRow <= matrixMaxRow && matrixMaxCol >= 7)
                        {
                            cabinetItem.CabinetNo = Convert.ToString(sheetValMatrix[sumRow, 2]) ?? "";
                            cabinetItem.CabinetName = Convert.ToString(sheetValMatrix[sumRow, 3]) ?? "";
                            cabinetItem.CabinetModel = Convert.ToString(sheetValMatrix[sumRow, 4]) ?? "";

                            // 读取台数 (优先 Col 6，兜底 Col 5)
                            object qVal = sheetValMatrix[sumRow, 6] ?? sheetValMatrix[sumRow, 5];
                            if (qVal != null && int.TryParse(Convert.ToString(qVal), out int q) && q > 0)
                            {
                                cabinetItem.Quantity = q;
                            }

                            // 读取单价并计算总价
                            object pVal = sheetValMatrix[sumRow, 7];
                            if (pVal != null && decimal.TryParse(Convert.ToString(pVal), out decimal p))
                            {
                                cabinetItem.UnitPrice = p;
                            }

                            cabinetItem.TotalPrice = cabinetItem.UnitPrice * cabinetItem.Quantity;
                            cabinetItem.Remark = matrixMaxCol >= 9 ? (Convert.ToString(sheetValMatrix[sumRow, 9]) ?? "") : "";
                        }
                    }

                    // 2. 从整表内存数组提取明细箱柜信息行属性 (尺寸、图号)
                    if (cabAnchor.Det != null)
                    {
                        int detRow = Convert.ToInt32(cabAnchor.Det.Row);
                        if (detRow >= 1 && detRow <= matrixMaxRow)
                        {
                            if (matrixMaxCol >= 5) cabinetItem.Size = Convert.ToString(sheetValMatrix[detRow, 5]) ?? "";
                            if (matrixMaxCol >= 10) cabinetItem.CadDrawingNo = Convert.ToString(sheetValMatrix[detRow, 10]) ?? "";
                        }

                        // 3. 从整表内存数组提取元器件明细列表 (起点 detRow+2，终点 subsumRow-1，规则 6 / 规则 11)
                        if (cabAnchor.Subsum != null)
                        {
                            int subsumRow = Convert.ToInt32(cabAnchor.Subsum.Row);
                            int startCompRow = detRow + 2;
                            int endCompRow = Math.Min(subsumRow - 1, matrixMaxRow);

                            if (endCompRow >= startCompRow)
                            {
                                int compSeq = 1;
                                for (int r = startCompRow; r <= endCompRow; r++)
                                {
                                    string compName = Convert.ToString(sheetValMatrix[r, 2]) ?? "";
                                    string compModel = Convert.ToString(sheetValMatrix[r, 3]) ?? "";

                                    // 过滤空行与空白无效行
                                    if (string.IsNullOrWhiteSpace(compName) && string.IsNullOrWhiteSpace(compModel))
                                    {
                                        continue;
                                    }

                                    string compManufacturer = Convert.ToString(sheetValMatrix[r, 4]) ?? "";
                                    string compUnit = Convert.ToString(sheetValMatrix[r, 5]) ?? "台";

                                    // 解析元件数量
                                    decimal compQty = 1;
                                    object cQVal = sheetValMatrix[r, 6];
                                    if (cQVal != null && decimal.TryParse(Convert.ToString(cQVal), out decimal cq))
                                    {
                                        compQty = cq;
                                    }

                                    // 解析元件单价
                                    decimal compPrice = 0;
                                    object cPVal = sheetValMatrix[r, 7];
                                    if (cPVal != null && decimal.TryParse(Convert.ToString(cPVal), out decimal cp))
                                    {
                                        compPrice = cp;
                                    }

                                    // 解析元件合价
                                    decimal compTotal = compQty * compPrice;
                                    object cTVal = sheetValMatrix[r, 8];
                                    if (cTVal != null && decimal.TryParse(Convert.ToString(cTVal), out decimal ct) && ct > 0)
                                    {
                                        compTotal = ct;
                                    }

                                    string compRemark = Convert.ToString(sheetValMatrix[r, 9]) ?? "";

                                    // 提取 Q 列 (第 17 列) 物料类别与 AB 列 (第 28 列) 二次组标记
                                    string compCategory = matrixMaxCol >= 17 ? (Convert.ToString(sheetValMatrix[r, 17])?.Trim() ?? "") : "";
                                    string compGroupTag = matrixMaxCol >= 28 ? (Convert.ToString(sheetValMatrix[r, 28])?.Trim() ?? "") : "";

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

                            // 4. 在内存中探测或读取计费区域费用项清单 (起点 subsumRow，终点 tolsumRow-1，规则 6 / 规则 7)
                            int tolsumRow = cabAnchor.Tolsum != null ? Convert.ToInt32(cabAnchor.Tolsum.Row) : 0;
                            if (tolsumRow == 0)
                            {
                                int maxScan = Math.Min(subsumRow + 20, matrixMaxRow); // --硬编码: 向下探测上限20行--
                                for (int r = subsumRow + 1; r <= maxScan; r++)
                                {
                                    string aText = Convert.ToString(sheetValMatrix[r, 1]) ?? "";
                                    string bText = Convert.ToString(sheetValMatrix[r, 2]) ?? "";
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
                            int endFeeRow = Math.Min(tolsumRow > 0 ? tolsumRow - 1 : subsumRow, matrixMaxRow);

                            if (endFeeRow >= startFeeRow)
                            {
                                int feeSeq = 1;
                                for (int r = startFeeRow; r <= endFeeRow; r++)
                                {
                                    string feeName = Convert.ToString(sheetValMatrix[r, 2]) ?? "";
                                    // 规则 6: 计费区域不能有空行，跳过名称为空的无效行
                                    if (string.IsNullOrWhiteSpace(feeName)) continue;

                                    string feeModel = Convert.ToString(sheetValMatrix[r, 3]) ?? "";
                                    string feeMfr = Convert.ToString(sheetValMatrix[r, 4]) ?? "";
                                    string feeUnit = Convert.ToString(sheetValMatrix[r, 5]) ?? "";

                                    // 解析费用数量
                                    decimal feeQty = 0;
                                    object fqVal = sheetValMatrix[r, 6];
                                    if (fqVal != null && decimal.TryParse(Convert.ToString(fqVal), out decimal fq) && fq > 0)
                                    {
                                        feeQty = fq;
                                    }

                                    // 解析费用单价
                                    decimal feePrice = 0;
                                    object fpVal = sheetValMatrix[r, 7];
                                    if (fpVal != null && decimal.TryParse(Convert.ToString(fpVal), out decimal fp) && fp > 0)
                                    {
                                        feePrice = fp;
                                    }

                                    // 解析费用总价
                                    decimal feeTotal = 0;
                                    object ftVal = sheetValMatrix[r, 8];
                                    if (ftVal != null && decimal.TryParse(Convert.ToString(ftVal), out decimal ft))
                                    {
                                        feeTotal = ft;
                                    }
                                    else if (feeQty > 0 && feePrice > 0)
                                    {
                                        feeTotal = feeQty * feePrice;
                                    }

                                    string feeRemark = matrixMaxCol >= 9 ? (Convert.ToString(sheetValMatrix[r, 9]) ?? "") : "";

                                    // 从内存 H 列公式矩阵提取该费用项原始公式
                                    string origFeeFormula = "";
                                    if (sheetHFormulaMatrix != null && r <= formulaMaxRow)
                                    {
                                        origFeeFormula = Convert.ToString(sheetHFormulaMatrix[r, 1]) ?? "";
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
                                        OriginalRow = r,
                                        OriginalFormula = origFeeFormula
                                    });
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
        /// 对普通文本单元格进行防公式误解析转义 (避免以 =/+/-/@ 开头的型号或名称写入 Formula 时报错)
        /// </summary>
        /// <param name="val">待写入单元格的文本内容</param>
        /// <returns>转义后的安全文本</returns>
        private static string EscapeFormulaCellText(string? val)
        {
            if (string.IsNullOrEmpty(val)) return string.Empty;
            // 若首字符为 Excel 公式触发符号，前置单引号保留纯文本语义
            char first = val[0];
            if (first == '=' || first == '+' || first == '-' || first == '@')
            {
                return "'" + val;
            }
            return val;
        }

        /// <summary>
        /// 在内存中预先推算《屏柜汇总表》各箱柜的物理行号映射，供分项表一步写入反向跳转超链接
        /// </summary>
        /// <param name="categories">参与导出的分类与箱柜数据列表</param>
        /// <param name="includeSummary">是否导出汇总表</param>
        /// <returns>箱柜全局序号到汇总表物理行号的映射字典</returns>
        private static Dictionary<int, int> PrecalculateSummaryRowMap(
            List<TenderReportCategoryGroup> categories,
            bool includeSummary)
        {
            var cabSumRowMap = new Dictionary<int, int>();
            if (!includeSummary || categories == null) return cabSumRowMap;

            // 严格对齐 PopulateSummaryWorksheet 的行游标步进 (从第 11 行开始) --硬编码--
            int currentRow = 11;
            int globalIndex = 1;
            foreach (var cat in categories)
            {
                // 跳过分类标题行与表头行 (共 2 行)
                currentRow += 2;
                int count = cat.Cabinets?.Count ?? 0;
                for (int k = 0; k < count; k++)
                {
                    cabSumRowMap[globalIndex++] = currentRow++;
                }
                // 跳过分类合计行 (1 行)
                currentRow += 1;
            }
            return cabSumRowMap;
        }

        /// <summary>
        /// 批量复制单行母版格式与合并单元格到多个非连续目标行 (分批拼接地址控制长度，异常时逐行兜底)
        /// </summary>
        /// <param name="tplRow">母版单行 Range 对象 (如 templateSheet.Rows[11])</param>
        /// <param name="targetSheet">目标工作表对象</param>
        /// <param name="targetRows">待套用格式的目标物理行号列表</param>
        private static void BatchCopyTemplateRow(dynamic tplRow, dynamic targetSheet, List<int> targetRows)
        {
            if (targetRows == null || targetRows.Count == 0) return;

            // 按 220 字符分批拼接非连续整行区域 (避免超出 Excel Range 地址长度上限 255) --硬编码--
            var batchList = new List<int>();
            int currentLen = 0;
            for (int i = 0; i < targetRows.Count; i++)
            {
                int rowNum = targetRows[i];
                string token = $"{rowNum}:{rowNum}";
                int addLen = (batchList.Count == 0 ? 0 : 1) + token.Length;
                if (batchList.Count > 0 && currentLen + addLen > 220)
                {
                    ExecuteBatchRowCopy(tplRow, targetSheet, batchList);
                    batchList.Clear();
                    currentLen = 0;
                }
                batchList.Add(rowNum);
                currentLen += (batchList.Count == 1 ? token.Length : token.Length + 1);
            }
            if (batchList.Count > 0)
            {
                ExecuteBatchRowCopy(tplRow, targetSheet, batchList);
            }
        }

        /// <summary>
        /// 执行单批次非连续整行母版复制 (若多重区域不兼容则自动降级为该批逐行复制)
        /// </summary>
        private static void ExecuteBatchRowCopy(dynamic tplRow, dynamic targetSheet, List<int> rows)
        {
            string rangeSpec = string.Join(",", rows.Select(r => $"{r}:{r}"));
            try
            {
                // 一次性将母版行高、底色、边框及合并单元格复制到多行区域
                tplRow.Copy(targetSheet.Range[rangeSpec]);
            }
            catch
            {
                // 容错降级：个别非标宿主对多重整行区域支持有限时，退回逐行复制
                foreach (int r in rows)
                {
                    try { tplRow.Copy(targetSheet.Rows[r]); } catch { }
                }
            }
        }

        /// <summary>
        /// 批量清空指定物理行的内容与格式 (用于清理箱柜间空白间隔行底纹与边框)
        /// </summary>
        /// <param name="targetSheet">目标工作表对象</param>
        /// <param name="targetRows">待清空的目标物理行号列表</param>
        private static void BatchClearRows(dynamic targetSheet, List<int> targetRows)
        {
            if (targetRows == null || targetRows.Count == 0) return;

            var batchList = new List<int>();
            int currentLen = 0;
            // 按 220 字符分批清理，规避地址长度超限 --硬编码--
            for (int i = 0; i < targetRows.Count; i++)
            {
                int rowNum = targetRows[i];
                string token = $"{rowNum}:{rowNum}";
                int addLen = (batchList.Count == 0 ? 0 : 1) + token.Length;
                if (batchList.Count > 0 && currentLen + addLen > 220)
                {
                    ExecuteBatchRowClear(targetSheet, batchList);
                    batchList.Clear();
                    currentLen = 0;
                }
                batchList.Add(rowNum);
                currentLen += (batchList.Count == 1 ? token.Length : token.Length + 1);
            }
            if (batchList.Count > 0)
            {
                ExecuteBatchRowClear(targetSheet, batchList);
            }
        }

        /// <summary>
        /// 执行单批次非连续整行清空操作
        /// </summary>
        private static void ExecuteBatchRowClear(dynamic targetSheet, List<int> rows)
        {
            string rangeSpec = string.Join(",", rows.Select(r => $"{r}:{r}"));
            try
            {
                targetSheet.Range[rangeSpec].Clear();
            }
            catch
            {
                foreach (int r in rows)
                {
                    try { targetSheet.Rows[r].Clear(); } catch { }
                }
            }
        }

        /// <summary>
        /// 将母版行数组按占位符字典在内存中替换为新行并写入目标整表二维矩阵 (零 COM 调用)
        /// </summary>
        /// <param name="tplMatrix">母版二维数组 (1-based)</param>
        /// <param name="tplRowIndex">母版行在数组中的 1-based 行索引</param>
        /// <param name="targetMatrix">目标整表二维矩阵 (0-based)</param>
        /// <param name="targetRowOffset">目标行在矩阵中的 0-based 行偏移</param>
        /// <param name="maxCol">列总宽度</param>
        /// <param name="replacements">占位符到实际值的映射字典</param>
        /// <param name="fallbackCol">未命中任何占位符时的兜底列号 (1-based，0 表示不兜底)</param>
        /// <param name="fallbackValue">兜底写入文本</param>
        private static void CopyMatrixTemplateRow(
            object[,] tplMatrix,
            int tplRowIndex,
            object?[,] targetMatrix,
            int targetRowOffset,
            int maxCol,
            Dictionary<string, string>? replacements = null,
            int fallbackCol = 0,
            string fallbackValue = "")
        {
            bool matchedAny = false;
            for (int c = 1; c <= maxCol; c++)
            {
                object? rawVal = tplMatrix[tplRowIndex, c];
                // 保持合并单元格从属格的 null 原貌，避免破坏结构
                if (rawVal == null) continue;

                string text = Convert.ToString(rawVal) ?? string.Empty;
                if (replacements != null && text.Length > 0)
                {
                    foreach (var kv in replacements)
                    {
                        if (text.Contains(kv.Key))
                        {
                            text = text.Replace(kv.Key, kv.Value ?? string.Empty);
                            matchedAny = true;
                        }
                    }
                }
                // 使用防公式误解析转义后写入矩阵
                targetMatrix[targetRowOffset, c - 1] = EscapeFormulaCellText(text);
            }

            // 若整行均未命中占位符且提供了兜底列，安全回退写入
            if (!matchedAny && fallbackCol > 0 && fallbackCol <= maxCol && !string.IsNullOrWhiteSpace(fallbackValue))
            {
                targetMatrix[targetRowOffset, fallbackCol - 1] = EscapeFormulaCellText(fallbackValue);
            }
        }

        /// <summary>
        /// 填充《屏柜汇总表》工作表 (整表矩阵一次写入，一步完成单价跨表公式与跳转超链接)
        /// </summary>
        /// <param name="reportWb">目标报表 Excel 工作簿</param>
        /// <param name="proj">项目基础信息</param>
        /// <param name="categories">分类与箱柜数据列表</param>
        /// <param name="includeSummary">是否输出汇总表</param>
        /// <param name="settings">用户自由配置偏好设置</param>
        /// <param name="cabDetailMap">分项表中各箱柜的工作表名、信息栏行号与单台单价单元格映射</param>
        private static void PopulateSummaryWorksheet(
            dynamic reportWb,
            TenderReportProjectInfo proj,
            List<TenderReportCategoryGroup> categories,
            bool includeSummary,
            TenderReportSettings settings,
            Dictionary<int, (string SheetName, int HeaderRow, string PriceCellRef)> cabDetailMap)
        {
            dynamic? sumSheet = null;
            try { sumSheet = reportWb.Sheets["屏柜汇总表"]; } catch { }
            if (sumSheet == null) return;

            // 若用户未勾选导出汇总表，直接安全删除该工作表
            if (!includeSummary)
            {
                try { sumSheet.Delete(); } catch { }
                return;
            }

            try
            {
                // 切断分页符重算以加速批量格式复制
                try { sumSheet.DisplayPageBreaks = false; } catch { }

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

                // 2. 一次性读取模板第 11~18 行母版数组 (8 行 x 26 列)，免除创建临时工作表
                object[,] tpl8Rows = (object[,])sumSheet.Range["A11:Z18"].Value2;
                int maxCol = Math.Max(9, tpl8Rows.GetLength(1));

                // 扫描第 3 行母版数据行 (对应原 Row 13) 自适应解析列号
                int colCabSeq = 1;     // [箱柜序号]
                int colCabNo = 2;      // [箱柜柜号] / [柜号]
                int colCabName = 3;    // [箱柜名称]
                int colCabModel = 4;   // [箱柜型号]
                int colCabUnit = 5;    // [单位]
                int colCabQty = 6;     // [数量]
                int colCabPrice = 7;   // [箱柜单价] / [单价]
                int colCabTotal = 8;   // [箱柜总价] / [总价]
                int colCabRemark = 9;  // [备注]

                for (int c = 1; c <= maxCol; c++)
                {
                    string tag = Convert.ToString(tpl8Rows[3, c]) ?? "";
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

                string qtyColLetter = GetExcelColumnLetter(colCabQty);
                string priceColLetter = GetExcelColumnLetter(colCabPrice);
                string totalColLetter = GetExcelColumnLetter(colCabTotal);

                // 3. 预先计算总行数 (每分类 3 行框架 + 箱柜行 + 项目总计 1 行 + 报价说明 3 行 + 签名 1 行)
                int totalSumRows = 0;
                foreach (var cat in categories)
                {
                    totalSumRows += 3 + (cat.Cabinets?.Count ?? 0);
                }
                totalSumRows += 1; // 项目总计行
                if (settings.OutputNotesInSummary) totalSumRows += 3; // 报价说明标签 + 内容 + 空行
                totalSumRows += 1; // 签名落款行

                int startSumRow = 11; // --硬编码: 汇总表数据起始行--
                int lastSumRow = startSumRow + totalSumRows - 1;
                // 计算底部安全母版暂存行基准行号 (避开所有输出行及清理区) --硬编码--
                int safeTplBaseRow = Math.Max(1050, lastSumRow + 100);

                // 将原第 11~18 行母版暂存到本表底部安全区，免除 Worksheets.Add()
                sumSheet.Rows["11:18"].Copy(sumSheet.Rows[$"{safeTplBaseRow}:{safeTplBaseRow + 7}"]);

                // 清理输出区原有残留内容与格式
                sumSheet.Range[$"A11:Z{Math.Max(1000, lastSumRow + 20)}"].Clear();

                try
                {
                    // 初始化整表矩阵与各分类风格行号集合
                    object?[,] fullSumMatrix = new object?[totalSumRows, maxCol];
                    var catTitleRows = new List<int>();
                    var catHeaderRows = new List<int>();
                    var catSubtotalRows = new List<int>();
                    var blankGapRows = new List<int>();

                    int currentRow = startSumRow;
                    int globalIndex = 1;

                    // 4. 在内存中构建各个分类块
                    for (int catIdx = 0; catIdx < categories.Count; catIdx++)
                    {
                        var cat = categories[catIdx];

                        // ① 分类标题行 (母版索引 1)
                        catTitleRows.Add(currentRow);
                        CopyMatrixTemplateRow(tpl8Rows, 1, fullSumMatrix, currentRow - startSumRow, maxCol,
                            new Dictionary<string, string> { { "[分类名称]", $"分类：{cat.CategoryName}" } },
                            fallbackCol: 1, fallbackValue: $"分类：{cat.CategoryName}");
                        currentRow++;

                        // ② 表头行 (母版索引 2)
                        catHeaderRows.Add(currentRow);
                        CopyMatrixTemplateRow(tpl8Rows, 2, fullSumMatrix, currentRow - startSumRow, maxCol);
                        currentRow++;

                        // ③ 箱柜数据行 (母版索引 3)
                        int catDataStartRow = currentRow;
                        int catItemCount = cat.Cabinets?.Count ?? 0;

                        for (int k = 0; k < catItemCount; k++)
                        {
                            var cab = cat.Cabinets![k];
                            int rowOffset = currentRow - startSumRow;

                            // 清洗源数据前缀
                            string cleanCabNo = System.Text.RegularExpressions.Regex.Replace(cab.CabinetNo ?? "", @"^柜号[:：]\s*", "");
                            string cleanModel = System.Text.RegularExpressions.Regex.Replace(cab.CabinetModel ?? "", @"^型号[:：]\s*", "");
                            string cleanName = System.Text.RegularExpressions.Regex.Replace(cab.CabinetName ?? "", @"^名称[:：]\s*", "");
                            string cleanRemark = System.Text.RegularExpressions.Regex.Replace(cab.Remark ?? "", @"^备注[:：]\s*", "");
                            decimal cabPrice = settings.RoundCabinetUnitPrice ? Math.Round(cab.UnitPrice, 0) : cab.UnitPrice;

                            // 序号列：若开启一键定位且存在分项明细，直接写入 =HYPERLINK 公式一步定位
                            if (colCabSeq > 0)
                            {
                                if (settings.EnableOneKeyLocate && !cab.IsNoDetail && cabDetailMap != null && cabDetailMap.TryGetValue(globalIndex, out var jumpTarget))
                                {
                                    string safeJumpSheet = jumpTarget.SheetName.Replace("'", "''");
                                    fullSumMatrix[rowOffset, colCabSeq - 1] = $"=HYPERLINK(\"#'{safeJumpSheet}'!A{jumpTarget.HeaderRow}\", {globalIndex})";
                                }
                                else
                                {
                                    fullSumMatrix[rowOffset, colCabSeq - 1] = globalIndex;
                                }
                            }

                            if (colCabNo > 0) fullSumMatrix[rowOffset, colCabNo - 1] = EscapeFormulaCellText(cleanCabNo);
                            if (colCabName > 0) fullSumMatrix[rowOffset, colCabName - 1] = EscapeFormulaCellText(cleanName);
                            if (colCabModel > 0) fullSumMatrix[rowOffset, colCabModel - 1] = EscapeFormulaCellText(cleanModel);
                            if (colCabUnit > 0) fullSumMatrix[rowOffset, colCabUnit - 1] = EscapeFormulaCellText(string.IsNullOrWhiteSpace(cab.Unit) ? "台" : cab.Unit);
                            if (colCabQty > 0) fullSumMatrix[rowOffset, colCabQty - 1] = cab.Quantity;

                            // 单价列：若带公式且存在对应分项明细单价坐标，一步写入跨表公式；无明细箱柜自动保留固定单价
                            if (colCabPrice > 0)
                            {
                                if (settings.TotalWithFormula && !cab.IsNoDetail && cabDetailMap != null && cabDetailMap.TryGetValue(globalIndex, out var priceTarget))
                                {
                                    string safePriceSheet = priceTarget.SheetName.Replace("'", "''");
                                    fullSumMatrix[rowOffset, colCabPrice - 1] = settings.RoundCabinetUnitPrice
                                        ? $"=ROUND('{safePriceSheet}'!{priceTarget.PriceCellRef}, 0)"
                                        : $"='{safePriceSheet}'!{priceTarget.PriceCellRef}";
                                }
                                else
                                {
                                    fullSumMatrix[rowOffset, colCabPrice - 1] = cabPrice;
                                }
                            }

                            // 总价列公式或纯数值
                            if (colCabTotal > 0)
                            {
                                if (settings.TotalWithFormula)
                                {
                                    int totalDecimals = settings.RoundCabinetTotal ? 0 : 2;
                                    fullSumMatrix[rowOffset, colCabTotal - 1] = $"=ROUND({qtyColLetter}{currentRow}*{priceColLetter}{currentRow}, {totalDecimals})";
                                }
                                else
                                {
                                    decimal totalVal = cabPrice * cab.Quantity;
                                    fullSumMatrix[rowOffset, colCabTotal - 1] = settings.RoundCabinetTotal ? Math.Round(totalVal, 0) : Math.Round(totalVal, 2);
                                }
                            }

                            if (colCabRemark > 0) fullSumMatrix[rowOffset, colCabRemark - 1] = EscapeFormulaCellText(cleanRemark);

                            globalIndex++;
                            currentRow++;
                        }

                        int catDataEndRow = currentRow - 1;

                        // ④ 分类合计行 (母版索引 4)
                        catSubtotalRows.Add(currentRow);
                        int subOffset = currentRow - startSumRow;
                        CopyMatrixTemplateRow(tpl8Rows, 4, fullSumMatrix, subOffset, maxCol);

                        string catQtyFormula = catDataEndRow >= catDataStartRow ? $"=SUM({qtyColLetter}{catDataStartRow}:{qtyColLetter}{catDataEndRow})" : "0";
                        string catTotalFormula = catDataEndRow >= catDataStartRow
                            ? (settings.RoundCabinetTotal
                                ? $"=ROUND(SUM({totalColLetter}{catDataStartRow}:{totalColLetter}{catDataEndRow}), 0)"
                                : $"=SUM({totalColLetter}{catDataStartRow}:{totalColLetter}{catDataEndRow})")
                            : "0";

                        for (int sc = 1; sc <= maxCol; sc++)
                        {
                            string sVal = Convert.ToString(tpl8Rows[4, sc]) ?? "";
                            if (sVal.Contains("[分类台数]") || sVal.Contains("[台数]") || (sc == colCabQty && sVal.Contains("[")))
                            {
                                fullSumMatrix[subOffset, sc - 1] = catQtyFormula;
                            }
                            else if (sVal.Contains("[分类总价]") || sVal.Contains("[总价]") || (sc == colCabTotal && sVal.Contains("[")))
                            {
                                if (settings.TotalWithFormula)
                                {
                                    fullSumMatrix[subOffset, sc - 1] = catTotalFormula;
                                }
                                else
                                {
                                    decimal catTotalVal = cat.TotalAmount;
                                    fullSumMatrix[subOffset, sc - 1] = settings.RoundCabinetTotal ? Math.Round(catTotalVal, 0) : Math.Round(catTotalVal, 2);
                                }
                            }
                        }

                        currentRow++;
                    }

                    // 5. 写入项目总计行 (母版索引 5)
                    int grandTotalRow = currentRow;
                    int grandOffset = grandTotalRow - startSumRow;
                    CopyMatrixTemplateRow(tpl8Rows, 5, fullSumMatrix, grandOffset, maxCol);

                    string qtySumFormula = catSubtotalRows.Count > 0 ? "=" + string.Join("+", catSubtotalRows.Select(r => $"{qtyColLetter}{r}")) : "0";
                    string amtSumFormula = catSubtotalRows.Count > 0 ? "=" + string.Join("+", catSubtotalRows.Select(r => $"{totalColLetter}{r}")) : "0";
                    decimal grandTotalAmount = categories.Sum(c => c.TotalAmount);
                    decimal dispGrandAmount = settings.RoundProjectTotal ? Math.Round(grandTotalAmount, 0) : grandTotalAmount;
                    string upperAmount = ConvertAmountToChineseUpper(dispGrandAmount);

                    for (int gc = 1; gc <= maxCol; gc++)
                    {
                        string gVal = Convert.ToString(tpl8Rows[5, gc]) ?? "";
                        if (gVal.Contains("[项目台数]") || gVal.Contains("[总台数]"))
                        {
                            fullSumMatrix[grandOffset, gc - 1] = qtySumFormula;
                        }
                        else if (gVal.Contains("[项目总价大写]") || gVal.Contains("[大写]"))
                        {
                            fullSumMatrix[grandOffset, gc - 1] = upperAmount;
                        }
                        else if (gVal.Contains("[项目总价]") || gVal.Contains("[总金额]"))
                        {
                            fullSumMatrix[grandOffset, gc - 1] = settings.TotalWithFormula ? (object)amtSumFormula : dispGrandAmount;
                        }
                    }
                    currentRow++;

                    // 6. 写入报价说明 (受 settings.OutputNotesInSummary 控制)
                    int notesLabelRow = 0;
                    int notesContentRow = 0;
                    int notesContentCol = 2;
                    string quoteDesc = string.Empty;

                    if (settings.OutputNotesInSummary)
                    {
                        notesLabelRow = currentRow;
                        CopyMatrixTemplateRow(tpl8Rows, 6, fullSumMatrix, currentRow - startSumRow, maxCol);
                        currentRow++;

                        notesContentRow = currentRow;
                        // 加载企业设置中配置的报价说明，若为空则回退工程备注或标准文案
                        try
                        {
                            var entSettings = Controllers.EnterpriseSettingsController.LoadSettingsDirect();
                            if (entSettings != null && !string.IsNullOrWhiteSpace(entSettings.QuoteDescription))
                            {
                                quoteDesc = entSettings.QuoteDescription;
                            }
                        }
                        catch { }

                        if (string.IsNullOrWhiteSpace(quoteDesc))
                        {
                            quoteDesc = !string.IsNullOrWhiteSpace(proj.ProjectRemark)
                                ? proj.ProjectRemark
                                : "1. 本项目报价包含[箱柜数量]台成套设备，项目总价：[项目总价]元（大写：[大写总价]）。\n2. 报价依据设计图纸及技术规范配置核算，主要元器件：[器件名称]，厂家采用[器件厂家]。";
                        }

                        int totalCabinetQty = categories.Sum(c => c.Cabinets != null ? c.Cabinets.Sum(cab => cab.Quantity > 0 ? cab.Quantity : 1) : 0);
                        if (totalCabinetQty <= 0) totalCabinetQty = categories.Sum(c => c.Cabinets?.Count ?? 0);

                        string compNames = string.Empty;
                        string compMfrs = string.Empty;
                        try
                        {
                            compNames = string.Join("、", categories.SelectMany(c => c.Cabinets ?? new List<TenderReportCabinetItem>())
                                .SelectMany(cab => cab.Components ?? new List<TenderReportComponentItem>())
                                .Select(comp => comp.Name)
                                .Where(n => !string.IsNullOrWhiteSpace(n))
                                .Distinct().Take(5));

                            compMfrs = string.Join("、", categories.SelectMany(c => c.Cabinets ?? new List<TenderReportCabinetItem>())
                                .SelectMany(cab => cab.Components ?? new List<TenderReportComponentItem>())
                                .Select(comp => comp.Manufacturer)
                                .Where(m => !string.IsNullOrWhiteSpace(m))
                                .Distinct().Take(4));
                        }
                        catch { }

                        if (string.IsNullOrWhiteSpace(compNames)) compNames = "成套电气元器件";
                        if (string.IsNullOrWhiteSpace(compMfrs)) compMfrs = "原厂正品标准件";

                        quoteDesc = quoteDesc.Replace("[整柜数量]", totalCabinetQty.ToString())
                                             .Replace("[箱柜数量]", totalCabinetQty.ToString())
                                             .Replace("[项目总价]", dispGrandAmount.ToString("N2"))
                                             .Replace("[大写总价]", upperAmount)
                                             .Replace("[器件名称]", compNames)
                                             .Replace("[器件厂家]", compMfrs);

                        // 复制母版行并记录目标列号，稍后用 Value2 回写长文本避免 Formula 长度限制
                        CopyMatrixTemplateRow(tpl8Rows, 7, fullSumMatrix, currentRow - startSumRow, maxCol);
                        for (int nc = 1; nc <= maxCol; nc++)
                        {
                            string nVal = Convert.ToString(tpl8Rows[7, nc]) ?? "";
                            if (nVal.Contains("[报价说明]"))
                            {
                                notesContentCol = nc;
                                fullSumMatrix[currentRow - startSumRow, nc - 1] = null;
                                break;
                            }
                        }
                        currentRow++;

                        // 空一行留出视觉间距
                        blankGapRows.Add(currentRow);
                        currentRow++;
                    }

                    // 7. 写入签名落款行 (母版索引 8)
                    int signRow = currentRow;
                    CopyMatrixTemplateRow(tpl8Rows, 8, fullSumMatrix, currentRow - startSumRow, maxCol,
                        new Dictionary<string, string>
                        {
                            { "[报价人]", proj.Bidder },
                            { "[报价日期]", proj.QuotationDate }
                        });

                    // 8. 批量套用模板格式：先用数据母版铺满全区底板，再按行分组批量覆盖样式
                    if (lastSumRow >= startSumRow)
                    {
                        // 将数据行母版序号列设为常规格式，避免模板文本格式 "@" 导致 =HYPERLINK 公式被当纯文本显示
                        if (colCabSeq > 0)
                        {
                            sumSheet.Cells[safeTplBaseRow + 2, colCabSeq].NumberFormat = "General";
                        }
                        sumSheet.Rows[safeTplBaseRow + 2].Copy(sumSheet.Rows[$"{startSumRow}:{lastSumRow}"]);
                    }
                    BatchClearRows(sumSheet, blankGapRows);
                    BatchCopyTemplateRow(sumSheet.Rows[safeTplBaseRow + 0], sumSheet, catTitleRows);
                    BatchCopyTemplateRow(sumSheet.Rows[safeTplBaseRow + 1], sumSheet, catHeaderRows);
                    BatchCopyTemplateRow(sumSheet.Rows[safeTplBaseRow + 3], sumSheet, catSubtotalRows);
                    sumSheet.Rows[safeTplBaseRow + 4].Copy(sumSheet.Rows[grandTotalRow]);
                    if (settings.OutputNotesInSummary)
                    {
                        sumSheet.Rows[safeTplBaseRow + 5].Copy(sumSheet.Rows[notesLabelRow]);
                        sumSheet.Rows[safeTplBaseRow + 6].Copy(sumSheet.Rows[notesContentRow]);
                    }
                    sumSheet.Rows[safeTplBaseRow + 7].Copy(sumSheet.Rows[signRow]);

                    // 9. 整表 1 次写入全量数据与联动公式 (规则 12)
                    dynamic fullSumRange = sumSheet.Range[sumSheet.Cells[startSumRow, 1], sumSheet.Cells[lastSumRow, maxCol]];
                    fullSumRange.Formula = fullSumMatrix;

                    // 单独回写报价说明长文本，并按配置处理自动换行或自动行高
                    if (settings.OutputNotesInSummary && notesContentRow > 0)
                    {
                        sumSheet.Cells[notesContentRow, notesContentCol].Value2 = quoteDesc;
                        if (settings.NotesAutoFitRowHeight)
                        {
                            try { sumSheet.Rows[notesContentRow].AutoFit(); } catch { }
                        }
                    }
                    if (settings.TextAutoWrap)
                    {
                        try { fullSumRange.WrapText = true; } catch { }
                    }
                }
                finally
                {
                    // 清理底部暂存的 8 行母版，确保工作表整洁无残留
                    try { sumSheet.Rows[$"{safeTplBaseRow}:{safeTplBaseRow + 8}"].Clear(); } catch { }
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[TenderReport] 填充屏柜汇总表异常: {ex.Message}");
            }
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
        /// <param name="onProgress">可选的进度通知回调</param>
        /// <returns>各箱柜在分项表中的工作表名、信息栏行号与单价单元格映射字典</returns>
        private static Dictionary<int, (string SheetName, int HeaderRow, string PriceCellRef)> PopulateDetailWorksheets(
            dynamic reportWb,
            TenderReportProjectInfo proj,
            List<TenderReportCategoryGroup> categories,
            bool includeDetail,
            TenderReportSettings settings,
            Dictionary<int, int> cabSumRowMap,
            Action<int, string>? onProgress = null)
        {
            // 初始化返回的箱柜分项坐标映射字典
            var cabDetailMap = new Dictionary<int, (string SheetName, int HeaderRow, string PriceCellRef)>();

            // 若用户未勾选导出分项明细表，或所有分类均无有明细箱柜，安全删除模板表后返回
            bool hasAnyDetailCab = categories != null && categories.Any(c => c.Cabinets != null && c.Cabinets.Any(cab => !cab.IsNoDetail));
            if (!includeDetail || !hasAnyDetailCab || categories == null)
            {
                try { reportWb.Sheets["屏柜分项表"].Delete(); } catch { }
                return cabDetailMap;
            }

            dynamic? templateDetSheet = null;
            try { templateDetSheet = reportWb.Sheets["屏柜分项表"]; } catch { }
            if (templateDetSheet == null) return cabDetailMap;

            dynamic app = reportWb.Application;
            int runningGlobalCabIndex = 1;

            // 在调度入口仅读取 1 次母版第 11~14 行数组并解析列号，供所有分项表复用
            object[,] tpl4Rows = (object[,])templateDetSheet.Range["A11:Z14"].Value2;
            int maxCompCol = Math.Max(9, tpl4Rows.GetLength(1));

            // 预替换表头工程与供需信息到模板工作表 Row 1~10，使后续所有克隆出的 Sheet 天然自带正确表头
            ReplaceDetailSheetHeader(templateDetSheet, proj);

            // 核心判定：是否启用按“分类工作表”分别输出独立 Sheet
            bool splitBySheet = settings.SplitDetailBySheet && categories!.Count > 0;

            if (splitBySheet)
            {
                var validCats = categories.Where(c => c.Cabinets != null && c.Cabinets.Count > 0).ToList();
                if (validCats.Count == 0)
                {
                    validCats = categories;
                }

                // 遍历每个分类，独立克隆一份分项明细 Sheet
                int totalValidCats = validCats.Count;
                for (int i = 0; i < totalValidCats; i++)
                {
                    var cat = validCats[i];
                    // 推送 55%~82% 区间的分项表生成进度
                    int detPercent = 55 + (int)Math.Round(((i + 1) * 27.0) / Math.Max(1, totalValidCats));
                    onProgress?.Invoke(detPercent, $"正在生成分项表 [{cat.CategoryName}] ({i + 1}/{totalValidCats})...");

                    // 若该分类下全部为无明细箱柜，跳过生成分项 Sheet 并推进全局序号以保持与汇总表对齐
                    if (cat.Cabinets == null || !cat.Cabinets.Any(cab => !cab.IsNoDetail))
                    {
                        runningGlobalCabIndex += (cat.Cabinets?.Count ?? 0);
                        continue;
                    }

                    // 从已填充好表头的模板克隆工作表至末尾
                    templateDetSheet.Copy(After: reportWb.Sheets[reportWb.Sheets.Count]);
                    dynamic catSheet = reportWb.Sheets[reportWb.Sheets.Count];

                    // 规范化 Sheet 名称，剔除 Excel 不支持的特殊字符 \ / ? * : [ ]
                    string safeCatName = cat.CategoryName ?? "分项表";
                    foreach (char invalidChar in new char[] { '\\', '/', '?', '*', ':', '[', ']' })
                    {
                        safeCatName = safeCatName.Replace(invalidChar, '_');
                    }
                    if (safeCatName.Length > 25) safeCatName = safeCatName.Substring(0, 25); // --硬编码: Sheet 名称最大截取长度--
                    string finalSheetName = safeCatName;
                    int dupIndex = 1;
                    while (SheetExists(reportWb, finalSheetName))
                    {
                        finalSheetName = $"{safeCatName}_{dupIndex++}";
                    }
                    catSheet.Name = finalSheetName;

                    // 填充该独立分类工作表并收集单价与标题行坐标
                    PopulateSingleDetailSheet(
                        templateDetSheet,
                        catSheet,
                        finalSheetName,
                        tpl4Rows,
                        maxCompCol,
                        new List<TenderReportCategoryGroup> { cat },
                        settings,
                        cabSumRowMap,
                        ref runningGlobalCabIndex,
                        cabDetailMap);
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
                // 单表模式：从模板克隆出输出工作表后引用母版一次落盘，最后删除母版并还原表名
                onProgress?.Invoke(68, "正在整表生成《屏柜分项表》...");
                templateDetSheet.Copy(After: reportWb.Sheets[reportWb.Sheets.Count]);
                dynamic outDetSheet = reportWb.Sheets[reportWb.Sheets.Count];

                PopulateSingleDetailSheet(
                    templateDetSheet,
                    outDetSheet,
                    "屏柜分项表",
                    tpl4Rows,
                    maxCompCol,
                    categories!,
                    settings,
                    cabSumRowMap,
                    ref runningGlobalCabIndex,
                    cabDetailMap);

                // 删除原始模板工作表并将输出表重命名为正式名称“屏柜分项表”
                try
                {
                    app.DisplayAlerts = false;
                    templateDetSheet.Delete();
                    app.DisplayAlerts = true;
                    outDetSheet.Name = "屏柜分项表";
                }
                catch { }
            }

            return cabDetailMap;
        }

        /// <summary>
        /// 替换分项表模板顶部工程与供需信息占位符 (Row 1 至 Row 10)
        /// </summary>
        private static void ReplaceDetailSheetHeader(dynamic detSheet, TenderReportProjectInfo proj)
        {
            try
            {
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
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[TenderReport] 替换分项表表头占位符异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 填充单张分项明细工作表的核心引擎 (整表矩阵化 1 次落盘，批量套用母版格式，零剪贴板操作)
        /// </summary>
        private static void PopulateSingleDetailSheet(
            dynamic templateDetSheet,
            dynamic detSheet,
            string targetSheetName,
            object[,] tpl4Rows,
            int maxCompCol,
            List<TenderReportCategoryGroup> categories,
            TenderReportSettings settings,
            Dictionary<int, int> cabSumRowMap,
            ref int globalCabIndex,
            Dictionary<int, (string SheetName, int HeaderRow, string PriceCellRef)> cabDetailMap)
        {
            try
            {
                // 关闭目标表实时分页符重算，避免大批量复制格式卡顿
                try { detSheet.DisplayPageBreaks = false; } catch { }

                // 1. 依据母版第 3 行 (原 Row 13) 占位符自适应解析元件各列列号 (1-based)
                int colCompSeq = 1;     // [元件序号] / [序号]
                int colCompName = 2;    // [元件名称]
                int colCompModel = 3;   // [元件型号]
                int colCompUnit = 4;    // [元件单位] / [单位]
                int colCompQty = 5;     // [元件数量] / [数量]
                int colCompPrice = 6;   // [元件单价] / [单价]
                int colCompTotal = 7;   // [元件总价] / [总价]
                int colCompMfr = 8;     // [生产厂家] / [厂家]
                int colCompRemark = 9;  // [元件备注] / [备注]

                for (int c = 1; c <= maxCompCol; c++)
                {
                    string tag = Convert.ToString(tpl4Rows[3, c]) ?? "";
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

                string compQtyColLetter = GetExcelColumnLetter(colCompQty);
                string compPriceColLetter = GetExcelColumnLetter(colCompPrice);
                string compTotalColLetter = GetExcelColumnLetter(colCompTotal);

                // 2. 第一遍快速内存扫描：计算整张分项表总物理行数 (跳过无明细箱柜)
                int startRow = 11; // --硬编码: 分项表数据起始行--
                int totalRows = 0;
                foreach (var cat in categories)
                {
                    if (cat.Cabinets == null) continue;
                    foreach (var cab in cat.Cabinets)
                    {
                        if (cab.IsNoDetail) continue;
                        // 每台有明细箱柜占用：1 信息栏 + 1 表头 + 明细行数 + 1 总计栏 + 1 间隔空行
                        int detCnt = (cab.Components?.Count ?? 0) + (cab.FeeItems?.Count ?? 0);
                        totalRows += 4 + detCnt;
                    }
                }
                if (totalRows <= 0)
                {
                    // 若本表无有明细箱柜，直接清空模板数据区返回
                    detSheet.Range["A11:Z100"].Clear();
                    return;
                }

                // 去掉最后一台箱柜末尾预留的间隔空行，保持尾行紧致
                totalRows -= 1;
                int lastUsedRow = startRow + totalRows - 1;

                // 3. 在内存中一次性构造整张分项表二维矩阵，并登记各类样式行号清单
                object?[,] sheetMatrix = new object?[totalRows, maxCompCol];
                var cabInfoRows = new List<int>();
                var compHeaderRows = new List<int>();
                var cabTotalRows = new List<int>();
                var blankGapRows = new List<int>();
                var pageBreakRows = new List<int>();
                // 仅当箱柜信息行第 1 列显示文本超长无法安全拼入 HYPERLINK 公式时才收集后置补绑
                var fallbackHyperlinks = new List<(int Row, int SumRow, string DisplayText)>();

                int currentRow = startRow;
                bool hasWrittenDetailCab = false;

                for (int cIdx = 0; cIdx < categories.Count; cIdx++)
                {
                    var cat = categories[cIdx];
                    if (cat.Cabinets == null) continue;

                    for (int cabIdx = 0; cabIdx < cat.Cabinets.Count; cabIdx++)
                    {
                        var cab = cat.Cabinets[cabIdx];
                        // 无明细箱柜不生成分项明细块，仅递增全局序号保持与汇总表 1:1 对齐
                        if (cab.IsNoDetail)
                        {
                            globalCabIndex++;
                            continue;
                        }

                        // 若上一台已写入箱柜且开启分页打印，登记在当前箱柜首行插入水平分页符
                        if (hasWrittenDetailCab && settings.PrintSetting == "Paginated")
                        {
                            pageBreakRows.Add(currentRow);
                        }

                        int thisCabStartRow = currentRow;

                        // ① 箱柜信息栏 (母版索引 1)
                        cabInfoRows.Add(currentRow);
                        string cleanCabNo = System.Text.RegularExpressions.Regex.Replace(cab.CabinetNo ?? "", @"^柜号[:：]\s*", "");
                        string cleanCabModel = System.Text.RegularExpressions.Regex.Replace(cab.CabinetModel ?? "", @"^型号[:：]\s*", "");
                        string cleanCabName = System.Text.RegularExpressions.Regex.Replace(cab.CabinetName ?? "", @"^名称[:：]\s*", "");
                        string cleanCabRemark = System.Text.RegularExpressions.Regex.Replace(cab.Remark ?? "", @"^备注[:：]\s*", "");

                        int infoOffset = currentRow - startRow;
                        CopyMatrixTemplateRow(tpl4Rows, 1, sheetMatrix, infoOffset, maxCompCol, new Dictionary<string, string>
                        {
                            { "[箱柜序号]", globalCabIndex.ToString() },
                            { "[柜号]", cleanCabNo },
                            { "[箱柜型号]", cleanCabModel },
                            { "[箱柜名称]", cleanCabName },
                            { "[箱柜备注]", cleanCabRemark }
                        });

                        // 若开启一键定位，优先通过 =HYPERLINK 公式一步写入第 1 列反向跳转汇总表
                        if (settings.EnableOneKeyLocate && cabSumRowMap.TryGetValue(globalCabIndex, out int sumRow))
                        {
                            string dispText = Convert.ToString(sheetMatrix[infoOffset, 0]) ?? "";
                            if (dispText.StartsWith("'")) dispText = dispText.Substring(1);
                            if (!string.IsNullOrEmpty(dispText))
                            {
                                if (dispText.Length <= 150) // --硬编码: 防止超长文本超出 Excel 公式字面量 255 字符上限--
                                {
                                    string safeDisp = dispText.Replace("\"", "\"\"");
                                    sheetMatrix[infoOffset, 0] = $"=HYPERLINK(\"#'屏柜汇总表'!A{sumRow}\", \"{safeDisp}\")";
                                }
                                else
                                {
                                    fallbackHyperlinks.Add((currentRow, sumRow, dispText));
                                }
                            }
                        }
                        currentRow++;

                        // ② 元件表头栏 (母版索引 2)
                        compHeaderRows.Add(currentRow);
                        CopyMatrixTemplateRow(tpl4Rows, 2, sheetMatrix, currentRow - startRow, maxCompCol);
                        currentRow++;

                        // ③ 写入元器件与计费区域明细行
                        int compCount = cab.Components?.Count ?? 0;
                        int feeCount = cab.FeeItems?.Count ?? 0;
                        int totalDetailCount = compCount + feeCount;
                        int detailStartRow = currentRow;
                        int singleTotalRow = 0;
                        int subtotalRow = 0;

                        if (totalDetailCount > 0)
                        {
                            // 3.1 写入元器件明细行
                            for (int ci = 0; ci < compCount; ci++)
                            {
                                var item = cab.Components![ci];
                                int realRow = currentRow + ci;
                                int mOffset = realRow - startRow;

                                decimal compPrice = settings.RoundDetailUnitPriceTotal ? Math.Round(item.UnitPrice, 0) : item.UnitPrice;

                                if (colCompSeq > 0) sheetMatrix[mOffset, colCompSeq - 1] = item.Index;
                                if (colCompName > 0) sheetMatrix[mOffset, colCompName - 1] = EscapeFormulaCellText(item.Name);
                                if (colCompModel > 0) sheetMatrix[mOffset, colCompModel - 1] = EscapeFormulaCellText(item.Model);
                                if (colCompUnit > 0) sheetMatrix[mOffset, colCompUnit - 1] = EscapeFormulaCellText(item.Unit);
                                if (colCompQty > 0) sheetMatrix[mOffset, colCompQty - 1] = item.Quantity;
                                if (colCompPrice > 0) sheetMatrix[mOffset, colCompPrice - 1] = compPrice;

                                if (colCompTotal > 0)
                                {
                                    if (settings.TotalWithFormula)
                                    {
                                        int compDecimals = settings.RoundDetailUnitPriceTotal ? 0 : 2;
                                        sheetMatrix[mOffset, colCompTotal - 1] = $"=ROUND({compQtyColLetter}{realRow}*{compPriceColLetter}{realRow}, {compDecimals})";
                                    }
                                    else
                                    {
                                        decimal compTotalVal = item.Quantity * compPrice;
                                        sheetMatrix[mOffset, colCompTotal - 1] = settings.RoundDetailUnitPriceTotal ? Math.Round(compTotalVal, 0) : Math.Round(compTotalVal, 2);
                                    }
                                }
                                if (colCompMfr > 0) sheetMatrix[mOffset, colCompMfr - 1] = EscapeFormulaCellText(item.Manufacturer);
                                if (colCompRemark > 0) sheetMatrix[mOffset, colCompRemark - 1] = EscapeFormulaCellText(item.Remark);
                            }

                            // 提前建立计费区域原物理行号到目标新物理行号的映射字典
                            var origRowToNewRowMap = new Dictionary<int, int>();
                            for (int fi = 0; fi < feeCount; fi++)
                            {
                                var fItem = cab.FeeItems![fi];
                                int fRealRow = currentRow + compCount + fi;
                                if (fItem.OriginalRow > 0)
                                {
                                    origRowToNewRowMap[fItem.OriginalRow] = fRealRow;
                                }
                                if (fItem.Name.Contains("小计") && subtotalRow == 0)
                                {
                                    subtotalRow = fRealRow;
                                }
                                else if (fItem.Name.Contains("单台合计") || fItem.Name.Contains("单台总计"))
                                {
                                    singleTotalRow = fRealRow;
                                }
                            }
                            if (cab.OriginalSubsumRow > 0 && subtotalRow > 0 && !origRowToNewRowMap.ContainsKey(cab.OriginalSubsumRow))
                            {
                                origRowToNewRowMap[cab.OriginalSubsumRow] = subtotalRow;
                            }

                            // 3.2 写入计费区域费用项
                            for (int fi = 0; fi < feeCount; fi++)
                            {
                                var fee = cab.FeeItems![fi];
                                int realRow = currentRow + compCount + fi;
                                int mOffset = realRow - startRow;

                                bool isSubtotal = fee.Name.Contains("小计");
                                bool isSingleTotal = fee.Name.Contains("单台合计") || fee.Name.Contains("单台总计");

                                if (isSingleTotal) singleTotalRow = realRow;
                                else if (isSubtotal && subtotalRow == 0) subtotalRow = realRow;

                                int compDecimals = settings.RoundDetailUnitPriceTotal ? 0 : 2;
                                decimal feeTotalVal = settings.RoundDetailUnitPriceTotal ? Math.Round(fee.TotalPrice, 0) : Math.Round(fee.TotalPrice, 2);

                                if (colCompSeq > 0) sheetMatrix[mOffset, colCompSeq - 1] = compCount + fi + 1;
                                if (colCompName > 0) sheetMatrix[mOffset, colCompName - 1] = EscapeFormulaCellText(fee.Name);
                                if (colCompModel > 0) sheetMatrix[mOffset, colCompModel - 1] = EscapeFormulaCellText(fee.Model);
                                if (colCompUnit > 0) sheetMatrix[mOffset, colCompUnit - 1] = EscapeFormulaCellText(fee.Unit);
                                if (colCompQty > 0) sheetMatrix[mOffset, colCompQty - 1] = fee.Quantity > 0 ? (object)fee.Quantity : "";
                                if (colCompPrice > 0) sheetMatrix[mOffset, colCompPrice - 1] = fee.UnitPrice > 0 ? (object)fee.UnitPrice : "";

                                if (colCompTotal > 0)
                                {
                                    if (settings.TotalWithFormula)
                                    {
                                        if (isSubtotal)
                                        {
                                            int subtotalEndRow = realRow - 1;
                                            if (subtotalEndRow >= detailStartRow)
                                            {
                                                sheetMatrix[mOffset, colCompTotal - 1] = settings.RoundDetailUnitPriceTotal
                                                    ? $"=ROUND(SUM({compTotalColLetter}{detailStartRow}:{compTotalColLetter}{subtotalEndRow}), 0)"
                                                    : $"=SUM({compTotalColLetter}{detailStartRow}:{compTotalColLetter}{subtotalEndRow})";
                                            }
                                            else
                                            {
                                                sheetMatrix[mOffset, colCompTotal - 1] = feeTotalVal;
                                            }
                                        }
                                        else if (isSingleTotal)
                                        {
                                            int sumStartRow = subtotalRow > 0 ? subtotalRow : detailStartRow;
                                            int sumEndRow = realRow - 1;
                                            if (sumEndRow >= sumStartRow)
                                            {
                                                sheetMatrix[mOffset, colCompTotal - 1] = settings.RoundDetailUnitPriceTotal
                                                    ? $"=ROUND(SUM({compTotalColLetter}{sumStartRow}:{compTotalColLetter}{sumEndRow}), 0)"
                                                    : $"=SUM({compTotalColLetter}{sumStartRow}:{compTotalColLetter}{sumEndRow})";
                                            }
                                            else
                                            {
                                                sheetMatrix[mOffset, colCompTotal - 1] = feeTotalVal;
                                            }
                                        }
                                        else
                                        {
                                            // 优先平移原表同列公式
                                            string translatedFormula = string.Empty;
                                            bool hasSameColFormula = !string.IsNullOrWhiteSpace(fee.OriginalFormula) &&
                                                TryTranslateSameColumnFormula(fee.OriginalFormula, "H", compTotalColLetter, origRowToNewRowMap, out translatedFormula);

                                            if (hasSameColFormula)
                                            {
                                                sheetMatrix[mOffset, colCompTotal - 1] = translatedFormula;
                                            }
                                            else if (!settings.FeeItemWithoutFormula && fee.Quantity > 0 && fee.UnitPrice > 0)
                                            {
                                                sheetMatrix[mOffset, colCompTotal - 1] = $"=ROUND({compQtyColLetter}{realRow}*{compPriceColLetter}{realRow}, {compDecimals})";
                                            }
                                            else
                                            {
                                                sheetMatrix[mOffset, colCompTotal - 1] = feeTotalVal;
                                            }
                                        }
                                    }
                                    else
                                    {
                                        sheetMatrix[mOffset, colCompTotal - 1] = feeTotalVal;
                                    }
                                }
                                if (colCompMfr > 0) sheetMatrix[mOffset, colCompMfr - 1] = EscapeFormulaCellText(fee.Manufacturer);
                                if (colCompRemark > 0) sheetMatrix[mOffset, colCompRemark - 1] = EscapeFormulaCellText(fee.Remark);
                            }

                            currentRow += totalDetailCount;
                        }

                        int detailEndRow = currentRow - 1;

                        // ④ 箱柜总计栏 (母版索引 4)
                        cabTotalRows.Add(currentRow);
                        int totalOffset = currentRow - startRow;
                        CopyMatrixTemplateRow(tpl4Rows, 4, sheetMatrix, totalOffset, maxCompCol);

                        // 识别总计行数量列与总价列并替换数值/联动公式
                        string cabQtyColLetter = compQtyColLetter;
                        for (int tc = 1; tc <= maxCompCol; tc++)
                        {
                            string tVal = Convert.ToString(tpl4Rows[4, tc]) ?? "";
                            if (tVal.Contains("[箱柜数量]") || tVal.Contains("[数量]"))
                            {
                                cabQtyColLetter = GetExcelColumnLetter(tc);
                                sheetMatrix[totalOffset, tc - 1] = cab.Quantity;
                            }
                        }

                        int cabTotalDecimals = settings.RoundCabinetTotal ? 0 : 2;
                        for (int tc = 1; tc <= maxCompCol; tc++)
                        {
                            string tVal = Convert.ToString(tpl4Rows[4, tc]) ?? "";
                            if (tVal.Contains("[箱柜总价]") || tVal.Contains("[总价]"))
                            {
                                if (settings.TotalWithFormula)
                                {
                                    if (singleTotalRow > 0)
                                    {
                                        sheetMatrix[totalOffset, tc - 1] = $"=ROUND({compTotalColLetter}{singleTotalRow}*{cabQtyColLetter}{currentRow}, {cabTotalDecimals})";
                                    }
                                    else if (subtotalRow > 0 && feeCount > 1)
                                    {
                                        sheetMatrix[totalOffset, tc - 1] = $"=ROUND(SUM({compTotalColLetter}{subtotalRow}:{compTotalColLetter}{detailEndRow})*{cabQtyColLetter}{currentRow}, {cabTotalDecimals})";
                                    }
                                    else if (totalDetailCount > 0)
                                    {
                                        sheetMatrix[totalOffset, tc - 1] = $"=ROUND(SUM({compTotalColLetter}{detailStartRow}:{compTotalColLetter}{detailEndRow})*{cabQtyColLetter}{currentRow}, {cabTotalDecimals})";
                                    }
                                    else
                                    {
                                        sheetMatrix[totalOffset, tc - 1] = settings.RoundCabinetTotal ? Math.Round(cab.TotalPrice, 0) : Math.Round(cab.TotalPrice, 2);
                                    }
                                }
                                else
                                {
                                    sheetMatrix[totalOffset, tc - 1] = settings.RoundCabinetTotal ? Math.Round(cab.TotalPrice, 0) : Math.Round(cab.TotalPrice, 2);
                                }
                            }
                        }

                        // 记录当前箱柜的分项表目标坐标 (供汇总表单价联动与一键定位一步使用)
                        if (globalCabIndex > 0)
                        {
                            int targetPriceRow = singleTotalRow > 0 ? singleTotalRow : (subtotalRow > 0 ? subtotalRow : detailEndRow);
                            cabDetailMap[globalCabIndex] = (targetSheetName, thisCabStartRow, $"{compTotalColLetter}{targetPriceRow}");
                        }

                        currentRow++;
                        hasWrittenDetailCab = true;

                        // 非尾行时登记箱柜间空白间隔行
                        if (currentRow <= lastUsedRow)
                        {
                            blankGapRows.Add(currentRow);
                            currentRow++;
                        }

                        globalCabIndex++;
                    }
                }

                // 4. 批量铺设模板样式：清空旧区 -> 元件母版铺满底板 -> 清理空行 -> 批量覆盖柜头/表头/总计栏
                detSheet.Range[$"A11:Z{Math.Max(10000, lastUsedRow + 20)}"].Clear();
                templateDetSheet.Rows[13].Copy(detSheet.Rows[$"{startRow}:{lastUsedRow}"]);
                BatchClearRows(detSheet, blankGapRows);
                // 将箱柜信息行母版第 1 列设为常规格式，避免模板文本格式 "@" 导致反向跳转 =HYPERLINK 公式被当纯文本显示
                templateDetSheet.Cells[11, 1].NumberFormat = "General";
                BatchCopyTemplateRow(templateDetSheet.Rows[11], detSheet, cabInfoRows);
                BatchCopyTemplateRow(templateDetSheet.Rows[12], detSheet, compHeaderRows);
                BatchCopyTemplateRow(templateDetSheet.Rows[14], detSheet, cabTotalRows);

                // 5. 整表 1 次写入全部内容与公式 (规则 12)
                dynamic fullDetailRange = detSheet.Range[detSheet.Cells[startRow, 1], detSheet.Cells[lastUsedRow, maxCompCol]];
                fullDetailRange.Formula = sheetMatrix;

                // 补绑超长文本箱柜的反向跳转超链接
                foreach (var hl in fallbackHyperlinks)
                {
                    try
                    {
                        detSheet.Hyperlinks.Add(
                            Anchor: detSheet.Cells[hl.Row, 1],
                            Address: "",
                            SubAddress: $"'屏柜汇总表'!A{hl.SumRow}",
                            ScreenTip: "点击返回汇总表该柜所在行",
                            TextToDisplay: hl.DisplayText);
                    }
                    catch { }
                }

                // 文字自动换行支持
                if (settings.TextAutoWrap)
                {
                    try { fullDetailRange.WrapText = true; } catch { }
                }

                // 数据与格式全部完成后再批量追加水平分页符
                foreach (int pbRow in pageBreakRows)
                {
                    try { detSheet.HPageBreaks.Add(detSheet.Cells[pbRow, 1]); } catch { }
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
