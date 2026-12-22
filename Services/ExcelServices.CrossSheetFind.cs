using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using ExcelAddInDemo.Forms;
using ExcelAddInDemo.Models;
using ExcelAddInDemo.Services;
using ExcelDna.Integration;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 核心业务服务分部类：跨表查找、结果展示与穿透跳转
    /// 遵循规则 3: 所有 Excel 操作收拢于 ExcelServices
    /// 遵循规则 7: COM 读写统一使用二维数组一次性读写到内存
    /// </summary>
    public static partial class ExcelServices
    {
        // 跨表查找非模态窗口单例句柄
        private static CrossSheetFindForm? _crossSheetFindForm;

        // 偏好配置文件名称 --硬编码: 跨表查找用户偏好文件名--
        private const string CrossSheetPrefsFileName = "cross_sheet_find_prefs.json";

        // 导出工作表固定名称 --硬编码: 跨表查找结果导出表名--
        private const string CrossSheetExportSheetName = "跨表查找结果";

        // 内部模板表排除名称 --硬编码: 始终排除的极深隐藏模板表--
        private const string CrossSheetExcludedTemplateName = "_CabinetTemplate_";

        // 默认自动缓存的最大列数 (A~AZ 共 52 列) --硬编码: 默认缓存列上限--
        private const int CrossSheetDefaultMaxCacheCol = 52;

        // 单次查找允许返回的最大命中行数 --硬编码: 跨表查找最大命中行上限--
        private const int CrossSheetMaxHitRows = 20000;

        // 支持的本地 Excel 扩展名集合 --硬编码: 支持的 Excel 文件后缀--
        private static readonly HashSet<string> SupportedExcelExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            ".xlsx", ".xlsm", ".xls"
        };

        // 通用 JSON 序列化配置
        private static readonly JsonSerializerOptions CrossSheetJsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = true
        };

        /// <summary>
        /// 内存工作表快照 (在 Excel 主线程读取 COM 后脱离 COM 上下文供后台并发匹配)
        /// </summary>
        public class CrossSheetMemorySheet
        {
            // 所属工作簿键
            public string WorkbookKey { get; set; } = string.Empty;

            // 所属工作簿名
            public string WorkbookName { get; set; } = string.Empty;

            // 所属工作簿路径
            public string FullPath { get; set; } = string.Empty;

            // 是否已打开
            public bool IsOpened { get; set; }

            // 工作表名
            public string SheetName { get; set; } = string.Empty;

            // UsedRange 起始行 (1-based)
            public int StartRow { get; set; } = 1;

            // UsedRange 起始列 (1-based)
            public int StartCol { get; set; } = 1;

            // 值二维数组 (0-based)
            public object?[,]? Values { get; set; }

            // 公式二维数组 (0-based，仅查公式时加载)
            public object?[,]? Formulas { get; set; }

            // 读取失败时的告警信息
            public string? Warning { get; set; }
        }

        /// <summary>
        /// 查找区域矩形边界定义 (1-based)
        /// </summary>
        private struct CrossSheetCellRect
        {
            // 起始行
            public int RowStart;

            // 结束行
            public int RowEnd;

            // 起始列
            public int ColStart;

            // 结束列
            public int ColEnd;
        }

        /// <summary>
        /// 唤起或前置显示“跨表查找”工作台非模态窗口
        /// </summary>
        public static void ShowCrossSheetFindDialog()
        {
            try
            {
                // 使用统一非模态单例调度器打开窗口
                ShowModelessForm(ref _crossSheetFindForm, () => new CrossSheetFindForm());
                // 若窗体处于迷你悬浮条模式，再次从入口唤起时自动还原
                _crossSheetFindForm?.RestoreFromMiniMode();
            }
            catch (Exception ex)
            {
                // 异常直接弹窗提醒
                System.Windows.Forms.MessageBox.Show($"打开跨表查找窗口失败: {ex.Message}", "错误提示", System.Windows.Forms.MessageBoxButtons.OK, System.Windows.Forms.MessageBoxIcon.Error);
                LogHelper.WriteLog($"[跨表查找] ShowCrossSheetFindDialog 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 读取跨表查找用户偏好配置
        /// </summary>
        public static CrossSheetUserPrefs LoadCrossSheetFindPrefs()
        {
            try
            {
                // 定位共享/本地配置路径
                string path = Path.Combine(Tool.GetAppDataDirectory(), CrossSheetPrefsFileName);
                if (File.Exists(path))
                {
                    // 读取并反序列化偏好 JSON
                    string json = File.ReadAllText(path, Encoding.UTF8);
                    var prefs = JsonSerializer.Deserialize<CrossSheetUserPrefs>(json, CrossSheetJsonOptions);
                    if (prefs != null)
                    {
                        // 校验表头行兜底
                        if (prefs.HeaderRow <= 0) prefs.HeaderRow = 1;
                        return prefs;
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录读取日志但不阻断界面启动
                LogHelper.WriteLog($"[跨表查找] 读取用户偏好失败: {ex.Message}");
            }

            // 返回默认偏好实例
            return new CrossSheetUserPrefs();
        }

        /// <summary>
        /// 持久化保存跨表查找用户偏好配置
        /// </summary>
        public static void SaveCrossSheetFindPrefs(CrossSheetUserPrefs? prefs)
        {
            if (prefs == null) return;
            try
            {
                // 确保目录存在
                string dir = Tool.GetAppDataDirectory();
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                // 写入偏好 JSON 文件
                string path = Path.Combine(dir, CrossSheetPrefsFileName);
                string json = JsonSerializer.Serialize(prefs, CrossSheetJsonOptions);
                File.WriteAllText(path, json, Encoding.UTF8);
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[跨表查找] 保存用户偏好失败: {ex.Message}");
            }
        }

        /// <summary>
        /// 获取当前 Excel 中所有已打开工作簿及工作表结构 (必须在 Excel 主线程执行)
        /// </summary>
        public static List<CrossSheetWorkbookDto> GetOpenedWorkbooksForFind(bool includeHiddenSheets)
        {
            var result = new List<CrossSheetWorkbookDto>();
            try
            {
                // 获取 Excel 顶层 Application 实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return result;

                // 记录当前活动工作簿与活动工作表用于默认高亮
                dynamic? activeWb = null;
                dynamic? activeSheet = null;
                try { activeWb = app.ActiveWorkbook; } catch { }
                try { activeSheet = app.ActiveSheet; } catch { }

                string activeWbName = string.Empty;
                string activeWbFull = string.Empty;
                string activeSheetName = string.Empty;
                if (activeWb != null)
                {
                    // 提取活动工作簿名称与路径
                    try { activeWbName = Convert.ToString(activeWb.Name) ?? string.Empty; } catch { }
                    try { activeWbFull = Convert.ToString(activeWb.FullName) ?? string.Empty; } catch { }
                }
                if (activeSheet != null)
                {
                    // 提取活动工作表名称
                    try { activeSheetName = Convert.ToString(activeSheet.Name) ?? string.Empty; } catch { }
                }

                // 遍历所有已打开的工作簿
                foreach (dynamic wb in app.Workbooks)
                {
                    try
                    {
                        // 跳过插件隐藏工作簿 (.xlam / IsAddin)
                        bool isAddin = false;
                        try { isAddin = Convert.ToBoolean(wb.IsAddin); } catch { }
                        if (isAddin) continue;

                        // 读取工作簿名称、完整路径与未保存标记
                        string wbName = Convert.ToString(wb.Name) ?? string.Empty;
                        string wbPath = string.Empty;
                        try { wbPath = Convert.ToString(wb.FullName) ?? string.Empty; } catch { }
                        // 判断是否为尚未保存的新建工作簿 (FullName 不含路径分隔符且无物理文件)
                        bool hasDiskPath = !string.IsNullOrWhiteSpace(wbPath) && (wbPath.Contains("\\") || wbPath.Contains("/"));
                        string normalizedPath = hasDiskPath ? Path.GetFullPath(wbPath) : string.Empty;
                        // 构造工作簿唯一标识键 --硬编码: 未保存工作簿键前缀 open::--
                        string wbKey = hasDiskPath ? normalizedPath : $"open::{wbName}";

                        // 判断是否为当前活动工作簿
                        bool isWbActive = (!string.IsNullOrEmpty(activeWbFull) && string.Equals(wbPath, activeWbFull, StringComparison.OrdinalIgnoreCase)) ||
                                          (string.IsNullOrEmpty(activeWbFull) && string.Equals(wbName, activeWbName, StringComparison.OrdinalIgnoreCase));

                        var wbDto = new CrossSheetWorkbookDto
                        {
                            WorkbookKey = wbKey,
                            Name = wbName,
                            FullPath = normalizedPath,
                            SourceType = "opened",
                            IsOpened = true,
                            IsActive = isWbActive
                        };

                        // 遍历工作簿中的工作表集合
                        foreach (dynamic ws in wb.Worksheets)
                        {
                            try
                            {
                                string sName = Convert.ToString(ws.Name) ?? string.Empty;
                                // 始终排除内部隐藏模板表
                                if (string.Equals(sName, CrossSheetExcludedTemplateName, StringComparison.OrdinalIgnoreCase)) continue;

                                // 读取工作表可见状态 (-1=可见, 0=普通隐藏, 2=极深隐藏)
                                int visible = -1;
                                try { visible = Convert.ToInt32(ws.Visible); } catch { }
                                // 始终跳过极深隐藏工作表 (xlSheetVeryHidden = 2)
                                if (visible == 2) continue;
                                // 默认不展示普通隐藏工作表，除非开启开关
                                bool isHidden = (visible == 0);
                                if (isHidden && !includeHiddenSheets) continue;

                                wbDto.Sheets.Add(new CrossSheetSheetDto
                                {
                                    SheetName = sName,
                                    IsHidden = isHidden,
                                    IsActive = isWbActive && string.Equals(sName, activeSheetName, StringComparison.OrdinalIgnoreCase)
                                });
                            }
                            catch { }
                        }

                        result.Add(wbDto);
                    }
                    catch { }
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[跨表查找] 获取已打开工作簿列表异常: {ex.Message}");
            }

            // 将当前活动工作簿排在首位
            return result.OrderByDescending(w => w.IsActive).ThenBy(w => w.Name, StringComparer.OrdinalIgnoreCase).ToList();
        }

        /// <summary>
        /// 探测指定本地 Excel 文件集合的工作表结构 (支持 .xlsx/.xlsm 纯流式读取，.xls 通过主线程静默只读打开)
        /// </summary>
        public static List<CrossSheetWorkbookDto> InspectLocalExcelFilesForFind(
            IEnumerable<string> filePaths,
            bool includeHiddenSheets,
            string sourceType,
            IReadOnlyCollection<string>? openedPaths = null)
        {
            var results = new List<CrossSheetWorkbookDto>();
            // 构造已打开路径哈希集便于快速去重
            var openedSet = openedPaths != null
                ? new HashSet<string>(openedPaths.Where(p => !string.IsNullOrWhiteSpace(p)), StringComparer.OrdinalIgnoreCase)
                : new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            var xlsQueue = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (string rawPath in filePaths)
            {
                if (string.IsNullOrWhiteSpace(rawPath)) continue;
                string fullPath;
                try { fullPath = Path.GetFullPath(rawPath); }
                catch { continue; }

                // 去重并过滤临时锁文件 (~$) 与不支持的扩展名
                if (!seen.Add(fullPath)) continue;
                string fileName = Path.GetFileName(fullPath);
                if (fileName.StartsWith("~$", StringComparison.OrdinalIgnoreCase)) continue;
                string ext = Path.GetExtension(fullPath);
                if (!SupportedExcelExtensions.Contains(ext)) continue;

                // 若已在 Excel 中打开则跳过外部重复挂载
                if (openedSet.Contains(fullPath)) continue;

                // 若物理文件不存在直接记录错误
                if (!File.Exists(fullPath))
                {
                    results.Add(new CrossSheetWorkbookDto
                    {
                        WorkbookKey = fullPath,
                        Name = fileName,
                        FullPath = fullPath,
                        SourceType = sourceType,
                        IsOpened = false,
                        LoadError = "文件不存在或已被移动。"
                    });
                    continue;
                }

                // .xlsx / .xlsm 走纯托管 OpenXML 流式快速读取
                if (string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(ext, ".xlsm", StringComparison.OrdinalIgnoreCase))
                {
                    results.Add(ReadXlsxMetadata(fullPath, includeHiddenSheets, sourceType));
                }
                else
                {
                    // .xls 放入 COM 静默读取队列
                    xlsQueue.Add(fullPath);
                }
            }

            // 若存在旧版 .xls 文件，必须在 Excel 主线程静默只读读取表结构
            if (xlsQueue.Count > 0)
            {
                var xlsDtos = ReadLegacyXlsMetadataOnExcelThread(xlsQueue, includeHiddenSheets, sourceType);
                results.AddRange(xlsDtos);
            }

            return results;
        }

        /// <summary>
        /// 扫描本地文件夹中的所有 Excel 文件并读取其工作表结构
        /// </summary>
        public static (List<CrossSheetWorkbookDto> Workbooks, string? Error) ScanFolderExcelFilesForFind(
            string folderPath,
            bool includeSubfolders,
            bool includeHiddenSheets,
            IReadOnlyCollection<string>? openedPaths = null)
        {
            try
            {
                // 校验目录有效性
                if (string.IsNullOrWhiteSpace(folderPath) || !Directory.Exists(folderPath))
                {
                    return (new List<CrossSheetWorkbookDto>(), $"目录不存在: {folderPath}");
                }

                // 根据递归开关枚举全部 Excel 文件
                var option = includeSubfolders ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
                var files = Directory.EnumerateFiles(folderPath, "*.*", option)
                    .Where(f =>
                    {
                        string name = Path.GetFileName(f);
                        string ext = Path.GetExtension(f);
                        return !name.StartsWith("~$", StringComparison.OrdinalIgnoreCase) && SupportedExcelExtensions.Contains(ext);
                    })
                    .OrderBy(f => f, StringComparer.OrdinalIgnoreCase)
                    .ToList();

                // 批量探测文件工作表结构
                var dtos = InspectLocalExcelFilesForFind(files, includeHiddenSheets, "folder", openedPaths);
                return (dtos, null);
            }
            catch (Exception ex)
            {
                return (new List<CrossSheetWorkbookDto>(), $"扫描文件夹失败: {ex.Message}");
            }
        }

        /// <summary>
        /// 使用纯托管 ZipArchive 读取 .xlsx/.xlsm 的工作表列表
        /// </summary>
        private static CrossSheetWorkbookDto ReadXlsxMetadata(string fullPath, bool includeHiddenSheets, string sourceType)
        {
            var dto = new CrossSheetWorkbookDto
            {
                WorkbookKey = fullPath,
                Name = Path.GetFileName(fullPath),
                FullPath = fullPath,
                SourceType = sourceType,
                IsOpened = false
            };

            try
            {
                // 以只读共享模式打开，避免与外部编辑器/WPS/Excel 冲突
                using var fs = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                using var zip = new ZipArchive(fs, ZipArchiveMode.Read, leaveOpen: false);

                // 查找 workbook.xml 入口
                var wbEntry = FindZipEntryIgnoreCase(zip, "xl/workbook.xml");
                if (wbEntry == null)
                {
                    dto.LoadError = "未找到 xl/workbook.xml，文件可能不是标准 Excel 文档或已加密。";
                    return dto;
                }

                // 解析工作表元数据
                using var stream = wbEntry.Open();
                var sheets = ParseWorkbookSheetsXml(stream);
                foreach (var item in sheets)
                {
                    // 始终排除极深隐藏与内部模板表
                    if (string.Equals(item.State, "veryHidden", StringComparison.OrdinalIgnoreCase)) continue;
                    if (string.Equals(item.Name, CrossSheetExcludedTemplateName, StringComparison.OrdinalIgnoreCase)) continue;

                    // 普通隐藏表跟随用户开关
                    bool isHidden = string.Equals(item.State, "hidden", StringComparison.OrdinalIgnoreCase);
                    if (isHidden && !includeHiddenSheets) continue;

                    dto.Sheets.Add(new CrossSheetSheetDto
                    {
                        SheetName = item.Name,
                        IsHidden = isHidden
                    });
                }
            }
            catch (Exception ex)
            {
                // 按规则 9 直接记录可读错误信息
                dto.LoadError = $"读取工作表清单失败: {ex.Message}";
            }

            return dto;
        }

        /// <summary>
        /// 在 Excel 主线程静默只读打开旧版 .xls 文件以提取工作表列表 (确保执行后立刻关闭)
        /// </summary>
        private static List<CrossSheetWorkbookDto> ReadLegacyXlsMetadataOnExcelThread(
            List<string> xlsPaths,
            bool includeHiddenSheets,
            string sourceType)
        {
            var list = new List<CrossSheetWorkbookDto>();
            // 同步转交 Excel 主线程执行 COM 操作
            var doneEvent = new ManualResetEventSlim(false);
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                dynamic? app = null;
                bool prevScreen = true;
                bool prevAlerts = true;
                bool prevEvents = true;
                try
                {
                    app = ExcelDnaSafeAccessor.GetApplication();
                    if (app == null)
                    {
                        // 无法获取 Excel 实例时按错误处理
                        foreach (string p in xlsPaths)
                        {
                            list.Add(new CrossSheetWorkbookDto
                            {
                                WorkbookKey = p,
                                Name = Path.GetFileName(p),
                                FullPath = p,
                                SourceType = sourceType,
                                LoadError = "无法获取 Excel COM 实例，无法读取 .xls 文件。"
                            });
                        }
                        return;
                    }

                    // 暂存并关闭屏幕刷新/弹窗/事件，提升速度并避免触发插件事件
                    try { prevScreen = Convert.ToBoolean(app.ScreenUpdating); app.ScreenUpdating = false; } catch { }
                    try { prevAlerts = Convert.ToBoolean(app.DisplayAlerts); app.DisplayAlerts = false; } catch { }
                    try { prevEvents = Convert.ToBoolean(app.EnableEvents); app.EnableEvents = false; } catch { }

                    foreach (string fullPath in xlsPaths)
                    {
                        var dto = new CrossSheetWorkbookDto
                        {
                            WorkbookKey = fullPath,
                            Name = Path.GetFileName(fullPath),
                            FullPath = fullPath,
                            SourceType = sourceType,
                            IsOpened = false
                        };

                        dynamic? wb = null;
                        try
                        {
                            // 静默只读打开，不更新外部链接
                            wb = app.Workbooks.Open(
                                fullPath,
                                UpdateLinks: 0,
                                ReadOnly: true,
                                IgnoreReadOnlyRecommended: true,
                                AddToMru: false
                            );

                            // 提取工作表列表
                            foreach (dynamic ws in wb.Worksheets)
                            {
                                string sName = Convert.ToString(ws.Name) ?? string.Empty;
                                if (string.Equals(sName, CrossSheetExcludedTemplateName, StringComparison.OrdinalIgnoreCase)) continue;
                                int vis = -1;
                                try { vis = Convert.ToInt32(ws.Visible); } catch { }
                                if (vis == 2) continue;
                                bool isHidden = (vis == 0);
                                if (isHidden && !includeHiddenSheets) continue;

                                dto.Sheets.Add(new CrossSheetSheetDto
                                {
                                    SheetName = sName,
                                    IsHidden = isHidden
                                });
                            }
                        }
                        catch (Exception ex)
                        {
                            dto.LoadError = $"读取 .xls 文件失败: {ex.Message}";
                        }
                        finally
                        {
                            // 立即无保存关闭只读临时打开的工作簿
                            try { if (wb != null) wb.Close(false); } catch { }
                        }

                        list.Add(dto);
                    }
                }
                finally
                {
                    // 严格恢复 Excel 宿主状态
                    if (app != null)
                    {
                        try { app.EnableEvents = prevEvents; } catch { }
                        try { app.DisplayAlerts = prevAlerts; } catch { }
                        try { app.ScreenUpdating = prevScreen; } catch { }
                    }
                    doneEvent.Set();
                }
            });

            // 等待主线程采集完成
            doneEvent.Wait();
            return list;
        }

        /// <summary>
        /// 拾取当前 Excel 选区地址字符串 (如 B2:E50 或 B2:D20,F2:F20)
        /// </summary>
        public static (bool Success, string Address, string Message) PickCurrentExcelSelectionAddress()
        {
            try
            {
                // 获取 Excel 顶层对象
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return (false, string.Empty, "未检测到活动的 Excel 实例。");

                // 获取当前 Selection 对象
                dynamic? sel = app.Selection;
                if (sel == null) return (false, string.Empty, "当前未选中任何工作表区域。");

                // 读取不含 $ 绝对符号的相对地址字符串
                string addr = string.Empty;
                try { addr = Convert.ToString(sel.Address[false, false]) ?? string.Empty; } catch { }
                if (string.IsNullOrWhiteSpace(addr))
                {
                    return (false, string.Empty, "当前选中对象不是有效的单元格区域（请选中单元格后再拾取）。");
                }

                return (true, addr, "已拾取当前 Excel 选区");
            }
            catch (Exception ex)
            {
                return (false, string.Empty, $"拾取选区失败: {ex.Message}");
            }
        }

        /// <summary>
        /// 在 Excel 主线程为所有已打开工作簿及 .xls 文件批量截取内存数据快照 (规则 7)
        /// </summary>
        public static List<CrossSheetMemorySheet> CaptureComWorkbookSnapshots(
            CrossSheetFindRequest req,
            out List<string> warnings)
        {
            warnings = new List<string>();
            var snapshots = new List<CrossSheetMemorySheet>();

            // 筛选出需要通过 Excel COM 读取的目标（已打开工作簿 或 本地 .xls 文件）
            var comTargets = req.Targets
                .Where(t => t.SheetNames.Count > 0 &&
                            (t.IsOpened || string.Equals(Path.GetExtension(t.FullPath), ".xls", StringComparison.OrdinalIgnoreCase)))
                .ToList();

            if (comTargets.Count == 0) return snapshots;

            dynamic? app = ExcelDnaSafeAccessor.GetApplication();
            if (app == null)
            {
                warnings.Add("无法获取 Excel COM 实例，已跳过已打开工作簿与 .xls 文件。");
                return snapshots;
            }

            // 建立当前已打开工作簿的索引字典
            var openedByPath = new Dictionary<string, dynamic>(StringComparer.OrdinalIgnoreCase);
            var openedByName = new Dictionary<string, dynamic>(StringComparer.OrdinalIgnoreCase);
            foreach (dynamic wb in app.Workbooks)
            {
                try
                {
                    bool isAddin = false;
                    try { isAddin = Convert.ToBoolean(wb.IsAddin); } catch { }
                    if (isAddin) continue;

                    string wName = Convert.ToString(wb.Name) ?? string.Empty;
                    string wFull = string.Empty;
                    try { wFull = Convert.ToString(wb.FullName) ?? string.Empty; } catch { }
                    if (!string.IsNullOrWhiteSpace(wFull) && (wFull.Contains("\\") || wFull.Contains("/")))
                    {
                        openedByPath[Path.GetFullPath(wFull)] = wb;
                    }
                    if (!string.IsNullOrWhiteSpace(wName))
                    {
                        openedByName[wName] = wb;
                    }
                }
                catch { }
            }

            // 判断是否需要同步读取公式数组
            bool needFormula = string.Equals(req.SearchIn, "formula", StringComparison.OrdinalIgnoreCase);
            bool prevScreen = true;
            bool prevAlerts = true;
            bool prevEvents = true;

            try
            {
                // 关闭无关状态提升批量数组读取性能
                try { prevScreen = Convert.ToBoolean(app.ScreenUpdating); app.ScreenUpdating = false; } catch { }
                try { prevAlerts = Convert.ToBoolean(app.DisplayAlerts); app.DisplayAlerts = false; } catch { }
                try { prevEvents = Convert.ToBoolean(app.EnableEvents); app.EnableEvents = false; } catch { }

                foreach (var target in comTargets)
                {
                    dynamic? wb = null;
                    bool tempOpened = false;

                    try
                    {
                        // 先按路径或名称从已打开工作簿字典匹配
                        if (!string.IsNullOrWhiteSpace(target.FullPath) && openedByPath.TryGetValue(target.FullPath, out dynamic? foundByPath))
                        {
                            wb = foundByPath;
                        }
                        else if (target.IsOpened && openedByName.TryGetValue(target.Name, out dynamic? foundByName))
                        {
                            wb = foundByName;
                        }
                        else if (!string.IsNullOrWhiteSpace(target.FullPath) && File.Exists(target.FullPath))
                        {
                            // 本地未打开的 .xls 文件静默只读打开
                            wb = app.Workbooks.Open(
                                target.FullPath,
                                UpdateLinks: 0,
                                ReadOnly: true,
                                IgnoreReadOnlyRecommended: true,
                                AddToMru: false
                            );
                            tempOpened = true;
                        }

                        if (wb == null)
                        {
                            warnings.Add($"工作簿【{target.Name}】未打开且物理文件不存在，已跳过。");
                            continue;
                        }

                        // 遍历目标工作表，一次性读取 UsedRange 到内存二维数组
                        foreach (string sheetName in target.SheetNames)
                        {
                            try
                            {
                                dynamic? ws = null;
                                try { ws = wb.Worksheets[sheetName]; } catch { }
                                if (ws == null)
                                {
                                    warnings.Add($"【{target.Name}】中未找到工作表【{sheetName}】。");
                                    continue;
                                }

                                // 读取 UsedRange 及其起始偏移
                                dynamic used = ws.UsedRange;
                                int startRow = Convert.ToInt32(used.Row);
                                int startCol = Convert.ToInt32(used.Column);

                                // 规则 7: 一次性将整个 UsedRange 读入内存二维数组
                                object? rawVal = used.Value2;
                                object?[,]? valMatrix = ConvertComVariantToZeroBasedMatrix(rawVal);

                                object?[,]? formulaMatrix = null;
                                if (needFormula)
                                {
                                    // 仅在查找公式模式下额外读取 Formula 数组
                                    object? rawFormula = used.Formula;
                                    formulaMatrix = ConvertComVariantToZeroBasedMatrix(rawFormula);
                                }

                                snapshots.Add(new CrossSheetMemorySheet
                                {
                                    WorkbookKey = target.WorkbookKey,
                                    WorkbookName = target.Name,
                                    FullPath = target.FullPath,
                                    IsOpened = target.IsOpened,
                                    SheetName = sheetName,
                                    StartRow = startRow,
                                    StartCol = startCol,
                                    Values = valMatrix,
                                    Formulas = formulaMatrix
                                });
                            }
                            catch (Exception wsEx)
                            {
                                warnings.Add($"读取【{target.Name} / {sheetName}】数据失败: {wsEx.Message}");
                            }
                        }
                    }
                    catch (Exception wbEx)
                    {
                        warnings.Add($"打开工作簿【{target.Name}】失败: {wbEx.Message}");
                    }
                    finally
                    {
                        // 临时只读打开的 .xls 文件用完立刻关闭
                        if (tempOpened && wb != null)
                        {
                            try { wb!.Close(false); } catch { }
                        }
                    }
                }
            }
            finally
            {
                // 恢复 Excel 宿主状态
                try { app.EnableEvents = prevEvents; } catch { }
                try { app.DisplayAlerts = prevAlerts; } catch { }
                try { app.ScreenUpdating = prevScreen; } catch { }
            }

            return snapshots;
        }

        /// <summary>
        /// 执行跨表查找核心主逻辑 (纯内存+纯托管 OpenXML 流式并发运算，可安全运行于后台线程)
        /// </summary>
        public static CrossSheetFindResponse ExecuteCrossSheetFind(
            CrossSheetFindRequest req,
            List<CrossSheetMemorySheet> comSnapshots,
            List<string>? preWarnings,
            Action<string, int, int>? onProgress,
            CancellationToken ct)
        {
            var sw = Stopwatch.StartNew();
            var response = new CrossSheetFindResponse();
            if (preWarnings != null && preWarnings.Count > 0)
            {
                response.Warnings.AddRange(preWarnings);
            }

            try
            {
                // 1. 基础入参合法性校验 (遵循规则 9: 明确报错，不做兜底)
                if (req.Targets == null || req.Targets.All(t => t.SheetNames == null || t.SheetNames.Count == 0))
                {
                    response.Success = false;
                    response.Message = "请至少勾选一个工作簿及工作表后再开始查找。";
                    return response;
                }

                // 2. 解析关键词列表
                var keywords = ParseKeywords(req.KeywordsRaw);
                if (keywords.Count == 0)
                {
                    response.Success = false;
                    response.Message = "请输入要查找的关键词内容。";
                    return response;
                }

                // 3. 解析并校验查找范围参数
                var scopeConfig = ParseSearchScope(req);

                // 4. 构建匹配评估器 (含正则语法校验)
                bool isAndLogic = string.Equals(req.KeywordLogic, "and", StringComparison.OrdinalIgnoreCase);
                bool searchFormula = string.Equals(req.SearchIn, "formula", StringComparison.OrdinalIgnoreCase);
                var singleMatchers = BuildKeywordMatchers(keywords, req.MatchMode, req.CaseSensitive);

                // 5. 计算需要缓存的展示列集合 (默认 A~AZ 加上预设展示列)
                var presetColIndices = string.IsNullOrWhiteSpace(req.PresetDisplayCols)
                    ? new List<int>()
                    : ParseColumnSpec(req.PresetDisplayCols);
                int maxCacheCol = presetColIndices.Count > 0
                    ? Math.Max(CrossSheetDefaultMaxCacheCol, presetColIndices.Max())
                    : CrossSheetDefaultMaxCacheCol;
                var cacheColSet = new HashSet<int>(Enumerable.Range(1, CrossSheetDefaultMaxCacheCol));
                foreach (int c in presetColIndices) cacheColSet.Add(c);

                int headerRow = req.HeaderRow > 0 ? req.HeaderRow : 1;

                // 记录所有出现过非空内容或被预设的列及表头样本
                var headerSampleMap = new Dictionary<int, string>();
                var nonEmptyColIndices = new HashSet<int>(presetColIndices);

                // 准备按工作簿维度组织 COM 快照索引，保持与用户勾选顺序一致
                var snapshotMap = new Dictionary<string, CrossSheetMemorySheet>(StringComparer.OrdinalIgnoreCase);
                foreach (var snap in comSnapshots)
                {
                    snapshotMap[$"{snap.WorkbookKey}||{snap.SheetName}"] = snap;
                }

                var activeTargets = req.Targets.Where(t => t.SheetNames != null && t.SheetNames.Count > 0).ToList();
                int totalWorkbooks = activeTargets.Count;
                int doneWorkbooks = 0;

                // 6. 逐工作簿执行查找
                foreach (var target in activeTargets)
                {
                    ct.ThrowIfCancellationRequested();
                    onProgress?.Invoke(target.Name, doneWorkbooks, totalWorkbooks);
                    response.ScannedWorkbookCount++;

                    string ext = Path.GetExtension(target.FullPath);
                    bool useComSnapshot = target.IsOpened || string.Equals(ext, ".xls", StringComparison.OrdinalIgnoreCase);

                    if (useComSnapshot)
                    {
                        // 引擎 A: 遍历内存中截取的 COM 二维数组快照
                        foreach (string sheetName in target.SheetNames)
                        {
                            ct.ThrowIfCancellationRequested();
                            if (response.Items.Count >= CrossSheetMaxHitRows)
                            {
                                response.Truncated = true;
                                break;
                            }

                            string mapKey = $"{target.WorkbookKey}||{sheetName}";
                            if (!snapshotMap.TryGetValue(mapKey, out var snap)) continue;

                            response.ScannedSheetCount++;
                            ScanMemorySnapshotSheet(
                                snap,
                                scopeConfig,
                                singleMatchers,
                                isAndLogic,
                                searchFormula,
                                cacheColSet,
                                maxCacheCol,
                                headerRow,
                                headerSampleMap,
                                nonEmptyColIndices,
                                response
                            );
                        }
                    }
                    else
                    {
                        // 引擎 B: 纯托管 OpenXML 流式扫描未打开的 .xlsx/.xlsm 文件
                        ScanXlsxWorkbookStreaming(
                            target,
                            scopeConfig,
                            singleMatchers,
                            isAndLogic,
                            searchFormula,
                            cacheColSet,
                            maxCacheCol,
                            headerRow,
                            headerSampleMap,
                            nonEmptyColIndices,
                            response,
                            ct
                        );
                    }

                    doneWorkbooks++;
                    onProgress?.Invoke(target.Name, doneWorkbooks, totalWorkbooks);

                    if (response.Truncated) break;
                }

                // 7. 整理最终可用列元数据 (升序排列)
                response.AvailableColumns = nonEmptyColIndices
                    .OrderBy(c => c)
                    .Select(c => new CrossSheetColumnMetaDto
                    {
                        ColIndex = c,
                        ColLetter = IndexToColumnLetter(c),
                        SampleHeader = headerSampleMap.TryGetValue(c, out string? h) ? h : string.Empty
                    })
                    .ToList();

                sw.Stop();
                response.Success = true;
                response.ElapsedMs = sw.ElapsedMilliseconds;
                response.TotalHitRows = response.Items.Count;
                response.Message = response.Truncated
                    ? $"查找完成（已达单次 {CrossSheetMaxHitRows} 行上限截断），共命中 {response.TotalHitRows} 行 / {response.TotalHitCells} 处单元格。"
                    : $"查找完成，共扫描 {response.ScannedWorkbookCount} 个工作簿 / {response.ScannedSheetCount} 张表，命中 {response.TotalHitRows} 行 / {response.TotalHitCells} 处单元格。";
                return response;
            }
            catch (OperationCanceledException)
            {
                // 用户主动停止查找
                sw.Stop();
                response.Success = true;
                response.ElapsedMs = sw.ElapsedMilliseconds;
                response.TotalHitRows = response.Items.Count;
                response.Message = $"已停止查找，当前已保留已扫到的 {response.TotalHitRows} 行结果。";
                return response;
            }
            catch (Exception ex)
            {
                sw.Stop();
                response.Success = false;
                response.ElapsedMs = sw.ElapsedMilliseconds;
                response.Message = ex.Message;
                return response;
            }
        }

        /// <summary>
        /// 扫描内存二维数组工作表快照 (引擎 A)
        /// </summary>
        private static void ScanMemorySnapshotSheet(
            CrossSheetMemorySheet snap,
            SearchScopeConfig scope,
            List<Func<string, bool>> matchers,
            bool isAndLogic,
            bool searchFormula,
            HashSet<int> cacheColSet,
            int maxCacheCol,
            int headerRow,
            Dictionary<int, string> headerSampleMap,
            HashSet<int> nonEmptyColIndices,
            CrossSheetFindResponse response)
        {
            // 若目标数组为空 (空白工作表)，直接返回
            object?[,]? values = snap.Values;
            object?[,]? formulas = snap.Formulas;
            if (values == null && formulas == null) return;

            int rowCount = values?.GetLength(0) ?? formulas!.GetLength(0);
            int colCount = values?.GetLength(1) ?? formulas!.GetLength(1);
            if (rowCount == 0 || colCount == 0) return;

            // 采集表头样本 (如果表头行落在该表 UsedRange 范围内)
            if (headerRow >= snap.StartRow && headerRow < snap.StartRow + rowCount)
            {
                int hr0 = headerRow - snap.StartRow;
                for (int c0 = 0; c0 < colCount; c0++)
                {
                    int actualCol = snap.StartCol + c0;
                    if (!cacheColSet.Contains(actualCol)) continue;
                    string hText = FormatCellObject(values != null ? values[hr0, c0] : formulas?[hr0, c0]);
                    if (!string.IsNullOrWhiteSpace(hText) && !headerSampleMap.ContainsKey(actualCol))
                    {
                        headerSampleMap[actualCol] = hText;
                    }
                }
            }

            // 逐行扫描并按行合并命中结果
            for (int r0 = 0; r0 < rowCount; r0++)
            {
                if (response.Items.Count >= CrossSheetMaxHitRows)
                {
                    response.Truncated = true;
                    break;
                }

                int actualRow = snap.StartRow + r0;
                // 快速跳过不在行范围交集内的整行
                if (!scope.IsRowPossiblyInScope(actualRow)) continue;

                var rowMatchedCells = new List<CrossSheetMatchedCellDto>();
                // 记录该行命中的关键词索引集合，用于判定多关键词 AND 逻辑
                var hitKeywordIndices = new HashSet<int>();

                for (int c0 = 0; c0 < colCount; c0++)
                {
                    int actualCol = snap.StartCol + c0;
                    if (!scope.IsCellInScope(actualRow, actualCol)) continue;

                    // 根据查找目标提取待匹配字符串
                    string candidate = searchFormula
                        ? FormatCellObject(formulas != null ? formulas[r0, c0] : null)
                        : FormatCellObject(values != null ? values[r0, c0] : null);

                    if (string.IsNullOrEmpty(candidate)) continue;

                    // 校验该单元格命中的关键词集合
                    bool cellHitAny = false;
                    for (int k = 0; k < matchers.Count; k++)
                    {
                        if (matchers[k](candidate))
                        {
                            cellHitAny = true;
                            hitKeywordIndices.Add(k);
                        }
                    }

                    if (cellHitAny)
                    {
                        string colLetter = IndexToColumnLetter(actualCol);
                        rowMatchedCells.Add(new CrossSheetMatchedCellDto
                        {
                            ColIndex = actualCol,
                            ColLetter = colLetter,
                            Address = $"{colLetter}{actualRow}",
                            MatchedText = candidate
                        });
                    }
                }

                // 若本行有单元格命中，再判定是否满足 OR / AND 总条件
                if (rowMatchedCells.Count == 0) continue;
                if (isAndLogic && hitKeywordIndices.Count < matchers.Count) continue;

                // 组装该行的展示列缓存字典 (仅采集需要缓存且非空的列)
                var rowValues = new Dictionary<string, string>();
                for (int c0 = 0; c0 < colCount; c0++)
                {
                    int actualCol = snap.StartCol + c0;
                    if (actualCol > maxCacheCol && !cacheColSet.Contains(actualCol)) continue;

                    string displayVal = FormatCellObject(values != null ? values[r0, c0] : formulas?[r0, c0]);
                    if (!string.IsNullOrEmpty(displayVal))
                    {
                        string colLetter = IndexToColumnLetter(actualCol);
                        rowValues[colLetter] = displayVal;
                        nonEmptyColIndices.Add(actualCol);
                    }
                }

                // 生成按行合并后的标准结果记录
                var firstHit = rowMatchedCells[0];
                string summaryText = string.Join(" | ", rowMatchedCells.Select(m => m.MatchedText).Distinct());
                response.TotalHitCells += rowMatchedCells.Count;
                response.Items.Add(new CrossSheetHitRowDto
                {
                    RowId = $"{snap.WorkbookKey}||{snap.SheetName}||{actualRow}",
                    WorkbookKey = snap.WorkbookKey,
                    WorkbookName = snap.WorkbookName,
                    FullPath = snap.FullPath,
                    IsOpened = snap.IsOpened,
                    SheetName = snap.SheetName,
                    RowIndex = actualRow,
                    FirstMatchCol = firstHit.ColIndex,
                    FirstMatchAddress = firstHit.Address,
                    SummaryMatchedText = summaryText,
                    MatchedCells = rowMatchedCells,
                    RowValues = rowValues
                });
            }
        }

        /// <summary>
        /// 使用纯托管 OpenXML 流式扫描未打开的 .xlsx / .xlsm 工作簿 (引擎 B)
        /// </summary>
        private static void ScanXlsxWorkbookStreaming(
            CrossSheetTargetWorkbookDto target,
            SearchScopeConfig scope,
            List<Func<string, bool>> matchers,
            bool isAndLogic,
            bool searchFormula,
            HashSet<int> cacheColSet,
            int maxCacheCol,
            int headerRow,
            Dictionary<int, string> headerSampleMap,
            HashSet<int> nonEmptyColIndices,
            CrossSheetFindResponse response,
            CancellationToken ct)
        {
            if (string.IsNullOrWhiteSpace(target.FullPath) || !File.Exists(target.FullPath))
            {
                response.Warnings.Add($"文件不存在，已跳过: {target.Name}");
                return;
            }

            try
            {
                using var fs = new FileStream(target.FullPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                using var zip = new ZipArchive(fs, ZipArchiveMode.Read, leaveOpen: false);

                // 1. 解析工作簿与关系文件建立 SheetName -> Zip 内部 xml 路径映射
                var sheetPathMap = ResolveXlsxSheetPaths(zip);

                // 2. 加载共享字符串表 (xl/sharedStrings.xml)
                var sharedStrings = LoadXlsxSharedStrings(zip, ct);

                // 3. 逐个扫描勾选的工作表
                foreach (string sheetName in target.SheetNames)
                {
                    ct.ThrowIfCancellationRequested();
                    if (response.Items.Count >= CrossSheetMaxHitRows)
                    {
                        response.Truncated = true;
                        break;
                    }

                    if (!sheetPathMap.TryGetValue(sheetName, out string? sheetXmlPath))
                    {
                        response.Warnings.Add($"【{target.Name}】中未映射工作表【{sheetName}】的 XML 节点。");
                        continue;
                    }

                    var sheetEntry = FindZipEntryIgnoreCase(zip, sheetXmlPath);
                    if (sheetEntry == null)
                    {
                        response.Warnings.Add($"【{target.Name}】中未找到工作表数据文件: {sheetXmlPath}");
                        continue;
                    }

                    response.ScannedSheetCount++;
                    using var sheetStream = sheetEntry.Open();
                    ScanSingleXlsxSheetStream(
                        sheetStream,
                        target,
                        sheetName,
                        sharedStrings,
                        scope,
                        matchers,
                        isAndLogic,
                        searchFormula,
                        cacheColSet,
                        maxCacheCol,
                        headerRow,
                        headerSampleMap,
                        nonEmptyColIndices,
                        response,
                        ct
                    );
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                response.Warnings.Add($"流式扫描【{target.Name}】失败: {ex.Message}");
            }
        }

        /// <summary>
        /// 流式扫描单张 OpenXML 工作表 XML 节点
        /// </summary>
        private static void ScanSingleXlsxSheetStream(
            Stream sheetStream,
            CrossSheetTargetWorkbookDto target,
            string sheetName,
            List<string> sharedStrings,
            SearchScopeConfig scope,
            List<Func<string, bool>> matchers,
            bool isAndLogic,
            bool searchFormula,
            HashSet<int> cacheColSet,
            int maxCacheCol,
            int headerRow,
            Dictionary<int, string> headerSampleMap,
            HashSet<int> nonEmptyColIndices,
            CrossSheetFindResponse response,
            CancellationToken ct)
        {
            var settings = new XmlReaderSettings
            {
                IgnoreWhitespace = true,
                IgnoreComments = true,
                DtdProcessing = DtdProcessing.Prohibit
            };

            using var reader = XmlReader.Create(sheetStream, settings);
            int currentRow = 0;

            while (reader.Read())
            {
                ct.ThrowIfCancellationRequested();
                if (response.Items.Count >= CrossSheetMaxHitRows)
                {
                    response.Truncated = true;
                    break;
                }

                if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "row") continue;

                // 提取当前行号，缺省时按上一行递增
                string? rowAttr = reader.GetAttribute("r");
                currentRow = int.TryParse(rowAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsedRow)
                    ? parsedRow
                    : currentRow + 1;

                bool isHeaderRow = (currentRow == headerRow);
                bool rowInScope = scope.IsRowPossiblyInScope(currentRow);

                // 若既不是表头行又不在查找行范围，直接跳过整行 DOM 子树
                if (!isHeaderRow && !rowInScope)
                {
                    reader.Skip();
                    continue;
                }

                // 若为空 <row .../> 自闭合标签，无需继续向下读取
                if (reader.IsEmptyElement) continue;

                // 单行临时收集容器
                var rowDisplayValues = new Dictionary<int, string>();
                var rowMatchedCells = new List<CrossSheetMatchedCellDto>();
                var hitKeywordIndices = new HashSet<int>();
                int lastColInRow = 0;

                // 读取当前 <row> 内部所有 <c> 单元格节点
                while (reader.Read())
                {
                    if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "row") break;
                    if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "c") continue;

                    string? cellRef = reader.GetAttribute("r");
                    string cellType = reader.GetAttribute("t") ?? string.Empty;
                    int colIdx = !string.IsNullOrEmpty(cellRef)
                        ? ParseColumnIndexFromCellRef(cellRef)
                        : lastColInRow + 1;
                    lastColInRow = colIdx;

                    if (reader.IsEmptyElement) continue;

                    // 提取单元格内的公式 <f>、值 <v> 与内联字符串 <is>
                    string? formulaText = null;
                    string? rawValueText = null;
                    string? inlineStrText = null;
                    bool advanceCell = true;

                    while (advanceCell ? reader.Read() : !reader.EOF)
                    {
                        advanceCell = true;
                        if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "c") break;
                        if (reader.NodeType != XmlNodeType.Element) continue;

                        if (reader.LocalName == "f")
                        {
                            // ReadElementContentAsString 会把游标推进到下一个节点，下轮不再重复 Read
                            formulaText = reader.ReadElementContentAsString();
                            advanceCell = false;
                        }
                        else if (reader.LocalName == "v")
                        {
                            // 读取数值或共享字符串索引后禁止下轮额外推进
                            rawValueText = reader.ReadElementContentAsString();
                            advanceCell = false;
                        }
                        else if (reader.LocalName == "is")
                        {
                            inlineStrText = ReadInlineStringFromReader(reader);
                        }
                    }

                    // 解析单元格可读值文本
                    string displayVal = ResolveXlsxCellDisplayValue(cellType, rawValueText, inlineStrText, sharedStrings);
                    if (string.IsNullOrEmpty(displayVal) && !string.IsNullOrEmpty(formulaText))
                    {
                        // 某些未保存计算缓存的公式单元格，以公式文本兜底展示
                        displayVal = "=" + formulaText;
                    }

                    // 收集表头样本
                    if (isHeaderRow && !string.IsNullOrWhiteSpace(displayVal) &&
                        (colIdx <= maxCacheCol || cacheColSet.Contains(colIdx)) &&
                        !headerSampleMap.ContainsKey(colIdx))
                    {
                        headerSampleMap[colIdx] = displayVal.Trim();
                    }

                    // 缓存可能展示的列值
                    if (rowInScope && !string.IsNullOrEmpty(displayVal) && (colIdx <= maxCacheCol || cacheColSet.Contains(colIdx)))
                    {
                        rowDisplayValues[colIdx] = displayVal.Trim();
                    }

                    // 判断是否命中查找范围与关键词
                    if (rowInScope && scope.IsCellInScope(currentRow, colIdx))
                    {
                        string candidate = searchFormula
                            ? (!string.IsNullOrEmpty(formulaText) ? "=" + formulaText : displayVal)
                            : displayVal;

                        if (!string.IsNullOrEmpty(candidate))
                        {
                            bool cellHitAny = false;
                            for (int k = 0; k < matchers.Count; k++)
                            {
                                if (matchers[k](candidate))
                                {
                                    cellHitAny = true;
                                    hitKeywordIndices.Add(k);
                                }
                            }

                            if (cellHitAny)
                            {
                                string colLetter = IndexToColumnLetter(colIdx);
                                rowMatchedCells.Add(new CrossSheetMatchedCellDto
                                {
                                    ColIndex = colIdx,
                                    ColLetter = colLetter,
                                    Address = $"{colLetter}{currentRow}",
                                    MatchedText = candidate
                                });
                            }
                        }
                    }
                }

                // 若本行满足全部匹配条件，则写入合并行结果
                if (rowMatchedCells.Count == 0) continue;
                if (isAndLogic && hitKeywordIndices.Count < matchers.Count) continue;

                var rowValuesDict = new Dictionary<string, string>();
                foreach (var kv in rowDisplayValues)
                {
                    string colLetter = IndexToColumnLetter(kv.Key);
                    rowValuesDict[colLetter] = kv.Value;
                    nonEmptyColIndices.Add(kv.Key);
                }

                var firstHit = rowMatchedCells[0];
                string summaryText = string.Join(" | ", rowMatchedCells.Select(m => m.MatchedText).Distinct());
                response.TotalHitCells += rowMatchedCells.Count;
                response.Items.Add(new CrossSheetHitRowDto
                {
                    RowId = $"{target.WorkbookKey}||{sheetName}||{currentRow}",
                    WorkbookKey = target.WorkbookKey,
                    WorkbookName = target.Name,
                    FullPath = target.FullPath,
                    IsOpened = target.IsOpened,
                    SheetName = sheetName,
                    RowIndex = currentRow,
                    FirstMatchCol = firstHit.ColIndex,
                    FirstMatchAddress = firstHit.Address,
                    SummaryMatchedText = summaryText,
                    MatchedCells = rowMatchedCells,
                    RowValues = rowValuesDict
                });
            }
        }

        /// <summary>
        /// 跳转查看目标单元格 (已打开直接激活，未打开本地文件正常读写打开后激活，联动聚光灯)
        /// 必须在 Excel 主线程调用
        /// </summary>
        public static CrossSheetLocateResponse LocateCrossSheetResult(CrossSheetLocateRequest req)
        {
            var resp = new CrossSheetLocateResponse();
            try
            {
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null)
                {
                    resp.Message = "未检测到活动的 Excel 实例。";
                    return resp;
                }

                // 1. 在已打开工作簿中匹配目标工作簿
                dynamic? targetWb = null;
                foreach (dynamic wb in app.Workbooks)
                {
                    try
                    {
                        bool isAddin = false;
                        try { isAddin = Convert.ToBoolean(wb.IsAddin); } catch { }
                        if (isAddin) continue;

                        string wFull = string.Empty;
                        try { wFull = Convert.ToString(wb.FullName) ?? string.Empty; } catch { }
                        string wName = Convert.ToString(wb.Name) ?? string.Empty;

                        if (!string.IsNullOrWhiteSpace(req.FullPath) &&
                            string.Equals(wFull, req.FullPath, StringComparison.OrdinalIgnoreCase))
                        {
                            targetWb = wb;
                            break;
                        }
                        if (string.IsNullOrWhiteSpace(req.FullPath) &&
                            string.Equals(wName, req.WorkbookName, StringComparison.OrdinalIgnoreCase))
                        {
                            targetWb = wb;
                            break;
                        }
                    }
                    catch { }
                }

                // 2. 若工作簿尚未打开，以正常读写模式在 Excel 中打开
                bool newlyOpened = false;
                if (targetWb == null)
                {
                    if (string.IsNullOrWhiteSpace(req.FullPath) || !File.Exists(req.FullPath))
                    {
                        resp.Message = $"目标工作簿未打开且本地文件不存在: {req.WorkbookName}";
                        return resp;
                    }

                    // 正常读写模式打开目标工作簿
                    targetWb = app.Workbooks.Open(req.FullPath);
                    newlyOpened = true;
                }

                // 激活目标工作簿
                try { targetWb.Activate(); } catch { }

                // 3. 定位目标工作表
                dynamic? targetSheet = null;
                try { targetSheet = targetWb.Worksheets[req.SheetName]; } catch { }
                if (targetSheet == null)
                {
                    resp.Message = $"工作簿【{req.WorkbookName}】中未找到工作表【{req.SheetName}】。";
                    return resp;
                }

                // 若工作表处于普通隐藏状态，先取消隐藏再激活定位
                bool unhidSheet = false;
                try
                {
                    int visible = Convert.ToInt32(targetSheet.Visible);
                    if (visible == 0)
                    {
                        targetSheet.Visible = -1;
                        unhidSheet = true;
                    }
                }
                catch { }

                // 激活工作表并定位单元格
                targetSheet.Activate();
                int safeRow = Math.Max(1, req.RowIndex);
                int safeCol = Math.Max(1, req.ColIndex);
                dynamic targetCell = targetSheet.Cells[safeRow, safeCol];

                // 滚动使目标行尽量处于视口上方合适位置并选中目标单元格
                try
                {
                    app.Goto(targetCell, true);
                    int scrollRow = Math.Max(1, safeRow - 4);
                    app.ActiveWindow.ScrollRow = scrollRow;
                }
                catch { }

                try { targetCell.Select(); } catch { }

                // 4. 恢复 Excel 窗口并将系统前台焦点切回 Excel
                try
                {
                    if (app.WindowState == (int)Microsoft.Office.Interop.Excel.XlWindowState.xlMinimized)
                    {
                        app.WindowState = (int)Microsoft.Office.Interop.Excel.XlWindowState.xlNormal;
                    }
                    IntPtr excelHwnd = new IntPtr((int)app.Hwnd);
                    Win32Interop.SetForegroundWindow(excelHwnd);
                }
                catch { }

                // 5. 若聚光灯处于开启状态，同步更新并延迟 50ms 补正对齐
                try
                {
                    if (ExcelServices.IsSpotlightEnabled)
                    {
                        ExcelServices.UpdateSpotlightPosition(targetCell);
                        System.Threading.Tasks.Task.Delay(50).ContinueWith(_ =>
                        {
                            ExcelAsyncUtil.QueueAsMacro(() =>
                            {
                                ExcelServices.UpdateSpotlightPosition(targetCell);
                            });
                        });
                    }
                }
                catch { }

                string colLetter = IndexToColumnLetter(safeCol);
                resp.Success = true;
                resp.Message = unhidSheet
                    ? $"目标表【{req.SheetName}】原为隐藏状态，已自动取消隐藏并定位至 {colLetter}{safeRow}。"
                    : (newlyOpened
                        ? $"已打开工作簿【{req.WorkbookName}】并定位至 {req.SheetName}!{colLetter}{safeRow}。"
                        : $"已定位至 {req.SheetName}!{colLetter}{safeRow}。");
                return resp;
            }
            catch (Exception ex)
            {
                resp.Success = false;
                resp.Message = $"跳转定位失败: {ex.Message}";
                return resp;
            }
        }

        /// <summary>
        /// 将当前筛选后的查找结果与勾选列批量导出至当前活动工作簿的“跨表查找结果”表 (规则 7)
        /// 必须在 Excel 主线程调用
        /// </summary>
        public static CrossSheetExportResponse ExportCrossSheetFindResults(CrossSheetExportRequest req)
        {
            var resp = new CrossSheetExportResponse { SheetName = CrossSheetExportSheetName };
            try
            {
                dynamic? appObj = ExcelDnaSafeAccessor.GetApplication();
                if (appObj == null)
                {
                    resp.Message = "未检测到活动的 Excel 实例。";
                    return resp;
                }
                dynamic app = appObj;
                dynamic? activeWbObj = app.ActiveWorkbook;
                if (activeWbObj == null)
                {
                    resp.Message = "当前没有活动的 Excel 工作簿，请先打开或新建一个工作簿后再导出。";
                    return resp;
                }
                dynamic activeWb = activeWbObj;

                if (req.Rows == null || req.Rows.Count == 0)
                {
                    resp.Message = "当前没有可导出的查找结果记录。";
                    return resp;
                }

                bool prevScreen = true;
                bool prevAlerts = true;
                try
                {
                    try { prevScreen = Convert.ToBoolean(app.ScreenUpdating); app.ScreenUpdating = false; } catch { }
                    try { prevAlerts = Convert.ToBoolean(app.DisplayAlerts); app.DisplayAlerts = false; } catch { }

                    // 查找或新建位于末尾的固定导出工作表
                    dynamic? exportSheet = null;
                    foreach (dynamic ws in activeWb.Worksheets)
                    {
                        if (string.Equals(Convert.ToString(ws.Name), CrossSheetExportSheetName, StringComparison.OrdinalIgnoreCase))
                        {
                            exportSheet = ws;
                            break;
                        }
                    }

                    if (exportSheet == null)
                    {
                        dynamic lastSheet = activeWb.Worksheets[activeWb.Worksheets.Count];
                        exportSheet = activeWb.Worksheets.Add(After: lastSheet);
                        exportSheet.Name = CrossSheetExportSheetName;
                    }
                    else
                    {
                        // 重复导出时确保工作表可见并清空旧内容
                        try { exportSheet.Visible = -1; } catch { }
                        exportSheet.Cells.Clear();
                    }

                    var dynCols = req.Columns ?? new List<CrossSheetExportColumnDto>();
                    // 固定基础列数: 序号、工作簿、工作表、行号、命中坐标、命中内容 --硬编码: 导出固定前缀列数 6--
                    const int fixedColCount = 6;
                    int totalCols = fixedColCount + dynCols.Count;
                    int totalRows = 2 + req.Rows.Count;

                    // 先将正文区域设为文本格式，避免长编码变科学计数法或 "=..." 触发二次公式计算
                    dynamic dataArea = exportSheet.Range[exportSheet.Cells[2, 1], exportSheet.Cells[totalRows, totalCols]];
                    dataArea.NumberFormat = "@";

                    // 组装写入用的二维内存数组 (1-based)
                    object[,] matrix = new object[totalRows, totalCols];
                    matrix[0, 0] = $"跨表查找结果 | 关键词: {req.KeywordsSummary} | 导出时间: {DateTime.Now:yyyy-MM-dd HH:mm:ss} | 共 {req.Rows.Count} 行";

                    // 写入第 2 行表头
                    matrix[1, 0] = "序号";
                    matrix[1, 1] = "工作簿";
                    matrix[1, 2] = "工作表";
                    matrix[1, 3] = "行号";
                    matrix[1, 4] = "命中坐标";
                    matrix[1, 5] = "命中内容";
                    for (int c = 0; c < dynCols.Count; c++)
                    {
                        matrix[1, fixedColCount + c] = string.IsNullOrWhiteSpace(dynCols[c].Label)
                            ? $"{dynCols[c].ColLetter}列"
                            : dynCols[c].Label;
                    }

                    // 填充数据行 (索引从第 3 行开始)
                    for (int r = 0; r < req.Rows.Count; r++)
                    {
                        var row = req.Rows[r];
                        int mRow = r + 2;
                        matrix[mRow, 0] = (r + 1).ToString(CultureInfo.InvariantCulture);
                        matrix[mRow, 1] = row.WorkbookName ?? string.Empty;
                        matrix[mRow, 2] = row.SheetName ?? string.Empty;
                        matrix[mRow, 3] = row.RowIndex.ToString(CultureInfo.InvariantCulture);
                        matrix[mRow, 4] = row.MatchedAddresses ?? string.Empty;
                        matrix[mRow, 5] = row.SummaryMatchedText ?? string.Empty;

                        for (int c = 0; c < dynCols.Count; c++)
                        {
                            string colKey = dynCols[c].ColLetter;
                            string cellVal = (row.RowValues != null && row.RowValues.TryGetValue(colKey, out string? v))
                                ? (v ?? string.Empty)
                                : string.Empty;
                            matrix[mRow, fixedColCount + c] = cellVal;
                        }
                    }

                    // 规则 7: 一次性数组写入目标区域
                    dynamic writeRange = exportSheet.Range[exportSheet.Cells[1, 1], exportSheet.Cells[totalRows, totalCols]];
                    writeRange.Value2 = matrix;

                    // 美化概览行与主题表头 (#009688 绿蓝主题色) --硬编码: 主题色 BGR 值--
                    dynamic titleRow = exportSheet.Range[exportSheet.Cells[1, 1], exportSheet.Cells[1, totalCols]];
                    titleRow.Merge();
                    titleRow.Font.Bold = true;
                    titleRow.Font.Size = 11;
                    titleRow.RowHeight = 24;
                    titleRow.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(224, 242, 241));
                    titleRow.Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(0, 105, 92));

                    dynamic headerRange = exportSheet.Range[exportSheet.Cells[2, 1], exportSheet.Cells[2, totalCols]];
                    headerRange.Font.Bold = true;
                    headerRange.RowHeight = 22;
                    headerRange.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(0, 150, 136));
                    headerRange.Font.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.White);

                    // 开启自动筛选并自适应列宽 (限制上限防止超宽列撑破视图)
                    try
                    {
                        dynamic fullTable = exportSheet.Range[exportSheet.Cells[2, 1], exportSheet.Cells[totalRows, totalCols]];
                        fullTable.AutoFilter();
                        fullTable.Columns.AutoFit();
                        for (int c = 1; c <= totalCols; c++)
                        {
                            dynamic colObj = exportSheet.Columns[c];
                            double w = Convert.ToDouble(colObj.ColumnWidth);
                            if (w > 48) colObj.ColumnWidth = 48;
                            if (w < 8) colObj.ColumnWidth = 8;
                        }
                    }
                    catch { }

                    // 激活导出表并聚焦 A1
                    exportSheet.Activate();
                    try
                    {
                        exportSheet.Cells[3, 1].Select();
                        app.ActiveWindow.FreezePanes = false;
                        app.ActiveWindow.FreezePanes = true;
                        exportSheet.Cells[1, 1].Select();
                    }
                    catch { }

                    resp.Success = true;
                    resp.ExportedCount = req.Rows.Count;
                    resp.Message = $"已成功导出 {req.Rows.Count} 条记录至工作表【{CrossSheetExportSheetName}】！";
                    return resp;
                }
                finally
                {
                    try { app.DisplayAlerts = prevAlerts; } catch { }
                    try { app.ScreenUpdating = prevScreen; } catch { }
                }
            }
            catch (Exception ex)
            {
                resp.Success = false;
                resp.Message = $"导出结果失败: {ex.Message}";
                return resp;
            }
        }

        #region 范围解析、关键词匹配与 OpenXML 底层解析辅助

        /// <summary>
        /// 统一封装的查找范围判定器
        /// </summary>
        private class SearchScopeConfig
        {
            // 范围模式: all / rowcol / range
            public string Mode { get; set; } = "all";

            // 列集合 (用于 rowcol 模式，空表示不限列)
            public HashSet<int>? ColSet { get; set; }

            // 起始行 (用于 rowcol 模式)
            public int? RowStart { get; set; }

            // 结束行 (用于 rowcol 模式)
            public int? RowEnd { get; set; }

            // 矩形区域列表 (用于 range 模式)
            public List<CrossSheetCellRect>? Rects { get; set; }

            /// <summary>
            /// 快速判断某行是否可能落在目标范围内 (用于整行跳过优化)
            /// </summary>
            public bool IsRowPossiblyInScope(int row)
            {
                if (Mode == "all") return true;
                if (Mode == "rowcol")
                {
                    if (RowStart.HasValue && row < RowStart.Value) return false;
                    if (RowEnd.HasValue && row > RowEnd.Value) return false;
                    return true;
                }
                if (Mode == "range" && Rects != null)
                {
                    foreach (var rect in Rects)
                    {
                        if (row >= rect.RowStart && row <= rect.RowEnd) return true;
                    }
                    return false;
                }
                return false;
            }

            /// <summary>
            /// 精确判断指定行列坐标是否在查找范围内
            /// </summary>
            public bool IsCellInScope(int row, int col)
            {
                if (Mode == "all") return true;
                if (Mode == "rowcol")
                {
                    if (RowStart.HasValue && row < RowStart.Value) return false;
                    if (RowEnd.HasValue && row > RowEnd.Value) return false;
                    if (ColSet != null && ColSet.Count > 0 && !ColSet.Contains(col)) return false;
                    return true;
                }
                if (Mode == "range" && Rects != null)
                {
                    foreach (var rect in Rects)
                    {
                        if (row >= rect.RowStart && row <= rect.RowEnd &&
                            col >= rect.ColStart && col <= rect.ColEnd)
                        {
                            return true;
                        }
                    }
                    return false;
                }
                return false;
            }
        }

        /// <summary>
        /// 解析并严格校验用户的查找范围请求
        /// </summary>
        private static SearchScopeConfig ParseSearchScope(CrossSheetFindRequest req)
        {
            string mode = (req.ScopeMode ?? "all").Trim().ToLowerInvariant();
            if (mode == "all")
            {
                return new SearchScopeConfig { Mode = "all" };
            }

            if (mode == "rowcol")
            {
                // 校验起止行与列条件不能全部为空
                bool hasCol = !string.IsNullOrWhiteSpace(req.ColSpec);
                bool hasRowStart = req.RowStart.HasValue && req.RowStart.Value > 0;
                bool hasRowEnd = req.RowEnd.HasValue && req.RowEnd.Value > 0;

                if (!hasCol && !hasRowStart && !hasRowEnd)
                {
                    throw new ArgumentException("按列/行范围查找时，请至少填写“指定列”、“起始行”或“结束行”中的一项。");
                }

                if (hasRowStart && hasRowEnd && req.RowStart!.Value > req.RowEnd!.Value)
                {
                    throw new ArgumentException($"起始行 ({req.RowStart}) 不能大于结束行 ({req.RowEnd})。");
                }

                HashSet<int>? colSet = hasCol ? new HashSet<int>(ParseColumnSpec(req.ColSpec)) : null;
                return new SearchScopeConfig
                {
                    Mode = "rowcol",
                    ColSet = colSet,
                    RowStart = hasRowStart ? req.RowStart : null,
                    RowEnd = hasRowEnd ? req.RowEnd : null
                };
            }

            if (mode == "range")
            {
                if (string.IsNullOrWhiteSpace(req.RangeSpec))
                {
                    throw new ArgumentException("指定区域模式下，请输入有效区域（如 A1:F200 或 B2:D50,G2:G50）。");
                }
                var rects = ParseRangeSpec(req.RangeSpec);
                return new SearchScopeConfig { Mode = "range", Rects = rects };
            }

            throw new ArgumentException($"不支持的范围模式: {req.ScopeMode}");
        }

        /// <summary>
        /// 解析列字符串 (支持 B、B,C,E、B:F 及混合)
        /// </summary>
        public static List<int> ParseColumnSpec(string colSpec)
        {
            var result = new SortedSet<int>();
            string[] tokens = colSpec.Split(new[] { ',', '，', ';', '；', ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Length == 0)
            {
                throw new ArgumentException("列格式无效，请输入如 B,C,E 或 B:F。");
            }

            foreach (string rawToken in tokens)
            {
                string token = rawToken.Trim().ToUpperInvariant();
                if (token.Contains(":"))
                {
                    string[] parts = token.Split(':');
                    if (parts.Length != 2) throw new ArgumentException($"列范围语法错误: {rawToken}");
                    int start = ColumnLetterToIndex(parts[0].Trim());
                    int end = ColumnLetterToIndex(parts[1].Trim());
                    if (start > end) (start, end) = (end, start);
                    for (int c = start; c <= end; c++) result.Add(c);
                }
                else
                {
                    result.Add(ColumnLetterToIndex(token));
                }
            }

            return result.ToList();
        }

        /// <summary>
        /// 解析自定义区域表达式 (支持 A1:D50, C5, B:D, 2:100 及多区域逗号分隔)
        /// </summary>
        private static List<CrossSheetCellRect> ParseRangeSpec(string rangeSpec)
        {
            var rects = new List<CrossSheetCellRect>();
            string[] tokens = rangeSpec.Split(new[] { ',', '，', ';', '；' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Length == 0)
            {
                throw new ArgumentException("请输入有效的单元格区域表达式。");
            }

            // Excel 最大行列边界常数 --硬编码: Excel 工作表最大行列边界--
            const int maxExcelRow = 1048576;
            const int maxExcelCol = 16384;

            foreach (string rawToken in tokens)
            {
                string token = rawToken.Trim().Replace("$", string.Empty).ToUpperInvariant();
                // 若带工作表前缀如 Sheet1!A1:B2，剥离表名前缀
                int bangIdx = token.LastIndexOf('!');
                if (bangIdx >= 0) token = token.Substring(bangIdx + 1);

                string[] parts = token.Split(':');
                if (parts.Length == 1)
                {
                    var (row, col) = ParseCellCoord(parts[0].Trim());
                    rects.Add(new CrossSheetCellRect { RowStart = row, RowEnd = row, ColStart = col, ColEnd = col });
                }
                else if (parts.Length == 2)
                {
                    string p1 = parts[0].Trim();
                    string p2 = parts[1].Trim();

                    // 判断整列范围 (B:F)
                    if (Regex.IsMatch(p1, "^[A-Z]+$") && Regex.IsMatch(p2, "^[A-Z]+$"))
                    {
                        int c1 = ColumnLetterToIndex(p1);
                        int c2 = ColumnLetterToIndex(p2);
                        if (c1 > c2) (c1, c2) = (c2, c1);
                        rects.Add(new CrossSheetCellRect { RowStart = 1, RowEnd = maxExcelRow, ColStart = c1, ColEnd = c2 });
                    }
                    // 判断整行范围 (2:100)
                    else if (int.TryParse(p1, out int r1) && int.TryParse(p2, out int r2) && r1 > 0 && r2 > 0)
                    {
                        if (r1 > r2) (r1, r2) = (r2, r1);
                        rects.Add(new CrossSheetCellRect { RowStart = r1, RowEnd = r2, ColStart = 1, ColEnd = maxExcelCol });
                    }
                    else
                    {
                        // 标准矩形坐标 (A1:D50)
                        var (rs, cs) = ParseCellCoord(p1);
                        var (re, ce) = ParseCellCoord(p2);
                        if (rs > re) (rs, re) = (re, rs);
                        if (cs > ce) (cs, ce) = (ce, cs);
                        rects.Add(new CrossSheetCellRect { RowStart = rs, RowEnd = re, ColStart = cs, ColEnd = ce });
                    }
                }
                else
                {
                    throw new ArgumentException($"区域表达式语法无效: {rawToken}");
                }
            }

            return rects;
        }

        /// <summary>
        /// 解析单个单元格坐标如 B25 -> (Row=25, Col=2)
        /// </summary>
        private static (int Row, int Col) ParseCellCoord(string coord)
        {
            var m = Regex.Match(coord, @"^([A-Z]+)([1-9][0-9]*)$");
            if (!m.Success)
            {
                throw new ArgumentException($"无效的单元格坐标: {coord}");
            }
            int col = ColumnLetterToIndex(m.Groups[1].Value);
            int row = int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
            return (row, col);
        }

        /// <summary>
        /// 解析多关键词字符串 (支持空格与换行分隔，双引号包裹含空格词组)
        /// </summary>
        private static List<string> ParseKeywords(string raw)
        {
            var list = new List<string>();
            if (string.IsNullOrWhiteSpace(raw)) return list;

            // 匹配双引号短语或连续非空白词条
            var matches = Regex.Matches(raw, "\"([^\"]+)\"|([^\\s\\r\\n]+)");
            foreach (Match m in matches)
            {
                string kw = m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value;
                if (!string.IsNullOrEmpty(kw))
                {
                    list.Add(kw);
                }
            }
            return list;
        }

        /// <summary>
        /// 为每个关键词构建匹配断言委托
        /// </summary>
        private static List<Func<string, bool>> BuildKeywordMatchers(
            List<string> keywords,
            string matchMode,
            bool caseSensitive)
        {
            string mode = (matchMode ?? "contains").Trim().ToLowerInvariant();
            StringComparison comp = caseSensitive ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            RegexOptions rxOptions = RegexOptions.Compiled | (caseSensitive ? RegexOptions.None : RegexOptions.IgnoreCase);

            var list = new List<Func<string, bool>>();
            foreach (string kw in keywords)
            {
                if (mode == "contains")
                {
                    list.Add(text => text.IndexOf(kw, comp) >= 0);
                }
                else if (mode == "exact")
                {
                    list.Add(text => string.Equals(text, kw, comp));
                }
                else if (mode == "wildcard")
                {
                    // 将 * 与 ? 通配符转换为整串等价正则
                    string pattern = "^" + Regex.Escape(kw).Replace("\\*", ".*").Replace("\\?", ".") + "$";
                    var rx = new Regex(pattern, rxOptions | RegexOptions.Singleline);
                    list.Add(text => rx.IsMatch(text));
                }
                else if (mode == "regex")
                {
                    try
                    {
                        var rx = new Regex(kw, rxOptions);
                        list.Add(text => rx.IsMatch(text));
                    }
                    catch (Exception ex)
                    {
                        throw new ArgumentException($"正则表达式“{kw}”语法错误: {ex.Message}");
                    }
                }
                else
                {
                    throw new ArgumentException($"不支持的匹配模式: {matchMode}");
                }
            }

            return list;
        }

        /// <summary>
        /// 列字母转 1-based 列号 (A->1, Z->26, AA->27)
        /// </summary>
        public static int ColumnLetterToIndex(string col)
        {
            if (string.IsNullOrWhiteSpace(col) || !Regex.IsMatch(col, "^[A-Za-z]+$"))
            {
                throw new ArgumentException($"无效的列标识: {col}");
            }

            string upper = col.ToUpperInvariant();
            int sum = 0;
            foreach (char ch in upper)
            {
                sum = sum * 26 + (ch - 'A' + 1);
            }
            if (sum <= 0 || sum > 16384)
            {
                throw new ArgumentException($"列号超出 Excel 合法范围 (A~XFD): {col}");
            }
            return sum;
        }

        /// <summary>
        /// 1-based 列号转列字母
        /// </summary>
        public static string IndexToColumnLetter(int colIndex)
        {
            if (colIndex <= 0) return "A";
            var sb = new StringBuilder();
            int dividend = colIndex;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                sb.Insert(0, (char)('A' + modulo));
                dividend = (dividend - modulo) / 26;
            }
            return sb.ToString();
        }

        /// <summary>
        /// 从单元格坐标如 "AB123" 中快速提取列索引 (1-based)
        /// </summary>
        private static int ParseColumnIndexFromCellRef(string cellRef)
        {
            int col = 0;
            for (int i = 0; i < cellRef.Length; i++)
            {
                char ch = cellRef[i];
                if (ch >= 'A' && ch <= 'Z')
                {
                    col = col * 26 + (ch - 'A' + 1);
                }
                else if (ch >= 'a' && ch <= 'z')
                {
                    col = col * 26 + (ch - 'a' + 1);
                }
                else
                {
                    break;
                }
            }
            return col > 0 ? col : 1;
        }

        /// <summary>
        /// 将 COM Variant 转换为统一的 0-based 二维数组 (解决单单元格非数组坑)
        /// </summary>
        private static object?[,]? ConvertComVariantToZeroBasedMatrix(object? raw)
        {
            if (raw == null) return null;
            if (raw is object[,] arr)
            {
                int rLow = arr.GetLowerBound(0);
                int cLow = arr.GetLowerBound(1);
                int rLen = arr.GetLength(0);
                int cLen = arr.GetLength(1);
                var result = new object?[rLen, cLen];
                for (int r = 0; r < rLen; r++)
                {
                    for (int c = 0; c < cLen; c++)
                    {
                        result[r, c] = arr[rLow + r, cLow + c];
                    }
                }
                return result;
            }

            // 单单元格标量统一包装为 1x1 数组
            var single = new object?[1, 1];
            single[0, 0] = raw;
            return single;
        }

        /// <summary>
        /// 将单元格对象格式化为可比对的字符串
        /// </summary>
        private static string FormatCellObject(object? val)
        {
            if (val == null || val == DBNull.Value) return string.Empty;
            if (val is double d) return d.ToString("G15", CultureInfo.InvariantCulture);
            if (val is float f) return f.ToString("G7", CultureInfo.InvariantCulture);
            if (val is decimal m) return m.ToString(CultureInfo.InvariantCulture);
            if (val is bool b) return b ? "TRUE" : "FALSE";
            return Convert.ToString(val, CultureInfo.InvariantCulture)?.Trim() ?? string.Empty;
        }

        /// <summary>
        /// 不区分大小写与斜杠方向查找 ZipArchive 条目
        /// </summary>
        private static ZipArchiveEntry? FindZipEntryIgnoreCase(ZipArchive zip, string entryPath)
        {
            string normalized = entryPath.Replace('\\', '/').TrimStart('/');
            foreach (var entry in zip.Entries)
            {
                if (string.Equals(entry.FullName.Replace('\\', '/').TrimStart('/'), normalized, StringComparison.OrdinalIgnoreCase))
                {
                    return entry;
                }
            }
            return null;
        }

        /// <summary>
        /// 解析 workbook.xml 内的 sheet 名称、关系 ID 与可见状态
        /// </summary>
        private static List<(string Name, string RelId, string State)> ParseWorkbookSheetsXml(Stream wbStream)
        {
            var sheets = new List<(string Name, string RelId, string State)>();
            var settings = new XmlReaderSettings { IgnoreWhitespace = true, IgnoreComments = true, DtdProcessing = DtdProcessing.Prohibit };
            using var reader = XmlReader.Create(wbStream, settings);

            while (reader.Read())
            {
                if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "sheet") continue;
                string name = reader.GetAttribute("name") ?? string.Empty;
                string state = reader.GetAttribute("state") ?? "visible";
                string relId = string.Empty;

                // 遍历属性查找关系 r:id (兼容 strict 与 transitional OpenXML 命名空间)
                if (reader.HasAttributes)
                {
                    for (int i = 0; i < reader.AttributeCount; i++)
                    {
                        reader.MoveToAttribute(i);
                        if (reader.LocalName == "id")
                        {
                            relId = reader.Value ?? string.Empty;
                            break;
                        }
                    }
                    reader.MoveToElement();
                }

                if (!string.IsNullOrEmpty(name))
                {
                    sheets.Add((name, relId, state));
                }
            }

            return sheets;
        }

        /// <summary>
        /// 解析工作簿工作表名称到 Zip 内 XML 路径的映射
        /// </summary>
        private static Dictionary<string, string> ResolveXlsxSheetPaths(ZipArchive zip)
        {
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var wbEntry = FindZipEntryIgnoreCase(zip, "xl/workbook.xml");
            var relsEntry = FindZipEntryIgnoreCase(zip, "xl/_rels/workbook.xml.rels");
            if (wbEntry == null || relsEntry == null) return result;

            // 读取 rId -> Target 字典
            var relTargets = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var settings = new XmlReaderSettings { IgnoreWhitespace = true, IgnoreComments = true, DtdProcessing = DtdProcessing.Prohibit };
            using (var relStream = relsEntry.Open())
            using (var relReader = XmlReader.Create(relStream, settings))
            {
                while (relReader.Read())
                {
                    if (relReader.NodeType != XmlNodeType.Element || relReader.LocalName != "Relationship") continue;
                    string id = relReader.GetAttribute("Id") ?? string.Empty;
                    string target = relReader.GetAttribute("Target") ?? string.Empty;
                    if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                    {
                        relTargets[id] = target;
                    }
                }
            }

            // 拼接完整 Zip 内部路径
            using (var wbStream = wbEntry.Open())
            {
                foreach (var sheet in ParseWorkbookSheetsXml(wbStream))
                {
                    if (!relTargets.TryGetValue(sheet.RelId, out string? rawTarget)) continue;
                    string clean = rawTarget.Replace('\\', '/');
                    string fullZipPath = clean.StartsWith("/")
                        ? clean.TrimStart('/')
                        : (clean.StartsWith("xl/", StringComparison.OrdinalIgnoreCase) ? clean : "xl/" + clean.TrimStart('.', '/'));
                    result[sheet.Name] = fullZipPath;
                }
            }

            return result;
        }

        /// <summary>
        /// 流式解析 xl/sharedStrings.xml 共享字符串表 (严格忽略 rPh 注音文本)
        /// </summary>
        private static List<string> LoadXlsxSharedStrings(ZipArchive zip, CancellationToken ct)
        {
            var strings = new List<string>();
            var entry = FindZipEntryIgnoreCase(zip, "xl/sharedStrings.xml");
            if (entry == null) return strings;

            var settings = new XmlReaderSettings { IgnoreWhitespace = false, IgnoreComments = true, DtdProcessing = DtdProcessing.Prohibit };
            using var stream = entry.Open();
            using var reader = XmlReader.Create(stream, settings);

            var sb = new StringBuilder();
            bool inSi = false;
            int phoneticDepth = 0;
            bool advance = true;

            while (advance ? reader.Read() : !reader.EOF)
            {
                advance = true;
                ct.ThrowIfCancellationRequested();
                if (reader.NodeType == XmlNodeType.Element)
                {
                    if (reader.LocalName == "si")
                    {
                        inSi = true;
                        sb.Clear();
                        if (reader.IsEmptyElement)
                        {
                            strings.Add(string.Empty);
                            inSi = false;
                        }
                    }
                    else if (inSi && reader.LocalName == "rPh")
                    {
                        if (!reader.IsEmptyElement) phoneticDepth++;
                    }
                    else if (inSi && phoneticDepth == 0 && reader.LocalName == "t")
                    {
                        // ReadElementContentAsString 会推进到结束标签或下个兄弟节点，下轮保留当前游标
                        sb.Append(reader.ReadElementContentAsString());
                        advance = false;
                    }
                }
                else if (reader.NodeType == XmlNodeType.EndElement)
                {
                    if (reader.LocalName == "rPh" && phoneticDepth > 0)
                    {
                        phoneticDepth--;
                    }
                    else if (reader.LocalName == "si" && inSi)
                    {
                        strings.Add(sb.ToString().Trim());
                        inSi = false;
                    }
                }
            }

            return strings;
        }

        /// <summary>
        /// 从 OpenXML 内联字符串 &lt;is&gt; 节点中读取完整文本 (忽略注音节点)
        /// </summary>
        private static string ReadInlineStringFromReader(XmlReader reader)
        {
            if (reader.IsEmptyElement) return string.Empty;
            var sb = new StringBuilder();
            int phoneticDepth = 0;
            bool advance = true;

            while (advance ? reader.Read() : !reader.EOF)
            {
                advance = true;
                if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "is") break;
                if (reader.NodeType == XmlNodeType.Element)
                {
                    if (reader.LocalName == "rPh" && !reader.IsEmptyElement) phoneticDepth++;
                    else if (phoneticDepth == 0 && reader.LocalName == "t")
                    {
                        // ReadElementContentAsString 后下轮不重复 Read，确保不跳过闭合 </is>
                        sb.Append(reader.ReadElementContentAsString());
                        advance = false;
                    }
                }
                else if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "rPh" && phoneticDepth > 0)
                {
                    phoneticDepth--;
                }
            }

            return sb.ToString().Trim();
        }

        /// <summary>
        /// 将 OpenXML 单元格原始编码解码为展示文本
        /// </summary>
        private static string ResolveXlsxCellDisplayValue(
            string cellType,
            string? rawValue,
            string? inlineStr,
            List<string> sharedStrings)
        {
            if (cellType == "inlineStr") return inlineStr ?? string.Empty;
            if (string.IsNullOrEmpty(rawValue)) return string.Empty;

            if (cellType == "s")
            {
                if (int.TryParse(rawValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out int idx) &&
                    idx >= 0 && idx < sharedStrings.Count)
                {
                    return sharedStrings[idx];
                }
                return string.Empty;
            }

            if (cellType == "b")
            {
                return rawValue == "1" ? "TRUE" : "FALSE";
            }

            return rawValue!.Trim();
        }

        #endregion
    }
}
