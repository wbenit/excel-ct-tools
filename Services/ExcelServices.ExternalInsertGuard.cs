using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace ExcelAddInDemo
{
    /// <summary>
    /// ExcelServices 公共服务分部类：外部插入软件焦点切换守卫
    /// 监听焦点从 Excel 切向配置的外部软件（如电小二）时，自动将「元件汇总表」单行光标对齐至 A 列
    /// </summary>
    public static partial class ExcelServices
    {
        // 元件汇总表标准工作表名称常量 --硬编码: 元件汇总表名称--
        private const string SummarySheetNameConst = "元件汇总表";

        // 元件汇总表数据区起始物理行号（第 1~5 行为标题与双层表头） --硬编码: 数据区起始行--
        private const int SummaryDataStartRowConst = 6;

        // Win32 进程查询权限标志：仅查询有限信息（支持 64 位进程查询 32 位进程路径） --硬编码: Win32权限常量--
        private const uint ProcessQueryLimitedInformation = 0x1000;

        // Win32 API: 打开目标进程句柄以读取可执行文件路径
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr OpenProcess(uint dwDesiredAccess, bool bInheritHandle, uint dwProcessId);

        // Win32 API: 读取进程完整可执行文件路径（兼容 32/64 位跨位宽场景）
        [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern bool QueryFullProcessImageName(IntPtr hProcess, uint dwFlags, StringBuilder lpExeName, ref uint lpdwSize);

        // Win32 API: 关闭已打开的进程句柄
        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool CloseHandle(IntPtr hObject);

        // 焦点守卫定时器实例（运行在 Excel UI 线程）
        private static System.Windows.Forms.Timer? _externalInsertGuardTimer;

        // 缓存当前配置解析出的目标进程名（不含 .exe 扩展名）
        private static string _cachedExternalInsertProcessName = string.Empty;

        // 缓存当前配置解析出的目标程序所在目录（用于匹配同目录下的真实子进程，如 Dx2.exe -> Dx2Net.exe）
        private static string _cachedExternalInsertDirectory = string.Empty;

        // 缓存与进程名对应的原始配置路径，用于判断配置是否变化
        private static string _cachedExternalInsertRawPath = string.Empty;

        // 记录上一次轮询时前台窗口是否属于当前 Excel 进程（用于边沿跃迁判定）
        private static bool _lastForegroundWasCurrentExcel = false;

        // 记录上一次轮询的前台窗口句柄，避免同一窗口重复探测进程
        private static IntPtr _lastPolledForegroundHwnd = IntPtr.Zero;

        // 缓存当前 Excel 插件宿主进程 ID
        private static readonly int _currentExcelPid = Process.GetCurrentProcess().Id;

        /// <summary>
        /// 启动外部插入软件焦点切换守卫（由 ExcelEventManager 在注册事件时调用）
        /// </summary>
        public static void StartExternalInsertFocusGuard()
        {
            try
            {
                // 启动前先刷新一次目标进程名与目录缓存
                RefreshExternalInsertTargetProcessCache();

                // 若定时器尚未创建，则在当前 UI 线程初始化
                if (_externalInsertGuardTimer == null)
                {
                    // 设置 250ms 轮询间隔，兼顾响应速度与极低 CPU 开销 --硬编码: 轮询间隔毫秒--
                    _externalInsertGuardTimer = new System.Windows.Forms.Timer { Interval = 250 };
                    _externalInsertGuardTimer.Tick += OnExternalInsertGuardTick;
                }

                // 重置状态并启动定时器
                _lastPolledForegroundHwnd = IntPtr.Zero;
                _lastForegroundWasCurrentExcel = false;
                if (!_externalInsertGuardTimer.Enabled)
                {
                    _externalInsertGuardTimer.Start();
                }
            }
            catch (Exception ex)
            {
                // 静默记录异常，不影响插件其他事件注册
                LogHelper.WriteLog($"[ExternalInsertGuard] 启动守卫失败: {ex.Message}");
            }
        }

        /// <summary>
        /// 停止并释放外部插入软件焦点切换守卫（由 ExcelEventManager 在注销事件时调用）
        /// </summary>
        public static void StopExternalInsertFocusGuard()
        {
            try
            {
                // 安全停止并销毁定时器资源
                if (_externalInsertGuardTimer != null)
                {
                    _externalInsertGuardTimer.Stop();
                    _externalInsertGuardTimer.Tick -= OnExternalInsertGuardTick;
                    _externalInsertGuardTimer.Dispose();
                    _externalInsertGuardTimer = null;
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[ExternalInsertGuard] 停止守卫异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 根据全局配置刷新外部插入目标进程名与安装目录缓存（支持 .lnk 快捷方式与 .exe 路径）
        /// </summary>
        public static void RefreshExternalInsertTargetProcessCache()
        {
            try
            {
                // 从全局配置读取用户设置的外部软件路径
                string rawPath = AppConfig.Instance?.Excel?.ExternalInsertToolPath?.Trim() ?? string.Empty;
                _cachedExternalInsertRawPath = rawPath;

                // 未配置路径时清空目标进程缓存，不执行任何硬编码兜底
                if (string.IsNullOrWhiteSpace(rawPath))
                {
                    _cachedExternalInsertProcessName = string.Empty;
                    _cachedExternalInsertDirectory = string.Empty;
                    return;
                }

                // 展开可能包含的系统环境变量并解析真实目标进程名与所在目录
                string expandedPath = Environment.ExpandEnvironmentVariables(rawPath);
                var resolved = ResolveTargetFromConfiguredPath(expandedPath);
                _cachedExternalInsertProcessName = resolved.ProcessName;
                _cachedExternalInsertDirectory = resolved.DirectoryPath;
            }
            catch (Exception ex)
            {
                // 解析异常时清空缓存并写日志
                _cachedExternalInsertProcessName = string.Empty;
                _cachedExternalInsertDirectory = string.Empty;
                LogHelper.WriteLog($"[ExternalInsertGuard] 刷新目标进程缓存异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 从配置路径（.lnk 快捷方式或 .exe 文件）解析目标进程名及所在目录
        /// </summary>
        private static (string ProcessName, string DirectoryPath) ResolveTargetFromConfiguredPath(string path)
        {
            // 空路径直接返回空结果
            if (string.IsNullOrWhiteSpace(path)) return (string.Empty, string.Empty);

            // 若配置为 .lnk 快捷方式，通过宿主原生 WScript.Shell 读取其 TargetPath 与 WorkingDirectory
            if (string.Equals(Path.GetExtension(path), ".lnk", StringComparison.OrdinalIgnoreCase))
            {
                try
                {
                    // 仅当快捷方式文件存在时解析目标路径
                    if (File.Exists(path))
                    {
                        Type? shellType = Type.GetTypeFromProgID("WScript.Shell");
                        if (shellType != null)
                        {
                            // 动态创建 WScript.Shell 实例并读取快捷方式属性
                            dynamic? shell = Activator.CreateInstance(shellType);
                            dynamic? shortcut = shell?.CreateShortcut(path);
                            string targetPath = Convert.ToString(shortcut?.TargetPath)?.Trim() ?? string.Empty;
                            string workDir = Convert.ToString(shortcut?.WorkingDirectory)?.Trim() ?? string.Empty;

                            // 优先从 TargetPath 提取进程名与安装目录（若工作目录为空则取目标文件所在目录）
                            string procName = !string.IsNullOrWhiteSpace(targetPath)
                                ? Path.GetFileNameWithoutExtension(targetPath)
                                : string.Empty;
                            string dirPath = !string.IsNullOrWhiteSpace(targetPath)
                                ? (Path.GetDirectoryName(targetPath) ?? workDir)
                                : workDir;
                            return (procName, NormalizeDirPath(dirPath));
                        }
                    }
                }
                catch (Exception ex)
                {
                    LogHelper.WriteLog($"[ExternalInsertGuard] 解析快捷方式失败 ({path}): {ex.Message}");
                }
                return (string.Empty, string.Empty);
            }

            // 直接配置了 .exe 或进程名时提取文件名主体与所在目录
            string cleanPath = path.Trim();
            string exeDir = NormalizeDirPath(Path.GetDirectoryName(cleanPath) ?? string.Empty);
            return (Path.GetFileNameWithoutExtension(cleanPath), exeDir);
        }

        /// <summary>
        /// 规范化目录路径格式（去除末尾反斜杠便于前缀比对）
        /// </summary>
        private static string NormalizeDirPath(string dirPath)
        {
            // 空目录返回空串
            if (string.IsNullOrWhiteSpace(dirPath)) return string.Empty;
            try
            {
                // 转为规范绝对路径并移除末尾分隔符
                return Path.GetFullPath(dirPath).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            }
            catch
            {
                return dirPath.Trim().TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            }
        }

        /// <summary>
        /// 定时检查前台窗口焦点跃迁：仅当从当前 Excel 切向目标外部进程时触发单行 A 列对齐
        /// </summary>
        private static void OnExternalInsertGuardTick(object? sender, EventArgs e)
        {
            try
            {
                // 若当前配置文件路径发生外部变更，先同步刷新缓存
                string currentCfgPath = AppConfig.Instance?.Excel?.ExternalInsertToolPath?.Trim() ?? string.Empty;
                if (!string.Equals(currentCfgPath, _cachedExternalInsertRawPath, StringComparison.OrdinalIgnoreCase))
                {
                    RefreshExternalInsertTargetProcessCache();
                }

                // 未配置有效目标进程名且无有效目标目录时直接退出，零 COM 开销
                if (string.IsNullOrWhiteSpace(_cachedExternalInsertProcessName) &&
                    string.IsNullOrWhiteSpace(_cachedExternalInsertDirectory))
                {
                    return;
                }

                // 获取当前系统前台窗口句柄，若未变化则跳过
                IntPtr fgHwnd = GetForegroundWindow();
                if (fgHwnd == IntPtr.Zero || fgHwnd == _lastPolledForegroundHwnd) return;
                _lastPolledForegroundHwnd = fgHwnd;

                // 读取前台窗口所属进程 ID
                GetWindowThreadProcessId(fgHwnd, out uint fgPid);
                if (fgPid == 0)
                {
                    _lastForegroundWasCurrentExcel = false;
                    return;
                }

                // 判断新前台窗口是否为当前 Excel 宿主进程
                if ((int)fgPid == _currentExcelPid)
                {
                    _lastForegroundWasCurrentExcel = true;
                    return;
                }

                // 仅当上一刻焦点在本 Excel 窗口、此刻跃迁切出时才检测目标进程
                bool wasExcel = _lastForegroundWasCurrentExcel;
                _lastForegroundWasCurrentExcel = false;
                if (!wasExcel) return;

                // 比对新前台进程是否命中配置的外部软件（进程名匹配或位于同一安装目录下，如 Dx2.exe -> Dx2Net.exe）
                if (IsTargetExternalProcess(fgPid))
                {
                    AlignSummarySheetSelectionToFirstColumnIfNeeded();
                }
            }
            catch
            {
                // 进程可能已瞬间退出或无权限读取，静默忽略
            }
        }

        /// <summary>
        /// 判断指定 PID 的进程是否匹配配置的目标外部软件（支持进程名匹配或同安装目录子进程匹配）
        /// </summary>
        private static bool IsTargetExternalProcess(uint pid)
        {
            // 先通过 Win32 读取完整可执行文件路径（兼顾 32/64 位进程）
            string fullExePath = TryGetProcessFullImagePath(pid);
            if (!string.IsNullOrWhiteSpace(fullExePath))
            {
                // 1. 优先比对进程文件所在目录是否等于或位于目标安装目录下
                if (!string.IsNullOrWhiteSpace(_cachedExternalInsertDirectory))
                {
                    string exeDir = NormalizeDirPath(Path.GetDirectoryName(fullExePath) ?? string.Empty);
                    if (string.Equals(exeDir, _cachedExternalInsertDirectory, StringComparison.OrdinalIgnoreCase) ||
                        exeDir.StartsWith(_cachedExternalInsertDirectory + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }

                // 2. 比对可执行文件名（无扩展名）是否命中配置进程名
                string exeName = Path.GetFileNameWithoutExtension(fullExePath);
                if (!string.IsNullOrWhiteSpace(_cachedExternalInsertProcessName) &&
                    string.Equals(exeName, _cachedExternalInsertProcessName, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            // 回退通过 Process.ProcessName 比对（防止无路径权限时漏判）
            if (!string.IsNullOrWhiteSpace(_cachedExternalInsertProcessName))
            {
                try
                {
                    using Process proc = Process.GetProcessById((int)pid);
                    if (string.Equals(proc.ProcessName, _cachedExternalInsertProcessName, StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
                catch { }
            }

            return false;
        }

        /// <summary>
        /// 通过 Win32 QueryFullProcessImageName 安全读取目标进程完整 exe 路径
        /// </summary>
        private static string TryGetProcessFullImagePath(uint pid)
        {
            IntPtr hProcess = IntPtr.Zero;
            try
            {
                // 以受限查询权限打开进程句柄
                hProcess = OpenProcess(ProcessQueryLimitedInformation, false, pid);
                if (hProcess == IntPtr.Zero) return string.Empty;

                // 读取完整镜像路径缓冲区 --硬编码: 缓冲区大小--
                uint capacity = 1024;
                var sb = new StringBuilder((int)capacity);
                if (QueryFullProcessImageName(hProcess, 0, sb, ref capacity))
                {
                    return sb.ToString();
                }
            }
            catch { }
            finally
            {
                // 及时释放非托管进程句柄
                if (hProcess != IntPtr.Zero) CloseHandle(hProcess);
            }
            return string.Empty;
        }

        /// <summary>
        /// 若当前活动表为「元件汇总表」且选中单行数据区（非 A 列），自动将光标对齐至当前行第 1 列（A 列）
        /// </summary>
        private static void AlignSummarySheetSelectionToFirstColumnIfNeeded()
        {
            try
            {
                // 获取当前 Excel Application COM 实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return;

                // 获取当前活动工作表并校验是否为「元件汇总表」
                dynamic? sheet = app.ActiveSheet;
                if (sheet == null) return;
                string sheetName = Convert.ToString(sheet.Name) ?? string.Empty;
                if (!string.Equals(sheetName, SummarySheetNameConst, StringComparison.Ordinal)) return;

                // 校验当前选区：选中多行或离散多块选区时不拦截触发
                dynamic? selection = app.Selection;
                if (selection != null)
                {
                    // 离散多选区直接放行
                    if (selection.Areas != null && Convert.ToInt32(selection.Areas.Count) > 1) return;
                    // 连续多行选区直接放行
                    if (Convert.ToInt32(selection.Rows.Count) > 1) return;
                }

                // 读取当前活动单元格行列号
                dynamic? activeCell = app.ActiveCell;
                if (activeCell == null) return;
                int activeRow = Convert.ToInt32(activeCell.Row);
                int activeCol = Convert.ToInt32(activeCell.Column);

                // 若已在 A 列或位于表头（第 1~5 行）则无需移动
                if (activeCol <= 1 || activeRow < SummaryDataStartRowConst) return;

                // 定位合计行边界：确保仅在合计行上方的数据区内自动归位
                int totalRow = FindSummarySheetTotalRow(sheet);
                if (totalRow > 0 && activeRow >= totalRow) return;

                // 选中当前行第 1 列（A 列）并在状态栏给出简短提示
                sheet.Cells[activeRow, 1].Select();
                try
                {
                    app.StatusBar = "已自动对齐到 A 列，可直接从外部软件插入";
                }
                catch { }
            }
            catch (Exception ex)
            {
                // 避免在用户编辑公式态等特殊状态抛错打扰
                LogHelper.WriteLog($"[ExternalInsertGuard] 对齐 A 列跳过: {ex.Message}");
            }
        }

        /// <summary>
        /// 批量读取「元件汇总表」A~B 列定位首个合计/总计行行号（未找到返回 0）
        /// </summary>
        private static int FindSummarySheetTotalRow(dynamic sheet)
        {
            try
            {
                // 读取已用区域末行以控制内存数组读取范围
                dynamic usedRange = sheet.UsedRange;
                int usedLastRow = Convert.ToInt32(usedRange.Row) + Convert.ToInt32(usedRange.Rows.Count) - 1;
                if (usedLastRow < SummaryDataStartRowConst) return 0;

                // 一次性批量读取数据起始行至末行的 A~B 列二维数组，避免单格 COM I/O
                dynamic scanRange = sheet.Range[sheet.Cells[SummaryDataStartRowConst, 1], sheet.Cells[usedLastRow, 2]];
                object[,]? matrix = scanRange.Value2 as object[,];
                if (matrix == null) return 0;

                // 逐行扫描首个包含「合计」或「总计」的物理行号
                int rowCount = matrix.GetLength(0);
                for (int r = 1; r <= rowCount; r++)
                {
                    string colA = Convert.ToString(matrix[r, 1])?.Trim() ?? string.Empty;
                    string colB = Convert.ToString(matrix[r, 2])?.Trim() ?? string.Empty;
                    if (colA.Contains("合计") || colA.Contains("总计") || colB.Contains("合计") || colB.Contains("总计"))
                    {
                        return SummaryDataStartRowConst + r - 1;
                    }
                }
            }
            catch { }
            return 0;
        }
    }
}
