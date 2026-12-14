using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.IO.Pipes;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Threading;
using System.Threading.Tasks;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo.Services
{
    /// <summary>
    /// Excel 端向 AutoCAD 跨进程同步夹点选中的客户端服务
    /// 支持 50ms 自动防抖与异步非阻塞管道推送
    /// </summary>
    public static class CadSyncClient
    {
        // 目标命名管道名称（与 CAD 端保持一致）--硬编码--
        private const string PipeName = "CadExcelHandleSyncPipe";

        // 全局联动开关（默认开启）
        public static bool SyncToCadEnabled { get; set; } = true;

        // 全局自动缩放对焦开关（默认开启）
        public static bool AutoZoomEnabled { get; set; } = true;

        // 防抖计时器
        private static Timer? _debounceTimer;

        // 待发送的最新句柄集合暂存区
        private static List<string> _pendingHandles = new List<string>();

        // 待发送的是否缩放标志暂存
        private static bool _pendingAutoZoom = true;

        // 待发送的所属箱柜名称暂存区
        private static string _pendingCabinetName = string.Empty;

        // 待发送的规格型号文本暂存区 (用于双轨联动定位)
        private static string _pendingModel = string.Empty;

        // 待发送的源 DWG 图纸路径暂存区 (用于跨图自动切换激活图纸)
        private static string _pendingSourceDwgPath = string.Empty;

        // 同步锁
        private static readonly object _timerLock = new object();

        // accoreconsole.exe 串行执行信号量（避免并发覆盖临时任务清单 dwg_scan_tasks.txt）
        private static readonly SemaphoreSlim _accoreLock = new SemaphoreSlim(1, 1);

        // accoreconsole.exe 测算失败冷却表（避免同一张无法提取尺寸的图纸短时间内反复冷启动控制台）
        private static readonly ConcurrentDictionary<string, DateTime> _accoreFailedCooldown =
            new ConcurrentDictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);

        // 单张图纸离线测算失败后的冷却时长
        private static readonly TimeSpan AccoreFailedCooldownDuration = TimeSpan.FromMinutes(5);

        /// <summary>
        /// 检测本地是否已有正在运行的 AutoCAD 桌面主进程 (acad.exe)
        /// </summary>
        public static bool IsAutoCadRunning()
        {
            try
            {
                return System.Diagnostics.Process.GetProcessesByName("acad").Length > 0;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 检测本机是否具备 accoreconsole.exe 与尺寸测算插件程序集（用于无界面离线测算）
        /// </summary>
        public static bool IsAccoreConsoleAvailable()
        {
            try
            {
                string accorePath = GetAccoreConsolePath();
                if (string.IsNullOrWhiteSpace(accorePath) || !File.Exists(accorePath)) return false;

                string pluginDllPath = ResolveCadPluginDllPath();
                return !string.IsNullOrWhiteSpace(pluginDllPath) && File.Exists(pluginDllPath);
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 带有 50ms 防抖的句柄推送方法：用户在 Excel 快速切换行时仅发送停稳后的最后一项
        /// </summary>
        /// <param name="handles">CAD 句柄列表</param>
        /// <param name="autoZoom">是否开启视角自动缩放对焦，默认 true</param>
        /// <param name="delayMs">防抖延时毫秒数，默认 50ms</param>
        /// <param name="cabinetName">当前选中的箱柜名称 (柜号)，用于联动 TuFan 面板同步选择</param>
        /// <param name="model">当前选中的元器件型号文本 (用于句柄缺失时的型号智能定位兜底)</param>
        /// <param name="sourceDwgPath">当前箱柜所属的源 DWG 图纸路径 (用于跨图联动自动切换)</param>
        public static void SendHandlesDebounced(List<string>? handles, bool autoZoom = true, int delayMs = 50, string? cabinetName = null, string? model = null, string? sourceDwgPath = null)
        {
            // 若联动开关未开启，直接忽略
            if (!SyncToCadEnabled) return;

            lock (_timerLock)
            {
                // 暂存最新的句柄数据副本与对焦标志 (兼容处理由 '-' 或分隔符拼接的复合句柄)
                _pendingHandles = handles != null
                    // 将可能混入的复合句柄进行扁平化拆分
                    ? handles.SelectMany(h => h.Split(new[] { ',', ';', '-', ' ' }, StringSplitOptions.RemoveEmptyEntries))
                             // 清洗首尾空白
                             .Select(h => h.Trim())
                             // 过滤空项
                             .Where(h => !string.IsNullOrEmpty(h))
                             // 忽略大小写去重
                             .Distinct(StringComparer.OrdinalIgnoreCase)
                             // 转换为纯净句柄列表
                             .ToList()
                    : new List<string>();
                _pendingAutoZoom = autoZoom && AutoZoomEnabled;
                // 暂存当前行关联的箱柜名称
                _pendingCabinetName = cabinetName ?? string.Empty;
                // 暂存当前行关联的型号文本
                _pendingModel = model ?? string.Empty;
                // 暂存当前行关联的源 DWG 图纸路径
                _pendingSourceDwgPath = sourceDwgPath ?? string.Empty;

                // 若计时器已存在则重置触发时间，否则新建一次性计时器
                if (_debounceTimer == null)
                {
                    _debounceTimer = new Timer(OnDebounceTimerFired, null, delayMs, Timeout.Infinite);
                }
                else
                {
                    _debounceTimer.Change(delayMs, Timeout.Infinite);
                }
            }
        }

        /// <summary>
        /// 防抖计时器触发回调：提取最新暂存句柄并投递至异步管道发送任务
        /// </summary>
        private static void OnDebounceTimerFired(object? state)
        {
            List<string> handlesToSend;
            bool autoZoomToSend;
            string cabinetNameToSend;
            string modelToSend;
            string sourceDwgToSend;
            lock (_timerLock)
            {
                // 复制出待发送的句柄集合与缩放标志
                handlesToSend = new List<string>(_pendingHandles);
                autoZoomToSend = _pendingAutoZoom;
                // 复制出待发送的箱柜名称
                cabinetNameToSend = _pendingCabinetName;
                // 复制出待发送的型号文本
                modelToSend = _pendingModel;
                // 复制出待发送的源图纸路径
                sourceDwgToSend = _pendingSourceDwgPath;
            }

            // 启动后台异步任务发送数据至 CAD
            Task.Run(() => SendToPipeAsync(handlesToSend, autoZoomToSend, cabinetNameToSend, modelToSend, sourceDwgToSend));
        }

        /// <summary>
        /// 异步向命名管道发送句柄数据（非阻塞，超时 50ms 即焚，绝不卡死 Excel）
        /// </summary>
        /// <param name="handles">句柄列表</param>
        /// <param name="autoZoom">是否自动聚焦缩放</param>
        /// <param name="cabinetName">当前选中的箱柜名称</param>
        /// <param name="model">当前选中的规格型号</param>
        /// <param name="sourceDwgPath">当前箱柜所属的源 DWG 图纸路径</param>
        private static async Task SendToPipeAsync(List<string> handles, bool autoZoom, string? cabinetName = null, string? model = null, string? sourceDwgPath = null)
        {
            try
            {
                // 构造入站管道客户端实例
                using (var pipeClient = new NamedPipeClientStream(".", PipeName, PipeDirection.Out))
                {
                    // 尝试连接 CAD 管道服务端，设置超时 200 毫秒（非阻塞异步连接）
                    await pipeClient.ConnectAsync(200);

                    // 构造发送的载荷对象
                    var payload = new
                    {
                        action = "selectHandles",
                        handles = handles,
                        autoZoom = autoZoom,
                        cabinetName = cabinetName ?? string.Empty,
                        model = model ?? string.Empty,
                        sourceDwgPath = sourceDwgPath ?? string.Empty
                    };

                    // 序列化为 JSON 字符串并在尾部添加换行符以契合服务端按行读取协议
                    string jsonStr = JsonSerializer.Serialize(payload) + "\n";
                    byte[] buffer = Encoding.UTF8.GetBytes(jsonStr);

                    // 写入管道并刷新缓冲区
                    await pipeClient.WriteAsync(buffer, 0, buffer.Length);
                    await pipeClient.FlushAsync();

                    // 给予服务端微小时间缓冲确保整行 JSON 完整读取，防止客户端过快释放导致管道已中断
                    await Task.Delay(30);
                }
            }
            catch
            {
                // CAD 未运行或管道未就绪时静默忽略，保证 Excel 零感无缝运行
            }
        }

        /// <summary>
        /// 同步向 AutoCAD 发送缺失 DWG 图纸尺寸提取请求并等待直接回传结果
        /// 采用 100ms 极速探测（握手上限 80ms），CAD 未响应时零感降级返回空列表，绝不卡死 Excel
        /// </summary>
        /// <param name="dwgPaths">待测算的 DWG 磁盘物理路径列表</param>
        /// <param name="timeoutMs">总等待超时毫秒数，默认 100ms --硬编码: 极速管道探测超时--</param>
        /// <returns>CAD 端返回的尺寸实体列表</returns>
        public static List<DwgDimensionItem> RequestExtractDwgDimensions(List<string>? dwgPaths, int timeoutMs = 100, bool allowAccoreFallback = true, bool bypassCooldown = false)
        {
            // 校验路径集合是否为空
            if (dwgPaths == null || dwgPaths.Count == 0)
            {
                // 空路径集合直接返回空列表
                return new List<DwgDimensionItem>();
            }

            try
            {
                // 在后台线程运行异步请求并等待结果
                return Task.Run(() => RequestExtractDwgDimensionsAsync(dwgPaths, timeoutMs, allowAccoreFallback, bypassCooldown)).GetAwaiter().GetResult();
            }
            catch
            {
                // 出现任何不可预见异常或超时降级返回空列表
                return new List<DwgDimensionItem>();
            }
        }

        /// <summary>
        /// 异步向 AutoCAD 命名管道发送 extractDimensions 请求并读取返回结果；若 CAD 未启动则自动降级调用 accoreconsole.exe 静默测算
        /// </summary>
        /// <param name="dwgPaths">图纸物理路径列表</param>
        /// <param name="timeoutMs">管道超时毫秒数 (传 0 时根据图纸数量自动计算)</param>
        /// <param name="allowAccoreFallback">CAD 管道不可用时是否自动降级调用 accoreconsole.exe</param>
        /// <param name="bypassCooldown">是否跳过失败冷却表强制重新调用 accoreconsole.exe</param>
        /// <returns>提取结果集合</returns>
        public static async Task<List<DwgDimensionItem>> RequestExtractDwgDimensionsAsync(List<string> dwgPaths, int timeoutMs = 0, bool allowAccoreFallback = true, bool bypassCooldown = false)
        {
            // 初始化返回测算结果列表
            var resultList = new List<DwgDimensionItem>();
            // 校验图纸路径列表是否为空
            if (dwgPaths == null || dwgPaths.Count == 0) return resultList;

            // 仅当本地存在运行中的 AutoCAD 进程时才尝试命名管道连接，未启动时 0ms 直接跳过管道等待
            if (IsAutoCadRunning())
            {
                // 若未指定超时时间，按每张图 800ms 动态放宽并设 6000ms 保底以确保 CAD 充足执行
                int effectiveTimeout = timeoutMs > 0 ? timeoutMs : Math.Max(6000, dwgPaths.Count * 800); // --硬编码: 保底超时 6000ms--

                // 创建超时取消标记源
                using (var cts = new CancellationTokenSource(effectiveTimeout))
                {
                    try
                    {
                        // 构造双向异步命名管道客户端以支持双向收发
                        using (var pipeClient = new NamedPipeClientStream(".", PipeName, PipeDirection.InOut, PipeOptions.Asynchronous))
                        {
                            // 尝试连接 CAD 服务端（握手连接超时设为 2500ms，为 CAD 调度主线程留出充分时间）
                            int connectTimeout = Math.Min(2500, effectiveTimeout); // --硬编码: 握手连接超时 2500ms--
                            // 异步连接 AutoCAD 管道服务端
                            await pipeClient.ConnectAsync(connectTimeout, cts.Token);

                            // 创建流写入器并保留流开启状态
                            using (var writer = new StreamWriter(pipeClient, Encoding.UTF8, 4096, leaveOpen: true))
                            {
                                // 构造提取图纸尺寸的请求载荷
                                var reqPayload = new
                                {
                                    action = "extractDimensions",
                                    dwgPaths = dwgPaths
                                };

                                // 序列化为 JSON 字符串
                                string jsonStr = JsonSerializer.Serialize(reqPayload);
                                // 换行发送并立即刷新缓冲区，服务端采用 ReadLineAsync 读取
                                await writer.WriteLineAsync(jsonStr);
                                // 强制刷新输出流缓冲区
                                await writer.FlushAsync();
                            }

                            // 创建流读取器以读取 CAD 端直接回传的尺寸响应
                            using (var reader = new StreamReader(pipeClient, Encoding.UTF8, false, 4096, leaveOpen: true))
                            {
                                // 按行异步读取响应数据
                                string? responseJson = await reader.ReadLineAsync();
                                // 校验响应内容非空
                                if (!string.IsNullOrWhiteSpace(responseJson))
                                {
                                    // 配置 JSON 反序列化选项：开启大小写不敏感匹配以兼容 CAD 端返回的 PascalCase 格式
                                    var jsonOptions = new JsonSerializerOptions
                                    {
                                        // 允许属性名称大小写不敏感（匹配 "Width" 与 "width"）
                                        PropertyNameCaseInsensitive = true
                                    };

                                    // 反序列化 CAD 返回的尺寸数据载荷（采用大小写兼容配置）
                                    var resp = JsonSerializer.Deserialize<CadExtractDimensionsResponse>(responseJson, jsonOptions);
                                    // 校验反序列化结果与子项有效性
                                    if (resp != null && resp.Success && resp.Items != null)
                                    {
                                        // 提取成功解析出的测算实体集合
                                        resultList = resp.Items;
                                    }
                                }
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        // 超时或管道中断时记录降级日志，确保 Excel 流程稳定不崩溃
                        LogHelper.WriteLog($"[CadSyncClient] RequestExtractDwgDimensionsAsync 管道降级或异常: {ex.Message}");
                    }
                }
            }

            // 若管道未提取到结果（如 AutoCAD 未启动或未加载插件），无缝触发后台 accoreconsole 极速静默测算自愈
            if (resultList.Count == 0 && allowAccoreFallback && dwgPaths != null && dwgPaths.Count > 0)
            {
                // 调用后台核心控制台自愈测算引擎
                resultList = await TryRunAccoreConsoleBatchExtractAsync(dwgPaths, bypassCooldown);
            }

            // 返回提取到的尺寸数据列表
            return resultList;
        }

        /// <summary>
        /// 离线静默自愈引擎：当 AutoCAD 未前台运行时，调用 accoreconsole.exe 无界面批量测算图纸并持久化至 SQLite
        /// </summary>
        /// <param name="dwgPaths">待测算的 DWG 绝对路径列表</param>
        /// <param name="bypassCooldown">是否跳过失败冷却表强制重算</param>
        /// <returns>测算入库的尺寸实体列表</returns>
        private static async Task<List<DwgDimensionItem>> TryRunAccoreConsoleBatchExtractAsync(List<string> dwgPaths, bool bypassCooldown = false)
        {
            // 初始化返回列表
            var resultList = new List<DwgDimensionItem>();
            // 校验路径有效性
            if (dwgPaths == null || dwgPaths.Count == 0) return resultList;

            // 去重、校验文件物理存在，并按需过滤处于失败冷却期的图纸
            DateTime nowUtc = DateTime.UtcNow;
            var targetPaths = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var rawPath in dwgPaths)
            {
                if (string.IsNullOrWhiteSpace(rawPath)) continue;
                string fullPath = rawPath.Trim();
                if (!seen.Add(fullPath) || !File.Exists(fullPath)) continue;

                if (!bypassCooldown && _accoreFailedCooldown.TryGetValue(fullPath, out DateTime failedAt))
                {
                    if (nowUtc - failedAt < AccoreFailedCooldownDuration)
                    {
                        continue;
                    }
                    _accoreFailedCooldown.TryRemove(fullPath, out _);
                }
                targetPaths.Add(fullPath);
            }

            if (targetPaths.Count == 0) return resultList;

            // 检索系统中的 accoreconsole.exe 控制台执行路径
            string accorePath = GetAccoreConsolePath();
            // 检查控制台程序物理是否存在
            if (string.IsNullOrWhiteSpace(accorePath) || !File.Exists(accorePath))
            {
                LogHelper.WriteLog("[CadSyncClient] 未检测到 accoreconsole.exe，跳过离线自愈测算");
                return resultList;
            }

            // 智能检索并定位 AutoCAD 尺寸提取插件程序集路径 (优先从配置读取，支持多级智能探测)
            string pluginDllPath = ResolveCadPluginDllPath();
            // 校验插件程序集物理文件是否存在
            if (string.IsNullOrWhiteSpace(pluginDllPath) || !File.Exists(pluginDllPath))
            {
                // 记录明确的中文告警日志并退出
                LogHelper.WriteLog("[CadSyncClient] 未找到 AutoCAD 尺寸测算插件程序集 (ClassLibrary3.dll)，请在 appsettings.json 中配置 CadSyncSettings:PluginDllPath 或将 DLL 放置于插件目录");
                return resultList;
            }

            await _accoreLock.WaitAsync();
            string? scrFile = null;
            string? customTaskFile = null;
            string? customOutFile = null;
            try
            {
                bool useDwgDimCore = Path.GetFileName(pluginDllPath)
                    .Equals("DwgDimCore.dll", StringComparison.OrdinalIgnoreCase);

                string tempDir = Path.GetTempPath();
                string runToken = Guid.NewGuid().ToString("N");
                string taskFile;
                string commandName;

                if (useDwgDimCore)
                {
                    customTaskFile = Path.Combine(tempDir, $"xr_dwg_scan_tasks_{runToken}.txt");
                    customOutFile = Path.Combine(tempDir, $"xr_dwg_scan_out_{runToken}.tsv");
                    taskFile = customTaskFile;
                    commandName = "XR_ACCORE_SCAN_DWG_DIM";
                }
                else
                {
                    taskFile = Path.Combine(tempDir, "dwg_scan_tasks.txt"); // --硬编码: 与 ClassLibrary3 SCAN_BATCH_FROM_FILE 约定的临时任务清单路径--
                    commandName = "SCAN_BATCH_FROM_FILE";
                }

                // 1. 将待测算的图纸物理路径写入临时任务清单文件（无 BOM UTF-8）
                File.WriteAllLines(taskFile, targetPaths, new UTF8Encoding(false));

                // 2. 构造 accoreconsole 执行的独立 SCR 批处理脚本（使用系统默认 ANSI 编码以兼容中文目录路径）
                scrFile = Path.Combine(tempDir, $"dwg_batch_extract_{runToken}.scr");
                string normalizedDllPath = pluginDllPath.Replace('\\', '/');
                string scrContent = $"(command \"NETLOAD\" \"{normalizedDllPath}\")\r\n{commandName}\r\nQUIT\r\n";
                File.WriteAllText(scrFile, scrContent, Encoding.Default);

                // 3. 构造以第一张图纸为承载上下文的静默控制台执行进程（不强制 /l en-US 以兼容纯中文版 AutoCAD）
                string sampleDwg = targetPaths[0];
                var psi = new System.Diagnostics.ProcessStartInfo
                {
                    FileName = accorePath,
                    Arguments = $"/i \"{sampleDwg}\" /s \"{scrFile}\"",
                    CreateNoWindow = true,
                    UseShellExecute = false,
                    RedirectStandardOutput = true,
                    RedirectStandardError = true,
                    StandardOutputEncoding = Encoding.Unicode,
                    WindowStyle = System.Diagnostics.ProcessWindowStyle.Hidden
                };

                if (useDwgDimCore && customTaskFile != null && customOutFile != null)
                {
                    psi.EnvironmentVariables["XR_DWG_SCAN_TASK_FILE"] = customTaskFile;
                    psi.EnvironmentVariables["XR_DWG_SCAN_OUT_FILE"] = customOutFile;
                }

                string stdoutText = string.Empty;
                string stderrText = string.Empty;
                bool timedOut = false;

                // 启动后台静默进程
                using (var proc = System.Diagnostics.Process.Start(psi))
                {
                    if (proc != null)
                    {
                        var stdoutTask = proc.StandardOutput.ReadToEndAsync();
                        var stderrTask = proc.StandardError.ReadToEndAsync();

                        // 异步等待进程完成（15s 冷启动保底 + 每张图 1.5s，上限 180s）
                        int waitMs = Math.Max(20000, Math.Min(180000, 15000 + targetPaths.Count * 1500));
                        bool exited = await Task.Run(() => proc.WaitForExit(waitMs));
                        if (!exited)
                        {
                            timedOut = true;
                            try { proc.Kill(); } catch { }
                        }

                        try { stdoutText = await stdoutTask; } catch { }
                        try { stderrText = await stderrTask; } catch { }
                    }
                }

                var extractedFileNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                if (useDwgDimCore && !string.IsNullOrWhiteSpace(customOutFile) && File.Exists(customOutFile))
                {
                    // 4A. 直接解析 DwgDimCore 输出的 TSV 结果，并在 Excel 进程内直接批量写入 SQLite（确保读写同一数据库）
                    string[] outLines = File.ReadAllLines(customOutFile, Encoding.UTF8);
                    string nowStr = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                    foreach (string line in outLines)
                    {
                        if (string.IsNullOrWhiteSpace(line)) continue;
                        string[] parts = line.Split('\t');
                        if (parts.Length < 8) continue;

                        string filePath = parts[0].Trim();
                        if (!double.TryParse(parts[1], System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double width)) continue;
                        if (!double.TryParse(parts[2], System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double height)) continue;
                        if (!double.TryParse(parts[3], System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double depth)) depth = 65.0;
                        bool hasTextDepth = parts[4] == "1";
                        string matchedText = parts[5];
                        long.TryParse(parts[6], System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out long mtimeTicks);
                        long.TryParse(parts[7], System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out long fileSizeBytes);

                        if (width <= 0 && height <= 0) continue;

                        string fileName = Path.GetFileName(filePath);
                        string dirName = Path.GetFileName(Path.GetDirectoryName(filePath)) ?? string.Empty;
                        string relPath = PersonalComponentDbService.NormalizeDwgKey(
                            string.IsNullOrWhiteSpace(dirName) ? fileName : $"{dirName}/{fileName}");

                        var dimItem = new DwgDimensionItem
                        {
                            DirName = dirName,
                            DwgName = fileName,
                            RelPath = relPath,
                            Width = width,
                            Height = height,
                            Depth = depth,
                            HasTextDepth = hasTextDepth,
                            MatchedText = matchedText,
                            LastModifiedTicks = mtimeTicks,
                            FileSizeBytes = fileSizeBytes,
                            UpdatedAt = nowStr
                        };

                        resultList.Add(dimItem);
                        extractedFileNames.Add(fileName);
                    }

                    if (resultList.Count > 0)
                    {
                        PersonalComponentDbService.BatchSaveOrUpdateDwgDimensions(resultList);
                    }
                }
                else
                {
                    // 4B. 兼容旧版 ClassLibrary3：从 SQLite 中批量提取最新已测算入库的尺寸数据
                    var queryKeys = new List<string>();
                    foreach (var path in targetPaths)
                    {
                        queryKeys.Add(Path.GetFileName(path));
                        string? dirName = Path.GetFileName(Path.GetDirectoryName(path));
                        if (!string.IsNullOrWhiteSpace(dirName))
                        {
                            queryKeys.Add($"{dirName}/{Path.GetFileName(path)}");
                        }
                    }

                    var dimDict = PersonalComponentDbService.BatchGetDwgDimensions(queryKeys);
                    if (dimDict != null && dimDict.Count > 0)
                    {
                        var distinctItems = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        foreach (var kvp in dimDict)
                        {
                            if (kvp.Value != null && (kvp.Value.Width > 0 || kvp.Value.Height > 0) && !distinctItems.Contains(kvp.Value.DwgName))
                            {
                                distinctItems.Add(kvp.Value.DwgName);
                                extractedFileNames.Add(kvp.Value.DwgName);
                                resultList.Add(kvp.Value);
                            }
                        }
                    }
                }

                // 更新失败冷却表：成功的移出冷却，仍未测算出尺寸的写入短期冷却避免反复冷启动
                DateTime finishedUtc = DateTime.UtcNow;
                foreach (var path in targetPaths)
                {
                    string fname = Path.GetFileName(path);
                    if (extractedFileNames.Contains(fname))
                    {
                        _accoreFailedCooldown.TryRemove(path, out _);
                    }
                    else
                    {
                        _accoreFailedCooldown[path] = finishedUtc;
                    }
                }

                if (resultList.Count > 0)
                {
                    LogHelper.WriteLog($"[CadSyncClient] accoreconsole 离线自愈成功提取入库: {resultList.Count}/{targetPaths.Count} 条尺寸 (dll={Path.GetFileName(pluginDllPath)})");
                }
                else
                {
                    string diag = string.IsNullOrWhiteSpace(stderrText) ? stdoutText : stderrText;
                    if (diag.Length > 400) diag = diag.Substring(diag.Length - 400);
                    LogHelper.WriteLog($"[CadSyncClient] accoreconsole 离线测算未提取到尺寸 (timedOut={timedOut}, count={targetPaths.Count}, dll={Path.GetFileName(pluginDllPath)}): {diag.Replace("\r", " ").Replace("\n", " ")}");
                }
            }
            catch (Exception exAccore)
            {
                // 记录离线执行异常日志
                LogHelper.WriteLog($"[CadSyncClient] TryRunAccoreConsoleBatchExtractAsync 异常: {exAccore.Message}");
            }
            finally
            {
                // 清理临时脚本与中间文件
                foreach (var tmp in new[] { scrFile, customTaskFile, customOutFile })
                {
                    if (!string.IsNullOrWhiteSpace(tmp))
                    {
                        try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
                    }
                }
                _accoreLock.Release();
            }

            return resultList;
        }

        /// <summary>
        /// 智能解析并定位 AutoCAD 尺寸测算插件程序集的物理绝对路径
        /// 优先定位独立的零冲突无界面核心库 DwgDimCore.dll，若缺失则回退至配置的 ClassLibrary3.dll
        /// </summary>
        /// <returns>有效的文件绝对路径；若未找到则返回空字符串</returns>
        private static string ResolveCadPluginDllPath()
        {
            // 获取当前 Excel 插件所在的物理根目录
            string appDir = Tool.GetAppDirectory();

            // 0. 优先探测专供 accoreconsole.exe 的零冲突无界面核心库 DwgDimCore.dll
            string localCoreDll = Path.Combine(appDir, "DwgDimCore.dll");
            if (File.Exists(localCoreDll)) return localCoreDll;

            string pluginsCoreDll = Path.Combine(appDir, "plugins", "DwgDimCore.dll");
            if (File.Exists(pluginsCoreDll)) return pluginsCoreDll;

            try
            {
                string devCoreDll = Path.GetFullPath(Path.Combine(appDir, @"..\..\..\DwgDimCore\bin\Release\net48\DwgDimCore.dll"));
                if (File.Exists(devCoreDll)) return devCoreDll;
            }
            catch { }

            try
            {
                // 1. 回退读取 appsettings.json 中的用户显式配置
                string configuredPath = AppConfig.Instance.CadSync.PluginDllPath;
                // 判断配置项是否非空有效
                if (!string.IsNullOrWhiteSpace(configuredPath))
                {
                    // 若配置为绝对路径则直接使用，若为相对路径则基于插件根目录解析
                    string fullConfigured = Path.IsPathRooted(configuredPath)
                        ? configuredPath
                        : Path.Combine(appDir, configuredPath);

                    // 检查配置文件指定的物理文件是否存在
                    if (File.Exists(fullConfigured))
                    {
                        return fullConfigured;
                    }
                }
            }
            catch { }

            // 2. 探测发布目录/当前运行同级目录下的 ClassLibrary3.dll
            string localPath = Path.Combine(appDir, "ClassLibrary3.dll");
            // 校验同级目录下是否存在目标动态库
            if (File.Exists(localPath))
            {
                return localPath;
            }

            // 3. 探测 plugins 专属插件子目录
            string pluginsSubPath = Path.Combine(appDir, "plugins", "ClassLibrary3.dll");
            // 校验子目录下是否存在目标动态库
            if (File.Exists(pluginsSubPath))
            {
                return pluginsSubPath;
            }

            // 4. 开发环境多工程相对路径探测 (消除绝对盘符依赖，适配相邻工程结构)
            try
            {
                // 向上追溯三级目录探测相邻工程 cad-net_1 的编译输出目录
                string devRelativePath = Path.GetFullPath(Path.Combine(appDir, @"..\..\..\cad-net_1\cad1\ClassLibrary1\bin\Debug\ClassLibrary3.dll"));
                // 校验相对解析后的开发产物是否存在
                if (File.Exists(devRelativePath))
                {
                    return devRelativePath;
                }
            }
            catch { }

            // 全部探测路径均未命中时返回空字符串
            return string.Empty;
        }

        /// <summary>
        /// 自动多维自适应探测 AutoCAD accoreconsole.exe 核心控制台的物理绝对路径
        /// 探测策略：用户自定义配置 -> 注册表多版本动态枚举 -> 磁盘全盘符多版本扫描 -> PATH 环境变量
        /// </summary>
        /// <returns>有效可执行文件绝对路径，未找到时返回空字符串</returns>
        private static string GetAccoreConsolePath()
        {
            // 0. 优先检测用户自定义显式配置项
            try
            {
                // 读取配置中显式指定的 accoreconsole 自定义路径
                string customPath = AppConfig.Instance.CadSync.CustomAccoreConsolePath;
                // 校验自定义路径非空且文件物理存在
                if (!string.IsNullOrWhiteSpace(customPath) && File.Exists(customPath))
                {
                    return customPath;
                }
            }
            catch { }

            // 1. 动态自适应枚举 Windows 注册表中已安装的所有 AutoCAD 版本 (高版本优先)
            string registryPath = ProbeAccoreConsoleFromRegistry();
            // 校验注册表探测结果有效性
            if (!string.IsNullOrWhiteSpace(registryPath) && File.Exists(registryPath))
            {
                return registryPath;
            }

            // 2. 遍历系统所有固定磁盘多版本常用安装目录兜底排查
            string diskPath = ProbeAccoreConsoleFromCommonDisks();
            // 校验磁盘扫描探测结果有效性
            if (!string.IsNullOrWhiteSpace(diskPath) && File.Exists(diskPath))
            {
                return diskPath;
            }

            // 3. 从系统 PATH 环境变量中嗅探
            string envPath = ProbeAccoreConsoleFromEnvironmentPath();
            // 校验环境变量探测结果有效性
            if (!string.IsNullOrWhiteSpace(envPath) && File.Exists(envPath))
            {
                return envPath;
            }

            // 全部途径均未探测到时返回空
            return string.Empty;
        }

        /// <summary>
        /// 动态枚举 Windows 注册表寻找各版本 AutoCAD 安装目录下的 accoreconsole.exe
        /// </summary>
        private static string ProbeAccoreConsoleFromRegistry()
        {
            // 定义需要检索的注册表基项配置 (覆盖 64 位 HKLM、HKCU 与 32 位视图)
            var regRoots = new[]
            {
                (Hive: Microsoft.Win32.RegistryHive.LocalMachine, View: Microsoft.Win32.RegistryView.Registry64),
                (Hive: Microsoft.Win32.RegistryHive.CurrentUser, View: Microsoft.Win32.RegistryView.Registry64),
                (Hive: Microsoft.Win32.RegistryHive.LocalMachine, View: Microsoft.Win32.RegistryView.Registry32)
            };

            foreach (var root in regRoots)
            {
                try
                {
                    // 打开目标注册表基项视图
                    using (var baseKey = Microsoft.Win32.RegistryKey.OpenBaseKey(root.Hive, root.View))
                    // 打开 AutoCAD 统一根路径
                    using (var cadRoot = baseKey.OpenSubKey(@"SOFTWARE\Autodesk\AutoCAD"))
                    {
                        // 校验根键有效性
                        if (cadRoot == null) continue;

                        // 获取所有版本子项名称并按版本号降序排序 (如 R24.3, R24.2, R24.1, R24.0, R23.1 等，高版本优先)
                        var versionKeys = cadRoot.GetSubKeyNames()
                            .OrderByDescending(v => v, StringComparer.OrdinalIgnoreCase);

                        foreach (var verName in versionKeys)
                        {
                            // 逐个打开版本子键
                            using (var verKey = cadRoot.OpenSubKey(verName))
                            {
                                if (verKey == null) continue;

                                // 遍历版本下的具体语言与产品代码子项 (如 ACAD-4101:804、ACAD-5101:409 等)
                                foreach (var prodName in verKey.GetSubKeyNames())
                                {
                                    using (var prodKey = verKey.OpenSubKey(prodName))
                                    {
                                        if (prodKey == null) continue;

                                        // 读取 AutoCAD 安装物理根目录
                                        string? acadLoc = prodKey.GetValue("AcadLocation") as string;
                                        if (!string.IsNullOrWhiteSpace(acadLoc))
                                        {
                                            // 拼接 accoreconsole.exe 绝对路径
                                            string exePath = Path.Combine(acadLoc, "accoreconsole.exe");
                                            // 校验文件物理存在性
                                            if (File.Exists(exePath))
                                            {
                                                return exePath;
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                catch { }
            }

            return string.Empty;
        }

        /// <summary>
        /// 遍历系统各本地固定磁盘驱动器与多版本常见目录探测 accoreconsole.exe
        /// </summary>
        private static string ProbeAccoreConsoleFromCommonDisks()
        {
            try
            {
                // 获取当前系统中所有就绪的固定硬盘驱动器盘符 (如 C:\, D:\, E:\ 等，自适应不写死)
                var driveRoots = DriveInfo.GetDrives()
                    .Where(d => d.DriveType == DriveType.Fixed && d.IsReady)
                    .Select(d => d.RootDirectory.FullName)
                    .ToList();

                // 候选常见 AutoCAD 发行年份 (由近及远降序排查)
                int[] candidateYears = new[] { 2026, 2025, 2024, 2023, 2022, 2021, 2020, 2019, 2018 };

                foreach (var drive in driveRoots)
                {
                    foreach (var year in candidateYears)
                    {
                        // 常见候选安装相对目录模式
                        string[] candidateRelativeDirs = new[]
                        {
                            Path.Combine("Program Files", "Autodesk", $"AutoCAD {year}"),
                            Path.Combine("Program Files (x86)", "Autodesk", $"AutoCAD {year}"),
                            Path.Combine("Autodesk", $"AutoCAD {year}"),
                            $"AutoCAD {year}"
                        };

                        foreach (var relDir in candidateRelativeDirs)
                        {
                            // 构造完整的可执行程序探测路径
                            string targetExe = Path.Combine(drive, relDir, "accoreconsole.exe");
                            // 命中物理存在即可返回
                            if (File.Exists(targetExe))
                            {
                                return targetExe;
                            }
                        }
                    }
                }
            }
            catch { }

            return string.Empty;
        }

        /// <summary>
        /// 从系统环境变量 PATH 注册目录中探测 accoreconsole.exe
        /// </summary>
        private static string ProbeAccoreConsoleFromEnvironmentPath()
        {
            try
            {
                // 读取系统的 PATH 环境变量文本
                string? pathEnv = Environment.GetEnvironmentVariable("PATH");
                if (string.IsNullOrWhiteSpace(pathEnv)) return string.Empty;

                // 拆分各目录片段
                var paths = pathEnv.Split(new[] { Path.PathSeparator }, StringSplitOptions.RemoveEmptyEntries);
                foreach (var dir in paths)
                {
                    // 组合目标程序绝对路径
                    string candidate = Path.Combine(dir.Trim(), "accoreconsole.exe");
                    // 校验文件物理存在性
                    if (File.Exists(candidate))
                    {
                        return candidate;
                    }
                }
            }
            catch { }

            return string.Empty;
        }

        /// <summary>
        /// 异步向 AutoCAD 命名管道发送更新元器件规格型号指令 (非阻塞，超时 50ms 即焚)
        /// </summary>
        /// <param name="handles">需要更新的 CAD 句柄列表</param>
        /// <param name="newSpec">新的规格型号字符串</param>
        public static void SendUpdateComponentSpec(List<string>? handles, string newSpec)
        {
            // 校验句柄集合与新规格字符串有效性
            if (handles == null || handles.Count == 0 || string.IsNullOrWhiteSpace(newSpec)) return;

            // 启动后台异步非阻塞任务发送指令至 CAD
            Task.Run(async () =>
            {
                try
                {
                    // 构造入站管道客户端实例
                    using (var pipeClient = new NamedPipeClientStream(".", PipeName, PipeDirection.Out))
                    {
                        // 尝试连接 CAD 管道服务端，超时 300 毫秒 --硬编码: 极速管道连接超时--
                        await pipeClient.ConnectAsync(300);

                        // 构造发送载荷对象
                        var payload = new
                        {
                            action = "updateComponentSpec",
                            handles = handles,
                            newSpec = newSpec
                        };

                        // 序列化并在尾部添加换行符
                        string jsonStr = JsonSerializer.Serialize(payload) + "\n";
                        byte[] buffer = Encoding.UTF8.GetBytes(jsonStr);

                        // 写入管道并立即刷新
                        await pipeClient.WriteAsync(buffer, 0, buffer.Length);
                        await pipeClient.FlushAsync();
                        LogHelper.WriteLog($"[CadSyncClient] SendUpdateComponentSpec 成功推送: handles={string.Join(",", handles)}, newSpec={newSpec}");
                    }
                }
                catch (Exception ex)
                {
                    // 记录管道未就绪或超时日志
                    LogHelper.WriteLog($"[CadSyncClient] SendUpdateComponentSpec 异常: {ex.Message}");
                }
            });
        }
    }

    /// <summary>
    /// CAD 端图纸尺寸提取响应数据载荷模型
    /// </summary>
    public class CadExtractDimensionsResponse
    {
        // 动作指令标识
        [JsonPropertyName("action")]
        public string? Action { get; set; }

        // 是否执行成功
        [JsonPropertyName("success")]
        public bool Success { get; set; }

        // 提取出的图纸尺寸实体集合
        [JsonPropertyName("items")]
        public List<DwgDimensionItem>? Items { get; set; }
    }
}
