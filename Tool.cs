using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Text.Json;
using ExcelAddInDemo.Controllers;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo
{
    /// <summary>
    /// 系统通用工具类，提供全局通用的路径获取、目录检索等工具方法
    /// </summary>
    public static class Tool
    {
        // 全局共享小驼峰 JSON 序列化选项（大小写不敏感，避免各窗体重复实例化）
        public static readonly JsonSerializerOptions JsonCamelCase = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true
        };

        // 全局共享带缩进的小驼峰 JSON 序列化选项（供配置文件持久化等易读场景复用）
        public static readonly JsonSerializerOptions JsonIndentedCamelCase = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = true
        };

        // 静态构造函数：注册全局程序集动态解析，确保在 CAD (acad.exe) 等外部宿主调用时能自动定位加载依赖 DLL
        static Tool()
        {
            try
            {
                // 挂载全局 AssemblyResolve 事件监听
                AppDomain.CurrentDomain.AssemblyResolve += CurrentDomain_AssemblyResolve;
            }
            catch { }
        }

        /// <summary>
        /// 全局程序集动态解析处理函数，优先从插件物理目录及应用基目录加载
        /// </summary>
        private static Assembly? CurrentDomain_AssemblyResolve(object? sender, ResolveEventArgs args)
        {
            try
            {
                // 提取缺失程序集的 DLL 文件名
                string dllName = new AssemblyName(args.Name).Name + ".dll";
                // 获取插件实际安装/运行物理目录
                string appDir = GetAppDirectory();
                if (!string.IsNullOrWhiteSpace(appDir))
                {
                    // 拼接插件目录下的目标路径
                    string target = Path.Combine(appDir, dllName);
                    if (File.Exists(target))
                    {
                        // 从插件目录动态加载
                        return Assembly.LoadFrom(target);
                    }
                }

                // 回退尝试从当前应用域基目录查找
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                if (!string.IsNullOrWhiteSpace(baseDir))
                {
                    // 拼接基目录下的目标路径
                    string target = Path.Combine(baseDir, dllName);
                    if (File.Exists(target))
                    {
                        // 从基目录动态加载
                        return Assembly.LoadFrom(target);
                    }
                }
            }
            catch { }
            return null;
        }

        /// <summary>
        /// 安全获取当前插件 DLL / XLL 文件所在的实际物理目录路径 (支持 publish 及 bin 输出目录)
        /// </summary>
        /// <returns>插件物理目录绝对路径，若无法获取则返回 BaseDirectory 兜底</returns>
        public static string GetAppDirectory()
        {
            string currentDir = "";

            // 1. 尝试从当前运行程序集的 Location 获取物理路径 (需安全校验防范内存加载引发的空路径异常)
            try
            {
                // 获取程序集 Location 绝对路径
                string asmLocation = Assembly.GetExecutingAssembly().Location;

                // 判断 Location 字符串有效性
                if (!string.IsNullOrWhiteSpace(asmLocation))
                {
                    // 提取所在的文件夹路径
                    currentDir = Path.GetDirectoryName(asmLocation) ?? "";
                }
            }
            catch { }

            // 2. 若 Location 为空 (例如打包内存加载情况)，尝试安全获取 Excel-DNA 的 XLL 文件物理路径
            if (string.IsNullOrWhiteSpace(currentDir))
            {
                try
                {
                    // 安全获取 XLL 文件的绝对物理路径 (不触发 JIT 强制加载 ExcelDna.Integration)
                    string? xllPath = ExcelDnaSafeAccessor.GetXllPath();

                    // 判断 XLL 路径有效性
                    if (!string.IsNullOrWhiteSpace(xllPath))
                    {
                        // 提取 XLL 文件所在的文件夹路径
                        currentDir = Path.GetDirectoryName(xllPath) ?? "";
                    }
                }
                catch { }
            }

            // 3. 若仍为空，再次兜底获取 AppDomain.CurrentDomain.BaseDirectory
            if (string.IsNullOrWhiteSpace(currentDir))
            {
                try
                {
                    // 获取当前应用域根目录
                    currentDir = AppDomain.CurrentDomain.BaseDirectory ?? "";
                }
                catch { }
            }

            // 返回最终确定的物理目录路径
            return currentDir;
        }

        /// <summary>
        /// 智能自适应解析元器件图纸库的物理基准根目录
        /// 优先级：1.配置文件显式路径 -> 2.当前活动工作簿同级及子目录 -> 3.插件根目录子目录 -> 4.全硬盘动态自愈探测
        /// </summary>
        /// <returns>已确认物理存在的图纸库绝对路径；若未找到则返回空字符串</returns>
        public static string ResolveComponentDwgBaseDirectory()
        {
            // 1. 优先读取 appsettings.json 中的用户显式配置
            try
            {
                // 获取当前生效的图纸匹配配置项
                string configuredDir = ConfigManager.Instance.Current?.ComponentParamMatch?.BaseDirectory ?? string.Empty;
                // 校验配置文本非空
                if (!string.IsNullOrWhiteSpace(configuredDir))
                {
                    // 若配置为相对路径则基于插件根目录解析为绝对路径
                    string fullConfigured = Path.IsPathRooted(configuredDir)
                        ? configuredDir
                        : Path.Combine(GetAppDirectory(), configuredDir);

                    // 校验配置文件指定的物理目录是否存在
                    if (Directory.Exists(fullConfigured))
                    {
                        return fullConfigured;
                    }
                }
            }
            catch { }

            // 2. 探测当前 Excel 活动工作簿同级及常见子目录
            try
            {
                // 安全获取 Excel-DNA 主程序实例
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                // 获取当前活动工作簿物理所在文件夹路径
                string? wbPath = app?.ActiveWorkbook?.Path as string;
                if (!string.IsNullOrWhiteSpace(wbPath) && Directory.Exists(wbPath))
                {
                    // 候选工作簿相关子目录清单
                    string[] wbSubCandidates = new[]
                    {
                        Path.Combine(wbPath, "BaseData", "新库"),
                        Path.Combine(wbPath, "新库"),
                        Path.Combine(wbPath, "BaseData"),
                        Path.Combine(wbPath, "图纸库"),
                        Path.Combine(wbPath, "DWG")
                    };

                    foreach (var cand in wbSubCandidates)
                    {
                        // 命中物理存在的目录立即返回
                        if (Directory.Exists(cand)) return cand;
                    }
                }
            }
            catch { }

            // 3. 探测插件自身安装根目录下的常见子目录
            string appDir = GetAppDirectory();
            if (!string.IsNullOrWhiteSpace(appDir))
            {
                // 候选插件内置图纸子目录清单
                string[] appSubCandidates = new[]
                {
                    Path.Combine(appDir, "BaseData", "新库"),
                    Path.Combine(appDir, "新库"),
                    Path.Combine(appDir, "BaseData"),
                    Path.Combine(appDir, "DwgLibrary")
                };

                foreach (var cand in appSubCandidates)
                {
                    // 命中物理存在的目录立即返回
                    if (Directory.Exists(cand)) return cand;
                }
            }

            // 4. 全盘符动态自愈扫描 (兼容历史开发环境，彻底消除绝对盘符依赖)
            try
            {
                // 动态枚举所有已就绪的本地固定磁盘 (如 C, D, E, F 等，自适应不写死)
                var drives = DriveInfo.GetDrives()
                    .Where(d => d.DriveType == DriveType.Fixed && d.IsReady)
                    .Select(d => d.RootDirectory.FullName);

                foreach (var drive in drives)
                {
                    // 候选典型基准库相对路径清单
                    string[] driveCandidates = new[]
                    {
                        Path.Combine(drive, "BaiduNetdiskWorkspace", "BaseData", "新库"),
                        Path.Combine(drive, "BaseData", "新库"),
                        Path.Combine(drive, "新库")
                    };

                    foreach (var cand in driveCandidates)
                    {
                        // 命中物理存在的目录立即返回
                        if (Directory.Exists(cand)) return cand;
                    }
                }
            }
            catch { }

            // 全部途径均未找到时安全返回空字符串
            return string.Empty;
        }

        /// <summary>
        /// 全局自适应解析指定 HTML 静态前端资源的物理绝对路径
        /// 优先级：插件运行目录 Resources -> 应用域基准目录 Resources -> 根目录向上回溯源码/发布目录 -> 根目录直接匹配
        /// 彻底消除对 @"E:\Ace\ExcelAddInCTtools\..." 或 @"d:\code\..." 等固定开发路径的硬编码依赖
        /// </summary>
        /// <param name="htmlFileName">HTML 文件名称 (如 finished_handover.html)</param>
        /// <returns>已确认物理存在的绝对路径；若未找到则返回标准推荐路径</returns>
        public static string ResolveHtmlResourcePath(string htmlFileName)
        {
            // 1. 获取当前插件的主程序集运行目录 (如 publish 或 bin/Debug/net48)
            string appDir = GetAppDirectory();
            // 2. 获取当前宿主应用域基准目录 (如 Excel 进程所在目录或临时目录)
            string baseDir = AppDomain.CurrentDomain.BaseDirectory ?? string.Empty;

            // 3. 构建多级高容错的候选查找路径列表
            var candidatePaths = new List<string>
            {
                // ① 插件根目录的 Resources 文件夹 (标准安装/发布结构: publish/Resources/xxx.html)
                Path.Combine(appDir, "Resources", htmlFileName),
                // ② 插件根目录下的 publish/Resources (从项目源码根目录启动或调试)
                Path.Combine(appDir, "publish", "Resources", htmlFileName),
                // ③ 插件根目录直接放置
                Path.Combine(appDir, htmlFileName),
                // ④ 应用域基准目录下的 Resources
                Path.Combine(baseDir, "Resources", htmlFileName),
                // ⑤ 应用域基准目录下的 publish/Resources
                Path.Combine(baseDir, "publish", "Resources", htmlFileName),
                // ⑥ 应用域基准目录直接放置
                Path.Combine(baseDir, htmlFileName),
                // ⑦ 当前工作目录下的 Resources
                Path.Combine(Directory.GetCurrentDirectory(), "Resources", htmlFileName)
            };

            // 4. 向上攀爬推导：在 VS/Rider 开发调试状态下，程序集输出在 bin/Debug/net48，需向上回溯至工程源码目录
            try
            {
                // 从 appDir 向上查找包含 Resources 目录的父级
                DirectoryInfo? currentDirInfo = new DirectoryInfo(appDir);
                // 最多向上攀爬 4 级目录
                for (int depth = 0; depth < 4 && currentDirInfo != null; depth++)
                {
                    // 构造父级 Resources 候选路径
                    string candidateInParent = Path.Combine(currentDirInfo.FullName, "Resources", htmlFileName);
                    // 去重加入候选集
                    if (!candidatePaths.Contains(candidateInParent))
                    {
                        // 登记父级 Resources 路径
                        candidatePaths.Add(candidateInParent);
                    }
                    // 构造父级 publish/Resources 候选路径
                    string candidateInParentPublish = Path.Combine(currentDirInfo.FullName, "publish", "Resources", htmlFileName);
                    // 去重加入候选集
                    if (!candidatePaths.Contains(candidateInParentPublish))
                    {
                        // 登记父级 publish/Resources 路径
                        candidatePaths.Add(candidateInParentPublish);
                    }
                    // 向上迈进一级
                    currentDirInfo = currentDirInfo.Parent;
                }
            }
            catch { }

            // 5. 遍历各候选路径，返回首个物理存在的文件绝对路径
            foreach (var candidate in candidatePaths)
            {
                // 校验路径非空且文件真实存在
                if (!string.IsNullOrWhiteSpace(candidate) && File.Exists(candidate))
                {
                    // 返回规范化绝对路径
                    return Path.GetFullPath(candidate);
                }
            }

            // 6. 若未找到已存在文件，则返回标准推荐规范路径 (优先 appDir/Resources)
            return Path.Combine(appDir, "Resources", htmlFileName);
        }

        // 缓存当前进程中用户自定义的数据存储目录
        private static string? _customDataDirectoryCache = null;

        // 缓存当前进程中用户自定义的新建项目默认存储目录
        private static string? _defaultProjectDirectoryCache = null;

        // 厂商/套件公共根目录名称 --硬编码: 套件根目录--
        // 套件公共根目录名称 --硬编码: 套件根目录--
        public const string SuiteRootFolderName = "XingRen";

        // 双端共享配置子目录名称 --硬编码: 共享配置目录--
        private const string SharedConfigFolderName = "Shared";

        // 本插件专属应用目录名称 --硬编码: 插件应用目录--
        public const string AppFolderName = "XR成套报价";

        // 全局引导配置文件的默认文件名 --硬编码: 全局引导文件名--
        private const string GlobalConfigFileName = "global_config.json";

        // 线程同步锁对象，确保多线程下读写配置安全
        private static readonly object _configLock = new object();

        /// <summary>
        /// 获取存储在用户 AppData 漫游目录下的全局引导配置文件全路径
        /// </summary>
        /// <returns>全局引导配置文件绝对路径</returns>
        public static string GetGlobalConfigFilePath()
        {
            // 获取 Windows 系统当前用户的 Roaming AppData 路径
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            // 拼接套件公共共享配置文件夹路径 (%APPDATA%\XingRen\Shared)
            string folder = Path.Combine(appData, SuiteRootFolderName, SharedConfigFolderName);
            // 若配置目录不存在则自动创建
            if (!Directory.Exists(folder))
            {
                // 创建目录
                Directory.CreateDirectory(folder);
            }
            // 返回 global_config.json 完整文件路径
            return Path.Combine(folder, GlobalConfigFileName);
        }

        /// <summary>
        /// 首次运行时初始化统一公共共享目录并将安装包 defaults 中的默认模板按需播种过去（不覆盖已有文件）
        /// </summary>
        public static void EnsureSharedDefaultsSeeded()
        {
            try
            {
                // 1. 探测或初始化 global_config.json 中的 customDataDirectory
                string customDataDir = GetCustomDataDirectoryFromGlobalConfig();
                if (string.IsNullOrWhiteSpace(customDataDir))
                {
                    // 默认统一共享数据目录：%APPDATA%\XingRen\Shared\SharedData --硬编码: 默认共享数据目录--
                    string defaultSharedDir = Path.Combine(
                        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                        SuiteRootFolderName, SharedConfigFolderName, "SharedData");
                    // 保存至 global_config.json（保留原有默认项目目录）
                    SetCustomDataDirectory(defaultSharedDir);
                    customDataDir = defaultSharedDir;
                }

                // 确保共享数据目录物理存在
                if (!Directory.Exists(customDataDir)) Directory.CreateDirectory(customDataDir);

                // 2. 扫描安装包 {app}\data\defaults 与 {app}\data 按需补拷缺失模板（绝不覆盖）
                string appDir = GetAppDirectory();
                string[] srcDirs = new string[]
                {
                    Path.Combine(appDir, "data", "defaults"),
                    Path.Combine(appDir, "data")
                };
                // 共享默认模板清单（与安装包 Defaults 目录保持 1:1 对齐，共 17 项）--硬编码: 共享默认模板文件--
                string[] seedFiles = new string[]
                {
                    "ebox_export_config.json",
                    "special_keywords_config.json",
                    "personal_components.db",
                    "formula_fee_settings.json",
                    "ComponentGroupRules.json",
                    "ModelParserConfig.json",
                    "quotation_rules.json",
                    "cabinet_pipeline_rules.json",
                    "distribution_name_sort.json",
                    "smart_input_config.json",
                    "online_price_config.json",
                    "target_price_adjust_config.json",
                    "smart_components.json",
                    "cloud_schemes.json",
                    "component_match_filter_config.json",
                    "cross_sheet_find_prefs.json",
                    "EnterpriseSettings.json"
                };

                foreach (string fileName in seedFiles)
                {
                    string destPath = Path.Combine(customDataDir, fileName);
                    if (File.Exists(destPath)) continue;
                    // 查找首个存在的模板源并单向复制
                    foreach (string srcDir in srcDirs)
                    {
                        string srcPath = Path.Combine(srcDir, fileName);
                        if (File.Exists(srcPath))
                        {
                            File.Copy(srcPath, destPath, false);
                            break;
                        }
                    }
                }
            }
            catch
            {
                // 播种异常静默处理，不阻断插件加载
            }
        }

        /// <summary>
        /// 从全局引导配置文件中读取用户自定义设置的数据目录路径
        /// </summary>
        /// <returns>用户自定义的数据目录路径，若未配置则返回空字符串</returns>
        public static string GetCustomDataDirectoryFromGlobalConfig()
        {
            // 加锁保护多线程并发读取
            lock (_configLock)
            {
                // 如果内存已有缓存且非空，直接返回内存缓存
                if (!string.IsNullOrWhiteSpace(_customDataDirectoryCache))
                {
                    return _customDataDirectoryCache;
                }
                try
                {
                    // 获取全局配置文件物理路径
                    string configPath = GetGlobalConfigFilePath();
                    // 校验配置文件是否存在
                    if (File.Exists(configPath))
                    {
                        // 读取全局配置文件文本
                        string json = File.ReadAllText(configPath);
                        // 解析 JSON 根元素
                        using var doc = JsonDocument.Parse(json);
                        // 提取 customDataDirectory 属性
                        if (doc.RootElement.TryGetProperty("customDataDirectory", out var prop))
                        {
                            // 读取配置的目录字符串
                            string? dir = prop.GetString();
                            // 校验配置路径有效性
                            if (!string.IsNullOrWhiteSpace(dir))
                            {
                                // 缓存并返回
                                _customDataDirectoryCache = dir;
                                return dir;
                            }
                        }
                    }
                }
                catch
                {
                    // 容错处理，读取异常时不影响正常流程
                }
                // 未设置则返回空字符串
                return string.Empty;
            }
        }

        /// <summary>
        /// 从全局引导配置文件中读取用户设置的新建项目默认保存目录
        /// </summary>
        /// <returns>配置的项目默认目录路径，若未设置则返回空字符串</returns>
        public static string GetDefaultProjectDirectoryFromGlobalConfig()
        {
            // 加锁保护并发安全
            lock (_configLock)
            {
                // 优先从内存缓存中读取
                if (!string.IsNullOrWhiteSpace(_defaultProjectDirectoryCache))
                {
                    return _defaultProjectDirectoryCache;
                }
                try
                {
                    // 获取全局配置文件物理路径
                    string configPath = GetGlobalConfigFilePath();
                    // 检查配置文件是否存在
                    if (File.Exists(configPath))
                    {
                        // 读取全局配置文件文本
                        string json = File.ReadAllText(configPath);
                        // 解析 JSON 文档
                        using var doc = JsonDocument.Parse(json);
                        // 提取 defaultProjectDirectory 节点
                        if (doc.RootElement.TryGetProperty("defaultProjectDirectory", out var prop))
                        {
                            // 提取目录字符串
                            string? dir = prop.GetString();
                            // 校验非空
                            if (!string.IsNullOrWhiteSpace(dir))
                            {
                                // 缓存并返回
                                _defaultProjectDirectoryCache = dir;
                                return dir;
                            }
                        }
                    }
                }
                catch
                {
                    // 异常容错处理
                }
                // 未设置时返回空字符串
                return string.Empty;
            }
        }

        /// <summary>
        /// 获取当前生效的新建项目默认保存目录 (若用户已配置且存在则返回配置路径，否则回退到用户桌面)
        /// </summary>
        /// <returns>有效的新建项目保存物理路径</returns>
        public static string GetDefaultProjectDirectory()
        {
            // 1. 尝试从全局配置中读取用户自定义的新建项目目录
            string customDir = GetDefaultProjectDirectoryFromGlobalConfig();
            // 2. 校验配置路径是否非空有效
            if (!string.IsNullOrWhiteSpace(customDir))
            {
                try
                {
                    // 若目录不存在则自动尝试创建
                    if (!Directory.Exists(customDir))
                    {
                        Directory.CreateDirectory(customDir);
                    }
                    // 返回用户配置的新建项目保存目录
                    return customDir;
                }
                catch
                {
                    // 若配置路径不可用 (如拔除的移动硬盘或失效网络路径)，自动回退
                }
            }
            // 3. 兜底回退：返回 Windows 当前用户的桌面路径
            return Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
        }

        /// <summary>
        /// 设置并原子持久化全局配置（包含数据共享目录与新建项目默认保存目录）
        /// </summary>
        /// <param name="customDataDir">CAD/Excel 共享数据目录</param>
        /// <param name="defaultProjectDir">新建项目默认保存目录</param>
        /// <returns>保存是否成功</returns>
        public static bool SaveGlobalSettings(string customDataDir, string defaultProjectDir)
        {
            // 加锁保护多线程并发写操作
            lock (_configLock)
            {
                try
                {
                    // 清理并修剪数据目录字符串
                    string cleanDataDir = (customDataDir ?? "").Trim();
                    // 清理并修剪项目保存目录字符串
                    string cleanProjectDir = (defaultProjectDir ?? "").Trim();

                    // 更新内存缓存
                    _customDataDirectoryCache = cleanDataDir;
                    _defaultProjectDirectoryCache = cleanProjectDir;

                    // 获取全局配置文件物理路径
                    string configPath = GetGlobalConfigFilePath();
                    // 构造包含两个维度的配置字典实体
                    var configObj = new Dictionary<string, string>
                    {
                        { "customDataDirectory", cleanDataDir },
                        { "defaultProjectDirectory", cleanProjectDir }
                    };

                    // 序列化为缩进格式的 JSON 字符串
                    string json = JsonSerializer.Serialize(configObj, new JsonSerializerOptions { WriteIndented = true });
                    // 覆盖写入物理文件
                    File.WriteAllText(configPath, json);

                    // 如果指定了有效的新数据目录，确保目录存在并自动同步基础配置文件
                    if (!string.IsNullOrWhiteSpace(cleanDataDir))
                    {
                        // 校验并创建目标数据目录
                        if (!Directory.Exists(cleanDataDir))
                        {
                            Directory.CreateDirectory(cleanDataDir);
                        }
                        // 获取安装目录下的默认 data 目录
                        string defaultDataDir = Path.Combine(GetAppDirectory(), "data");
                        // 若默认目录存在且与新目录不是同一路径，自动同步 JSON 文件
                        if (Directory.Exists(defaultDataDir) && !string.Equals(Path.GetFullPath(defaultDataDir), Path.GetFullPath(cleanDataDir), StringComparison.OrdinalIgnoreCase))
                        {
                            // 遍历旧目录所有 json 配置文件
                            foreach (string file in Directory.GetFiles(defaultDataDir, "*.json"))
                            {
                                // 提取文件名
                                string fileName = Path.GetFileName(file);
                                // 计算目标保存路径
                                string destFile = Path.Combine(cleanDataDir, fileName);
                                // 仅在目标文件不存在时复制，保护既有配置
                                if (!File.Exists(destFile))
                                {
                                    File.Copy(file, destFile, false);
                                }
                            }
                        }
                    }

                    // 如果指定了有效的新建项目目录，确保目录存在
                    if (!string.IsNullOrWhiteSpace(cleanProjectDir) && !Directory.Exists(cleanProjectDir))
                    {
                        // 自动创建新建项目目录
                        Directory.CreateDirectory(cleanProjectDir);
                    }

                    // 全部操作完成返回成功
                    return true;
                }
                catch (Exception ex)
                {
                    // 记录保存异常日志
                    LogHelper.WriteLog($"[Tool] SaveGlobalSettings 异常: {ex.Message}");
                    return false;
                }
            }
        }

        /// <summary>
        /// 设置并持久化用户自定义的数据配置存储目录，同时完成新目录基础文件同步（向后兼容保留）
        /// </summary>
        /// <param name="targetDir">目标自定义数据目录路径</param>
        /// <returns>是否设置成功</returns>
        public static bool SetCustomDataDirectory(string targetDir)
        {
            // 读取现有的项目默认目录，避免覆盖丢失
            string currentProjDir = GetDefaultProjectDirectoryFromGlobalConfig();
            // 调用统一的原子持久化方法
            return SaveGlobalSettings(targetDir, currentProjDir);
        }

        /// <summary>
        /// 获取当前插件运行目录下的 data 专属数据与配置存储目录路径 (支持自定义目录优先)
        /// </summary>
        /// <returns>插件有效数据配置专属目录全路径</returns>
        public static string GetAppDataDirectory()
        {
            // 1. 优先尝试获取用户在全局配置或企业设置中指定的自定义目录
            string customDir = GetCustomDataDirectoryFromGlobalConfig();
            // 判断自定义目录是否非空有效
            if (!string.IsNullOrWhiteSpace(customDir))
            {
                try
                {
                    // 若配置的文件夹尚不存在则自动创建
                    if (!Directory.Exists(customDir))
                    {
                        // 创建目标文件夹
                        Directory.CreateDirectory(customDir);
                    }
                    // 返回用户自定义的共享数据目录
                    return customDir;
                }
                catch
                {
                    // 若自定义目录访问异常 (如网络驱动器脱机或权限不足)，自动降级回退到默认目录
                }
            }

            // 2. 回退机制：获取插件当前运行的根物理目录
            string appDir = GetAppDirectory();

            // 拼接插件目录下的 data 专用数据与配置文件保存目录
            string appDataDir = Path.Combine(appDir, "data");

            // 检查文件夹是否存在，不存在则自动创建
            if (!Directory.Exists(appDataDir))
            {
                // 创建 data 文件夹
                Directory.CreateDirectory(appDataDir);
            }

            // 返回 data 目录全路径
            return appDataDir;
        }

        /// <summary>
        /// 获取统一归口的用户漫游数据目录 (%APPDATA%\XingRen\XR成套报价) 或其子路径
        /// </summary>
        public static string GetUserDataDirectory(params string[] subPaths)
        {
            // 拼接套件与 XR成套报价 专属漫游数据目录
            string baseDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                SuiteRootFolderName,
                AppFolderName);
            // 逐段拼接可选子路径并确保目录存在
            string target = CombineSubPaths(baseDir, subPaths);
            if (!Directory.Exists(target)) Directory.CreateDirectory(target);
            return target;
        }

        /// <summary>
        /// 获取统一归口的本机应用缓存目录 (%LOCALAPPDATA%\XingRen\XR成套报价) 或其子路径
        /// </summary>
        public static string GetLocalDataDirectory(params string[] subPaths)
        {
            // 拼接套件与 XR成套报价 专属本机缓存目录（避免触发网盘同步）
            string baseDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                SuiteRootFolderName,
                AppFolderName);
            // 逐段拼接可选子路径并确保目录存在
            string target = CombineSubPaths(baseDir, subPaths);
            if (!Directory.Exists(target)) Directory.CreateDirectory(target);
            return target;
        }

        /// <summary>
        /// 合并基准目录与可选子路径数组
        /// </summary>
        private static string CombineSubPaths(string baseDir, string[] subPaths)
        {
            // 未传入子路径时直接返回基准目录
            if (subPaths == null || subPaths.Length == 0) return baseDir;
            string current = baseDir;
            // 逐段合并非空子目录
            foreach (string seg in subPaths)
            {
                if (!string.IsNullOrWhiteSpace(seg)) current = Path.Combine(current, seg);
            }
            return current;
        }

        /// <summary>
        /// 获取统一的本地 WebView2 用户运行环境缓存目录 (固定位于 LocalApplicationData，严禁污染用户业务配置或网盘同步盘)
        /// </summary>
        /// <param name="subFolderName">可选子目录名，默认使用统一的 WebView2Data</param>
        /// <returns>可安全读写的系统本地缓存物理绝对路径</returns>
        public static string GetWebView2UserDataFolder(string subFolderName = "WebView2Data")
        {
            // 1. 获取统一归口的系统本地缓存目录 (%LOCALAPPDATA%\XingRen\XR成套报价)
            string targetFolder = string.IsNullOrWhiteSpace(subFolderName) ? "WebView2Data" : subFolderName;
            // 2. 拼接并返回自动创建后的子目录物理路径
            return GetLocalDataDirectory(targetFolder);
        }

        /// <summary>
        /// 提取定义名称中的纯标识文本 (清理可能存在的工作表前缀、单引号、等号与空格)
        /// </summary>
        /// <param name="rawName">原始定义名称字符串</param>
        /// <returns>清洗后的纯定义名称标识</returns>
        public static string ExtractCleanNameStr(string rawName)
        {
            // 校验入参有效性
            if (string.IsNullOrWhiteSpace(rawName)) return string.Empty;
            string clean = rawName;
            // 剔除可能包含的工作表前缀 (例如 '分类1'!Cab_Sum_1 -> Cab_Sum_1)
            if (clean.Contains("!"))
            {
                // 提取感叹号之后的纯名称标识
                clean = clean.Substring(clean.IndexOf("!") + 1);
            }
            // 修剪首尾可能存在的单引号、等号、空格与双引号
            return clean.Trim('\'', '=', ' ', '"');
        }

        /// <summary>
        /// 从定义名称全名中安全解析提取箱柜序号数字 (支持 Cab_Sum_ / Cab_Det_ / Cab_Subsum_ / Cab_Tolsum_)
        /// </summary>
        /// <param name="fullName">定义名称全称</param>
        /// <param name="sumPrefix">汇总行前缀 (可选)</param>
        /// <param name="detPrefix">信息行前缀 (可选)</param>
        /// <param name="subsumPrefix">小计行前缀 (可选)</param>
        /// <param name="tolsumPrefix">总计行前缀 (可选)</param>
        /// <returns>提取出的箱柜数字序号，失败返回 0</returns>
        public static int ExtractIndexFromName(string fullName, string? sumPrefix = null, string? detPrefix = null, string? subsumPrefix = null, string? tolsumPrefix = null)
        {
            // 校验输入字符串是否为空
            if (string.IsNullOrWhiteSpace(fullName)) return 0;

            // 提取或回退默认前缀 (复用 CabinetPrefixConfig 值类型)
            var currentPrefixes = CabinetPrefixConfig.Current;
            sumPrefix = sumPrefix ?? currentPrefixes.SumPrefix;
            detPrefix = detPrefix ?? currentPrefixes.DetPrefix;
            subsumPrefix = subsumPrefix ?? currentPrefixes.SubsumPrefix;
            tolsumPrefix = tolsumPrefix ?? currentPrefixes.TolsumPrefix;

            // 清理可能存在的工作表前缀与单引号/等号
            string cleanName = ExtractCleanNameStr(fullName);

            // 遍历 4 个前缀进行匹配提取序号
            string[] prefixes = new[] { sumPrefix, detPrefix, subsumPrefix, tolsumPrefix };
            foreach (var prefix in prefixes)
            {
                // 若匹配以前缀开头
                if (!string.IsNullOrEmpty(prefix) && cleanName.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                {
                    // 截取前缀后的数字文本
                    string numStr = cleanName.Substring(prefix.Length);
                    // 解析数字
                    if (int.TryParse(numStr, out int k)) return k;
                }
            }

            // 未匹配到返回 0
            return 0;
        }

        /// <summary>
        /// 动态平移公式表达式中的相对行号，并解析动态宏（如 [器件首行]）为实际物理行号
        /// 遵循规范：公式中的相对行号 1~10 分别严格对应计费区各行：
        /// 1 对应 feeStartRow (计费首行，如辅材)，2 对应 feeStartRow + 1 (如箱体)，以此类推，绝不连接到上一行
        /// </summary>
        /// <param name="formula">待平移的公式字符串</param>
        /// <param name="feeStartRow">箱柜计费区起始实际物理行号 (feeStartRow)</param>
        /// <param name="compStartRow">元器件起始物理行号 (依据规则 6: Cab_Det + 2，默认 0)</param>
        /// <returns>平移修正后的公式字符串</returns>
        public static string TransformFormulaRowOffset(string formula, int feeStartRow, int compStartRow = 0)
        {
            // 校验公式格式是否以等号开头
            if (string.IsNullOrWhiteSpace(formula) || !formula.StartsWith("=")) return formula;

            // 1. 正则匹配公式中的单元格引用与行号 (如 F1, G1, B1, H1, K1, F2, G2, H3, H4 等)
            // 公式内部 1~10 计费区相对行号映射规范:
            // 行号 1 严格映射为 feeStartRow (计费首行，例如辅材本行)
            // 行号 2 严格映射为 feeStartRow + 1 (计费第 2 行，例如箱体本行)
            // 行号 rowNum 映射为 feeStartRow + (rowNum - 1)
            string transformed = System.Text.RegularExpressions.Regex.Replace(formula, @"([A-Z]+)(\d+)", match =>
            {
                string col = match.Groups[1].Value;
                if (int.TryParse(match.Groups[2].Value, out int rowNum))
                {
                    // 若模板中行号在 1~10 之间，严格按 feeStartRow + (rowNum - 1) 计算
                    if (rowNum >= 1 && rowNum <= 10)
                    {
                        // 计算实际物理行号 (如 rowNum=1 时即 feeStartRow，绝不连到上一行)
                        int realRow = feeStartRow + (rowNum - 1);
                        return $"{col}{realRow}";
                    }
                }
                return match.Value;
            });

            // 2. 解析 [器件首行] 宏占位符: 替换为当前箱柜实际元器件起始物理行号 (规则 6: Cab_Det + 2)
            if (compStartRow > 0 && transformed.Contains("[器件首行]"))
            {
                // 正则容错替换 [器件首行] (允许内部空白) 为实际物理行号
                transformed = System.Text.RegularExpressions.Regex.Replace(
                    transformed,
                    @"\[\s*器件首行\s*\]",
                    compStartRow.ToString());
            }

            return transformed;
        }

        /// <summary>
        /// 将计费公式配置项集合转换为可直接批量写入 Excel 的二维数据矩阵 (规则 6 & 规则 7)
        /// </summary>
        /// <param name="items">公式配置项列表</param>
        /// <param name="cabDetRow">箱柜信息行物理行号 (Cab_Det)</param>
        /// <param name="subsumRow">计费小计起始物理行号 (Cab_Subsum)</param>
        /// <param name="compStartRow">元器件起始物理行号</param>
        /// <param name="compEndRow">元器件终止物理行号</param>
        /// <param name="totalCols">输出矩阵总列数 (默认 17 列，对应 A 列至 Q 列)</param>
        /// <param name="cabSumRow">可选的对应顶部汇总行行号 (用于总计行数量联动)</param>
        /// <param name="preservedTolQty">可选的原总计行数量 (数值或公式，优先继承保留)</param>
        /// <returns>构建完成的二维数据与公式矩阵</returns>
        public static object[,] BuildFeeMatrix(
            List<FormulaItemModel> items,
            int cabDetRow,
            int subsumRow,
            int compStartRow,
            int compEndRow,
            int totalCols = 17,
            int cabSumRow = 0,
            object? preservedTolQty = null)
        {
            // 若入参为空，返回空矩阵
            if (items == null || items.Count == 0) return new object[0, 0];

            int n = items.Count;
            // 构建 N 行 totalCols 列的二维数据矩阵
            object[,] feeMatrix = new object[n, totalCols];

            // 遍历每个配置项逐行转换
            for (int i = 0; i < n; i++)
            {
                var item = items[i];

                // A 列 (索引 0): 序号处理
                if (item.No == "总计" || i == n - 1)
                {
                    // 总计行标记为“总计”
                    feeMatrix[i, 0] = "总计";
                }
                else if (item.No == "[序号]" || string.IsNullOrWhiteSpace(item.No))
                {
                    // 动态序号公式: =ROW()-ROW(A${cabDetRow+1})
                    feeMatrix[i, 0] = $"=ROW()-ROW(A${cabDetRow + 1})";
                }
                else if (item.No.StartsWith("="))
                {
                    // 自定义公式
                    feeMatrix[i, 0] = item.No;
                }
                else
                {
                    // 普通文本序号
                    feeMatrix[i, 0] = item.No;
                }

                // B 列 (索引 1): 元件/费用名称
                feeMatrix[i, 1] = item.Name ?? string.Empty;

                // C 列 (索引 2): 规格型号
                feeMatrix[i, 2] = item.Model ?? string.Empty;

                // D 列 (索引 3): 生产厂家
                feeMatrix[i, 3] = item.Manufacturer ?? string.Empty;

                // E 列 (索引 4): 单位
                feeMatrix[i, 4] = item.Unit ?? string.Empty;

                // F 列 (索引 5): 数量处理 (方案 3: 保护原总计行台数，空时自动联动汇总行 =F{cabSumRow})
                bool isTolsumRow = (i == n - 1 || item.No == "总计");
                if (isTolsumRow)
                {
                    // 优先级 1: 优先采用继承保留的原总计行公式或数值 (杜绝调费清空台数)
                    if (preservedTolQty != null && !string.IsNullOrWhiteSpace(Convert.ToString(preservedTolQty)))
                    {
                        feeMatrix[i, 5] = preservedTolQty;
                    }
                    // 优先级 2: 若模板总计行显式配置了公式或数值，按配置解析转换
                    else if (!string.IsNullOrEmpty(item.Quantity))
                    {
                        if (item.Quantity.StartsWith("="))
                            feeMatrix[i, 5] = TransformFormulaRowOffset(item.Quantity, subsumRow, compStartRow);
                        else
                            feeMatrix[i, 5] = item.Quantity;
                    }
                    // 优先级 2 (续): 若无原值且模板为空，但存在顶部汇总行，自动生成联动公式 =F{cabSumRow}
                    else if (cabSumRow > 0)
                    {
                        feeMatrix[i, 5] = $"=F{cabSumRow}";
                    }
                    // 优先级 3: 最终兜底为 1 台，绝不留空
                    else
                    {
                        feeMatrix[i, 5] = 1;
                    }
                }
                else
                {
                    // 非总计行普通处理: 支持公式行号平移及 [器件首行] 宏解析
                    if (!string.IsNullOrEmpty(item.Quantity))
                    {
                        if (item.Quantity.StartsWith("="))
                            feeMatrix[i, 5] = TransformFormulaRowOffset(item.Quantity, subsumRow, compStartRow);
                        else
                            feeMatrix[i, 5] = item.Quantity;
                    }
                    else
                    {
                        feeMatrix[i, 5] = string.Empty;
                    }
                }

                // G 列 (索引 6): 单价 (支持公式行号平移及 [器件首行] 宏解析)
                if (!string.IsNullOrEmpty(item.Price))
                {
                    if (item.Price.StartsWith("="))
                        feeMatrix[i, 6] = TransformFormulaRowOffset(item.Price, subsumRow, compStartRow);
                    else
                        feeMatrix[i, 6] = item.Price;
                }
                else
                {
                    feeMatrix[i, 6] = string.Empty;
                }

                // H 列 (索引 7): 销售总价公式转换
                if (!string.IsNullOrEmpty(item.TotalPriceFormula))
                {
                    if (item.TotalPriceFormula == "[总价小计]")
                    {
                        // 动态汇总元器件销售总价区域 (从表头总价行到小计上一行，防首行上方插行漏算并保留两位小数)
                        feeMatrix[i, 7] = $"=ROUND(SUM(H{compStartRow - 1}:INDEX(H:H,ROW()-1)),2)";
                    }
                    else if (item.TotalPriceFormula.StartsWith("="))
                    {
                        // 相对公式平移及 [器件首行] 宏解析
                        feeMatrix[i, 7] = TransformFormulaRowOffset(item.TotalPriceFormula, subsumRow, compStartRow);
                    }
                    else
                    {
                        feeMatrix[i, 7] = item.TotalPriceFormula;
                    }
                }
                else
                {
                    feeMatrix[i, 7] = string.Empty;
                }

                // I 列 (索引 8): 备注 (保留空字符串)
                feeMatrix[i, 8] = string.Empty;

                // J 列 (索引 9): 成本单价 (支持公式行号平移及 [器件首行] 宏解析)
                if (!string.IsNullOrEmpty(item.CostPrice))
                {
                    if (item.CostPrice.StartsWith("="))
                        feeMatrix[i, 9] = TransformFormulaRowOffset(item.CostPrice, subsumRow, compStartRow);
                    else
                        feeMatrix[i, 9] = item.CostPrice;
                }
                else
                {
                    feeMatrix[i, 9] = string.Empty;
                }

                // K 列 (索引 10): 成本总价公式转换
                if (!string.IsNullOrEmpty(item.CostTotalPriceFormula))
                {
                    if (item.CostTotalPriceFormula == "[成本总价小计]")
                    {
                        // 动态汇总元器件成本总价区域 (自适应插入行并保留两位小数)
                        feeMatrix[i, 10] = $"=ROUND(SUM(K{compStartRow - 1}:INDEX(K:K,ROW()-1)),2)";
                    }
                    else if (item.CostTotalPriceFormula.StartsWith("="))
                    {
                        // 相对成本公式平移及 [器件首行] 宏解析
                        feeMatrix[i, 10] = TransformFormulaRowOffset(item.CostTotalPriceFormula, subsumRow, compStartRow);
                    }
                    else
                    {
                        feeMatrix[i, 10] = item.CostTotalPriceFormula;
                    }
                }
                else
                {
                    feeMatrix[i, 10] = string.Empty;
                }

                // L 列 (索引 11): 系数 (加价/报出系数，支持公式行号平移及 [器件首行] 宏解析)
                if (totalCols > 11)
                {
                    // 若配置了系数属性
                    if (!string.IsNullOrEmpty(item.Coefficient))
                    {
                        // 若以等号开头，进行相对行号偏移转换与参数宏解析
                        if (item.Coefficient.StartsWith("="))
                            feeMatrix[i, 11] = TransformFormulaRowOffset(item.Coefficient, subsumRow, compStartRow);
                        else
                            feeMatrix[i, 11] = item.Coefficient;
                    }
                    else
                    {
                        // 无配置默认为空串
                        feeMatrix[i, 11] = string.Empty;
                    }
                }

                // M 列 (索引 12): 表价 (官方表价/面价，支持公式行号平移及 [器件首行] 宏解析)
                if (totalCols > 12)
                {
                    // 若配置了表价属性
                    if (!string.IsNullOrEmpty(item.MarkedPrice))
                    {
                        // 若以等号开头，进行相对行号偏移转换与参数宏解析
                        if (item.MarkedPrice.StartsWith("="))
                            feeMatrix[i, 12] = TransformFormulaRowOffset(item.MarkedPrice, subsumRow, compStartRow);
                        else
                            feeMatrix[i, 12] = item.MarkedPrice;
                    }
                    else
                    {
                        // 无配置默认为空串
                        feeMatrix[i, 12] = string.Empty;
                    }
                }

                // 若有超过 16 列的输出，Q 列 (索引 16): 类别
                if (totalCols > 16)
                {
                    feeMatrix[i, 16] = item.Category ?? string.Empty;
                }
            }

            // 返回构建完成的二维矩阵
            return feeMatrix;
        }

        /// <summary>
        /// 构建元器件区域的二维公式与数据矩阵 (17 列，覆盖 A 列至 Q 列)
        /// 遵循规则 6 与规则 7，并根据要求动态填充 F、G、H、J、K、L、N、Q 列的自适应空行判断公式
        /// </summary>
        /// <param name="compStartRow">元器件起始物理行号</param>
        /// <param name="compEndRow">元器件终止物理行号</param>
        /// <param name="cabDetRow">箱柜明细信息行物理行号 (用于 A 列序号偏移)</param>
        /// <param name="totalCols">矩阵总列数 (默认 17 列，对应 A 列至 Q 列)</param>
        /// <param name="components">可选的已有元器件实体数据列表</param>
        /// <returns>构建完成的元器件二维数据与公式矩阵</returns>
        public static object[,] BuildComponentRowsMatrix(
            int compStartRow,
            int compEndRow,
            int cabDetRow,
            int totalCols = 17,
            List<Models.ComponentItem>? components = null)
        {
            // 校验行号区间有效性
            if (compEndRow < compStartRow || compStartRow <= 0) return new object[0, 0];

            int rowCount = compEndRow - compStartRow + 1;
            // 确保总列数至少为 17 列
            int cols = Math.Max(totalCols, 17);
            object[,] matrix = new object[rowCount, cols];

            // 遍历元器件区域每一行填充数据与自适应公式
            for (int r = 0; r < rowCount; r++)
            {
                // 当前单元格的绝对物理行号
                int currPhysicalRow = compStartRow + r;

                // A 列 (索引 0): 动态序号公式
                matrix[r, 0] = $"=ROW()-ROW(A${cabDetRow + 1})";

                // B 列 (索引 1): 元件名称
                string name = string.Empty;
                // C 列 (索引 2): 规格型号
                string spec = string.Empty;
                // D 列 (索引 3): 生产厂家
                string mfr = string.Empty;
                // E 列 (索引 4): 计量单位
                string unit = string.Empty;
                // M 列 (索引 12): 面价/基准价
                object mVal = string.Empty;

                // 若传入了元器件实体且当前行索引在范围内
                if (components != null && r < components.Count)
                {
                    var comp = components[r];
                    name = comp.Name ?? string.Empty;
                    spec = comp.Specification ?? string.Empty;
                    mfr = comp.Manufacturer ?? string.Empty;
                    // 优先使用实体自带的有效计量单位，无单位时兜底填入"只"
                    unit = !string.IsNullOrWhiteSpace(comp.Unit) ? comp.Unit : "只";
                    // 若单价大于 0 则赋给面价值
                    if (comp.UnitPrice > 0) mVal = comp.UnitPrice;
                }

                matrix[r, 1] = name;
                matrix[r, 2] = spec;
                matrix[r, 3] = mfr;
                // 若单位有效非空则直接写入具体单位，否则写入自适应公式: 若B与C均为空则显示空，否则默认"只" --硬编码: 默认元器件单位--
                matrix[r, 4] = !string.IsNullOrWhiteSpace(unit)
                    ? (object)unit
                    : $"=IF(AND(B{currPhysicalRow}=\"\",C{currPhysicalRow}=\"\"),\"\",\"只\")";

                // F 列 (索引 5): 数量 (若有实体按真实数量赋值，否则采用空行自适应公式)
                if (components != null && r < components.Count)
                {
                    decimal qty = components[r].Quantity > 0 ? components[r].Quantity : 1;
                    matrix[r, 5] = qty;
                }
                else
                {
                    matrix[r, 5] = $"=IF(AND(B{currPhysicalRow}=\"\",C{currPhysicalRow}=\"\"),\"\",1)";
                }

                // G 列 (索引 6): 销售单价 =IF(AND(B{row}="",C{row}=""),"",ROUND(M{row}*L{row}*N{row},2))
                matrix[r, 6] = $"=IF(AND(B{currPhysicalRow}=\"\",C{currPhysicalRow}=\"\"),\"\",ROUND(M{currPhysicalRow}*L{currPhysicalRow}*N{currPhysicalRow},2))";

                // H 列 (索引 7): 销售总价 =IF(AND(B{row}="",C{row}=""),"",ROUND(F{row}*G{row},2))
                matrix[r, 7] = $"=IF(AND(B{currPhysicalRow}=\"\",C{currPhysicalRow}=\"\"),\"\",ROUND(F{currPhysicalRow}*G{currPhysicalRow},2))";

                // I 列 (索引 8): 备注 (若传入元器件包含备注则安全回写，否则保留空字符串)
                matrix[r, 8] = (components != null && r < components.Count && !string.IsNullOrWhiteSpace(components[r].Remark))
                    ? components[r].Remark
                    : string.Empty;

                // J 列 (索引 9): 成本单价 =IF(AND(B{row}="",C{row}=""),"",ROUND(M{row}*N{row},2))
                if (components != null && r < components.Count && components[r].CostUnitPrice > 0)
                {
                    matrix[r, 9] = components[r].CostUnitPrice;
                }
                else
                {
                    matrix[r, 9] = $"=IF(AND(B{currPhysicalRow}=\"\",C{currPhysicalRow}=\"\"),\"\",ROUND(M{currPhysicalRow}*N{currPhysicalRow},2))";
                }

                // K 列 (索引 10): 成本总价 =IF(AND(B{row}="",C{row}=""),"",ROUND(J{row}*F{row},2))
                matrix[r, 10] = $"=IF(AND(B{currPhysicalRow}=\"\",C{currPhysicalRow}=\"\"),\"\",ROUND(J{currPhysicalRow}*F{currPhysicalRow},2))";

                // L 列 (索引 11): 加价系数 =IF(AND(B{row}="",C{row}=""),"",1)
                matrix[r, 11] = $"=IF(AND(B{currPhysicalRow}=\"\",C{currPhysicalRow}=\"\"),\"\",1)";

                // M 列 (索引 12): 面价/基准单价
                matrix[r, 12] = mVal;

                // N 列 (索引 13): 折扣/采购系数 =IF(AND(B{row}="",C{row}=""),"",1)
                matrix[r, 13] = $"=IF(AND(B{currPhysicalRow}=\"\",C{currPhysicalRow}=\"\"),\"\",1)";

                // O 列 (索引 14): 预留
                matrix[r, 14] = string.Empty;

                // P 列 (索引 15): 预留
                matrix[r, 15] = string.Empty;

                // Q 列 (索引 16): 类别 =IF(AND(B{row}="",C{row}=""),"","元件")
                matrix[r, 16] = $"=IF(AND(B{currPhysicalRow}=\"\",C{currPhysicalRow}=\"\"),\"\",\"元件\")";
                if (totalCols >= 20)
                {
                    // R~T 列 (索引 17~19): 预留空白
                    matrix[r, 17] = string.Empty;
                    matrix[r, 18] = string.Empty;
                    matrix[r, 19] = string.Empty;
                    // U 列 (索引 20): 原始型号备份
                    matrix[r, 20] = spec;
                }
                if (totalCols >= 25)
                {
                    // V 列 (索引 21): 预留空白
                    matrix[r, 21] = string.Empty;
                    if (components != null && r < components.Count)
                    {
                        var comp = components[r];
                        // W 列 (索引 22): 额定电流 (纯数字优先) --硬编码: W列索引22--
                        matrix[r, 22] = string.IsNullOrWhiteSpace(comp.Current)
                            ? (object)string.Empty
                            : (double.TryParse(comp.Current, out double dw) ? (object)dw : comp.Current);
                        // X 列 (索引 23): 极数 (纯数字优先) --硬编码: X列索引23--
                        matrix[r, 23] = string.IsNullOrWhiteSpace(comp.Poles)
                            ? (object)string.Empty
                            : (int.TryParse(comp.Poles, out int px) ? (object)px : comp.Poles);
                        // Y 列 (索引 24): 脱扣方式 --硬编码: Y列索引24--
                        matrix[r, 24] = comp.TripMode ?? string.Empty;
                    }
                    else
                    {
                        // 预留空行 W~Y 列置空
                        matrix[r, 22] = string.Empty;
                        matrix[r, 23] = string.Empty;
                        matrix[r, 24] = string.Empty;
                    }
                }
            }

            // 返回构建完成的元器件二维矩阵
            return matrix;
        }

        /// <summary>
        /// 清洗指定单元格区域内公式中包含的模板外部文件绝对路径引用 (如 [CabinetTemplate.xlsx])
        /// 显式跳过 A 列 (锚点列)，在 100% 擦除公式物理路径的同时，绝对保护名称管理器与超链接
        /// </summary>
        /// <summary>
        /// 清洗指定单元格区域内公式中包含的模板外部文件绝对路径引用 (如 [CabinetTemplate.xlsx])
        /// 以及跨工作表复制产生的源工作表限定前缀 (如 '分类1'!)，恢复为本地自适应公式
        /// </summary>
        /// <param name="targetRange">需要执行公式清洗的 Excel 单元格 Range 区域</param>
        /// <param name="sourceSheetNameToStrip">可选的需要从公式中剔除的源工作表纯文本名称</param>
        /// <param name="oldCabinetK">可选待替换的源箱柜定义名称序号 (例如 70)</param>
        /// <param name="newCabinetK">可选替换后的目标新箱柜序号 (例如 15)</param>
        // 预编译跨工作簿外部路径清洗正则，避免批量公式清洗时重复构造正则对象
        private static readonly System.Text.RegularExpressions.Regex ExternalQuotedXlsxRegex =
            new System.Text.RegularExpressions.Regex(
                @"\'[^\'\n\r]*?\[[^\]\n\r]+\.[xX][lL][sS][a-zA-Z0-9]*\]([^\'\n\r]*)\'!",
                System.Text.RegularExpressions.RegexOptions.Compiled);

        private static readonly System.Text.RegularExpressions.Regex ExternalBracketXlsxRegex =
            new System.Text.RegularExpressions.Regex(
                @"\[[^\]\n\r]+\.[xX][lL][sS][a-zA-Z0-9]*\]",
                System.Text.RegularExpressions.RegexOptions.Compiled);

        public static void CleanRangeFormulas(
            dynamic targetRange,
            string? sourceSheetNameToStrip = null,
            int oldCabinetK = 0,
            int newCabinetK = 0,
            string? sourceWorkbookNameToStrip = null)
        {
            Dictionary<int, int>? keyMap = null;
            if (oldCabinetK > 0 && newCabinetK > 0 && oldCabinetK != newCabinetK)
            {
                keyMap = new Dictionary<int, int> { [oldCabinetK] = newCabinetK };
            }
            CleanRangeFormulasBatch(targetRange, sourceSheetNameToStrip, keyMap, sourceWorkbookNameToStrip);
        }

        /// <summary>
        /// 高性能二维数组版公式清洗：收敛至有效列区间，单次 COM 读入内存批量清洗并整块写回（支持多组箱柜 Key 映射）
        /// </summary>
        public static void CleanRangeFormulasBatch(
            dynamic targetRange,
            string? sourceSheetNameToStrip = null,
            Dictionary<int, int>? cabinetKeyMap = null,
            string? sourceWorkbookNameToStrip = null)
        {
            try
            {
                if (targetRange == null) return;

                // 1. 将目标区域收敛到工作表 UsedRange 有效列范围内，杜绝整行 Rows["r1:r2"] 扫描 16384 列
                dynamic boundedRange = targetRange;
                try
                {
                    dynamic ws = targetRange.Worksheet;
                    dynamic used = ws.UsedRange;
                    int usedLastCol = Convert.ToInt32(used.Column) + Convert.ToInt32(used.Columns.Count) - 1;
                    int r1 = Convert.ToInt32(targetRange.Row);
                    int r2 = r1 + Convert.ToInt32(targetRange.Rows.Count) - 1;
                    int c1 = Convert.ToInt32(targetRange.Column);
                    int c2 = c1 + Convert.ToInt32(targetRange.Columns.Count) - 1;
                    if (usedLastCol >= c1 && c2 > usedLastCol)
                    {
                        c2 = usedLastCol;
                        boundedRange = ws.Range[ws.Cells[r1, c1], ws.Cells[r2, c2]];
                    }
                    else if (c2 < c1)
                    {
                        return;
                    }
                }
                catch { }

                // 2. 预构建源工作簿/表名前缀正则与箱柜定义名称 Key 映射正则
                System.Text.RegularExpressions.Regex? stripQuotedWorkbookRegex = null;
                System.Text.RegularExpressions.Regex? stripBracketWorkbookRegex = null;
                if (!string.IsNullOrWhiteSpace(sourceWorkbookNameToStrip))
                {
                    string escapedWb = System.Text.RegularExpressions.Regex.Escape(sourceWorkbookNameToStrip!.Trim());
                    stripQuotedWorkbookRegex = new System.Text.RegularExpressions.Regex(
                        @"\'[^\'\n\r]*?\[" + escapedWb + @"\]([^\'\n\r]*)\'!",
                        System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                    stripBracketWorkbookRegex = new System.Text.RegularExpressions.Regex(
                        @"\[" + escapedWb + @"\]",
                        System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                }

                System.Text.RegularExpressions.Regex? stripSheetRegex = null;
                if (!string.IsNullOrWhiteSpace(sourceSheetNameToStrip))
                {
                    string pattern = @"\'?" + System.Text.RegularExpressions.Regex.Escape(sourceSheetNameToStrip!) + @"\'?!";
                    stripSheetRegex = new System.Text.RegularExpressions.Regex(pattern, System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                }

                System.Text.RegularExpressions.Regex? keyMapRegex = null;
                if (cabinetKeyMap != null && cabinetKeyMap.Count > 0)
                {
                    var (sumPrefix, detPrefix, subsumPrefix, tolsumPrefix) = CabinetPrefixConfig.Current;
                    string prefixPattern = $@"\b({System.Text.RegularExpressions.Regex.Escape(sumPrefix)}|{System.Text.RegularExpressions.Regex.Escape(detPrefix)}|{System.Text.RegularExpressions.Regex.Escape(subsumPrefix)}|{System.Text.RegularExpressions.Regex.Escape(tolsumPrefix)})(\d+)\b";
                    keyMapRegex = new System.Text.RegularExpressions.Regex(prefixPattern, System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                }

                // 3. 单次 COM 读取区域公式（兼容 1x1 标量与二维数组）
                object rawFormulas = boundedRange.Formula;
                if (rawFormulas == null) return;

                if (rawFormulas is object[,] formulaArr)
                {
                    int rowCount = formulaArr.GetLength(0);
                    int colCount = formulaArr.GetLength(1);
                    bool anyChanged = false;
                    var changedCells = new List<(int Row, int Col, string Formula)>();

                    for (int r = 1; r <= rowCount; r++)
                    {
                        for (int c = 1; c <= colCount; c++)
                        {
                            if (formulaArr[r, c] is not string formula || formula.Length == 0 || formula[0] != '=')
                            {
                                continue;
                            }

                            string cleaned = CleanSingleFormulaText(
                                formula,
                                stripSheetRegex,
                                keyMapRegex,
                                cabinetKeyMap,
                                stripQuotedWorkbookRegex,
                                stripBracketWorkbookRegex);
                            if (!string.Equals(cleaned, formula, StringComparison.Ordinal))
                            {
                                formulaArr[r, c] = cleaned;
                                anyChanged = true;
                                changedCells.Add((r, c, cleaned));
                            }
                        }
                    }

                    if (!anyChanged) return;

                    // 优先整块单次写回；若区域含特殊数组/合并公式导致整块写回异常，则降级仅回写变更单元格
                    try
                    {
                        boundedRange.Formula = formulaArr;
                    }
                    catch
                    {
                        foreach (var (r, c, f) in changedCells)
                        {
                            try { boundedRange.Cells[r, c].Formula = f; } catch { }
                        }
                    }
                }
                else if (rawFormulas is string singleFormula && singleFormula.Length > 0 && singleFormula[0] == '=')
                {
                    string cleaned = CleanSingleFormulaText(
                        singleFormula,
                        stripSheetRegex,
                        keyMapRegex,
                        cabinetKeyMap,
                        stripQuotedWorkbookRegex,
                        stripBracketWorkbookRegex);
                    if (!string.Equals(cleaned, singleFormula, StringComparison.Ordinal))
                    {
                        boundedRange.Formula = cleaned;
                    }
                }
            }
            catch { }
        }

        /// <summary>
        /// 在纯内存中清洗单条公式文本（剥离外部 .xlsx 路径、源工作表前缀，并按映射表替换箱柜定义名称序号）
        /// </summary>
        private static string CleanSingleFormulaText(
            string formula,
            System.Text.RegularExpressions.Regex? stripSheetRegex,
            System.Text.RegularExpressions.Regex? keyMapRegex,
            Dictionary<int, int>? cabinetKeyMap,
            System.Text.RegularExpressions.Regex? stripQuotedWorkbookRegex = null,
            System.Text.RegularExpressions.Regex? stripBracketWorkbookRegex = null)
        {
            string cleanedFormula = formula;

            // 1. 剥离外部工作簿路径/名称引用 (兼容 .xlsx/.xlsm/.xlsb/.xls 及未保存工作簿如 [工作簿1])
            if (cleanedFormula.IndexOf('[') >= 0)
            {
                if (stripQuotedWorkbookRegex != null)
                {
                    cleanedFormula = stripQuotedWorkbookRegex.Replace(
                        cleanedFormula,
                        m =>
                        {
                            string sheetName = m.Groups[1].Value.Trim();
                            return string.IsNullOrEmpty(sheetName) ? "" : $"{sheetName}!";
                        });
                }
                if (stripBracketWorkbookRegex != null)
                {
                    cleanedFormula = stripBracketWorkbookRegex.Replace(cleanedFormula, "");
                }
                cleanedFormula = ExternalQuotedXlsxRegex.Replace(
                    cleanedFormula,
                    m =>
                    {
                        string sheetName = m.Groups[1].Value.Trim();
                        return string.IsNullOrEmpty(sheetName) ? "" : $"{sheetName}!";
                    });
                cleanedFormula = ExternalBracketXlsxRegex.Replace(cleanedFormula, "");
            }

            // 2. 剥离跨表复制产生的 '源表名'! 前缀
            if (stripSheetRegex != null)
            {
                cleanedFormula = stripSheetRegex.Replace(cleanedFormula, "");
            }

            // 3. 批量替换箱柜定义名称旧序号为新序号
            if (keyMapRegex != null && cabinetKeyMap != null)
            {
                cleanedFormula = keyMapRegex.Replace(
                    cleanedFormula,
                    m =>
                    {
                        if (int.TryParse(m.Groups[2].Value, out int oldK) && cabinetKeyMap.TryGetValue(oldK, out int newK))
                        {
                            return $"{m.Groups[1].Value}{newK}";
                        }
                        return m.Value;
                    });
            }

            return cleanedFormula;
        }

        /// <summary>
        /// 对比区域现有行数与目标行数，在指定起始物理行位置自动完成插行或删行对齐
        /// 遵循规则 6 紧凑无空行原则
        /// </summary>
        /// <param name="sheet">目标工作表 COM 引用</param>
        /// <param name="startRow">插删行的基准起始物理行号</param>
        /// <param name="currentCount">当前现有行数</param>
        /// <param name="targetCount">目标所需行数</param>
        /// <returns>行数变化差值 (targetCount - currentCount，正数表示插入行数，负数表示删除行数)</returns>
        public static int AlignRowRangeCount(dynamic sheet, int startRow, int currentCount, int targetCount)
        {
            // 校验工作表与行号参数有效性
            if (sheet == null || startRow <= 0) return 0;

            // 计算行数差值
            int diff = targetCount - currentCount;

            // 1. 若目标行数多于现有行数：在起始行处向下插入差值行
            if (diff > 0)
            {
                // 获取待插入行的 Range 区域
                dynamic insertRange = sheet.Rows[$"{startRow}:{startRow + diff - 1}"];
                // 执行向下位移插入新行
                insertRange.Insert(Microsoft.Office.Interop.Excel.XlInsertShiftDirection.xlShiftDown);
            }
            // 2. 若目标行数少于现有行数：从起始行起向上删除多余行
            else if (diff < 0)
            {
                // 计算需要删除的行数
                int deleteCount = -diff;
                // 获取待删除行的 Range 区域
                dynamic deleteRange = sheet.Rows[$"{startRow}:{startRow + deleteCount - 1}"];
                // 执行向上位移删除行
                deleteRange.Delete(Microsoft.Office.Interop.Excel.XlDeleteShiftDirection.xlShiftUp);
            }

            // 返回行数变化差值
            return diff;
        }

        /// <summary>
        /// 扫描定义名称集合，构建 箱柜序号 → CabinetAnchorModel 锚点列表
        /// 自动过滤非当前工作表的跨表引用，仅保留属于 currentSheetName 的锚点
        /// </summary>
        /// <param name="allNames">已收集的工作簿/工作表定义名称列表（dynamic COM 对象）</param>
        /// <param name="currentSheetName">当前活动工作表名称，用于过滤跨表引用</param>
        /// <param name="sumPrefix">汇总行定义名称前缀</param>
        /// <param name="detPrefix">箱柜信息行定义名称前缀</param>
        /// <param name="subsumPrefix">小计行定义名称前缀</param>
        /// <param name="tolsumPrefix">总计行定义名称前缀</param>
        /// <returns>按汇总行物理行号升序排列的有效箱柜锚点强类型列表</returns>
        public static List<KeyValuePair<int, Models.CabinetAnchorModel>> BuildCabinetMap(
            IEnumerable<dynamic> allNames,
            string currentSheetName,
            string sumPrefix, string detPrefix,
            string subsumPrefix, string tolsumPrefix)
        {
            // 构建中间字典，Key 为箱柜序号，Value 为强类型锚点模型
            var cabinetDict = new Dictionary<int, Models.CabinetAnchorModel>();

            // 遍历所有定义名称，逐个解析并填充锚点字典
            foreach (dynamic name in allNames)
            {
                try
                {
                    // 提取原始定义名称字符串
                    string rawName = Convert.ToString(name.Name) ?? "";

                    // 优化步骤 1: 若为工作表级局部名称 (如 'Sheet1'!Cab_Det_1)，优先比对感叹号前的工作表名
                    if (rawName.Contains("!"))
                    {
                        // 截取感叹号前的工作表名称
                        string scopeSheet = rawName.Substring(0, rawName.IndexOf('!')).Trim('\'', ' ');
                        // 若作用域明确不是当前工作表，直接跳过，0 次跨进程 COM 调用
                        if (!string.Equals(scopeSheet, currentSheetName, StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }
                    }

                    // 清洗提取定义名称字符串
                    string clean = ExtractCleanNameStr(rawName);

                    // 提取箱柜数字序号，无法匹配则跳过
                    int k = ExtractIndexFromName(clean, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);
                    if (k <= 0) continue;

                    // 提取公式引用字符串 (例如 ='Sheet1'!$A$44 或 =$A$44)
                    // 规则 7: 纯文本读取，避免不必要的跨进程 COM 调用
                    string refersTo = Convert.ToString(name.RefersTo) ?? string.Empty;

                    // 优化步骤 2: 若为工作簿级全局名称，读取轻量公式字符串 RefersTo 校验工作表归属
                    if (!rawName.Contains("!"))
                    {
                        // 核心拦截损坏坏链：若公式包含 #REF!，直接跳过
                        if (refersTo.Contains("#REF"))
                        {
                            // 损坏名称不参与映射构建
                            continue;
                        }

                        // 若公式中包含感叹号，提取其引用的工作表名称
                        if (refersTo.Contains("!"))
                        {
                            // 计算感叹号前工作表名称起止位置
                            int start = refersTo.StartsWith("=") ? 1 : 0;
                            // 查找感叹号索引
                            int excl = refersTo.IndexOf('!');
                            // 提取引用的工作表名称纯文本
                            string targetSheet = refersTo.Substring(start, excl - start).Trim('\'', ' ');
                            // 若公式引用的工作表非当前工作表，直接跳过，杜绝创建无关 Range COM 对象
                            if (!string.IsNullOrEmpty(targetSheet) && !string.Equals(targetSheet, currentSheetName, StringComparison.OrdinalIgnoreCase))
                            {
                                continue;
                            }
                        }
                    }

                    // 核心稳固增强：优先尝试从 RefersTo 字符串直接快速解析物理行号 (0ms 纯字符串，彻底免除切表 COM 拒绝异常)
                    // 匹配公式中类似 $A$25 或 A25 的物理行号
                    int rowNum = 0;
                    if (!string.IsNullOrEmpty(refersTo))
                    {
                        var match = _absCellRowRegex.Match(refersTo);
                        if (match.Success && int.TryParse(match.Groups[1].Value, out int parsedRow))
                        {
                            rowNum = parsedRow;
                        }
                    }

                    // 安全读取定义名称所指向的单元格 Range 引用 (仅在确实属于本表时调用)
                    dynamic? refRange = null;
                    try { refRange = name.RefersToRange; } catch { }

                    // 仅当未能从名称/RefersTo 明确确认归属表或未能解析出行号时，才回退读取 COM Worksheet.Name 与 Row（节省 66% COM 往返）
                    bool sheetVerifiedByText = rawName.Contains("!") || refersTo.Contains("!");
                    if (refRange != null)
                    {
                        if (!sheetVerifiedByText)
                        {
                            try
                            {
                                string refSheetName = Convert.ToString(refRange.Worksheet.Name) ?? "";
                                if (!string.IsNullOrEmpty(refSheetName) &&
                                    !string.Equals(refSheetName, currentSheetName, StringComparison.OrdinalIgnoreCase))
                                {
                                    continue;
                                }
                            }
                            catch { }
                        }

                        if (rowNum <= 0)
                        {
                            try
                            {
                                int r = Convert.ToInt32(refRange.Row);
                                if (r > 0) rowNum = r;
                            }
                            catch { }
                        }
                    }
                    else if (!sheetVerifiedByText)
                    {
                        // 核心安全守门：若为工作簿级全局名称，且公式未显式限定工作表名，且 COM 无法解析其有效 Range 归属，
                        // 判定为未绑定的游离全局名称，坚决不当做当前工作表名称，防止幽灵箱柜串入
                        continue;
                    }

                    // 关键兜底：如果 refRange 为空且 rowNum 也没能提取到，才跳过；只要 rowNum > 0，坚决保留！
                    if (refRange == null && rowNum <= 0) continue;

                    // 初始化字典中该序号的锚点模型
                    if (!cabinetDict.ContainsKey(k)) cabinetDict[k] = new Models.CabinetAnchorModel();

                    // 匹配 Det 锚点（箱柜信息行）
                    if (clean.StartsWith(detPrefix, StringComparison.OrdinalIgnoreCase))
                    {
                        // 记录 Det 锚点对象与物理行号
                        cabinetDict[k].Det = refRange;
                        // 记录行号
                        cabinetDict[k].DetRow = rowNum;
                    }
                    // 匹配 Sum 锚点（汇总行）
                    else if (clean.StartsWith(sumPrefix, StringComparison.OrdinalIgnoreCase))
                    {
                        // 记录 Sum 锚点对象与物理行号
                        cabinetDict[k].Sum = refRange;
                        // 记录行号
                        cabinetDict[k].SumRow = rowNum;
                    }
                    // 匹配 Subsum 锚点（小计行）
                    else if (clean.StartsWith(subsumPrefix, StringComparison.OrdinalIgnoreCase))
                    {
                        // 记录 Subsum 锚点对象与物理行号
                        cabinetDict[k].Subsum = refRange;
                        // 记录行号
                        cabinetDict[k].SubsumRow = rowNum;
                    }
                    // 匹配 Tolsum 锚点（总计行）
                    else if (clean.StartsWith(tolsumPrefix, StringComparison.OrdinalIgnoreCase))
                    {
                        // 记录 Tolsum 锚点对象与物理行号
                        cabinetDict[k].Tolsum = refRange;
                        // 记录行号
                        cabinetDict[k].TolsumRow = rowNum;
                    }
                }
                catch { }
            }

            // 兼容普通有明细箱柜 (同时具备 Sum 和 Det) 与纯汇总无明细箱柜 (仅具备 Sum 锚点)
            // 采用缓存的 SumRow 与 DetRow 进行纯内存排序，杜绝循环触发 COM 调用
            // 同时支持纯行号解析成功的锚点，防止跨表 COM 对象无法加载时误剔除有效箱柜
            var resList = cabinetDict
                .Where(x => x.Value.Sum != null || x.Value.SumRow > 0 || x.Value.Det != null || x.Value.DetRow > 0)
                .OrderBy(x => x.Value.SumRow > 0 ? x.Value.SumRow : x.Value.DetRow)
                .ToList();

            // 输出解析结果日志帮助诊断
            LogHelper.WriteLog($"[PROBE-BuildCabinetMap] sheet={currentSheetName}, 解析出箱柜数={resList.Count}");
            return resList;
        }

        /// <summary>
        /// 安全获取当前 Excel 活动运行环境上下文 (Application, ActiveWorkbook, ActiveSheet)
        /// 支持外部显式传入指定对象以进行覆盖
        /// </summary>
        /// <param name="explicitApp">外部显式传入的 Application 实例 (可选)</param>
        /// <param name="explicitSheet">外部显式传入的 Worksheet 实例 (可选)</param>
        /// <returns>包含 app, wb, sheet 的强类型上下文实体，任一关键对象获取失败时返回 null</returns>
        public static Models.ExcelContext? GetActiveExcelContext(
            dynamic? explicitApp = null,
            dynamic? explicitSheet = null)
        {
            // 获取当前运行的 Excel Application COM 接口实例 (优先使用传入实例，回退 ExcelDnaSafeAccessor)
            dynamic? app = explicitApp ?? ExcelDnaSafeAccessor.GetApplication();
            if (app == null) return null;

            // 获取目标工作簿对象 (当外部显式传入工作表时，优先反推其所属工作簿以支持跨工作簿后台操作)
            dynamic? wb = null;
            if (explicitSheet != null)
            {
                try { wb = explicitSheet.Parent; } catch { }
            }
            if (wb == null)
            {
                wb = app.ActiveWorkbook;
            }
            if (wb == null) return null;

            // 获取目标工作表对象 (优先使用传入工作表，回退活动工作表)
            dynamic? sheet = explicitSheet ?? wb.ActiveSheet;
            if (sheet == null) return null;

            // 返回包装完成的强类型上下文实体对象
            return new Models.ExcelContext(app, wb, sheet);
        }

        /// <summary>
        /// 安全收集指定工作簿与工作表中的所有定义名称 dynamic COM 对象 (双作用域完整扫描)
        /// 若初次扫描未获取到任何定义名称且指定了有效工作表，将自动触发智能识别并重新构建定义名称
        /// </summary>
        /// <param name="wb">目标工作簿 COM 对象 (可选)</param>
        /// <param name="sheet">目标工作表 COM 对象 (可选)</param>
        /// <param name="autoRebuildIfEmpty">若定义名称为空是否自动触发重新构建 (默认 false，纯查询安全)</param>
        /// <summary>
        /// 收集属于指定工作表的全部定义名称 (支持工作表局部名称与工作簿全局名称，具备严格单表作用域隔离与去重)
        /// </summary>
        /// <param name="wb">目标工作簿 COM 对象 (可选)</param>
        /// <param name="sheet">目标工作表 COM 对象 (可选)</param>
        /// <param name="autoRebuildIfEmpty">若定义名称为空是否自动触发重新构建 (默认 false，纯查询安全)</param>
        /// <returns>合并后的定义名称列表 (100% 仅包含属于当前表的定义名称，绝无重复)</returns>
        public static List<dynamic> CollectAllDefinedNames(
            dynamic? wb,
            dynamic? sheet,
            bool autoRebuildIfEmpty = false)
        {
            // 创建定义名称列表容器
            var allNames = new List<dynamic>();
            // 创建用于去重已收集定义名称标识的哈希集合 (防工作簿与工作表重复收集)
            var seenCleanNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // 提取目标工作表名称纯文本
            string targetSheetName = string.Empty;
            try { targetSheetName = Convert.ToString(sheet?.Name) ?? string.Empty; } catch { }

            // 内部辅助局部方法：执行单表严格作用域与有效性扫描
            void ScanNames()
            {
                // 1. 优先遍历收集工作表级局部定义名称 (100% 绝对属于当前工作表)
                if (sheet != null)
                {
                    try
                    {
                        if (sheet.Names != null)
                        {
                            foreach (dynamic n in sheet.Names)
                            {
                                try
                                {
                                    string rawName = Convert.ToString(n.Name) ?? "";
                                    string clean = ExtractCleanNameStr(rawName);
                                    // 记录并加入列表
                                    allNames.Add(n);
                                    if (!string.IsNullOrEmpty(clean)) seenCleanNames.Add(clean);
                                }
                                catch { }
                            }
                        }
                    }
                    catch { }
                }

                // 2. 遍历收集工作簿级定义名称 (严格过滤：仅收录属于当前工作表的定义名称)
                if (wb != null)
                {
                    try
                    {
                        if (wb.Names != null)
                        {
                            foreach (dynamic n in wb.Names)
                            {
                                try
                                {
                                    string rawName = Convert.ToString(n.Name) ?? "";
                                    // 若指定了目标工作表，执行严格工作表归属校验
                                    if (!string.IsNullOrEmpty(targetSheetName))
                                    {
                                        // 校验 A: 若为工作表级局部名称 (如 'Sheet1'!Cab_Det_1)，感叹号前必须匹配当前表名
                                        if (rawName.Contains("!"))
                                        {
                                            string scopeSheet = rawName.Substring(0, rawName.IndexOf('!')).Trim('\'', ' ');
                                            if (!string.Equals(scopeSheet, targetSheetName, StringComparison.OrdinalIgnoreCase))
                                            {
                                                continue; // 属于其他工作表，坚决跳过
                                            }
                                        }
                                        // 校验 B: 若为工作簿全局名称，检查公式 RefersTo 是否明确指向当前工作表
                                        else
                                        {
                                            string refersTo = Convert.ToString(n.RefersTo) ?? string.Empty;
                                            if (refersTo.Contains("!"))
                                            {
                                                int start = refersTo.StartsWith("=") ? 1 : 0;
                                                int excl = refersTo.IndexOf('!');
                                                string refSheet = refersTo.Substring(start, excl - start).Trim('\'', ' ');
                                                if (!string.IsNullOrEmpty(refSheet) && !string.Equals(refSheet, targetSheetName, StringComparison.OrdinalIgnoreCase))
                                                {
                                                    continue; // 公式指向其他工作表，坚决跳过
                                                }
                                            }
                                            else if (!refersTo.Contains("#REF"))
                                            {
                                                // 公式无感叹号且非坏链时尝试通过 COM RefersToRange 验证所属工作表
                                                try
                                                {
                                                    dynamic? refR = n.RefersToRange;
                                                    if (refR != null && refR.Worksheet != null)
                                                    {
                                                        string rSheet = Convert.ToString(refR.Worksheet.Name) ?? "";
                                                        if (!string.IsNullOrEmpty(rSheet) && !string.Equals(rSheet, targetSheetName, StringComparison.OrdinalIgnoreCase))
                                                        {
                                                            continue; // 跨表引用，坚决跳过
                                                        }
                                                    }
                                                }
                                                catch { }
                                            }
                                        }
                                    }

                                    // 去重防护：若当前名称标识已在工作表级名称中收集过，跳过重复项
                                    string cleanWb = ExtractCleanNameStr(rawName);
                                    if (!string.IsNullOrEmpty(cleanWb) && seenCleanNames.Contains(cleanWb))
                                    {
                                        continue;
                                    }

                                    // 加入收集列表并记录去重标记
                                    allNames.Add(n);
                                    if (!string.IsNullOrEmpty(cleanWb)) seenCleanNames.Add(cleanWb);
                                }
                                catch { }
                            }
                        }
                    }
                    catch { }
                }
            }

            // 执行初次名称扫描
            ScanNames();

            // 若扫描结果为空且允许自动重建且工作表对象有效
            if ((allNames == null || allNames.Count == 0) && autoRebuildIfEmpty && sheet != null)
            {
                // 仅当工作表属于【项目信息】白名单受纳管的有效分类明细表时，才允许触发定义名称补齐重建
                if (IsProjectCategorySheet(sheet))
                {
                    // 自动触发单表智能识别与定义名称补齐重建
                    FixAndFillCabinetNamesForSheet(sheet);

                    // 清空后重新执行名称扫描
                    allNames?.Clear();
                    seenCleanNames.Clear();
                    ScanNames();
                }
            }

            // 返回最终合并收集的所有定义名称集合 (保障非空)
            return allNames ?? new List<dynamic>();
        }

        // 预编译绝对单元格行号正则，避免高频扫描重复编译正则引擎
        private static readonly System.Text.RegularExpressions.Regex _absCellRowRegex =
            new System.Text.RegularExpressions.Regex(@"\$[A-Za-z]+\$(\d+)", System.Text.RegularExpressions.RegexOptions.Compiled);

        /// <summary>
        /// 从定义名称 RefersTo 公式文本快速解析物理行号（0 COM 开销，失败时回退 RefersToRange.Row）
        /// </summary>
        public static int ExtractRowFromDefinedName(dynamic? nameObj)
        {
            if (nameObj == null) return 0;
            try
            {
                string refersTo = Convert.ToString(nameObj.RefersTo) ?? string.Empty;
                if (!string.IsNullOrEmpty(refersTo) && !refersTo.Contains("#REF"))
                {
                    var match = _absCellRowRegex.Match(refersTo);
                    if (match.Success && int.TryParse(match.Groups[1].Value, out int parsedRow) && parsedRow > 0)
                    {
                        return parsedRow;
                    }
                }
            }
            catch { }
            try
            {
                dynamic? refRange = nameObj.RefersToRange;
                if (refRange != null)
                {
                    int r = Convert.ToInt32(refRange.Row);
                    if (r > 0) return r;
                }
            }
            catch { }
            return 0;
        }

        // 工作表有效箱柜映射长效内存缓存 (零 COM 耗时，配合写操作与整行事件主动失效)
        private static readonly Dictionary<string, (DateTime CacheTime, List<KeyValuePair<int, Models.CabinetAnchorModel>> Cabinets)> _sheetValidCabinetsCache =
            new Dictionary<string, (DateTime, List<KeyValuePair<int, Models.CabinetAnchorModel>>)>(StringComparer.OrdinalIgnoreCase);

        // 缓存有效时长 (设为 5 分钟，消除大工程每分钟穿透扫 COM 的顿挫)
        private static readonly TimeSpan _sheetValidCabinetsCacheExpiry = TimeSpan.FromMinutes(5);

        /// <summary>
        /// 主动失效工作表箱柜映射缓存 (当增删箱柜或重排时调用)
        /// </summary>
        /// <param name="sheetName">指定工作表名称，为空则清空全簿缓存</param>
        public static void InvalidateSheetCabinetsCache(string? sheetName = null)
        {
            if (string.IsNullOrEmpty(sheetName))
            {
                // 清空全簿所有工作表缓存
                _sheetValidCabinetsCache.Clear();
            }
            else
            {
                // 收集匹配的工作表缓存键 (兼容单表名与带工作簿前缀的复合键)
                var keysToRemove = new List<string>();
                foreach (var k in _sheetValidCabinetsCache.Keys)
                {
                    if (string.Equals(k, sheetName, StringComparison.OrdinalIgnoreCase) ||
                        k.EndsWith($"::{sheetName}", StringComparison.OrdinalIgnoreCase))
                    {
                        keysToRemove.Add(k);
                    }
                }
                // 执行缓存移除
                foreach (var k in keysToRemove)
                {
                    _sheetValidCabinetsCache.Remove(k);
                }
            }

            // 单向联动失效元器件行区间派生缓存，保持两层缓存一致
            ExcelServices.InvalidateCategoryRowCache(sheetName);
            // 同步联动失效事件管理器的箱柜行号快速索引缓存，杜绝脏读
            ExcelEventManager.InvalidateCabinetRowLookupCache(sheetName);
        }

        /// <summary>
        /// 快捷公共方法：获取指定工作表中按汇总行物理行号升序排列的有效箱柜映射列表
        /// 内部自动读取系统配置前缀、自动聚合双作用域定义名称并完成锚点结构化构建
        /// 默认只读安全查询 (allowAutoRebuild=false)，绝不擅自篡改或重建工作表定义名称
        /// </summary>
        /// <param name="sheet">目标工作表 COM 对象</param>
        /// <param name="wb">所属工作簿 COM 对象 (可选，若为空自动通过 sheet.Parent 向上获取)</param>
        /// <param name="allowAutoRebuild">若定义名称为空是否允许触发自愈重新构建 (默认 false，安全只读)</param>
        /// <returns>按汇总行物理行号升序排列的有效箱柜映射列表</returns>
        public static List<KeyValuePair<int, Models.CabinetAnchorModel>> GetSheetValidCabinets(
            object sheet,
            object? wb = null,
            bool allowAutoRebuild = false)
        {
            // 校验工作表对象有效性
            if (sheet == null) return new List<KeyValuePair<int, Models.CabinetAnchorModel>>();

            // 转换为 dynamic 方便调用 COM 属性
            dynamic dSheet = sheet;
            dynamic? dWb = wb;

            // 若工作簿为空尝试向上从 sheet.Parent 获取
            if (dWb == null)
            {
                // 向上追溯所属工作簿
                try { dWb = dSheet.Parent; } catch { }
            }

            // 核心安全守门：白名单中枢驱动，仅对在【项目信息】中登记的有效分类明细表构建箱柜映射
            if (!IsProjectCategorySheet(dSheet, dWb))
            {
                // 普通外部表或非纳管工作表直接返回空列表，杜绝触发补齐重建与公式篡改
                return new List<KeyValuePair<int, Models.CabinetAnchorModel>>();
            }

            // 读取全局配置中的 4 个定义名称前缀 (零堆分配)
            var (sumPrefix, detPrefix, subsumPrefix, tolsumPrefix) = CabinetPrefixConfig.Current;

            // 提取当前工作表纯文本名称
            string sheetName = Convert.ToString(dSheet.Name) ?? "";

            // 提取所属工作簿标识用于支持多工作簿隔离缓存
            string wbKey = string.Empty;
            try { wbKey = Convert.ToString(dWb?.FullName) ?? Convert.ToString(dWb?.Name) ?? string.Empty; } catch { }
            string cacheKey = string.IsNullOrEmpty(wbKey) ? sheetName : $"{wbKey}::{sheetName}";

            // 检查内存缓存，仅按工作簿隔离复合键命中 (杜绝多工作簿同名表串读)
            var now = DateTime.UtcNow;
            if (_sheetValidCabinetsCache.TryGetValue(cacheKey, out var cached) &&
                (now - cached.CacheTime) < _sheetValidCabinetsCacheExpiry &&
                cached.Cabinets != null && cached.Cabinets.Count > 0)
            {
                return cached.Cabinets;
            }

            // 收集双作用域所有定义名称 (依据参数决定是否允许触发自动重建)
            var allNames = CollectAllDefinedNames(dWb, dSheet, autoRebuildIfEmpty: allowAutoRebuild);

            // 调用 BuildCabinetMap 构建有效箱柜列表
            var validCabinets = BuildCabinetMap(allNames, sheetName, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);

            // 仅在明确允许自动重建且构建结果为空时，才执行二次容错重建与重新构建
            if ((validCabinets == null || validCabinets.Count == 0) && allowAutoRebuild)
            {
                // 强制触发定义名称补齐重建
                FixAndFillCabinetNamesForSheet(dSheet);
                // 再次收集定义名称
                allNames = CollectAllDefinedNames(dWb, dSheet, autoRebuildIfEmpty: false);
                // 再次构建有效箱柜列表
                validCabinets = BuildCabinetMap(allNames, sheetName, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);
            }

            // 写入工作簿隔离内存缓存 (不再写裸表名键，防止跨工作簿串读)
            if (validCabinets != null && validCabinets.Count > 0)
            {
                _sheetValidCabinetsCache[cacheKey] = (now, validCabinets);
            }

            // 返回构建结果 (保障非空)
            return validCabinets ?? new List<KeyValuePair<int, Models.CabinetAnchorModel>>();
        }

        /// <summary>
        /// 将已构建并校验健康的箱柜映射直接写入 60 秒内存缓存，供后续流程零耗时复用
        /// </summary>
        internal static void CacheSheetValidCabinets(
            dynamic sheet,
            dynamic? wb,
            string sheetName,
            IEnumerable<KeyValuePair<int, Models.CabinetAnchorModel>>? cabinets)
        {
            // 校验工作表名称与箱柜集合有效性
            if (string.IsNullOrEmpty(sheetName) || cabinets == null) return;
            var list = cabinets as List<KeyValuePair<int, Models.CabinetAnchorModel>> ?? cabinets.ToList();
            if (list.Count == 0) return;

            // 构造工作簿隔离缓存键
            string wbKey = string.Empty;
            try { wbKey = Convert.ToString(wb?.FullName) ?? Convert.ToString(wb?.Name) ?? string.Empty; } catch { }
            string cacheKey = string.IsNullOrEmpty(wbKey) ? sheetName : $"{wbKey}::{sheetName}";
            var now = DateTime.UtcNow;

            // 同步写入工作簿隔离缓存 (避免裸表名跨工作簿串读)
            _sheetValidCabinetsCache[cacheKey] = (now, list);
            // 联动清理旧的事件行号索引缓存，触发下次按最新锚点重建
            ExcelEventManager.InvalidateCabinetRowLookupCache(sheetName);
        }

        /// <summary>
        /// 单台直通新建箱柜完成后，增量更新内存缓存（原有明细行顺延 +1 并追加新箱柜锚点），免除下一次抓系统图全表重扫
        /// </summary>
        internal static void AppendCabinetToCacheAfterDirectInsert(
            dynamic sheet,
            dynamic? wb,
            string sheetName,
            int newK,
            int newSumRow,
            int newDetRow,
            int newSubsumRow,
            int newTolsumRow,
            bool insertedSummaryRow)
        {
            // 校验工作表名称有效性
            if (string.IsNullOrEmpty(sheetName) || newK <= 0) return;

            // 构造缓存键并尝试读取现有缓存
            string wbKey = string.Empty;
            try { wbKey = Convert.ToString(wb?.FullName) ?? Convert.ToString(wb?.Name) ?? string.Empty; } catch { }
            string cacheKey = string.IsNullOrEmpty(wbKey) ? sheetName : $"{wbKey}::{sheetName}";

            List<KeyValuePair<int, Models.CabinetAnchorModel>> list;
            if (_sheetValidCabinetsCache.TryGetValue(cacheKey, out var cached) &&
                cached.Cabinets != null && cached.Cabinets.Count > 0)
            {
                // 复制已有箱柜列表，若插入了汇总行则同步顺延所有已有箱柜明细行号 (+1)
                list = new List<KeyValuePair<int, Models.CabinetAnchorModel>>(cached.Cabinets.Count + 1);
                foreach (var kv in cached.Cabinets)
                {
                    if (kv.Key == newK || kv.Value == null) continue;
                    if (insertedSummaryRow)
                    {
                        if (kv.Value.DetRow > 0) kv.Value.DetRow += 1;
                        if (kv.Value.SubsumRow > 0) kv.Value.SubsumRow += 1;
                        if (kv.Value.TolsumRow > 0) kv.Value.TolsumRow += 1;
                    }
                    list.Add(kv);
                }
            }
            else
            {
                list = new List<KeyValuePair<int, Models.CabinetAnchorModel>>();
            }

            // 构造新箱柜纯整数锚点模型并追加至缓存
            var newAnchor = new Models.CabinetAnchorModel
            {
                SumRow = newSumRow,
                DetRow = newDetRow,
                SubsumRow = newSubsumRow,
                TolsumRow = newTolsumRow
            };
            list.Add(new KeyValuePair<int, Models.CabinetAnchorModel>(newK, newAnchor));

            // 刷新缓存时间戳并仅写回工作簿隔离键
            var now = DateTime.UtcNow;
            _sheetValidCabinetsCache[cacheKey] = (now, list);
            // 联动清理旧的事件行号索引缓存，保证新增箱柜即时生效
            ExcelEventManager.InvalidateCabinetRowLookupCache(sheetName);
        }

        /// <summary>
        /// 任意位置插入单台箱柜后增量更新内存缓存（同步偏移受影响的既有行号并追加新箱柜锚点），免除连续复制/剪切粘贴全表重扫
        /// </summary>
        internal static void UpdateCabinetCacheAfterInsert(
            dynamic sheet,
            dynamic? wb,
            string sheetName,
            int insertSumRow,
            int insertDetailRow,
            int detailBlockRowCount,
            int newK,
            int newDetRow,
            int newSubsumRow,
            int newTolsumRow)
        {
            if (string.IsNullOrEmpty(sheetName) || newK <= 0) return;

            string wbKey = string.Empty;
            try { wbKey = Convert.ToString(wb?.FullName) ?? Convert.ToString(wb?.Name) ?? string.Empty; } catch { }
            string cacheKey = string.IsNullOrEmpty(wbKey) ? sheetName : $"{wbKey}::{sheetName}";

            if (!_sheetValidCabinetsCache.TryGetValue(cacheKey, out var cached) ||
                cached.Cabinets == null || cached.Cabinets.Count == 0)
            {
                InvalidateSheetCabinetsCache(sheetName);
                return;
            }

            static int ShiftRow(int r, int sumIns, int detIns, int detCount)
            {
                if (r <= 0) return r;
                if (sumIns > 0 && r >= sumIns) r += 1;
                if (detCount > 0 && detIns > 0 && r >= detIns) r += detCount;
                return r;
            }

            var updated = new List<KeyValuePair<int, Models.CabinetAnchorModel>>(cached.Cabinets.Count + 1);
            foreach (var kv in cached.Cabinets)
            {
                if (kv.Key == newK || kv.Value == null) continue;
                var anc = kv.Value;
                anc.SumRow = ShiftRow(anc.SumRow, insertSumRow, insertDetailRow, detailBlockRowCount);
                anc.DetRow = ShiftRow(anc.DetRow, insertSumRow, insertDetailRow, detailBlockRowCount);
                anc.SubsumRow = ShiftRow(anc.SubsumRow, insertSumRow, insertDetailRow, detailBlockRowCount);
                anc.TolsumRow = ShiftRow(anc.TolsumRow, insertSumRow, insertDetailRow, detailBlockRowCount);
                updated.Add(kv);
            }

            var newAnchor = new Models.CabinetAnchorModel
            {
                SumRow = insertSumRow,
                DetRow = newDetRow,
                SubsumRow = newSubsumRow,
                TolsumRow = newTolsumRow
            };
            try
            {
                if (insertSumRow > 0) newAnchor.Sum = sheet.Cells[insertSumRow, 1];
                if (newDetRow > 0) newAnchor.Det = sheet.Cells[newDetRow, 1];
                if (newSubsumRow > 0) newAnchor.Subsum = sheet.Cells[newSubsumRow, 1];
                if (newTolsumRow > 0) newAnchor.Tolsum = sheet.Cells[newTolsumRow, 1];
            }
            catch { }

            updated.Add(new KeyValuePair<int, Models.CabinetAnchorModel>(newK, newAnchor));
            updated.Sort((a, b) =>
            {
                int ra = a.Value.SumRow > 0 ? a.Value.SumRow : a.Value.DetRow;
                int rb = b.Value.SumRow > 0 ? b.Value.SumRow : b.Value.DetRow;
                return ra.CompareTo(rb);
            });

            _sheetValidCabinetsCache[cacheKey] = (DateTime.UtcNow, updated);
            ExcelServices.InvalidateCategoryRowCache(sheetName);
            ExcelEventManager.InvalidateCabinetRowLookupCache(sheetName);
        }

        /// <summary>
        /// 物理删除部分箱柜后增量更新内存缓存（移除被删箱柜并同步上移受影响的剩余箱柜行号），免除连续剪切/删除后全表重扫
        /// </summary>
        internal static void UpdateCabinetCacheAfterDelete(
            dynamic? wb,
            string sheetName,
            HashSet<int> deletedKs,
            List<(int SumRow, int DetailStartRow, int DetailEndRow)> deletedBlocks)
        {
            if (string.IsNullOrEmpty(sheetName) || deletedKs == null || deletedKs.Count == 0) return;

            string wbKey = string.Empty;
            try { wbKey = Convert.ToString(wb?.FullName) ?? Convert.ToString(wb?.Name) ?? string.Empty; } catch { }
            string cacheKey = string.IsNullOrEmpty(wbKey) ? sheetName : $"{wbKey}::{sheetName}";

            if (!_sheetValidCabinetsCache.TryGetValue(cacheKey, out var cached) ||
                cached.Cabinets == null || cached.Cabinets.Count == 0)
            {
                InvalidateSheetCabinetsCache(sheetName);
                return;
            }

            int ShiftUp(int r)
            {
                if (r <= 0) return r;
                int delta = 0;
                foreach (var blk in deletedBlocks)
                {
                    if (blk.SumRow > 0 && blk.SumRow < r) delta += 1;
                    if (blk.DetailStartRow > 0 && blk.DetailEndRow >= blk.DetailStartRow && blk.DetailEndRow < r)
                    {
                        delta += (blk.DetailEndRow - blk.DetailStartRow + 1);
                    }
                }
                return Math.Max(1, r - delta);
            }

            var updated = new List<KeyValuePair<int, Models.CabinetAnchorModel>>(cached.Cabinets.Count);
            foreach (var kv in cached.Cabinets)
            {
                if (deletedKs.Contains(kv.Key) || kv.Value == null) continue;
                var anc = kv.Value;
                anc.SumRow = ShiftUp(anc.SumRow);
                anc.DetRow = ShiftUp(anc.DetRow);
                anc.SubsumRow = ShiftUp(anc.SubsumRow);
                anc.TolsumRow = ShiftUp(anc.TolsumRow);
                updated.Add(kv);
            }

            if (updated.Count > 0)
            {
                _sheetValidCabinetsCache[cacheKey] = (DateTime.UtcNow, updated);
            }
            else
            {
                _sheetValidCabinetsCache.Remove(cacheKey);
            }
            ExcelServices.InvalidateCategoryRowCache(sheetName);
            ExcelEventManager.InvalidateCabinetRowLookupCache(sheetName);
        }


        /// <summary>
        /// 根据指定的物理行号智能匹配其所属的箱柜锚点对象 (命中汇总行或明细大标题至总计行区间)
        /// 遵循规则 6 架构标准
        /// </summary>
        /// <param name="validCabinets">有效箱柜映射集合</param>
        /// <param name="row">待匹配的物理行号</param>
        /// <returns>匹配命中的箱柜键值对实体，未命中返回 null</returns>
        public static KeyValuePair<int, Models.CabinetAnchorModel>? FindCabinetByRow(
            IEnumerable<KeyValuePair<int, Models.CabinetAnchorModel>> validCabinets,
            int row)
        {
            // 校验入参与行号有效性
            if (validCabinets == null || row <= 0) return null;

            // 遍历所有有效箱柜进行区间命中判定
            foreach (var cab in validCabinets)
            {
                // 核心防护：优先读取纯内存整数行号，若回退 COM 则增加 try-catch 保护，彻底杜绝 0x800A01A8 异常
                int sumR = cab.Value.SumRow;
                if (sumR <= 0 && cab.Value.Sum != null) { try { sumR = Convert.ToInt32(cab.Value.Sum.Row); } catch { } }
                int detR = cab.Value.DetRow;
                if (detR <= 0 && cab.Value.Det != null) { try { detR = Convert.ToInt32(cab.Value.Det.Row); } catch { } }
                int tolR = cab.Value.TolsumRow;
                if (tolR <= 0 && cab.Value.Tolsum != null) { try { tolR = Convert.ToInt32(cab.Value.Tolsum.Row); } catch { } }
                if (tolR <= 0) tolR = detR > 0 ? detR + 27 : 0;

                // 判定行号是否命中汇总行，或落在明细大标题至总计行下方3行报价人信息完整区间 (规则 6 扩展)
                if (row == sumR || (detR > 0 && row >= (detR - 3) && row <= (tolR + 3)))
                {
                    // 返回命中的箱柜键值对
                    return cab;
                }
            }

            // 未命中返回 null
            return null;
        }

        /// <summary>
        /// 从 Excel Application 当前选区 (Selection) 智能扫描并提取所有命中的箱柜实体列表 (支持单选、跨行选区及离散 Areas)
        /// 遵循规则 6 架构标准，按汇总行物理行号升序排列并去重
        /// </summary>
        /// <param name="app">Excel Application COM 接口实例</param>
        /// <param name="validCabinets">当前工作表有效箱柜映射列表</param>
        /// <param name="fallbackActiveCell">当选区未匹配到任何箱柜时，是否尝试回退检查 ActiveCell (默认 true)</param>
        /// <param name="fallbackSingle">当仍未命中且当前工作表仅有 1 台箱柜时是否自动回退该箱柜 (默认 true)</param>
        /// <returns>命中的有效箱柜键值对集合 (保证非空，按行号升序排列)</returns>
        public static List<KeyValuePair<int, Models.CabinetAnchorModel>> GetSelectedCabinets(
            object app,
            List<KeyValuePair<int, Models.CabinetAnchorModel>> validCabinets,
            bool fallbackActiveCell = true,
            bool fallbackSingle = true)
        {
            // 校验入参有效性
            if (app == null || validCabinets == null || validCabinets.Count == 0)
            {
                // 返回空列表
                return new List<KeyValuePair<int, Models.CabinetAnchorModel>>();
            }

            // 存储用户选区覆盖的所有物理行号集合 (使用 HashSet 防重复)
            var selectedRows = new HashSet<int>();
            try
            {
                // 转换 COM 句柄
                dynamic dApp = app;
                // 获取当前活动工作表的选区对象
                dynamic? selection = dApp.Selection;
                if (selection != null)
                {
                    // 获取 Areas 区域集合 (支持 Ctrl 离散多选与多区域)
                    dynamic areas = selection.Areas;
                    int areaCount = 1;
                    try { areaCount = Convert.ToInt32(areas.Count); } catch { }

                    // 遍历所有选区 Area
                    for (int a = 1; a <= areaCount; a++)
                    {
                        // 获取单个 Area 对象
                        dynamic area = areaCount > 1 ? areas[a] : selection;
                        int startRow = Convert.ToInt32(area.Row);
                        int rowCount = Convert.ToInt32(area.Rows.Count);

                        // 将该区域覆盖的所有行号加入集合
                        for (int r = startRow; r < startRow + rowCount; r++)
                        {
                            selectedRows.Add(r);
                        }
                    }
                }
            }
            catch { }

            // 存储命中匹配的箱柜字典 (以箱柜序号 K 作为键去重)
            var matchedDict = new Dictionary<int, KeyValuePair<int, Models.CabinetAnchorModel>>();

            // 1. 若提取到了选区行号，逐行调用 FindCabinetByRow 匹配箱柜
            if (selectedRows.Count > 0)
            {
                // 遍历所有选中的物理行号
                foreach (int row in selectedRows)
                {
                    // 查找命中的箱柜实体
                    var matched = FindCabinetByRow(validCabinets, row);
                    if (matched.HasValue && !matchedDict.ContainsKey(matched.Value.Key))
                    {
                        // 记录命中的箱柜
                        matchedDict.Add(matched.Value.Key, matched.Value);
                    }
                }
            }

            // 2. 若选区未匹配到任何箱柜且允许回退 ActiveCell 光标
            if (matchedDict.Count == 0 && fallbackActiveCell)
            {
                int activeRow = 0;
                try
                {
                    // 获取活动焦点单元格行号
                    dynamic dApp = app;
                    dynamic? activeCell = dApp.ActiveCell;
                    if (activeCell != null) activeRow = Convert.ToInt32(activeCell.Row);
                }
                catch { }

                // 若活动行号有效进行匹配
                if (activeRow > 0)
                {
                    // 查找当前光标命中的箱柜
                    var matched = FindCabinetByRow(validCabinets, activeRow);
                    if (matched.HasValue && !matchedDict.ContainsKey(matched.Value.Key))
                    {
                        // 加入字典
                        matchedDict.Add(matched.Value.Key, matched.Value);
                    }
                }
            }

            // 3. 若仍未匹配到且允许单箱柜自动回退 (当且仅当当前表仅有 1 台箱柜)
            if (matchedDict.Count == 0 && fallbackSingle && validCabinets.Count == 1)
            {
                // 回退返回当前唯一的箱柜
                return new List<KeyValuePair<int, Models.CabinetAnchorModel>> { validCabinets[0] };
            }

            // 4. 将命中箱柜集合按汇总行物理行号从上到下升序排序输出
            var resultList = new List<KeyValuePair<int, Models.CabinetAnchorModel>>(matchedDict.Values);
            resultList.Sort((a, b) =>
            {
                // 核心防护：优先使用纯整数缓存行号，并在 COM 访问时添加安全捕获，彻底杜绝 0x800A01A8 报错
                int rowA = a.Value.SumRow;
                if (rowA <= 0 && a.Value.Sum != null) { try { rowA = Convert.ToInt32(a.Value.Sum.Row); } catch { } }
                int rowB = b.Value.SumRow;
                if (rowB <= 0 && b.Value.Sum != null) { try { rowB = Convert.ToInt32(b.Value.Sum.Row); } catch { } }
                return rowA.CompareTo(rowB);
            });

            // 返回排序后的箱柜列表
            return resultList;
        }

        /// <summary>
        /// 从 Excel Application 活动单元格光标或选区智能匹配所属箱柜 (支持单箱柜自动兜底)
        /// </summary>
        /// <param name="app">Excel Application COM 接口实例</param>
        /// <param name="validCabinets">当前工作表有效箱柜映射列表</param>
        /// <param name="fallbackSingle">当未命中且当前表仅有 1 台箱柜时是否自动回退该箱柜 (默认 true)</param>
        /// <returns>匹配到的箱柜实体，未命中返回 null</returns>
        public static KeyValuePair<int, Models.CabinetAnchorModel>? GetActiveCabinet(
            object app,
            List<KeyValuePair<int, Models.CabinetAnchorModel>> validCabinets,
            bool fallbackSingle = true)
        {
            // 校验入参有效性
            if (app == null || validCabinets == null || validCabinets.Count == 0) return null;

            // 调用通用选区与光标扫描方法
            var list = GetSelectedCabinets(app, validCabinets, fallbackActiveCell: true, fallbackSingle: fallbackSingle);

            // 若命中返回首个匹配的箱柜
            if (list != null && list.Count > 0)
            {
                // 返回首个命中实体
                return list[0];
            }

            // 未匹配到返回 null
            return null;
        }



        /// <summary>
        /// 遍历当前工作簿中的所有工作表，根据顶部汇总与明细特征自动校准补齐 4 个定义名称
        /// 遵循规则 6 架构与规则 7 内存批量读入
        /// </summary>
        /// <param name="targetWb">目标工作簿 COM 对象，若为空则自动使用当前活动工作簿</param>
        /// <returns>修复/校准的箱柜总数</returns>
        public static int FixAndFillCabinetNamesForAllSheets(dynamic? targetWb = null)
        {
            // 记录全局处理的箱柜累计总数
            int totalFixedCabinets = 0;
            try
            {
                // 获取 Excel 应用程序实例 (安全调用)
                dynamic? app = ExcelDnaSafeAccessor.GetApplication();
                if (app == null) return 0;

                // 若未传入工作簿则获取当前激活的工作簿
                if (targetWb == null) targetWb = app.ActiveWorkbook;
                if (targetWb == null) return 0;

                // 暂存屏刷、警告与事件响应状态以提升执行效率
                bool prevUpdating = app.ScreenUpdating;
                bool prevAlerts = app.DisplayAlerts;
                bool prevEvents = app.EnableEvents;

                // 关闭界面交互刷新提效
                app.ScreenUpdating = false;
                app.DisplayAlerts = false;
                app.EnableEvents = false;

                try
                {
                    // 遍历工作簿中的每一个工作表
                    foreach (dynamic sheet in targetWb.Worksheets)
                    {
                        // 针对单张工作表强制执行全量定义名称补齐与校准自愈 (forceRebuild: true 杜绝嗅探误判跳过)
                        totalFixedCabinets += FixAndFillCabinetNamesForSheet(sheet, forceRebuild: true);
                    }
                }
                finally
                {
                    // 恢复原始运行状态
                    app.ScreenUpdating = prevUpdating;
                    app.DisplayAlerts = prevAlerts;
                    app.EnableEvents = prevEvents;
                }
            }
            catch (Exception ex)
            {
                // 记录遍历补齐定义名称异常日志
                LogHelper.WriteLog($"遍历补齐工作簿定义名称失败: {ex.Message}");
            }

            // 返回累计修复的箱柜数量
            return totalFixedCabinets;
        }

        // 线程安全警告收集集合：记录最近一次箱柜校准/识别中未匹配预设方案等警告
        private static readonly System.Collections.Concurrent.ConcurrentBag<string> _cabinetWarnings = new();

        /// <summary>
        /// 清空最近一次收集的箱柜校准与费用匹配警告信息
        /// </summary>
        public static void ClearCabinetWarnings()
        {
            // 清空线程安全集合中所有历史警告
            while (_cabinetWarnings.TryTake(out _)) { }
        }

        /// <summary>
        /// 获取当前收集到的所有去重箱柜校准与费用匹配警告信息列表
        /// </summary>
        /// <returns>去重后的警告提示文本列表</returns>
        public static List<string> GetCabinetWarnings()
        {
            // 返回去重后的警告集合列表
            return _cabinetWarnings.Distinct().ToList();
        }

        /// <summary>
        /// 记录单条箱柜警告信息
        /// </summary>
        /// <param name="warning">警告信息内容</param>
        public static void AddCabinetWarning(string warning)
        {
            // 校验入参有效性
            if (!string.IsNullOrWhiteSpace(warning))
            {
                // 添加到线程安全集合中
                _cabinetWarnings.Add(warning.Trim());
            }
        }

        /// <summary>
        /// 检查指定工作表名称是否为非箱柜分类表的保留/报表工作表（如项目信息、封面、屏柜汇总表等）
        /// 避免被误当做箱柜明细表执行定义名称自愈导致篡改报表内容与公式
        /// </summary>
        /// <param name="sheetName">工作表名称</param>
        /// <returns>若为系统保留表或报表表返回 true，否则返回 false</returns>
        public static bool IsReservedOrReportSheet(string sheetName)
        {
            // 判空安全处理
            if (string.IsNullOrWhiteSpace(sheetName)) return false;
            // 去除首尾空白字符
            string trimmed = sheetName.Trim();
            // 系统保留与报表工作表黑名单 --硬编码: 系统保留表名--
            var reservedSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "项目信息", "封面", "元件汇总表", "材料分布表",
                "元件汇总分布表", "元件汇总调价清单", "屏柜汇总表", "屏柜分项表", "元器件数据管理", "汇总调价表",
                // 包含工作簿级常驻隐藏模板表及辅助字典表，防止被误判为业务分类表
                "采购清单", "询价清单", "领料清单", "人工清单", "成品交接单", "尺寸安装方式", "9x41标签", "二次元器件汇总", "元件分布明细", "跨表查找结果", "_CabinetTemplate_",
                "选择表", "云端箱柜属性"
            };
            // 匹配黑名单中的保留表名
            if (reservedSheets.Contains(trimmed)) return true;
            // 容错匹配以“分项表”结尾的独立工作表
            if (trimmed.EndsWith("分项表", StringComparison.OrdinalIgnoreCase)) return true;
            // 默认非保留表
            return false;
        }

        // 缓存各工作簿对应的合法项目分类工作表名称集合，以及最后缓存时间 (带 10 秒轻量有效性与版本自愈)
        private static readonly Dictionary<string, (DateTime CacheTime, HashSet<string> CategorySheets)> _projectCategorySheetsCache =
            new Dictionary<string, (DateTime, HashSet<string>)>(StringComparer.OrdinalIgnoreCase);

        // 线程安全互斥锁
        private static readonly object _categorySheetsCacheLock = new object();

        /// <summary>
        /// 主动清空项目分类工作表白名单缓存 (当工作簿新建、重命名、删除分类或切换工作簿时调用)
        /// </summary>
        public static void InvalidateProjectCategorySheetCache()
        {
            lock (_categorySheetsCacheLock)
            {
                // 清空全部工作簿分类表白名单缓存
                _projectCategorySheetsCache.Clear();
            }
        }

        // 工作簿是否为成套工程的短效纯内存缓存 (Key: 工作簿全路径或名称, Value: (是否成套工程, 缓存时间戳))
        private static readonly System.Collections.Concurrent.ConcurrentDictionary<string, (bool IsProject, DateTime CacheTime)> _projectWorkbookCache =
            new System.Collections.Concurrent.ConcurrentDictionary<string, (bool, DateTime)>();

        // 工作簿短效缓存有效期 (优化提升至 60 秒，有效规避跨工作簿切换反复穿透扫描)
        private static readonly TimeSpan _projectWorkbookCacheExpiry = TimeSpan.FromSeconds(60);

        /// <summary>
        /// 判定指定 Excel 工作簿是否属于标准的成套电气报价工程工作簿
        /// 核心准入标准：工作簿中必须显式包含名为【项目信息】的主表中枢
        /// </summary>
        /// <param name="wb">工作簿 COM 对象</param>
        /// <returns>若包含【项目信息】表返回 true，否则返回 false</returns>
        public static bool IsProjectWorkbook(object? wb)
        {
            // 校验工作簿对象有效性
            if (wb == null) return false;

            try
            {
                dynamic dWb = wb;
                // 提取工作簿唯一标识键 (优先使用 FullName，未存盘使用 Name)
                string wbKey = string.Empty;
                try { wbKey = Convert.ToString(dWb.FullName)?.Trim() ?? ""; } catch { }
                if (string.IsNullOrEmpty(wbKey))
                {
                    // 兜底提取纯工作簿名称
                    try { wbKey = Convert.ToString(dWb.Name)?.Trim() ?? ""; } catch { }
                }
                // 若仍为空则采用对象的散列码
                if (string.IsNullOrEmpty(wbKey)) wbKey = wb.GetHashCode().ToString();

                var now = DateTime.UtcNow;
                // 1. 高速纯内存缓存拦截 (0ms 纯内存命中，消除反复遍历与 COM 查询开销)
                if (_projectWorkbookCache.TryGetValue(wbKey, out var cached) && (now - cached.CacheTime) < _projectWorkbookCacheExpiry)
                {
                    // 命中有期内的内存缓存直接返回判定结果
                    return cached.IsProject;
                }

                bool isProj = false;
                // 2. 遍历工作簿的所有工作表名称进行比对 (杜绝通过 Sheets["项目信息"] 引发 COM 异常和栈解开)
                if (dWb.Worksheets != null)
                {
                    foreach (dynamic ws in dWb.Worksheets)
                    {
                        try
                        {
                            // 提取当前工作表名称
                            string sName = Convert.ToString(ws.Name)?.Trim() ?? "";
                            // 匹配是否存在“项目信息”工作表
                            if (string.Equals(sName, "项目信息", StringComparison.OrdinalIgnoreCase))
                            {
                                isProj = true;
                                break;
                            }
                        }
                        catch { }
                    }
                }

                // 3. 记录判定结果至短效内存缓存中
                _projectWorkbookCache[wbKey] = (isProj, now);
                return isProj;
            }
            catch { }

            // 未找到【项目信息】工作表，判定为普通常规工作簿
            return false;
        }

        /// <summary>
        /// 从当前工作簿的【项目信息】工作表中获取已登记在册的分类明细工作表名称白名单
        /// 遵循规则 7：采用二维数组单次 COM 读取到内存进行高速解析
        /// </summary>
        /// <param name="wb">目标工作簿 COM 对象</param>
        /// <param name="forceRefresh">是否强制刷新缓存 (默认 false)</param>
        /// <returns>已登记的有效分类明细工作表名称白名单集合</returns>
        public static HashSet<string> GetProjectCategorySheetNames(object? wb, bool forceRefresh = false)
        {
            // 校验工作簿有效性与是否包含【项目信息】表
            if (wb == null || !IsProjectWorkbook(wb))
            {
                // 非工程工作簿直接返回空集合
                return new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            }

            try
            {
                dynamic dWb = wb;
                // 提取工作簿唯一标识键 (优先使用 FullName 或 Name，若为空则生成哈希键)
                string wbKey = "";
                try { wbKey = Convert.ToString(dWb.FullName) ?? Convert.ToString(dWb.Name) ?? ""; } catch { }
                if (string.IsNullOrEmpty(wbKey)) wbKey = wb.GetHashCode().ToString();

                var now = DateTime.UtcNow;

                // 1. 检查内存缓存 (60秒内有效且非强制刷新)
                lock (_categorySheetsCacheLock)
                {
                    if (!forceRefresh && _projectCategorySheetsCache.TryGetValue(wbKey, out var entry))
                    {
                        if ((now - entry.CacheTime).TotalSeconds < 60)
                        {
                            // 纯内存命中直出 (0ms 零 COM 调用)
                            return entry.CategorySheets;
                        }
                    }
                }

                // 2. 收集工作簿中物理存在的全部工作表名称集合，用于交叉验证
                var existingSheets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                try
                {
                    if (dWb.Worksheets != null)
                    {
                        foreach (dynamic ws in dWb.Worksheets)
                        {
                            try
                            {
                                string wName = Convert.ToString(ws.Name)?.Trim() ?? "";
                                if (!string.IsNullOrEmpty(wName)) existingSheets.Add(wName);
                            }
                            catch { }
                        }
                    }
                }
                catch { }

                var categoryNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                // 3. 从【项目信息】工作表中读取分类汇总区域
                dynamic? infoSheet = null;
                try { infoSheet = dWb.Sheets["项目信息"]; } catch { }

                if (infoSheet != null)
                {
                    // 读取配置中的分类汇总起始物理行号与最大扫描数
                    var cfg = ConfigManager.Instance.Current.Excel;
                    int startRow = cfg.ProjectInfoCategorySummaryStartRow; // 默认 29
                    int maxScan = cfg.ProjectInfoCategorySummaryMaxScanRows; // 默认 50
                    int endRow = startRow + maxScan - 1;

                    // 规则 7: 一次性读取【项目信息】A 列至 B 列 (序号与分类名) 到内存二维数组
                    object[,]? matrix = null;
                    try
                    {
                        dynamic rng = infoSheet.Range[$"A{startRow}:B{endRow}"];
                        matrix = rng?.Value2 as object[,];
                    }
                    catch { }

                    if (matrix != null)
                    {
                        int rows = matrix.GetLength(0);
                        for (int i = 1; i <= rows; i++)
                        {
                            int physicalRow = startRow + i - 1;
                            // 提取 B 列内容
                            string cellB = Convert.ToString(matrix[i, 2])?.Trim() ?? "";

                            // 遇到小计或合计行，说明分类汇总已结束，立即终止扫描
                            if (cellB.Contains("小计") || cellB.Contains("合计")) break;

                            // 提取可能存在的分类表名
                            string candidateName = "";

                            // 优先尝试从 A 列超链接中提取目标 SheetName
                            try
                            {
                                dynamic cellA = infoSheet.Cells[physicalRow, 1];
                                if (cellA.Hyperlinks != null && cellA.Hyperlinks.Count > 0)
                                {
                                    string subAddr = Convert.ToString(cellA.Hyperlinks[1].SubAddress)?.Trim() ?? "";
                                    if (!string.IsNullOrEmpty(subAddr))
                                    {
                                        // 提取超链接中的工作表名 (例如 '分类1'!A1 -> 分类1)
                                        int exclamIdx = subAddr.IndexOf('!');
                                        if (exclamIdx > 0)
                                        {
                                            candidateName = subAddr.Substring(0, exclamIdx).Trim('\'', ' ', '"');
                                        }
                                        else
                                        {
                                            candidateName = subAddr.Trim('\'', ' ', '"');
                                        }
                                    }
                                }
                            }
                            catch { }

                            // 若超链接未提取到，且 B 列具有非空非破坏性文本，直接采用 B 列文本
                            if (string.IsNullOrEmpty(candidateName) && !string.IsNullOrWhiteSpace(cellB) &&
                                !cellB.Contains("#REF") && !cellB.StartsWith("#"))
                            {
                                candidateName = cellB;
                            }

                            // 若成功解析出候选表名，且该工作表确实物理存在于工作簿中，且非系统保留表
                            if (!string.IsNullOrEmpty(candidateName) &&
                                existingSheets.Contains(candidateName) &&
                                !IsReservedOrReportSheet(candidateName))
                            {
                                categoryNames.Add(candidateName);
                            }
                        }
                    }
                }

                // 4. 将提取结果写入轻量内存缓存
                lock (_categorySheetsCacheLock)
                {
                    _projectCategorySheetsCache[wbKey] = (DateTime.UtcNow, categoryNames);
                }

                return categoryNames;
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[ProjectCategory] 提取项目分类表白名单异常: {ex.Message}");
                return new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            }
        }

        /// <summary>
        /// 综合判定指定工作表是否为属于当前工程中受纳管的标准分类明细工作表
        /// 遵循白名单中枢驱动原则：只有所属工作簿为工程工作簿，且表名在【项目信息】中登记，才判定为 true
        /// </summary>
        /// <param name="sheet">目标工作表 COM 对象</param>
        /// <param name="wb">所属工作簿 COM 对象 (可选，若为空自动向上追溯)</param>
        /// <returns>若为受纳管的标准分类明细表返回 true，否则返回 false</returns>
        public static bool IsProjectCategorySheet(object? sheet, object? wb = null)
        {
            // 校验工作表对象有效性
            if (sheet == null) return false;

            try
            {
                dynamic dSheet = sheet;
                string sheetName = Convert.ToString(dSheet.Name)?.Trim() ?? "";
                if (string.IsNullOrEmpty(sheetName)) return false;

                // 核心安全守门一：若为系统保留表或报表表，直接返回 false
                if (IsReservedOrReportSheet(sheetName)) return false;

                // 向上追溯所属工作簿
                dynamic? dWb = wb;
                if (dWb == null)
                {
                    try { dWb = dSheet.Parent; } catch { }
                }

                // 核心安全守门二：若工作簿不是合法的成套工程工作簿 (不包含【项目信息】)，直接返回 false
                if (!IsProjectWorkbook(dWb)) return false;

                // 核心安全守门三：从【项目信息】白名单中检索当前表名
                var allowedCategories = GetProjectCategorySheetNames(dWb);
                return allowedCategories.Contains(sheetName);
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 针对单张工作表，根据顶部汇总与明细区域特征校准补齐 4 个定义名称
        /// 规则 6: Cab_Sum_k (汇总行), Cab_Det_k (信息行), Cab_Subsum_k (小计行), Cab_Tolsum_k (总计行)
        /// 规则 7: 采用数组一次性读到内存
        /// 架构优化：内置健康嗅探守门（Lazy Check），健康完好时耗时 0ms 直接跳过，仅在定义名称缺失或损坏时才执行逆向反推自愈
        /// </summary>
        /// <param name="sheet">目标工作表 COM 引用</param>
        /// <param name="forceRebuild">是否强制全量重建（默认 false，走轻量健康嗅探守门）</param>
        /// <returns>当前工作表有效/修复的箱柜数量</returns>
        public static int FixAndFillCabinetNamesForSheet(dynamic sheet, bool forceRebuild = false)
        {
            // 校验工作表入参有效性
            if (sheet == null) return 0;

            try
            {
                // 获取工作表名称
                string sheetName = Convert.ToString(sheet.Name) ?? "";
                if (string.IsNullOrWhiteSpace(sheetName)) return 0;

                // 诊断探针：记录自愈函数触发事件、表名与是否强制重建
                LogHelper.WriteLog($"[PROBE-FixAndFill] 进入: sheet={sheetName}, forceRebuild={forceRebuild}");

                // 核心安全守门：白名单中枢校验，仅允许在【项目信息】中登记的有效分类明细表执行自愈
                if (!IsProjectCategorySheet(sheet))
                {
                    // 普通外部表或系统保留表严禁执行箱柜定义名称自愈，杜绝篡改 A 列公式与注入定义名称
                    LogHelper.WriteLog($"[PROBE-FixAndFill] 拦截: sheet={sheetName} 非受管分类明细表，安全退出");
                    return 0;
                }

                // 读取 4 种定义名称前缀配置项 (零堆分配)
                var (sumPrefix, detPrefix, subsumPrefix, tolsumPrefix) = CabinetPrefixConfig.Current;

                // 读取顶部汇总行基准起始物理行号配置项 (默认 7)
                int cabSumStartRow = ConfigManager.Instance.Current.Excel.CabSumRowIndex;

                // 优化 3: 预定义现存定义名称映射缓存，避免在自愈流程中重复遍历整个工作簿的 Names 集合
                List<KeyValuePair<int, Models.CabinetAnchorModel>>? cachedExistingMap = null;

                // 1. 【防御性快速嗅探守门（Lazy Check）】：若非强制重建，优先校验现有定义名称健康度
                // 若本表已由代码或历史流程正确注册了完备的定义名称，耗时 0ms 直接跳过，彻底消灭性能损耗与启发式反噬
                if (!forceRebuild)
                {
                    try
                    {
                        // 尝试获取所属工作簿句柄以支持双作用域扫描
                        dynamic? parentWb = null;
                        try { parentWb = sheet.Parent; } catch { }

                        // 快速收集当前表的现有定义名称（注意 autoRebuildIfEmpty 设为 false，杜绝递归触发）
                        var existingNames = CollectAllDefinedNames(parentWb, sheet, autoRebuildIfEmpty: false);
                        // 构建现有定义名称映射列表
                        var existingMap = BuildCabinetMap(existingNames, sheetName, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);
                        // 缓存已收集的映射结果，供后文步骤 4 直接复用，彻底杜绝二次遍历 COM 集合
                        cachedExistingMap = existingMap as List<KeyValuePair<int, Models.CabinetAnchorModel>>;

                        // 校验现有定义名称的健康度与拓扑合法性
                        if (existingMap != null && existingMap.Count > 0)
                        {
                            bool isHealthy = true;
                            // 统计包含明细行 Det 的箱柜数量，并记录首个箱柜的 Det 物理行号 (避免 LINQ 动态调度 CS1977 异常)
                            int hasDetCount = 0;
                            int minDetRowForSum = 0;
                            foreach (var kv in existingMap)
                            {
                                // 若包含明细行锚点则累加，并取最小 Det 行作为顶部汇总区下界参照
                                if (kv.Value?.Det != null)
                                {
                                    hasDetCount++;
                                    int detR = kv.Value.DetRow > 0 ? kv.Value.DetRow : 0;
                                    if (detR <= 0) { try { detR = Convert.ToInt32(kv.Value.Det.Row); } catch { } }
                                    if (detR > 0 && (minDetRowForSum <= 0 || detR < minDetRowForSum)) minDetRowForSum = detR;
                                }
                            }

                            // 规则 7 & 8: 一次性读取顶部汇总区（起始行至首个箱柜 Det 行 - 3，无明细时回退 500 行）
                            int sumEndRow = minDetRowForSum > 0 ? Math.Max(cabSumStartRow, minDetRowForSum - 3) : 500;
                            try
                            {
                                dynamic checkRange = sheet.Range[$"A{cabSumStartRow}:G{sumEndRow}"];
                                object[,]? checkArr = checkRange.Value2 as object[,];
                                object[,]? checkFormulaArr = checkRange.Formula as object[,];
                                if (checkArr != null)
                                {
                                    int physicalSumCount = 0;
                                    int maxR = checkArr.GetLength(0);
                                    // 遍历数组统计具有柜号或设备名称的物理箱柜行
                                    for (int cr = 1; cr <= maxR; cr++)
                                    {
                                        string bVal = Convert.ToString(checkArr[cr, 2])?.Trim() ?? "";
                                        string cVal = Convert.ToString(checkArr[cr, 3])?.Trim() ?? "";
                                        if (bVal.Length > 0 || cVal.Length > 0)
                                        {
                                            // 遇汇总小计或总计行立即截断
                                            if (bVal.Contains("小计") || bVal.Contains("总计") || cVal.Contains("小计") || cVal.Contains("总计"))
                                                break;
                                            physicalSumCount++;
                                        }
                                        else
                                        {
                                            // 遇到明细表头大标题行截断
                                            string aVal = Convert.ToString(checkArr[cr, 1])?.Trim() ?? "";
                                            if (aVal.Contains("序号") || aVal.Contains("明细"))
                                                break;
                                        }
                                    }

                                    // 若物理箱柜数大于现有定义名称数量，说明存在断号未绑箱柜，唤醒全量自愈
                                    if (physicalSumCount > existingMap.Count)
                                    {
                                        LogHelper.WriteLog($"[PROBE-FixAndFill] 嗅探发现顶部物理箱柜数({physicalSumCount}) > 定义名称数({existingMap.Count})，判定残缺，触发全量自愈");
                                        isHealthy = false;
                                    }

                                    // 完美支持纯汇总箱柜：若存在缺失 Det 的箱柜，核实其是否为合法的纯汇总箱柜
                                    if (isHealthy && hasDetCount < existingMap.Count)
                                    {
                                        foreach (var kv in existingMap)
                                        {
                                            var anchor = kv.Value;
                                            // 仅核验未绑定明细行 Det 的箱柜
                                            if (anchor?.Det == null && anchor?.DetRow == 0)
                                            {
                                                int sRow = anchor?.Sum != null ? Convert.ToInt32(anchor.Sum.Row) : (anchor?.SumRow ?? 0);
                                                int relRow = sRow - cabSumStartRow + 1;
                                                // 校验汇总行是否落在预读数组范围内
                                                if (relRow >= 1 && relRow <= maxR)
                                                {
                                                    string gVal = Convert.ToString(checkArr[relRow, 7])?.Trim() ?? "";
                                                    string gFormula = checkFormulaArr != null ? (Convert.ToString(checkFormulaArr[relRow, 7])?.Trim() ?? "") : "";

                                                    // 纯汇总箱柜特征：单价为直接手填纯数字或空白，且无计算公式
                                                    bool isPureSummary = (double.TryParse(gVal, out _) || string.IsNullOrEmpty(gVal)) &&
                                                                         (string.IsNullOrEmpty(gFormula) || !gFormula.StartsWith("="));

                                                    // 若单价包含复杂公式，说明该箱柜本应有明细块却丢失了 Det，判定不健康唤醒自愈
                                                    if (!isPureSummary)
                                                    {
                                                        LogHelper.WriteLog($"[PROBE-FixAndFill] 箱柜 [{kv.Key}] 缺失Det锚点且G列包含公式({gFormula})，判定明细漏绑触发自愈");
                                                        isHealthy = false;
                                                        break;
                                                    }
                                                }
                                                else
                                                {
                                                    // 汇总行超出数组范围，判定不健康
                                                    isHealthy = false;
                                                    break;
                                                }
                                            }
                                        }
                                    }
                                }
                            }
                            catch { }

                            if (isHealthy)
                            {
                                // 逐个箱柜校验锚点有效性
                                foreach (var cab in existingMap)
                                {
                                    // 提取锚点模型对象
                                    var anchor = cab.Value;
                                    // 提取汇总行物理行号 (优先 COM Range，回退纯数字行号)
                                    int sRow = anchor.Sum != null ? Convert.ToInt32(anchor.Sum.Row) : anchor.SumRow;
                                    // 若行号小于起始汇总行，判定不健康
                                    if (sRow < cabSumStartRow) { isHealthy = false; break; }

                                    // 提取明细行物理行号 (若存在)
                                    int dRow = anchor.Det != null ? Convert.ToInt32(anchor.Det.Row) : anchor.DetRow;
                                    // 若具有明细行锚点，明细行物理行必须严格位于汇总行下方
                                    if (dRow > 0)
                                    {
                                        // 明细行必须位于汇总行下方
                                        if (dRow <= sRow) { isHealthy = false; break; }

                                        // 核心安全嗅探：检查明细表头行 (dRow + 1) A 列是否包含 #NAME? 或 #REF! 损坏
                                        try
                                        {
                                            // 提取明细表头 A 列当前显示文本
                                            string hText = Convert.ToString(sheet.Cells[dRow + 1, 1].Text) ?? "";
                                            // 若表头序号单元格呈现 #NAME? 或 #REF! 错误，坚决判定不健康以唤醒自愈
                                            if (hText.Contains("#NAME?") || hText.Contains("#REF!"))
                                            {
                                                // 标记为不健康状态，触发自愈修复
                                                isHealthy = false;
                                                break;
                                            }
                                        }
                                        catch { }

                                        // 提取小计行物理行号 (若存在)
                                        int subRow = anchor.Subsum != null ? Convert.ToInt32(anchor.Subsum.Row) : anchor.SubsumRow;
                                        // 若包含小计行锚点，必须位于明细表头行下方
                                        if (subRow > 0)
                                        {
                                            // 小计行必须大于明细行
                                            if (subRow <= dRow) { isHealthy = false; break; }

                                            // 提取总计行物理行号 (若存在)
                                            int tolRow = anchor.Tolsum != null ? Convert.ToInt32(anchor.Tolsum.Row) : anchor.TolsumRow;
                                            // 若包含总计行锚点，必须位于或等于小计行下方
                                            if (tolRow > 0 && tolRow < subRow) { isHealthy = false; break; }
                                        }
                                    }
                                }
                            }

                            // 若现有定义名称全部健康完好，耗时 0ms 直接返回现有箱柜数量，跳过后续所有 UsedRange 遍历与正则推导
                            if (isHealthy)
                            {
                                // 顺手将已校验健康的箱柜映射写入 60 秒内存缓存，避免后续 GetSheetValidCabinets 重复全表遍历 Names
                                CacheSheetValidCabinets(sheet, parentWb, sheetName, existingMap);
                                return existingMap.Count;
                            }
                        }
                    }
                    catch
                    {
                        // 嗅探阶段若遇任何异常，安全兜底放行至后续标准反推自愈流程
                    }
                }

                // 获取工作表已用区域 UsedRange
                dynamic usedRange = sheet.UsedRange;
                if (usedRange == null) return 0;

                // 获取已用区域起始行与总行数
                int usedStartRow = Convert.ToInt32(usedRange.Row);
                int totalRows = Convert.ToInt32(usedRange.Rows.Count);
                int usedEndRow = usedStartRow + totalRows - 1;
                if (totalRows <= 0) return 0;

                // 规则 7: 一次性读取已用区域的数值与公式数组到内存
                object[,]? valArray = null;
                object[,]? formulaArray = null;
                try { valArray = usedRange.Value2 as object[,]; } catch { }
                try { formulaArray = usedRange.Formula as object[,]; } catch { }
                if (valArray == null) return 0;

                // 获取内存二维数组的行列边界
                int arrRows = valArray.GetLength(0);
                int arrCols = valArray.GetLength(1);

                // 本地辅助函数：安全获取指定物理行和列(1-based)的纯文本
                string GetText(int r, int c)
                {
                    // 计算在二维数组中的相对行索引
                    int ar = r - usedStartRow + 1;
                    // 边界越界校验
                    if (ar < 1 || ar > arrRows || c < 1 || c > arrCols) return "";
                    // 提取并返回修剪后的单元格文本
                    return Convert.ToString(valArray[ar, c])?.Trim() ?? "";
                }

                // 本地辅助函数：安全获取指定物理行和列(1-based)的公式字符串
                string GetFormula(int r, int c)
                {
                    // 校验公式数组有效性
                    if (formulaArray == null) return "";
                    // 计算相对行索引
                    int ar = r - usedStartRow + 1;
                    // 边界越界校验
                    if (ar < 1 || ar > arrRows || c < 1 || c > arrCols) return "";
                    // 提取并返回修剪后的单元格公式
                    return Convert.ToString(formulaArray[ar, c])?.Trim() ?? "";
                }

                // 1. 【扫描明细区域中的所有箱柜信息行 Cab_Det】
                // 特征条件：A 列包含“柜号”或“箱柜”，且下一行 A 列包含“序号”或“项次”等表头标记
                var detRows = new List<int>();
                // 遍历已用区域扫描所有箱柜明细行 (<= usedEndRow 确保覆盖末尾箱柜)
                for (int r = cabSumStartRow + 1; r <= usedEndRow; r++)
                {
                    // 提取当前行 A 列与 B 列文本
                    string aText = GetText(r, 1);
                    string bText = GetText(r, 2);

                    // 核心过滤：排除大标题行 (包含“报价明细表”、“明细表”、“公司”等抬头)
                    if (aText.Contains("明细表") || aText.Contains("报价表") || aText.Contains("公司") ||
                        bText.Contains("明细表") || bText.Contains("报价表") || bText.Contains("公司"))
                    {
                        // 跳过公司抬头与总表大标题
                        continue;
                    }

                    // 判定当前行是否具备箱柜标识特征 (支持柜号、箱柜、图号，同时容错检测整行属性)
                    bool isCabInfo = aText.Contains("柜号") || aText.Contains("箱柜") || aText.Contains("图号") ||
                                    bText.Contains("柜号") || bText.Contains("箱柜") || bText.Contains("图号") ||
                                    GetText(r, 3).Contains("型号") || GetText(r, 10).Contains("箱体尺寸");

                    // 提取下一行 A、B、C 列文本 (用于强力识别元器件明细表头)
                    string nextAText = GetText(r + 1, 1);
                    string nextBText = GetText(r + 1, 2);
                    string nextCText = GetText(r + 1, 3);

                    // 判定下一行是否具备元件明细表头特征：
                    // 容错 A 列因删除定义名称公式断链呈现 -2146826259 (#REF!/#NAME?) 错误，关键增加 B 列“元件/名称”与 C 列“型号/规格”纯文本特征探测
                    bool isNextHeader = nextAText.Contains("序号") || nextAText.Contains("项次") || nextAText.Contains("NO") || nextAText.Contains("No") ||
                                        nextBText.Contains("元件") || nextBText.Contains("名称") ||
                                        nextCText.Contains("型号") || nextCText.Contains("规格") ||
                                        GetText(r + 2, 1) == "1";

                    // 当且仅当当前行为箱柜行且下一行为元件明细表头时，精准录入明细行号
                    if (isCabInfo && isNextHeader)
                    {
                        // 记录识别到的箱柜信息行行号
                        detRows.Add(r);
                    }
                }

                // 2. 【扫描顶部汇总行 Cab_Sum】
                // 若存在明细行，则终止于首个明细行之前；若无明细行，则扫描至已用区域末尾
                var sumRows = new List<int>();
                // 获取首个明细行的分界位置
                int firstDetRow = detRows.Count > 0 ? detRows[0] : (usedEndRow + 1);
                // 遍历扫描顶部汇总行
                for (int r = cabSumStartRow; r < firstDetRow; r++)
                {
                    // 提取当前行 A、B、C、D 列文本 (分别对应序号、柜号、设备名称/型号)
                    string aVal = GetText(r, 1);
                    string bVal = GetText(r, 2);
                    string cVal = GetText(r, 3);
                    string dVal = GetText(r, 4);

                    // 关键截断：若遇到汇总表底部的“合计”、“总计”、“小计”或计费费用项落款，说明箱柜列表已结束，立即中断扫描
                    if (aVal.Contains("合计") || bVal.Contains("合计") || cVal.Contains("合计") || dVal.Contains("合计") ||
                        aVal.Contains("总计") || bVal.Contains("总计") || cVal.Contains("总计") || dVal.Contains("总计") ||
                        aVal.Contains("小计") || bVal.Contains("小计") || cVal.Contains("小计") || dVal.Contains("小计") ||
                        bVal.Contains("包装费") || cVal.Contains("包装费") || bVal.Contains("运费") || cVal.Contains("运费") ||
                        aVal.Contains("大写") || bVal.Contains("大写") || aVal.Contains("说明") || bVal.Contains("说明") ||
                        aVal.Contains("审核") || bVal.Contains("审核") || aVal.Contains("批准") || bVal.Contains("批准") ||
                        aVal.Contains("制表") || bVal.Contains("制表") || aVal.Contains("编制") || bVal.Contains("编制"))
                    {
                        // 命中汇总底部截断关键字，立即终止扫描，绝不穿透至落款区
                        break;
                    }

                    // 排除表头重复行 (包含“序号”、“柜号”、“设备名称”等)
                    if (aVal.Contains("序号") || bVal.Contains("柜号"))
                    {
                        // 跳过表头行
                        continue;
                    }

                    // 核心过滤：箱柜必须具备实质特征内容，B 列(柜号)与 C 列(设备/箱柜名称)不能同时为空！
                    // 预留的空白行（仅 A 列有公式计算出的序号如 13、14，但无实际柜号与设备名），坚决跳过，绝不添加定义名称
                    if (string.IsNullOrWhiteSpace(bVal) && string.IsNullOrWhiteSpace(cVal))
                    {
                        // 跳过未录入箱柜内容的预留空行
                        continue;
                    }

                    // 记录识别到的有效汇总行物理行号
                    sumRows.Add(r);
                }


                // 探测前 15 行内是否存在成套开关柜顶部汇总表头 (包含“序号”、“柜号”、“设备名称”等典型特征)
                bool hasSummaryHeader = false;
                for (int r = 1; r <= Math.Min(15, usedEndRow); r++)
                {
                    // 提取前 3 列文本进行特征探测
                    string h1 = GetText(r, 1);
                    string h2 = GetText(r, 2);
                    string h3 = GetText(r, 3);
                    // 匹配成套表头关键字
                    if (h1.Contains("序号") || h2.Contains("序号") || h2.Contains("柜号") || h3.Contains("设备") || h3.Contains("名称") || h3.Contains("型号"))
                    {
                        hasSummaryHeader = true;
                        break;
                    }
                }

                // 若明细块与汇总行均未识别出任何箱柜，判定为非标准表，跳过
                if (detRows.Count == 0 && sumRows.Count == 0) return 0;

                // 核心安全守门：若完全无底表明细块且前置未检测到有效汇总表头，坚决不当做纯汇总箱柜处理，杜绝误伤
                if (detRows.Count == 0 && !hasSummaryHeader) return 0;

                // 箱柜总数取明细块与汇总行两者的较大值，全面兼容纯汇总无明细箱柜
                int cabCount = Math.Max(detRows.Count, sumRows.Count);

                // 3. 【精准配对顶部汇总行与底表明细块，全面支持穿插纯汇总无明细箱柜】
                // 建立每台箱柜分配到的明细行映射 (数组索引 i 对应第 k = i + 1 台箱柜，值为 0 代表纯汇总无明细)
                int[] matchedDetRows = new int[cabCount];

                // 若同时存在汇总行与明细行，进行智能特征与柜号双向对齐
                if (sumRows.Count > 0 && detRows.Count > 0)
                {
                    // 记录底表明细行是否已被配对使用
                    bool[] detUsed = new bool[detRows.Count];

                    // 内部辅助规范化函数：去除常见前缀与标点空格以支持高容错双向比对
                    string CleanCabStr(string s) => s.Replace("柜号", "").Replace("箱柜", "").Replace("设备", "").Replace("名称", "").Replace(":", "").Replace("：", "").Replace(" ", "").Trim();

                    // 优化 1: 预清洗并对象化投影，将 O(N*M*3) 次重复文本提取与 Replace 暴降为 O(N+M)
                    var sumItems = new (int Row, string CleanNo, string CleanName, string Remark, string RawNo, string RawName)[sumRows.Count];
                    for (int i = 0; i < sumRows.Count; i++)
                    {
                        // 提取原始柜号与名称
                        string sNo = GetText(sumRows[i], 2);
                        string sName = GetText(sumRows[i], 3);
                        // 构造轻量只读元组供后续微秒级比对
                        sumItems[i] = (sumRows[i], CleanCabStr(sNo), CleanCabStr(sName), GetText(sumRows[i], 9).Trim(), sNo, sName);
                    }

                    // 预清洗底表明细块特征
                    var detItems = new (int Row, string CleanNo, string CleanA, string Remark)[detRows.Count];
                    for (int j = 0; j < detRows.Count; j++)
                    {
                        // 提取底表原始信息并预清洗
                        detItems[j] = (detRows[j], CleanCabStr(GetText(detRows[j], 2)), CleanCabStr(GetText(detRows[j], 1)), GetText(detRows[j], 9).Trim());
                    }

                    // 第一轮 (A)：双维度指纹级强匹配（箱柜名称一致 + I 列非空备注/重名标记 100% 完全吻合）
                    // 彻底解决多台同名箱柜顺序被打乱时的错配问题，首选按 I 列标记精准 1 对 1 绑定
                    for (int i = 0; i < sumRows.Count; i++)
                    {
                        // 若已配对则跳过
                        if (matchedDetRows[i] > 0) continue;
                        // 若汇总行无备注则留待下一轮处理
                        if (string.IsNullOrEmpty(sumItems[i].Remark)) continue;
                        // 若汇总行无有效柜号与名称则跳过
                        if (string.IsNullOrEmpty(sumItems[i].CleanNo) && string.IsNullOrEmpty(sumItems[i].CleanName)) continue;

                        // 遍历底表明细块寻找双维度匹配的对应项
                        for (int j = 0; j < detRows.Count; j++)
                        {
                            if (detUsed[j]) continue;
                            // 校验 I 列备注是否完全一致 (不区分大小写)
                            if (!string.Equals(sumItems[i].Remark, detItems[j].Remark, StringComparison.OrdinalIgnoreCase)) continue;

                            // 判定柜号或设备名称是否完全吻合
                            bool isMatchNo = !string.IsNullOrEmpty(sumItems[i].CleanNo) && (
                                             (!string.IsNullOrEmpty(detItems[j].CleanNo) && string.Equals(detItems[j].CleanNo, sumItems[i].CleanNo, StringComparison.OrdinalIgnoreCase)) ||
                                             (!string.IsNullOrEmpty(detItems[j].CleanA) && string.Equals(detItems[j].CleanA, sumItems[i].CleanNo, StringComparison.OrdinalIgnoreCase)));
                            bool isMatchName = !string.IsNullOrEmpty(sumItems[i].CleanName) && (
                                               (!string.IsNullOrEmpty(detItems[j].CleanNo) && string.Equals(detItems[j].CleanNo, sumItems[i].CleanName, StringComparison.OrdinalIgnoreCase)) ||
                                               (!string.IsNullOrEmpty(detItems[j].CleanA) && string.Equals(detItems[j].CleanA, sumItems[i].CleanName, StringComparison.OrdinalIgnoreCase)));

                            // 名称与 I 列标记双维度同时吻合，建立指纹级精准锁定
                            if (isMatchNo || isMatchName)
                            {
                                matchedDetRows[i] = detItems[j].Row;
                                detUsed[j] = true;
                                break;
                            }
                        }
                    }

                    // 第一轮 (B)：规范对齐（箱柜名称一致 + 汇总与明细两者的 I 列备注均为空）
                    // 确保未加标记的唯一箱柜或首台同名箱柜，优先绑定同样未加标记的明细块，杜绝抢占后续带标记明细块
                    for (int i = 0; i < sumRows.Count; i++)
                    {
                        if (matchedDetRows[i] > 0) continue;
                        // 仅处理汇总行 I 列为空的箱柜
                        if (!string.IsNullOrEmpty(sumItems[i].Remark)) continue;
                        if (string.IsNullOrEmpty(sumItems[i].CleanNo) && string.IsNullOrEmpty(sumItems[i].CleanName)) continue;

                        for (int j = 0; j < detRows.Count; j++)
                        {
                            if (detUsed[j]) continue;
                            // 优先且仅匹配底表同样备注为空的明细块
                            if (!string.IsNullOrEmpty(detItems[j].Remark)) continue;

                            bool isMatchNo = !string.IsNullOrEmpty(sumItems[i].CleanNo) && (
                                             (!string.IsNullOrEmpty(detItems[j].CleanNo) && string.Equals(detItems[j].CleanNo, sumItems[i].CleanNo, StringComparison.OrdinalIgnoreCase)) ||
                                             (!string.IsNullOrEmpty(detItems[j].CleanA) && string.Equals(detItems[j].CleanA, sumItems[i].CleanNo, StringComparison.OrdinalIgnoreCase)));
                            bool isMatchName = !string.IsNullOrEmpty(sumItems[i].CleanName) && (
                                               (!string.IsNullOrEmpty(detItems[j].CleanNo) && string.Equals(detItems[j].CleanNo, sumItems[i].CleanName, StringComparison.OrdinalIgnoreCase)) ||
                                               (!string.IsNullOrEmpty(detItems[j].CleanA) && string.Equals(detItems[j].CleanA, sumItems[i].CleanName, StringComparison.OrdinalIgnoreCase)));

                            if (isMatchNo || isMatchName)
                            {
                                matchedDetRows[i] = detItems[j].Row;
                                detUsed[j] = true;
                                break;
                            }
                        }
                    }

                    // 第一轮 (C)：容错兜底纯名称对齐（忽略 I 列备注差异，全面向后兼容历史旧表格）
                    for (int i = 0; i < sumRows.Count; i++)
                    {
                        if (matchedDetRows[i] > 0) continue;
                        if (string.IsNullOrEmpty(sumItems[i].CleanNo) && string.IsNullOrEmpty(sumItems[i].CleanName)) continue;

                        for (int j = 0; j < detRows.Count; j++)
                        {
                            if (detUsed[j]) continue;
                            bool isMatchNo = !string.IsNullOrEmpty(sumItems[i].CleanNo) && (
                                             (!string.IsNullOrEmpty(detItems[j].CleanNo) && string.Equals(detItems[j].CleanNo, sumItems[i].CleanNo, StringComparison.OrdinalIgnoreCase)) ||
                                             (!string.IsNullOrEmpty(detItems[j].CleanA) && string.Equals(detItems[j].CleanA, sumItems[i].CleanNo, StringComparison.OrdinalIgnoreCase)));
                            bool isMatchName = !string.IsNullOrEmpty(sumItems[i].CleanName) && (
                                               (!string.IsNullOrEmpty(detItems[j].CleanNo) && string.Equals(detItems[j].CleanNo, sumItems[i].CleanName, StringComparison.OrdinalIgnoreCase)) ||
                                               (!string.IsNullOrEmpty(detItems[j].CleanA) && string.Equals(detItems[j].CleanA, sumItems[i].CleanName, StringComparison.OrdinalIgnoreCase)));

                            if (isMatchNo || isMatchName)
                            {
                                matchedDetRows[i] = detItems[j].Row;
                                detUsed[j] = true;
                                break;
                            }
                        }
                    }

                    // 规则 9: 取消自以为是的容错推测与拉郎配 (第二轮公式反推、第三轮顺序保底、第四轮孤立明细强塞)
                    // 严格仅保留基于指纹与柜号的规范对齐。对于未能匹配到汇总行的底表明细块，直接记录警告提醒用户排查图纸
                    for (int j = 0; j < detRows.Count; j++)
                    {
                        // 若该底表明细块未被任何汇总行匹配认领
                        if (!detUsed[j])
                        {
                            // 提取底表未匹配箱柜的柜号与标识文本
                            string unDetNo = GetText(detRows[j], 2);
                            // 提取 A 列辅助文本 (如包含柜号或图号)
                            string unDetA = GetText(detRows[j], 1);
                            // 记录警告日志供排查诊断
                            LogHelper.WriteLog($"[配对警告] 底表第 {detRows[j]} 行箱柜明细（柜号: '{unDetNo}', A列: '{unDetA}'）在顶部汇总表中未找到对应匹配项！");
                            // 规则 9: 绝不做猜测兼容，直接将警告加入收集器以便提醒用户核对图纸柜号
                            AddCabinetWarning($"【{sheetName}】底表第 {detRows[j]} 行箱柜（{unDetNo} {unDetA}）在顶部汇总表中未找到对应柜号，请核对柜号！");
                        }
                    }

                    // 优化 2 & 规则 9: 反向校验未能匹配到底表的汇总行
                    // 若某汇总行未配到明细，且其 G 列不是纯数字或空白（即本应有明细表），记录警告提醒用户
                    for (int i = 0; i < sumRows.Count; i++)
                    {
                        // 若汇总行未分配到底表明细
                        if (matchedDetRows[i] == 0)
                        {
                            // 提取汇总行 G 列单价数值与公式
                            string gVal = GetText(sumRows[i], 7);
                            string gFormula = GetFormula(sumRows[i], 7);
                            // 判断是否为纯汇总设备（纯数字或空白且无公式）
                            bool isPureSummary = (double.TryParse(gVal, out _) || string.IsNullOrEmpty(gVal)) && string.IsNullOrEmpty(gFormula);
                            // 若不是纯汇总设备，说明存在遗漏或柜号拼写错误
                            if (!isPureSummary)
                            {
                                string sNo = sumItems[i].RawNo;
                                string sName = sumItems[i].RawName;
                                // 记录日志与提示警告
                                LogHelper.WriteLog($"[配对警告] 汇总行第 {sumRows[i]} 行箱柜（柜号: '{sNo}', 名称: '{sName}'）在底表未找到对应明细！");
                                AddCabinetWarning($"【{sheetName}】汇总行第 {sumRows[i]} 行箱柜（{sNo} {sName}）在底表未找到对应明细，请核对柜号！");
                            }
                        }
                    }
                }
                else if (sumRows.Count == 0 && detRows.Count > 0)
                {
                    // 若无顶部汇总行，直接按明细行顺序对齐
                    for (int i = 0; i < detRows.Count; i++) matchedDetRows[i] = detRows[i];
                }

                // 优化 4: 方案库按需延迟加载标志位，绝大多数场景下定义名称完好，杜绝无谓反序列化磁盘 JSON
                List<Controllers.FormulaGroupModel>? sortedFeeGroups = null;
                bool feeGroupsLoaded = false;
                List<Controllers.FormulaGroupModel>? GetFeeGroupsLazy()
                {
                    // 若已加载过直接返回现有缓存
                    if (feeGroupsLoaded) return sortedFeeGroups;
                    feeGroupsLoaded = true;
                    try
                    {
                        // 实例化公式控制器提取系统已登记的所有公式组方案
                        var feeCtrl = new Controllers.FormulaAdjustFeeController();
                        var allGroups = feeCtrl.GetFormulaGroups();
                        // 优先按明细项数量倒序比对，确保优先匹配更具体更长且完全吻合的方案
                        sortedFeeGroups = allGroups?.Where(g => g.Details != null && g.Details.Count >= 3)
                                                   .OrderByDescending(g => g.Details!.Count)
                                                   .ToList();
                    }
                    catch { }
                    return sortedFeeGroups;
                }

                // 本地辅助函数：验证指定方案在当前总计行下是否 100% 逐项完全吻合 (严禁模糊猜测)
                bool TryMatchFormulaGroup(Controllers.FormulaGroupModel g, int tolsumRow, int detRow, out int feeStartRow)
                {
                    feeStartRow = 0;
                    // 校验方案明细项有效性
                    if (g.Details == null || g.Details.Count < 3) return false;
                    int N = g.Details.Count;
                    int candidateStart = tolsumRow - N + 1;
                    // 校验起始行合法性 (不能越过箱柜信息行和元器件起始行)
                    if (candidateStart < detRow + 2) return false;

                    int matchCount = 0;
                    // 逐行比对 B 列费用名称与序号特征
                    for (int idx = 0; idx < N; idx++)
                    {
                        // 方案预设费用名称与序号
                        string expName = g.Details[idx].Name?.Trim() ?? "";
                        string expNo = g.Details[idx].No?.Trim() ?? "";
                        // 单元格实际费用名称与序号 (覆盖 B 列与 A 列)
                        string actName = GetText(candidateStart + idx, 2);
                        string actNo = GetText(candidateStart + idx, 1);

                        // 判定单项是否 100% 吻合
                        bool isMatch = false;
                        // 规则 1: 若方案定义了费用名称且与实际单元格 B 列一致
                        if (!string.IsNullOrEmpty(expName) && string.Equals(actName, expName, StringComparison.OrdinalIgnoreCase))
                        {
                            isMatch = true;
                        }
                        // 规则 2: 总计行匹配 (方案项或序号含总计，或为末尾总计行，且实际 A/B 列含总计)
                        else if ((expNo.Contains("总计") || expName.Contains("总计") || idx == N - 1) &&
                                 (actNo.Contains("总计") || actName.Contains("总计")))
                        {
                            isMatch = true;
                        }
                        // 规则 3: 序号或项目代号严格完全一致
                        else if (!string.IsNullOrEmpty(expNo) && string.Equals(actNo, expNo, StringComparison.OrdinalIgnoreCase))
                        {
                            isMatch = true;
                        }

                        // 匹配计数累加
                        if (isMatch) matchCount++;
                    }

                    // 用户指示：严禁模糊猜测，必须 100% 逐项完全吻合 (matchCount == N) 才确认命中该方案
                    if (matchCount == N)
                    {
                        feeStartRow = candidateStart;
                        return true;
                    }
                    return false;
                }

                // 维护最近命中方案缓存 (高速验证通道)，在多台箱柜连续匹配时实现微秒级瞬时命中
                Controllers.FormulaGroupModel? lastMatchedGroup = null;

                // 优化 3: 直接复用前置嗅探阶段已收集的定义名称映射，杜绝二次全量遍历 COM 集合
                List<KeyValuePair<int, Models.CabinetAnchorModel>>? existingCabList = cachedExistingMap;
                if (existingCabList == null)
                {
                    dynamic? curParentWb = null;
                    try { curParentWb = sheet.Parent; } catch { }
                    // 仅当缓存为空（如 forceRebuild）时才按需执行一次收集
                    var existingNamesPre = CollectAllDefinedNames(curParentWb, sheet, autoRebuildIfEmpty: false);
                    existingCabList = BuildCabinetMap(existingNamesPre, sheetName, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);
                }

                // 转换为以箱柜序号为键的强类型字典以便安全高效索引
                var existingCabDict = new Dictionary<int, Models.CabinetAnchorModel>();
                if (existingCabList != null)
                {
                    // 遍历所有箱柜映射项填充字典
                    foreach (var kvp in existingCabList)
                    {
                        // 避免重复键异常
                        if (!existingCabDict.ContainsKey(kvp.Key))
                        {
                            // 保存箱柜定位锚点
                            existingCabDict[kvp.Key] = kvp.Value;
                        }
                    }
                }

                // 4. 【逐个箱柜定位 Subsum (小计) 与 Tolsum (总计) 并覆盖绑定定义名称】
                for (int i = 0; i < cabCount; i++)
                {
                    // 箱柜序号从 1 开始递增
                    int k = i + 1;

                    // 优化 5: 提前提取现存箱柜锚点，供各名称执行防重写入检查
                    Models.CabinetAnchorModel? existAnchor = null;
                    existingCabDict?.TryGetValue(k, out existAnchor);

                    // 提取现存汇总行与明细行行号
                    int existingSumRow = existAnchor?.Sum != null ? Convert.ToInt32(existAnchor.Sum.Row) : (existAnchor?.SumRow ?? 0);
                    int existingDetRow = existAnchor?.Det != null ? Convert.ToInt32(existAnchor.Det.Row) : (existAnchor?.DetRow ?? 0);
                    int existingSubsumRow = existAnchor?.Subsum != null ? Convert.ToInt32(existAnchor.Subsum.Row) : (existAnchor?.SubsumRow ?? 0);
                    int existingTolsumRow = existAnchor?.Tolsum != null ? Convert.ToInt32(existAnchor.Tolsum.Row) : (existAnchor?.TolsumRow ?? 0);

                    // 确定当前箱柜对应的汇总行（只有真正存在有效汇总行时才获取，严禁越界盲目向下推算）
                    int curSumRow = (i < sumRows.Count) ? sumRows[i] : 0;
                    if (curSumRow > 0)
                    {
                        // 优化 5: 仅当行号发生改变时才校准绑定 Cab_Sum_k，避免无谓覆写与 COM 开销
                        if (existingSumRow != curSumRow)
                        {
                            SafeSetSheetName(sheet, sheetName, $"{sumPrefix}{k}", curSumRow);
                        }
                    }
                    else if (forceRebuild)
                    {
                        // 若该箱柜在顶部无对应汇总行，仅在用户显式强制全量重建时安全清理，杜绝日常误删
                        SafeDeleteName(sheet, sheet.Parent, $"{sumPrefix}{k}");
                    }

                    // 获取当前箱柜精准匹配到的明细行行号 (为 0 说明当前箱柜为纯汇总无明细箱柜)
                    int curDetRow = (i < matchedDetRows.Length) ? matchedDetRows[i] : 0;

                    // 只有当精准匹配到底表明细块时，才定位并绑定明细块的 3 个定义名称
                    if (curDetRow > 0)
                    {
                        // 动态计算当前明细块搜索下边界 (下一个大于当前行号的明细行，或者已用区域末尾)
                        int nextBoundaryRow = usedEndRow + 1;
                        foreach (int dr in detRows)
                        {
                            // 寻找大于当前明细行且距离最近的下一个明细行
                            if (dr > curDetRow && dr < nextBoundaryRow)
                            {
                                nextBoundaryRow = dr;
                            }
                        }

                        // 1. 在当前箱柜区间 [curDetRow + 2, nextBoundaryRow - 1] 内部寻找总计行 Cab_Tolsum
                        int curTolsumRow = 0;
                        // 用户核心指示：若已存在合法的现成总计行定义名称，直接使用现成行号，无需倒序扫描
                        if (existingTolsumRow > curDetRow + 2 && (nextBoundaryRow <= 0 || existingTolsumRow < nextBoundaryRow))
                        {
                            // 直接使用现成总计行物理行号
                            curTolsumRow = existingTolsumRow;
                        }
                        else
                        {
                            int scanLimitRow = Math.Min(nextBoundaryRow - 1, usedEndRow);

                            // 优先按文本特征倒序扫描总计行 (支持 A/B/C 列合并单元格或文字位于 B 列的情况)
                            for (int r = scanLimitRow; r >= curDetRow + 2; r--)
                            {
                                // 提取前 3 列文本 (覆盖 A、B、C 列)
                                string aText = GetText(r, 1);
                                string bText = GetText(r, 2);
                                string cText = GetText(r, 3);

                                // 排除制表人、审核人、日期等落款说明行
                                bool isSignOff = aText.Contains("人") || bText.Contains("人") || aText.Contains("期") || bText.Contains("期") || aText.Contains("注") || bText.Contains("注");

                                // 只要 A/B/C 列明确包含“总计”且非落款说明行，立即锁定为总计行
                                if ((aText.Contains("总计") || bText.Contains("总计") || cText.Contains("总计")) && !isSignOff)
                                {
                                    // 成功锁定总计行物理行号
                                    curTolsumRow = r;
                                    break;
                                }
                            }

                            // 辅助容错：若未标注“总计”文字，依据销售总价或单价公式的汇总乘算特征探测总计行
                            if (curTolsumRow == 0)
                            {
                                // 倒序扫描寻找包含公式引用的汇总行
                                for (int r = scanLimitRow; r >= curDetRow + 2; r--)
                                {
                                    // 获取 H 列销售总价公式与 G 列单价公式
                                    string hFormula = GetFormula(r, 8);
                                    string gFormula = GetFormula(r, 7);

                                    // 判定是否具备总计行的公式特征 (单台合计乘台数或引用前置合计行)
                                    if ((!string.IsNullOrEmpty(hFormula) && hFormula.StartsWith("=") && hFormula.Contains("*")) ||
                                        (!string.IsNullOrEmpty(gFormula) && gFormula.StartsWith("=") && (gFormula.Contains("H") || gFormula.Contains("h"))))
                                    {
                                        // 容错锁定总计行物理行号
                                        curTolsumRow = r;
                                        break;
                                    }
                                }
                            }
                        }

                        // 2. 锁定计费首行 Cab_Subsum
                        int curFeeStartRow = 0;

                        // 核心指示：不需要再去识别计费区域了，已有现成的定义名称了，直接使用即可！
                        // 只要现存已有合法的 Cab_Subsum 定义名称，直接使用现成行号，绝不重新通过方案库或小计特征推算
                        if (existingSubsumRow > curDetRow + 1 && (curTolsumRow == 0 || existingSubsumRow <= curTolsumRow))
                        {
                            // 直接使用现存定义名称确立的计费起始行，彻底消除算法推测覆盖
                            curFeeStartRow = existingSubsumRow;
                        }
                        else if (curTolsumRow > 0)
                        {
                            // 优化 4: 仅当真正缺失 Cab_Subsum 且具备总计行时，才触发 Lazy 方案库获取
                            var activeFeeGroups = GetFeeGroupsLazy();
                            if (activeFeeGroups != null && activeFeeGroups.Count > 0)
                            {
                                try
                                {
                                    // 高速通道：优先验证上一个箱柜命中的方案 (同一张图纸大多数箱柜方案完全一致)
                                    if (lastMatchedGroup != null && TryMatchFormulaGroup(lastMatchedGroup, curTolsumRow, curDetRow, out int fastFeeStart))
                                    {
                                        // 命中最近方案，直接采用
                                        curFeeStartRow = fastFeeStart;
                                    }
                                    else
                                    {
                                        // 高速通道未命中或首次匹配，遍历按项数倒序排列的方案库
                                        foreach (var g in activeFeeGroups)
                                        {
                                            // 跳过已验证过的最近方案
                                            if (g == lastMatchedGroup) continue;
                                            // 逐项严格 100% 完全比对方案
                                            if (TryMatchFormulaGroup(g, curTolsumRow, curDetRow, out int matchedFeeStart))
                                            {
                                                curFeeStartRow = matchedFeeStart;
                                                // 成功命中，更新最近方案缓存
                                                lastMatchedGroup = g;
                                                break;
                                            }
                                        }
                                    }
                                }
                                catch { }
                            }

                            // 用户指示：若未能匹配到预设公式方案，则在 ABC 列包含“小计”的行作为计费区的第一行
                            if (curFeeStartRow == 0)
                            {
                                // 在当前箱柜区间 [curTolsumRow - 1 到 curDetRow + 2] 内部由底向上寻找小计行
                                for (int r = curTolsumRow - 1; r >= curDetRow + 2; r--)
                                {
                                    // 提取当前行 A、B、C 列文本
                                    string aText = GetText(r, 1);
                                    string bText = GetText(r, 2);
                                    string cText = GetText(r, 3);

                                    // 只要 A、B、C 列中任意一列包含“小计”，立即锁定为计费区第一行
                                    if (aText.Contains("小计") || bText.Contains("小计") || cText.Contains("小计"))
                                    {
                                        // 记录识别到的小计起始行
                                        curFeeStartRow = r;
                                        break;
                                    }
                                }

                                // 针对通过“小计”关键字兜底锁定的场景记录调试日志
                                if (curFeeStartRow > 0)
                                {
                                    LogHelper.WriteLog($"[小计特征锁定] 箱柜 [{k}] 未能匹配到预设方案，通过 ABC 列“小计”特征成功锁定计费首行为第 {curFeeStartRow} 行。");
                                }
                                else
                                {
                                    // 组装未匹配方案且未找到小计行的静默警告日志信息
                                    string warnMsg = $"箱柜 [{k}] (总计位于第 {curTolsumRow} 行) 未能匹配到任何预设方案且未找到“小计”行。";
                                    // 仅记录警告日志，严禁在此调用模态 MessageBox.Show 避免死锁
                                    LogHelper.WriteLog($"[费用方案匹配警告] {warnMsg}");
                                    // 将警告信息加入收集器，供上层 UI 统一优雅提示
                                    AddCabinetWarning($"【{sheetName}】箱柜 [{k}]：未能匹配到系统预设费用公式方案且未找到小计行");
                                }
                            }
                        }

                        // 3. 规范绑定定义名称与刷新公式
                        // 优化 5: 防重写入保护，仅当明细行物理位置变动时才调用 COM 覆写
                        if (existingDetRow != curDetRow)
                        {
                            SafeSetSheetName(sheet, sheetName, $"{detPrefix}{k}", curDetRow);
                        }
                        if (curTolsumRow > 0 && existingTolsumRow != curTolsumRow)
                        {
                            // 仅当总计行定义名称缺失或改变时才校准，避免无谓覆写
                            SafeSetSheetName(sheet, sheetName, $"{tolsumPrefix}{k}", curTolsumRow);
                        }

                        int curSubsumRow = curFeeStartRow;
                        // 只有当精准匹配到方案起始行或直接复用现成定义名称时，才安全校准/保护 Cab_Subsum 定义名称
                        if (curFeeStartRow > 0 && curTolsumRow > 0)
                        {
                            // 核心保护：若现存定义名称已指向该行，无需重复覆写，100% 保持用户现有定义名称
                            if (existingSubsumRow != curSubsumRow)
                            {
                                SafeSetSheetName(sheet, sheetName, $"{subsumPrefix}{k}", curSubsumRow);
                            }
                        }

                        // 4. 建立/自愈汇总行与明细行双向超链接并保护居中与虚线框样式 (规则 6 架构规范)
                        try
                        {
                            // 仅当存在有效汇总行时，才挂载汇总行超链接
                            if (curSumRow > 0)
                            {
                                // 汇总行 A 列单元格句柄
                                dynamic sumAnchor = sheet.Cells[curSumRow, 1];
                                string detTarget = $"'{sheetName}'!{detPrefix}{k}";

                                // 若已有超链接，就地更新目标地址，杜绝调用 Delete/Add 导致单元格边框与居中格式被 Excel 抹除
                                if (sumAnchor.Hyperlinks.Count > 0)
                                {
                                    // 直接就地更新超链接跳转子地址与屏幕提示
                                    dynamic hl = sumAnchor.Hyperlinks[1];
                                    hl.SubAddress = detTarget;
                                    hl.ScreenTip = "点击进入本箱柜明细表"; // --硬编码: 屏幕提示文本--
                                }
                                else
                                {
                                    // 仅当单元格无超链接时才挂载新超链接
                                    sheet.Hyperlinks.Add(
                                        Anchor: sumAnchor,
                                        Address: "",
                                        SubAddress: detTarget,
                                        ScreenTip: "点击进入本箱柜明细表" // --硬编码: 屏幕提示文本--
                                    );
                                }

                                // 恢复汇总行 A 列自适应动态序号公式
                                sumAnchor.Formula = "=ROW()-ROW(A$6)"; // --硬编码: 公式表达式--
                            }

                            // 明细行 A 列单元格句柄
                            dynamic detAnchor = sheet.Cells[curDetRow, 1];
                            string sumTarget = $"'{sheetName}'!{sumPrefix}{k}";

                            // 就地更新明细行超链接目标 (仅当有汇总行时才挂载跳转，无汇总行则清除)
                            if (curSumRow > 0)
                            {
                                if (detAnchor.Hyperlinks.Count > 0)
                                {
                                    dynamic hl = detAnchor.Hyperlinks[1];
                                    hl.SubAddress = sumTarget;
                                    hl.ScreenTip = "返回汇总行"; // --硬编码: 屏幕提示文本--
                                }
                                else
                                {
                                    // 挂载明细行返回顶部超链接
                                    sheet.Hyperlinks.Add(
                                        Anchor: detAnchor,
                                        Address: "",
                                        SubAddress: sumTarget,
                                        ScreenTip: "返回汇总行" // --硬编码: 屏幕提示文本--
                                    );
                                }
                            }
                            else
                            {
                                // 无对应汇总行时安全移除明细行超链接
                                try { if (detAnchor.Hyperlinks.Count > 0) detAnchor.Hyperlinks.Delete(); } catch { }
                            }

                            // 明细行 A 列格式保护：去除下划线与恢复自动黑色
                            try
                            {
                                detAnchor.Font.Underline = -4142;  // --硬编码: xlUnderlineStyleNone 去除下划线--
                            }
                            catch { }

                            // 规则：明细表头行 (detRow + 1) A 列自适应绑定汇总行序号动态公式
                            try
                            {
                                // 提取明细表头行 A 列单元格句柄 (curDetRow + 1)
                                dynamic detHeaderAnchor = sheet.Cells[curDetRow + 1, 1];
                                // 写入动态绑定公式，保留“序号”关键字以支持特征识别 --硬编码: 明细表头序号公式--
                                detHeaderAnchor.Formula = $"=\"序号\" & {sumPrefix}{k}";
                            }
                            catch { }

                            // 规则 6、7、8：当为强制全量重建 (forceRebuild) 时，同步自愈修复底部明细区域元器件行公式与小计公式
                            if (forceRebuild && curDetRow > 0 && curSubsumRow > curDetRow + 1 && curTolsumRow >= curSubsumRow)
                            {
                                try
                                {
                                    // 提取元器件起始行 (detRow + 2)
                                    int compStartRow = curDetRow + 2;
                                    // 调用公共业务服务自愈元器件行动态公式，并在小计公式损坏时自动补齐 (规则 7 内存批量执行)
                                    ExcelServices.RefreshCabinetFeeAreaFormulas(sheet, curDetRow, compStartRow, curSubsumRow, curTolsumRow, skipComponentArea: false, repairSubtotalIfBroken: true);
                                }
                                catch { }
                            }
                        }
                        catch { }

                        // 确保汇总行 B 列与明细行 B 列无任何超链接 (严格遵守规则 6 规范，仅当存在时安全删除)
                        if (curSumRow > 0)
                        {
                            try { if (sheet.Cells[curSumRow, 2].Hyperlinks.Count > 0) sheet.Cells[curSumRow, 2].Hyperlinks.Delete(); } catch { }
                        }
                        try { if (sheet.Cells[curDetRow, 2].Hyperlinks.Count > 0) sheet.Cells[curDetRow, 2].Hyperlinks.Delete(); } catch { }
                    }
                    else if (curSumRow > 0)
                    {
                        // 针对纯汇总无明细箱柜：仅当现存定义名称也确实没有明细锚点且明确为 forceRebuild 时才清理
                        // 若现存字典中本来就有 Det 锚点，说明明细块只是未被启发式规则探测到，坚决不能误删！
                        bool hasExistingDet = existingCabDict != null &&
                                              existingCabDict.TryGetValue(k, out var exCab) &&
                                              (exCab?.Det != null || exCab?.DetRow > 0);
                        if (!hasExistingDet && forceRebuild)
                        {
                            SafeDeleteSheetName(sheet, $"{detPrefix}{k}");
                            SafeDeleteSheetName(sheet, $"{subsumPrefix}{k}");
                            SafeDeleteSheetName(sheet, $"{tolsumPrefix}{k}");
                        }

                        // 纯汇总无明细箱柜：清除超链接后同步自愈还原居中与虚线边框
                        try
                        {
                            dynamic sumAnchor = sheet.Cells[curSumRow, 1];
                            if (sumAnchor.Hyperlinks.Count > 0)
                            {
                                sumAnchor.Hyperlinks.Delete();
                            }
                            // 确保自适应序号动态公式正常
                            sumAnchor.Formula = "=ROW()-ROW(A$6)"; // --硬编码: 公式表达式--

                            // 格式自愈与保护：还原居中、去除下划线、恢复自动黑色字体
                            sumAnchor.Font.Underline = -4142;      // --硬编码: xlUnderlineStyleNone 去除下划线--

                            // 同步同行 B 列的虚线边框
                            try
                            {
                                dynamic bBorders = sheet.Cells[curSumRow, 2].Borders;
                                int bLineStyle = Convert.ToInt32(bBorders.LineStyle);
                                if (bLineStyle != 0 && bLineStyle != -4142)
                                {
                                    sumAnchor.Borders.LineStyle = bLineStyle;
                                    try { sumAnchor.Borders.Weight = bBorders.Weight; } catch { }
                                }
                                else
                                {
                                    sumAnchor.Borders.LineStyle = -4115; // --硬编码: xlDot 点线虚线--
                                    sumAnchor.Borders.Weight = 1;        // --硬编码: xlHairline 极细线--
                                }
                            }
                            catch { }
                        }
                        catch { }
                        // 安全清理 B 列超链接
                        try { if (sheet.Cells[curSumRow, 2].Hyperlinks.Count > 0) sheet.Cells[curSumRow, 2].Hyperlinks.Delete(); } catch { }
                    }
                }

                // 5. 【优化 6: 单遍合并清理：超额旧箱柜名称与 #REF! 损坏失效名称】
                // 采用双作用域（工作表级与工作簿级）单遍倒序遍历，将 4 次 COM 遍历减半为 2 次，彻底消除循环冗余
                try
                {
                    // 1. 单遍倒序遍历工作表自身的作用域名称集合
                    dynamic sNames = sheet.Names;
                    if (sNames != null)
                    {
                        for (int nIdx = sNames.Count; nIdx >= 1; nIdx--)
                        {
                            dynamic singleName = sNames.Item(nIdx);
                            string sRef = Convert.ToString(singleName.RefersTo) ?? "";
                            // 规则 A: 失效死链无论是否 forceRebuild 均安全删除
                            if (sRef.Contains("#REF"))
                            {
                                LogHelper.WriteLog($"[CleanDeadName] 清理工作表死链定义名称: {singleName.Name}");
                                singleName.Delete();
                                continue;
                            }

                            // 规则 B: 当为 forceRebuild 强制重建且识别到有效箱柜时，清理序号超额的旧箱柜名称
                            if (cabCount > 0 && forceRebuild)
                            {
                                string nStr = ExtractCleanNameStr(Convert.ToString(singleName.Name) ?? "");
                                int nK = ExtractIndexFromName(nStr, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);
                                if (nK > 0 && nK > cabCount)
                                {
                                    LogHelper.WriteLog($"[CleanExtraName] 显式清理超额工作表名称: {nStr}, k={nK} > cabCount={cabCount}");
                                    singleName.Delete();
                                }
                            }
                        }
                    }

                    // 2. 单遍倒序遍历工作簿级别属于当前工作表的超额与死链定义名称
                    dynamic wbParent = sheet.Parent;
                    if (wbParent != null && wbParent.Names != null)
                    {
                        for (int wIdx = wbParent.Names.Count; wIdx >= 1; wIdx--)
                        {
                            dynamic wbName = wbParent.Names.Item(wIdx);
                            string refers = Convert.ToString(wbName.RefersTo) ?? "";
                            // 规则 A: 工作簿级失效死链直接删除
                            if (refers.Contains("#REF"))
                            {
                                LogHelper.WriteLog($"[CleanDeadName] 清理工作簿死链定义名称: {wbName.Name}");
                                wbName.Delete();
                                continue;
                            }

                            // 规则 B: 属于当前工作表且超额的箱柜定义名称删除
                            if (cabCount > 0 && forceRebuild)
                            {
                                string wnStr = ExtractCleanNameStr(Convert.ToString(wbName.Name) ?? "");
                                int wK = ExtractIndexFromName(wnStr, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);
                                if (wK > 0 && wK > cabCount)
                                {
                                    // 仅当定义名称引用指向当前工作表时才清理
                                    if (refers.Contains($"'{sheetName}'!") || refers.Contains($"{sheetName}!"))
                                    {
                                        LogHelper.WriteLog($"[CleanExtraName] 显式清理超额工作簿名称: {wnStr}, k={wK} > cabCount={cabCount}");
                                        wbName.Delete();
                                    }
                                }
                            }
                        }
                    }
                }
                catch { }


                // 返回当前工作表校准绑定的箱柜总数量
                return cabCount;
            }
            catch (Exception ex)
            {
                // 记录工作表定义名称校准异常
                LogHelper.WriteLog($"工作表校准定义名称异常: {ex.Message}");
                return 0;
            }
        }

        /// <summary>
        /// 安全删除工作表级别的指定定义名称
        /// </summary>
        /// <param name="sheet">目标工作表 COM 对象</param>
        /// <param name="tagName">定义名称字符串 (如 Cab_Det_1)</param>
        public static void SafeDeleteSheetName(dynamic sheet, string tagName)
        {
            // 校验入参工作表与标签有效性
            if (sheet == null || string.IsNullOrWhiteSpace(tagName)) return;
            // 统一委托至全功能双通道安全删除方法
            SafeDeleteName(sheet, null, tagName);
        }

        /// <summary>
        /// 安全设置/校准工作表级别的定义名称（若已存在且指向正确则跳过，避免盲目异常与跨进程往返）
        /// </summary>
        /// <param name="sheet">目标工作表 COM 对象</param>
        /// <param name="sheetName">工作表名称文本</param>
        /// <param name="tagName">定义名称标识</param>
        /// <param name="row">目标物理行号</param>
        /// <param name="isBrandNew">是否为全新递增序号（为 true 时跳过 Item 查找异常试探，直接添加）</param>
        public static void SafeSetSheetName(dynamic sheet, string sheetName, string tagName, int row, bool isBrandNew = false)
        {
            try
            {
                // 目标绝对单元格公式引用字符串
                string targetRef = $"='{sheetName}'!$A${row}";
                // 非全新序号时，检查已存在同名定义名称是否已经指向目标行
                if (!isBrandNew)
                {
                    try
                    {
                        // 尝试提取同名定义名称
                        dynamic existing = sheet.Names.Item(tagName);
                        if (existing != null)
                        {
                            // 获取现有引用的公式文本
                            string curRef = Convert.ToString(existing.RefersTo) ?? "";
                            // 若已精准指向目标单元格，直接安全保留，跳过 Delete/Add
                            if (curRef.EndsWith($"$A${row}", StringComparison.OrdinalIgnoreCase))
                            {
                                return;
                            }
                            // 指向不一致时安全删除旧引用
                            LogHelper.WriteLog($"[SafeSetSheetName] 修正重设: tag={tagName}, 旧引用={curRef}, 新引用={targetRef}");
                            existing.Delete();
                        }
                    }
                    catch { }
                }

                // 添加工作表级别定义名称 (Excel Names.Add 对同名工作表级名称会自动覆盖更新)
                sheet.Names.Add(tagName, targetRef);
            }
            catch (Exception ex)
            {
                // 记录添加失败异常帮助诊断
                LogHelper.WriteLog($"[SafeSetSheetName] 严重异常: 注册 {tagName} 失败! ref={sheetName}!$A${row}, ex={ex.Message}");
            }
        }

        /// <summary>
        /// 安全获取工作表级别的定义名称对象 (若不存在则安全返回 null)
        /// </summary>
        /// <param name="sheet">目标工作表 COM 对象</param>
        /// <param name="tagName">定义名称字符串 (如 Cab_Det_1)</param>
        /// <returns>找到的 Name 对象或 null</returns>
        public static dynamic? SafeGetSheetName(dynamic sheet, string tagName)
        {
            // 校验入参工作表与标签有效性
            if (sheet == null || string.IsNullOrWhiteSpace(tagName)) return null;
            try
            {
                // 1. 优先尝试从工作表局部名称集合中提取
                try { return sheet.Names.Item(tagName); } catch { }

                // 2. 向上追溯所属工作簿查找全局名称或带表名前缀名称
                dynamic? wb = null;
                try { wb = sheet.Parent; } catch { }
                if (wb != null)
                {
                    // 尝试直接提取工作簿级名称
                    try { return wb.Names.Item(tagName); } catch { }
                    // 尝试带表名限定前缀提取 (如 '分类1'!Cab_Sum_1)
                    string sName = Convert.ToString(sheet.Name) ?? "";
                    if (!string.IsNullOrEmpty(sName))
                    {
                        try { return wb.Names.Item($"'{sName}'!{tagName}"); } catch { }
                        try { return wb.Names.Item($"{sName}!{tagName}"); } catch { }
                    }
                }
                return null;
            }
            catch
            {
                // 找不到或异常时安全回退 null
                return null;
            }
        }

        /// <summary>
        /// 从模板工作表或工作簿中动态安全提取指定定义名称的实际物理行号
        /// 遵循工作表作用域优先原则（优先读取工作表级名称，后备工作簿全局名称）
        /// </summary>
        /// <param name="sheet">模板工作表 COM 对象</param>
        /// <param name="wb">模板工作簿 COM 对象 (可选)</param>
        /// <param name="tagName">定义名称（如 Cab_Subsum_1）</param>
        /// <param name="fallbackRow">未能提取时的安全兜底行号</param>
        /// <returns>提取到的物理行号</returns>
        public static int GetDefinedNameRowFromTemplate(dynamic sheet, dynamic? wb, string tagName, int fallbackRow)
        {
            try
            {
                // 1. 优先从工作表级名称提取 (本地局部作用域优先)
                dynamic? nameObj = null;
                try { nameObj = sheet?.Names?.Item(tagName); } catch { }
                // 2. 若工作表级未找到且提供了工作簿，从工作簿级全局名称查找
                if (nameObj == null && wb != null)
                {
                    try { nameObj = wb.Names?.Item(tagName); } catch { }
                }

                if (nameObj != null)
                {
                    // 优先通过 RefersTo 正则快速解析物理行号 (0ms 纯字符串，避免 COM 上下文切换异常)
                    string refersTo = Convert.ToString(nameObj.RefersTo) ?? string.Empty;
                    if (!string.IsNullOrEmpty(refersTo))
                    {
                        var match = System.Text.RegularExpressions.Regex.Match(refersTo, @"\$[A-Za-z]+\$(\d+)");
                        if (match.Success && int.TryParse(match.Groups[1].Value, out int parsedRow) && parsedRow > 0)
                        {
                            return parsedRow;
                        }
                    }

                    // 备用通过 COM RefersToRange 读取物理行号
                    try
                    {
                        dynamic? refRange = nameObj.RefersToRange;
                        if (refRange != null)
                        {
                            int r = Convert.ToInt32(refRange.Row);
                            if (r > 0) return r;
                        }
                    }
                    catch { }
                }
            }
            catch { }

            // 未能成功提取时返回安全兜底行号
            return fallbackRow;
        }

        /// <summary>
        /// 安全从工作表与工作簿中删除指定的定义名称 (O(1) 索引精准删除，彻底消除 158+ 箱柜大工程下的线性全表 COM 扫描瓶颈)
        /// </summary>
        /// <param name="sheet">目标工作表 COM 对象</param>
        /// <param name="wb">目标工作簿 COM 对象 (可选)</param>
        /// <param name="tagName">待删除的定义名称字符串 (如 Cab_Sum_2)</param>
        public static void SafeDeleteName(dynamic sheet, dynamic? wb, string tagName)
        {
            if (string.IsNullOrWhiteSpace(tagName)) return;
            if (wb == null && sheet != null)
            {
                try { wb = sheet.Parent; } catch { }
            }
            try
            {
                string curSheetName = string.Empty;
                try { curSheetName = Convert.ToString(sheet?.Name) ?? string.Empty; } catch { }

                // 1. O(1) 精准删除工作表级定义名称（Excel 保证单表作用域内名称唯一）
                if (sheet != null)
                {
                    dynamic? sheetNames = null;
                    try { sheetNames = sheet.Names; } catch { }
                    if (sheetNames != null)
                    {
                        bool deletedSheetLocal = false;
                        try
                        {
                            dynamic existingSheetName = sheetNames.Item(tagName);
                            if (existingSheetName != null)
                            {
                                existingSheetName.Delete();
                                deletedSheetLocal = true;
                            }
                        }
                        catch { }

                        if (!deletedSheetLocal && !string.IsNullOrEmpty(curSheetName))
                        {
                            try
                            {
                                dynamic existingQuoted = sheetNames.Item($"'{curSheetName}'!{tagName}");
                                if (existingQuoted != null)
                                {
                                    existingQuoted.Delete();
                                    deletedSheetLocal = true;
                                }
                            }
                            catch { }

                            if (!deletedSheetLocal)
                            {
                                try
                                {
                                    dynamic existingPlain = sheetNames.Item($"{curSheetName}!{tagName}");
                                    if (existingPlain != null) existingPlain.Delete();
                                }
                                catch { }
                            }
                        }
                    }
                }

                // 2. O(1) 精准删除历史残留的同名工作簿全局定义名称（严格校验归属当前表或 #REF，绝不误删其他工作表名称）
                if (wb != null)
                {
                    dynamic? wbNames = null;
                    try { wbNames = wb.Names; } catch { }
                    if (wbNames != null)
                    {
                        try
                        {
                            dynamic existingWbName = wbNames.Item(tagName);
                            if (existingWbName != null)
                            {
                                string rawWbName = Convert.ToString(existingWbName.Name) ?? "";
                                // 仅处理真正的工作簿级全局名称（不含 '!'），或作用域明确为当前表的名称
                                bool scopeMatches = !rawWbName.Contains("!");
                                if (!scopeMatches && !string.IsNullOrEmpty(curSheetName))
                                {
                                    string scopeSheet = rawWbName.Substring(0, rawWbName.IndexOf('!')).Trim('\'', ' ');
                                    scopeMatches = string.Equals(scopeSheet, curSheetName, StringComparison.OrdinalIgnoreCase);
                                }
                                if (scopeMatches)
                                {
                                    string refers = Convert.ToString(existingWbName.RefersTo) ?? "";
                                    if (string.IsNullOrEmpty(curSheetName) ||
                                        refers.IndexOf($"'{curSheetName}'!", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                        refers.IndexOf($"{curSheetName}!", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                        refers.IndexOf("#REF", StringComparison.OrdinalIgnoreCase) >= 0)
                                    {
                                        existingWbName.Delete();
                                    }
                                }
                            }
                        }
                        catch { }
                    }
                }
            }
            catch { }
        }

        /// <summary>
        /// 清理指定工作表中指向空白行且无明细块的幽灵/残留定义名称，以及同一物理单元格重复绑定的多余定义名称
        /// 确保规则 6 拓扑纯净，杜绝幽灵定义名称推高序号 K 与插入行号
        /// </summary>
        /// <param name="sheet">目标工作表 COM 实例</param>
        public static void PurgeGhostNamesForSheet(dynamic sheet)
        {
            // 校验工作表对象有效性
            if (sheet == null) return;
            try
            {
                // 获取工作表名称与所属工作簿
                string sheetName = Convert.ToString(sheet.Name) ?? "";
                if (string.IsNullOrWhiteSpace(sheetName)) return;
                // 获取所属工作簿句柄
                dynamic? wb = null;
                try { wb = sheet.Parent; } catch { }

                // 收集当前表与工作簿的相关定义名称
                var allNames = CollectAllDefinedNames(wb, sheet, autoRebuildIfEmpty: false);
                var (sumPrefix, detPrefix, subsumPrefix, tolsumPrefix) = CabinetPrefixConfig.Current;

                // 记录底表已存在的 Det 序号集合
                var existingDetK = new HashSet<int>();
                // 按行号归类汇总行定义名称以检测重复绑定
                var sumNamesByRow = new Dictionary<int, List<(string Clean, int K, dynamic NameObj)>>();
                // 按行号归类明细行定义名称以检测重复绑定
                var detNamesByRow = new Dictionary<int, List<(string Clean, int K, dynamic NameObj)>>();

                foreach (dynamic n in allNames)
                {
                    try
                    {
                        // 提取名称纯文本并解析序号
                        string rawName = Convert.ToString(n.Name) ?? "";
                        string clean = ExtractCleanNameStr(rawName);
                        // 提取箱柜序号
                        int k = ExtractIndexFromName(clean, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);
                        if (k <= 0) continue;

                        // 判断是否为明细行前缀
                        if (clean.StartsWith(detPrefix, StringComparison.OrdinalIgnoreCase))
                        {
                            // 安全提取所引用的行号
                            dynamic? refR = null;
                            try { refR = n.RefersToRange; } catch { }
                            if (refR != null)
                            {
                                // 核心严格防护：确保引用的工作表名称必须等于当前工作表
                                string refWsName = string.Empty;
                                try { refWsName = Convert.ToString(refR.Worksheet?.Name) ?? ""; } catch { }
                                if (!string.IsNullOrEmpty(refWsName) && !string.Equals(refWsName, sheetName, StringComparison.OrdinalIgnoreCase))
                                {
                                    continue; // 跨表引用，坚决跳过
                                }

                                // 记录存在的明细行箱柜编号
                                existingDetK.Add(k);
                                // 记录明细行物理行号
                                int r = Convert.ToInt32(refR.Row);
                                if (!detNamesByRow.ContainsKey(r)) detNamesByRow[r] = new List<(string, int, dynamic)>();
                                detNamesByRow[r].Add((clean, k, n));
                            }
                        }
                        // 判断是否为汇总行前缀
                        else if (clean.StartsWith(sumPrefix, StringComparison.OrdinalIgnoreCase))
                        {
                            // 安全提取汇总行所引用的行号
                            dynamic? refR = null;
                            try { refR = n.RefersToRange; } catch { }
                            if (refR != null)
                            {
                                // 核心严格防护：确保引用的工作表名称必须等于当前工作表
                                string refWsName = string.Empty;
                                try { refWsName = Convert.ToString(refR.Worksheet?.Name) ?? ""; } catch { }
                                if (!string.IsNullOrEmpty(refWsName) && !string.Equals(refWsName, sheetName, StringComparison.OrdinalIgnoreCase))
                                {
                                    continue; // 跨表引用，坚决跳过
                                }

                                // 仅纳管合规的汇总行行号
                                int r = Convert.ToInt32(refR.Row);
                                if (r >= 6)
                                {
                                    // 汇总行加入按行索引字典
                                    if (!sumNamesByRow.ContainsKey(r)) sumNamesByRow[r] = new List<(string, int, dynamic)>();
                                    sumNamesByRow[r].Add((clean, k, n));
                                }
                            }
                        }
                    }
                    catch { }
                }

                // 检查并清理孤立的 Cab_Sum 名称或 #REF! 损坏名称
                foreach (dynamic n in allNames)
                {
                    try
                    {
                        // 提取名称信息与公式引用
                        string rawName = Convert.ToString(n.Name) ?? "";
                        string clean = ExtractCleanNameStr(rawName);
                        string refersTo = Convert.ToString(n.RefersTo) ?? "";

                        // 清理引用的 #REF! 坏损名称
                        if (refersTo.Contains("#REF!"))
                        {
                            // 发现损坏的定义名称执行安全清理
                            SafeDeleteName(sheet, wb, clean);
                            continue;
                        }

                        // 仅针对属于当前表的 Cab_Sum 名称进行幽灵检测
                        if (clean.StartsWith(sumPrefix, StringComparison.OrdinalIgnoreCase))
                        {
                            // 提取汇总行箱柜编号
                            int k = ExtractIndexFromName(clean, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);
                            // 若底表不存在对应明细块，进一步核查物理单元格
                            if (k > 0 && !existingDetK.Contains(k))
                            {
                                // 安全读取所指向的 Range 对象
                                dynamic? refRange = null;
                                try { refRange = n.RefersToRange; } catch { }
                                if (refRange != null)
                                {
                                    // 核心严格防护：确保引用的工作表名称必须等于当前工作表
                                    string refWsName = string.Empty;
                                    try { refWsName = Convert.ToString(refRange.Worksheet?.Name) ?? ""; } catch { }
                                    if (!string.IsNullOrEmpty(refWsName) && !string.Equals(refWsName, sheetName, StringComparison.OrdinalIgnoreCase))
                                    {
                                        continue; // 跨表引用，坚决跳过
                                    }

                                    // 提取物理行号并校验文本内容
                                    int row = Convert.ToInt32(refRange.Row);
                                    string bVal = Convert.ToString(sheet.Cells[row, 2].Value2)?.Trim() ?? "";
                                    string cVal = Convert.ToString(sheet.Cells[row, 3].Value2)?.Trim() ?? "";
                                    // 若柜号 B 列与名称 C 列均为空，100% 判定为残留幽灵名称
                                    if (string.IsNullOrEmpty(bVal) && string.IsNullOrEmpty(cVal))
                                    {
                                        // 记录清理日志并彻底删除幽灵名称
                                        LogHelper.WriteLog($"[PurgeGhostNames] 清理幽灵定义名称: {clean} (指向空行 {row})");
                                        SafeDeleteName(sheet, wb, clean);
                                    }
                                }
                            }
                        }
                    }
                    catch { }
                }

                // 【核心增强 1】规则 6 架构自愈：检测并清理同一个汇总行单元格重复绑定的多余定义名称 (如 Cab_Sum_2 与 Cab_Sum_31 同在第 8 行)
                foreach (var pair in sumNamesByRow)
                {
                    // 若同一物理行绑定了多个不同的汇总行定义名称
                    if (pair.Value.Count > 1)
                    {
                        int row = pair.Key;
                        int bestK = 0;
                        // 尝试从 A 列超链接嗅探合法的真实箱柜明细指向
                        try
                        {
                            dynamic aCell = sheet.Cells[row, 1];
                            if (aCell.Hyperlinks != null && aCell.Hyperlinks.Count > 0)
                            {
                                // 读取超链接子地址文本
                                string subAddr = Convert.ToString(aCell.Hyperlinks.Item(1).SubAddress) ?? "";
                                // 遍历候选箱柜寻找匹配项
                                foreach (var item in pair.Value)
                                {
                                    if (subAddr.IndexOf($"{detPrefix}{item.K}", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                        subAddr.EndsWith($"_{item.K}", StringComparison.OrdinalIgnoreCase))
                                    {
                                        bestK = item.K;
                                        break;
                                    }
                                }
                            }
                        }
                        catch { }

                        // 兜底策略：若超链接未命中，优先选择序号最大者 (新分配序号)
                        if (bestK <= 0)
                        {
                            // 降序排序选取最大序号
                            bestK = pair.Value.Max(x => x.K);
                        }

                        // 将该行上除合法主序号之外的多余名称全部安全删除
                        foreach (var item in pair.Value)
                        {
                            // 判定是否为冗余的旧残留定义名称
                            if (item.K != bestK)
                            {
                                // 记录清理日志
                                LogHelper.WriteLog($"[PurgeGhostNames] 自动去重清理多余汇总行名称: {item.Clean} (与箱柜{bestK}重复指向第{row}行)");
                                SafeDeleteName(sheet, wb, item.Clean);
                                // 核心安全防线：仅当被淘汰的序号在底表没有独立的健康明细行时，才顺带清理其明细名称！
                                bool hasIndependentDet = false;
                                if (detNamesByRow != null)
                                {
                                    foreach (var dKvs in detNamesByRow)
                                    {
                                        // 若存在指向其他行号的明细块，认定为独立明细
                                        if (dKvs.Value.Any(x => x.K == item.K))
                                        {
                                            hasIndependentDet = true;
                                            break;
                                        }
                                    }
                                }
                                if (!hasIndependentDet)
                                {
                                    // 仅无独立明细时才清理关联明细名称
                                    SafeDeleteName(sheet, wb, $"{detPrefix}{item.K}");
                                    SafeDeleteName(sheet, wb, $"{subsumPrefix}{item.K}");
                                    SafeDeleteName(sheet, wb, $"{tolsumPrefix}{item.K}");
                                }
                            }
                        }
                    }
                }

                // 提取顶部汇总行中真实存在的全部合法箱柜序号集合
                var existingSumKs = new HashSet<int>(sumNamesByRow.Values.SelectMany(list => list.Select(x => x.K)));

                // 【核心增强 2】明细行多重绑定去重自愈：同一物理明细行若绑定多个 Cab_Det 名称，智能保留真正主箱柜序号
                foreach (var detPair in detNamesByRow)
                {
                    // 判定当前明细行是否存在重复绑定
                    if (detPair.Value.Count > 1)
                    {
                        int detRow = detPair.Key;
                        int bestDetK = 0;

                        // 策略 1 (最高优先级)：从候选名称中筛选出在顶部汇总行真实存在 Cab_Sum 的主序号
                        var matchedSumCandidates = detPair.Value.Where(x => existingSumKs.Contains(x.K)).ToList();
                        if (matchedSumCandidates.Count == 1)
                        {
                            // 唯一命中真实汇总箱柜，直接锁定为主序号
                            bestDetK = matchedSumCandidates[0].K;
                        }
                        else if (matchedSumCandidates.Count > 1)
                        {
                            // 策略 2：若有多个候选序号在顶部都有汇总行，尝试通过明细行 A 列超链接嗅探
                            try
                            {
                                dynamic aDetCell = sheet.Cells[detRow, 1];
                                if (aDetCell.Hyperlinks != null && aDetCell.Hyperlinks.Count > 0)
                                {
                                    // 提取明细行超链接跳转目标
                                    string subAddr = Convert.ToString(aDetCell.Hyperlinks.Item(1).SubAddress) ?? "";
                                    foreach (var cand in matchedSumCandidates)
                                    {
                                        // 比对超链接是否指向对应汇总行
                                        if (subAddr.IndexOf($"{sumPrefix}{cand.K}", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                            subAddr.EndsWith($"_{cand.K}", StringComparison.OrdinalIgnoreCase))
                                        {
                                            bestDetK = cand.K;
                                            break;
                                        }
                                    }
                                }
                            }
                            catch { }

                            // 若超链接未能区分，优先选取最小序号 (保持与汇总区自上而下顺序一致)
                            if (bestDetK <= 0)
                            {
                                bestDetK = matchedSumCandidates.Min(x => x.K);
                            }
                        }

                        // 策略 3：若候选名称全都不在顶部汇总行中，才兜底选取最大序号
                        if (bestDetK <= 0)
                        {
                            bestDetK = detPair.Value.Max(x => x.K);
                        }

                        // 清理确认为多余的旧明细定义名称
                        foreach (var item in detPair.Value)
                        {
                            // 判定是否为被淘汰的非主序号
                            if (item.K != bestDetK)
                            {
                                // 核心安全防线：若被淘汰的序号在顶部汇总区真实存在，坚决不删，避免将其误伤为无明细柜
                                if (existingSumKs.Contains(item.K))
                                {
                                    continue;
                                }

                                // 记录明细行去重日志
                                LogHelper.WriteLog($"[PurgeGhostNames] 自动去重清理多余明细行名称: {item.Clean} (与箱柜{bestDetK}重复指向第{detRow}行)");
                                SafeDeleteName(sheet, wb, item.Clean);
                                SafeDeleteName(sheet, wb, $"{subsumPrefix}{item.K}");
                                SafeDeleteName(sheet, wb, $"{tolsumPrefix}{item.K}");
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // 异常保护记录日志
                LogHelper.WriteLog($"[PurgeGhostNames] 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 在新插入箱柜位置，彻底清除除了 newK 之外任何由 Excel Range.Copy 跨表复制带入的同位置冗余旧定义名称
        /// </summary>
        /// <param name="sheet">目标工作表对象</param>
        /// <param name="wb">工作簿对象</param>
        /// <param name="sumRow">汇总行物理行号</param>
        /// <param name="detRow">明细行物理行号</param>
        /// <param name="subsumRow">小计行物理行号</param>
        /// <param name="tolsumRow">总计行物理行号</param>
        /// <param name="newK">新箱柜合法序号</param>
        public static void PurgeDuplicateNamesAtRow(dynamic sheet, dynamic? wb, int sumRow, int detRow, int subsumRow, int tolsumRow, int newK)
        {
            // 校验工作表入参有效性
            if (sheet == null) return;
            try
            {
                // 提取目标工作表名称纯文本
                string sheetName = Convert.ToString(sheet.Name) ?? "";
                if (string.IsNullOrWhiteSpace(sheetName)) return;

                // 自动提取所属工作簿实例
                if (wb == null)
                {
                    try { wb = sheet.Parent; } catch { }
                }
                // 获取箱柜标准名称前缀配置
                var (sumPrefix, detPrefix, subsumPrefix, tolsumPrefix) = CabinetPrefixConfig.Current;
                // 收集当前表严格作用域内的定义名称
                var allNames = CollectAllDefinedNames(wb, sheet, autoRebuildIfEmpty: false);

                foreach (dynamic n in allNames)
                {
                    try
                    {
                        // 提取纯定义名称标识
                        string rawName = Convert.ToString(n.Name) ?? "";
                        string clean = ExtractCleanNameStr(rawName);
                        // 解析箱柜序号
                        int k = ExtractIndexFromName(clean, sumPrefix, detPrefix, subsumPrefix, tolsumPrefix);
                        // 排除非法序号以及当前合规的新序号 newK
                        if (k <= 0 || k == newK) continue;

                        // 优先通过纯文本 RefersTo 快速解析归属表与行号（0 RefersToRange COM 开销）
                        string refersTo = Convert.ToString(n.RefersTo) ?? "";
                        if (string.IsNullOrEmpty(refersTo) || refersTo.IndexOf("#REF", StringComparison.OrdinalIgnoreCase) >= 0) continue;

                        if (refersTo.Contains("!"))
                        {
                            int start = refersTo.StartsWith("=") ? 1 : 0;
                            int excl = refersTo.IndexOf('!');
                            string refWsName = refersTo.Substring(start, excl - start).Trim('\'', ' ');
                            if (!string.IsNullOrEmpty(refWsName) && !string.Equals(refWsName, sheetName, StringComparison.OrdinalIgnoreCase))
                            {
                                continue;
                            }
                        }

                        var mRow = _absCellRowRegex.Match(refersTo);
                        if (!mRow.Success || !int.TryParse(mRow.Groups[1].Value, out int r) || r <= 0) continue;

                        bool shouldDelete =
                            (clean.StartsWith(sumPrefix, StringComparison.OrdinalIgnoreCase) && r == sumRow) ||
                            (clean.StartsWith(detPrefix, StringComparison.OrdinalIgnoreCase) && detRow > 0 && r == detRow) ||
                            (clean.StartsWith(subsumPrefix, StringComparison.OrdinalIgnoreCase) && subsumRow > 0 && r == subsumRow) ||
                            (clean.StartsWith(tolsumPrefix, StringComparison.OrdinalIgnoreCase) && tolsumRow > 0 && r == tolsumRow);

                        if (shouldDelete)
                        {
                            LogHelper.WriteLog($"[PurgeDuplicateNamesAtRow] 即时清理重复定义名称: {clean} (行{r}, 合法为箱柜{newK})");
                            try { n.Delete(); } catch { SafeDeleteName(sheet, wb, clean); }
                        }
                    }
                    catch { }
                }
            }
            catch (Exception ex)
            {
                // 异常保护记录日志
                LogHelper.WriteLog($"[PurgeDuplicateNamesAtRow] 异常: {ex.Message}");
            }
        }

        /// 动态扫描工作表，根据箱柜序号 K 智能探测并返回该箱柜的标准行号分布 (优先匹配指定 K，未完整覆盖时直接回退取最后一个 K)
        /// 避免硬编码行号因不同模板产生偏移与 +1 错误
        /// </summary>
        /// <param name="sheet">目标工作表对象</param>
        /// <param name="cabinetK">目标箱柜序号 (默认 1)</param>
        /// <returns>指定箱柜的汇总行、明细信息行、小计行、总计行元组 (cabSumRow, cabDetRow, cabSubsumRow, cabTolsumRow)</returns>
        public static (int cabSumRow, int cabDetRow, int cabSubsumRow, int cabTolsumRow) FindStandardCategoryRowIndexes(dynamic sheet, int cabinetK = 1)
        {
            // 读取配置中的默认兜底值
            var cfg = ConfigManager.Instance.Current.Excel;
            int defSum = cfg.CabSumRowIndex;
            int defDet = cfg.CabDetRowIndex;
            int defTol = cfg.CabTolsumRowIndex;
            int defSub = defTol - 5;

            // 若工作表为空直接返回兜底默认值
            if (sheet == null) return (defSum, defDet, defSub, defTol);

            try
            {
                // 1. 获取工作表中已识别的所有有效箱柜集合 (显式强类型接收，避免 dynamic 传染)
                List<KeyValuePair<int, Models.CabinetAnchorModel>> validCabinets = GetSheetValidCabinets((object)sheet);
                // 校验是否存在有效箱柜
                if (validCabinets != null && validCabinets.Count > 0)
                {
                    // 1. 全表末尾探测模式 (cabinetK <= 0): 分别求取汇总行绝对最大值与明细块绝对最大值
                    if (cabinetK <= 0)
                    {
                        // 记录全表汇总行最大物理行号
                        int maxSum = 0;
                        // 记录全表明细信息行最大物理行号
                        int maxDet = 0;
                        // 记录全表总计行最大物理行号
                        int maxTol = 0;
                        // 记录全表小计行最大物理行号
                        int maxSub = 0;

                        // 遍历当前工作表所有已识别的有效箱柜 (无论有无明细)
                        foreach (var pair in validCabinets)
                        {
                            var anc = pair.Value;
                            // 探测汇总行最大值 (普通箱柜与无明细箱柜均参与)
                            if (anc.Sum != null)
                            {
                                int r = Convert.ToInt32(anc.Sum.Row);
                                if (r > maxSum) maxSum = r;
                            }
                            // 探测箱柜信息行最大值
                            if (anc.Det != null)
                            {
                                int r = Convert.ToInt32(anc.Det.Row);
                                if (r > maxDet) maxDet = r;
                            }
                            // 探测小计行最大值
                            if (anc.Subsum != null)
                            {
                                int r = Convert.ToInt32(anc.Subsum.Row);
                                if (r > maxSub) maxSub = r;
                            }
                            // 探测总计行最大值
                            if (anc.Tolsum != null)
                            {
                                int r = Convert.ToInt32(anc.Tolsum.Row);
                                if (r > maxTol) maxTol = r;
                            }
                        }

                        // 汇总行优先取全表最大值，确保新增箱柜始终在全表最后（无明细箱柜之后）追加
                        int resSum = maxSum > 0 ? maxSum : defSum;
                        int resDet = maxDet > 0 ? maxDet : defDet;
                        int resTol = maxTol > 0 ? maxTol : defTol;
                        int resSub = maxSub > 0 ? maxSub : (resTol - 5);
                        // 返回末尾行号元组
                        return (resSum, resDet, resSub, resTol);
                    }

                    // 2. 指定箱柜精确查询模式 (cabinetK > 0)
                    Models.CabinetAnchorModel? targetAnchor = null;
                    // 遍历寻找序号匹配的箱柜
                    foreach (var pair in validCabinets)
                    {
                        if (pair.Key == cabinetK)
                        {
                            targetAnchor = pair.Value;
                            break;
                        }
                    }

                    // 提取目标箱柜的 4 个物理行号
                    if (targetAnchor != null)
                    {
                        int sumR = targetAnchor.Sum != null ? Convert.ToInt32(targetAnchor.Sum.Row) : 0;
                        int detR = targetAnchor.Det != null ? Convert.ToInt32(targetAnchor.Det.Row) : 0;
                        int tolR = targetAnchor.Tolsum != null ? Convert.ToInt32(targetAnchor.Tolsum.Row) : 0;
                        int subR = targetAnchor.Subsum != null ? Convert.ToInt32(targetAnchor.Subsum.Row) : (tolR > 0 ? tolR - 5 : 0);

                        // 只要汇总行或明细行任一有效即返回，无明细箱柜 detR/tolR 保持为 0
                        if (sumR > 0 || detR > 0)
                        {
                            return (sumR > 0 ? sumR : defSum, detR, subR, tolR);
                        }
                    }
                }

                // 3. 若未识别到任何有效箱柜定义，直接回退配置默认基准值
                return (defSum, defDet, defSub, defTol);
            }
            catch (Exception ex)
            {
                // 记录异常并回退默认值
                LogHelper.WriteLog($"探测箱柜 {cabinetK} 标准行号分布异常: {ex.Message}");
                return (defSum, defDet, defSub, defTol);
            }
        }
    }
}
