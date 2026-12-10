using System;
using System.IO;
using System.Text.Encodings.Web;
using System.Text.Json;

namespace ExcelAddInDemo
{
    // 配置管理器，采用单例模式统一提供全局配置的加载、保存及兜底处理
    public class ConfigManager
    {
        // 延迟初始化的线程安全静态单例句柄
        private static readonly Lazy<ConfigManager> _instance = new Lazy<ConfigManager>(() => new ConfigManager());

        // 获取全局配置管理器的单例访问点
        public static ConfigManager Instance => _instance.Value;

        // 当前加载生效的 AppConfig 配置实例对象
        public AppConfig Current { get; private set; }

        // 应用配置文件名称常量 --硬编码: 共享应用配置文件名--
        private const string AppSettingsFileName = "appsettings.json";

        // 私有构造函数，完成本地配置路径判定并读取配置文件
        private ConfigManager()
        {
            // 执行配置加载初始化
            Current = LoadConfig();
        }

        /// <summary>
        /// 动态获取当前生效共享数据目录下的 appsettings.json 完整路径
        /// </summary>
        private static string GetSharedConfigFilePath()
        {
            // 动态读取最新共享数据目录（或默认 data 目录）
            string appDataDir = Tool.GetAppDataDirectory();
            // 拼接共享配置文件绝对路径
            return Path.Combine(appDataDir, AppSettingsFileName);
        }

        /// <summary>
        /// 重新从当前共享目录或安装目录刷新加载全局配置
        /// </summary>
        public void ReloadConfig()
        {
            // 重新读取配置文件并刷新内存实例
            Current = LoadConfig();
        }

        // 从磁盘读取 JSON 配置（若用户已设置共享目录，则优先读取共享目录下的 appsettings.json）
        private AppConfig LoadConfig()
        {
            try
            {
                // 获取用户配置的全局共享目录及共享配置文件路径
                string customDataDir = Tool.GetCustomDataDirectoryFromGlobalConfig();
                string sharedConfigPath = GetSharedConfigFilePath();

                // 优先级 1：已显式设置共享目录且共享目录下存在 appsettings.json，优先加载共享配置
                if (!string.IsNullOrWhiteSpace(customDataDir) && File.Exists(sharedConfigPath))
                {
                    try
                    {
                        // 读取共享目录配置文件文本
                        string sharedJson = File.ReadAllText(sharedConfigPath);
                        // 反序列化为 AppConfig 对象
                        var sharedConfig = JsonSerializer.Deserialize<AppConfig>(sharedJson);
                        if (sharedConfig != null)
                        {
                            // 返回共享目录下的有效配置
                            return sharedConfig;
                        }
                    }
                    catch { }
                }

                // 优先级 2：读取插件 DLL/XLL 同级目录下的 appsettings.json (便携默认)
                string currentDir = Tool.GetAppDirectory();
                if (!string.IsNullOrWhiteSpace(currentDir))
                {
                    // 拼接插件同级目录配置文件路径
                    string localConfigPath = Path.Combine(currentDir, AppSettingsFileName);
                    if (File.Exists(localConfigPath))
                    {
                        try
                        {
                            // 读取并反序列化插件同级配置
                            string localJson = File.ReadAllText(localConfigPath);
                            var localConfig = JsonSerializer.Deserialize<AppConfig>(localJson);
                            if (localConfig != null)
                            {
                                // 返回同级目录配置
                                return localConfig;
                            }
                        }
                        catch { }
                    }
                }

                // 优先级 3：回退读取默认 data 目录下的 appsettings.json
                if (File.Exists(sharedConfigPath))
                {
                    try
                    {
                        // 读取回退配置文件文本
                        string json = File.ReadAllText(sharedConfigPath);
                        // 反序列化为 AppConfig 对象
                        var config = JsonSerializer.Deserialize<AppConfig>(json);
                        if (config != null)
                        {
                            // 返回回退配置对象
                            return config;
                        }
                    }
                    catch { }
                }
            }
            catch { }

            // 当上述方式均未成功加载时，生成全新的内置默认配置实例
            var defaultConfig = new AppConfig();
            return defaultConfig;
        }

        // 将修改后的配置序列化并保存至磁盘文件中 (共享目录优先 + 插件同级目录兼容写入)
        public void SaveConfig(AppConfig config)
        {
            try
            {
                // 配置 System.Text.Json 的输出选项，开启换行缩进与中文字符友好编码
                var options = new JsonSerializerOptions
                {
                    WriteIndented = true,
                    Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
                };

                // 将配置模型对象序列化为格式化 JSON 字符串
                string json = JsonSerializer.Serialize(config, options);

                // 1. 优先写入当前生效的共享数据目录 (如报价设置或 AppData\XingRen\Shared\SharedData)
                try
                {
                    // 动态获取共享配置文件完整路径
                    string sharedConfigPath = GetSharedConfigFilePath();
                    string? sharedDir = Path.GetDirectoryName(sharedConfigPath);
                    if (!string.IsNullOrWhiteSpace(sharedDir) && !Directory.Exists(sharedDir))
                    {
                        // 若共享目录尚不存在则自动创建
                        Directory.CreateDirectory(sharedDir);
                    }
                    // 写入共享配置文件
                    File.WriteAllText(sharedConfigPath, json);
                }
                catch (Exception sharedEx)
                {
                    // 记录共享目录写入异常
                    System.Diagnostics.Debug.WriteLine($"写入共享 appsettings.json 异常: {sharedEx.Message}");
                }

                // 2. 尝试将配置同步写回插件 DLL/XLL 运行的物理目录 (兼容便携版；Program Files 只读时静默忽略)
                try
                {
                    // 获取当前运行物理目录
                    string currentDir = Tool.GetAppDirectory();
                    if (!string.IsNullOrWhiteSpace(currentDir) && Directory.Exists(currentDir))
                    {
                        // 拼接插件目录下的 appsettings.json 绝对路径
                        string localConfigPath = Path.Combine(currentDir, AppSettingsFileName);
                        // 写入插件同级目录
                        File.WriteAllText(localConfigPath, json);
                    }
                }
                catch (Exception localEx)
                {
                    // 记录本地写入异常 (如 Program Files 目录无管理员权限)
                    System.Diagnostics.Debug.WriteLine($"写入插件同级 appsettings.json 异常: {localEx.Message}");
                }

                // 同步更新内存中的当前配置引用
                Current = config;
            }
            catch (Exception ex)
            {
                // 记录配置文件写入时的异常错误信息
                System.Diagnostics.Debug.WriteLine($"保存配置文件发生异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 设置并持久化右键菜单模式 (自定义业务菜单 或 Excel 原生菜单)
        /// </summary>
        /// <param name="useCustom">true 为启用 WebView2 业务菜单，false 为完全放行原生右键菜单</param>
        public void SetCustomContextMenuMode(bool useCustom)
        {
            // 读取当前配置对象的引用
            var cfg = Current;
            // 判断当前配置是否有效
            if (cfg != null && cfg.Excel != null)
            {
                // 更新右键菜单模式布尔值
                cfg.Excel.UseCustomContextMenu = useCustom;
                // 执行持久化保存至配置文件
                SaveConfig(cfg);
            }
        }

        /// <summary>
        /// 切换右键菜单模式并返回切换后的最新模式状态
        /// </summary>
        /// <returns>切换后的 UseCustomContextMenu 状态</returns>
        public bool ToggleCustomContextMenuMode()
        {
            // 获取当前右键菜单是否启用自定义模式
            bool currentMode = Current?.Excel?.UseCustomContextMenu ?? true;
            // 计算取反后的目标模式
            bool targetMode = !currentMode;
            // 保存并应用最新的目标模式
            SetCustomContextMenuMode(targetMode);
            // 返回更新后的目标模式状态
            return targetMode;
        }

        /// <summary>
        /// 更新并持久化二次排布图与回路代号的本地 DWG 图纸目录配置
        /// </summary>
        /// <param name="layoutDir">二次排布图本地目录路径 (为 null 则不更新)</param>
        /// <param name="circuitDir">回路代号原理图本地目录路径 (为 null 则不更新)</param>
        public void UpdateSecondaryDwgDirectories(string? layoutDir, string? circuitDir)
        {
            // 读取当前全局配置
            var cfg = Current ?? new AppConfig();
            // 确保配置节已被初始化
            if (cfg.SecondaryCircuit == null)
            {
                cfg.SecondaryCircuit = new SecondaryCircuitSettings();
            }

            // 更新排布图目录
            if (layoutDir != null)
            {
                cfg.SecondaryCircuit.LayoutDwgDirectory = layoutDir;
            }

            // 更新回路代号图纸目录
            if (circuitDir != null)
            {
                cfg.SecondaryCircuit.CircuitDwgDirectory = circuitDir;
            }

            // 持久化保存至磁盘配置文件
            SaveConfig(cfg);
        }

        /// <summary>
        /// 更新并持久化一次方案本地 DWG 图纸目录配置
        /// 遵循规范：每 3 行代码至少包含 1 行中文注释
        /// </summary>
        /// <param name="circuitDir">一次方案 DWG 图纸本地根物理目录路径</param>
        public void UpdatePrimaryDwgDirectory(string? circuitDir)
        {
            // 读取当前全局配置
            var cfg = Current ?? new AppConfig();
            // 确保配置节已被初始化
            if (cfg.PrimaryCircuit == null)
            {
                cfg.PrimaryCircuit = new PrimaryCircuitSettings();
            }

            // 更新一次图纸目录
            if (circuitDir != null)
            {
                cfg.PrimaryCircuit.CircuitDwgDirectory = circuitDir;
            }

            // 持久化保存至磁盘配置文件
            SaveConfig(cfg);
        }

        /// <summary>
        /// 更新并持久化元器件图纸参数匹配窗口 (200x800) 的图纸库根物理目录配置
        /// </summary>
        /// <param name="baseDir">图纸库根物理目录绝对路径</param>
        public void UpdateComponentParamMatchBaseDirectory(string baseDir)
        {
            // 读取当前全局配置
            var cfg = Current ?? new AppConfig();
            // 确保配置节已被安全初始化
            if (cfg.ComponentParamMatch == null)
            {
                cfg.ComponentParamMatch = new ComponentParamMatchSettings();
            }

            // 更新图纸库根物理目录
            cfg.ComponentParamMatch.BaseDirectory = baseDir ?? string.Empty;

            // 持久化保存至磁盘配置文件
            SaveConfig(cfg);
        }

        /// <summary>
        /// 更新并持久化外部插入软件路径（支持 .lnk 快捷方式或 .exe 主程序路径）
        /// </summary>
        /// <param name="toolPath">外部插入软件路径</param>
        public void UpdateExternalInsertToolPath(string toolPath)
        {
            // 读取当前全局配置
            var cfg = Current ?? new AppConfig();
            // 确保 Excel 配置节已被安全初始化
            if (cfg.Excel == null)
            {
                cfg.Excel = new ExcelSettings();
            }

            // 更新外部插入软件路径
            cfg.Excel.ExternalInsertToolPath = toolPath?.Trim() ?? string.Empty;

            // 持久化保存至磁盘配置文件
            SaveConfig(cfg);
        }
    }
}
