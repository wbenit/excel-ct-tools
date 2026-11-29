using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo.Controllers
{
    /// <summary>
    /// 二次元件组规则管道后端控制器 (负责配置持久化、沙盒调试与 Excel 批量生成)
    /// </summary>
    public class ComponentGroupBuilderController
    {
        // 存储二次元件组配置文件的绝对路径
        private readonly string _configFilePath;

        // 全局 JSON 序列化选项 (启用驼峰命名与格式化输出)
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = true
        };

        /// <summary>
        /// 构造函数: 初始化配置文件路径 (存储在 AppData 目录中)
        /// </summary>
        public ComponentGroupBuilderController()
        {
            // 获取数据保存基目录
            string appDataDir = Tool.GetAppDataDirectory();
            // 拼接 ComponentGroupRules.json 保存路径
            _configFilePath = Path.Combine(appDataDir, "ComponentGroupRules.json");
        }

        /// <summary>
        /// 加载配置: 从本地磁盘加载或初始化默认出厂规则库
        /// </summary>
        public ComponentGroupConfig LoadConfig()
        {
            try
            {
                // 检查本地配置文件是否存在
                if (!File.Exists(_configFilePath))
                {
                    // 若不存在则生成出厂默认配置并持久化写入
                    var defaultConfig = ComponentGroupConfig.CreateDefault();
                    SaveConfig(defaultConfig);
                    return defaultConfig;
                }

                // 读取 JSON 文件内容
                string jsonText = File.ReadAllText(_configFilePath);
                var config = JsonSerializer.Deserialize<ComponentGroupConfig>(jsonText, JsonOptions);

                // 若配置存在且仍包含旧版列映射 (V=22, W=23, X=24)，自动迁移升级为 (W=23, X=24, Z=26)
                if (config?.ColumnMapping != null &&
                    config.ColumnMapping.CurrentCol == 22 &&
                    config.ColumnMapping.PolesCol == 23 &&
                    config.ColumnMapping.AppendixCol == 24)
                {
                    // 将电流列迁移至 W 列 (23)
                    config.ColumnMapping.CurrentCol = 23;
                    // 将极数列迁移至 X 列 (24)
                    config.ColumnMapping.PolesCol = 24;
                    // 将脱扣列迁移至 Y 列 (25)
                    config.ColumnMapping.TrippingCol = 25;
                    // 将附件列迁移至 Z 列 (26)
                    config.ColumnMapping.AppendixCol = 26;
                    // 持久化保存升级后的新配置
                    SaveConfig(config);
                }

                // 若脱扣列未配置或仍为 0，自动补齐映射至 Y 列 (25)
                if (config?.ColumnMapping != null && config.ColumnMapping.TrippingCol <= 0)
                {
                    // 补齐脱扣列映射为第 25 列 (Y 列)
                    config.ColumnMapping.TrippingCol = 25;
                    // 持久化保存配置
                    SaveConfig(config);
                }

                // 若反序列化有效则返回，否则返回默认配置
                if (config == null) return ComponentGroupConfig.CreateDefault();

                // 兼容旧版配置文件: 补齐多智能匹配组集合及规则所属智能组标识
                config.SmartMatchGroups ??= new List<SmartMatchGroup>();
                if (config.Rules != null)
                {
                    // 遍历确保每条规则的智能组 ID 不为 null
                    foreach (var rule in config.Rules)
                    {
                        rule.SmartGroupId ??= "";
                    }
                }

                // 返回校验补齐后的配置对象
                return config;
            }
            catch
            {
                // 异常兜底返回默认配置
                return ComponentGroupConfig.CreateDefault();
            }
        }

        /// <summary>
        /// 保存配置至本地 JSON 文件
        /// </summary>
        public bool SaveConfig(ComponentGroupConfig config)
        {
            try
            {
                if (config == null) return false;

                // 保存前保证每条规则的 RawExpression 包含最新只读文字摘要 (供列表概览)
                if (config.Rules != null)
                {
                    foreach (var rule in config.Rules)
                    {
                        if (rule.ConditionTree != null)
                        {
                            // 自动生成单行概括摘要
                            rule.RawExpression = PipelineCompiler.BuildRuleSummary(rule);
                        }
                    }
                }

                // 序列化配置为格式化 JSON 字符串
                string jsonText = JsonSerializer.Serialize(config, JsonOptions);
                // 写入磁盘文件
                File.WriteAllText(_configFilePath, jsonText);
                return true;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 恢复出厂默认规则库
        /// </summary>
        public ComponentGroupConfig ResetToDefault()
        {
            // 构造出厂默认配置
            var defaultConfig = ComponentGroupConfig.CreateDefault();
            // 保存至本地磁盘
            SaveConfig(defaultConfig);
            // 返回默认对象
            return defaultConfig;
        }

        /// <summary>
        /// 从 Excel 中抓取当前选中箱柜的真实元件数据 (供前端沙盒测试)
        /// </summary>
        public List<EleComponentDto> GetActiveCabinetComponents(ComponentGroupConfig config)
        {
            var activeConfig = config ?? LoadConfig();
            return ExcelServices.GetActiveCabinetComponentsFromExcel(activeConfig);
        }

        /// <summary>
        /// 沙盒测试规则管道匹配
        /// </summary>
        public PipelineTestResultDto RunSandboxTest(ComponentGroupConfig config, List<EleComponentDto> components)
        {
            var activeConfig = config ?? LoadConfig();
            return ExcelServices.RunSandboxPipelineTest(activeConfig, components);
        }

        /// <summary>
        /// 执行批量二次元件组生成至 Excel (兼容旧版 bool 参数重载)
        /// </summary>
        /// <param name="config">二次元件组规则配置</param>
        /// <param name="activeCabinetOnly">是否仅处理当前选中的单个箱柜</param>
        /// <param name="progressCallback">执行进度与状态更新委托</param>
        public BatchGroupResultDto ExecuteBatch(
            ComponentGroupConfig config, 
            bool activeCabinetOnly, 
            Action<int, string>? progressCallback = null)
        {
            // 映射布尔作用域并转发至三态枚举重载
            var scope = activeCabinetOnly ? ComponentGroupBatchScope.ActiveCabinet : ComponentGroupBatchScope.CurrentSheet;
            return ExecuteBatch(config, scope, progressCallback);
        }

        /// <summary>
        /// 执行批量二次元件组生成至 Excel (支持仅当前箱柜 / 当前分类全表 / 全部项目分类)
        /// </summary>
        /// <param name="config">二次元件组规则配置</param>
        /// <param name="scope">批量生成作用域枚举</param>
        /// <param name="progressCallback">执行进度与状态更新委托</param>
        public BatchGroupResultDto ExecuteBatch(
            ComponentGroupConfig config,
            ComponentGroupBatchScope scope,
            Action<int, string>? progressCallback = null)
        {
            // 若传入配置，先保存配置
            if (config != null)
            {
                // 持久化当前配置到文件
                SaveConfig(config);
            }

            // 提取有效配置对象
            var activeConfig = config ?? LoadConfig();
            // 调用服务层核心执行逻辑并透传进度委托
            return ExcelServices.ExecuteBatchComponentGroup(activeConfig, scope, progressCallback);
        }
    }
}
