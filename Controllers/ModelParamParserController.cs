using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo.Controllers
{
    /// <summary>
    /// 元器件型号参数提取后端 WebAPI 控制器
    /// </summary>
    public class ModelParamParserController
    {
        // 存储型号识别配置文件的绝对路径
        private readonly string _configFilePath;

        // 全局 JSON 序列化选项 (启用驼峰命名与格式化输出)
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            // 启用驼峰命名转换以适配前端 Vue 3
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            // 启用属性名称忽略大小写
            PropertyNameCaseInsensitive = true,
            // 启用格式化缩进输出
            WriteIndented = true
        };

        /// <summary>
        /// 构造函数: 初始化配置文件路径 (存储在插件 AppData/data 目录中)
        /// </summary>
        public ModelParamParserController()
        {
            // 获取数据保存基目录
            string appDataDir = Tool.GetAppDataDirectory();
            // 拼接 ModelParserConfig.json 保存路径
            _configFilePath = Path.Combine(appDataDir, "ModelParserConfig.json");
        }

        /// <summary>
        /// 获取配置: 从磁盘加载或初始化默认配置
        /// </summary>
        public ModelParserConfig LoadConfig()
        {
            try
            {
                // 检查本地配置文件是否存在
                if (!File.Exists(_configFilePath))
                {
                    // 若不存在则生成出厂默认配置并持久化写入
                    var defaultConfig = ModelParserConfig.CreateDefault();
                    SaveConfig(defaultConfig);
                    return defaultConfig;
                }

                // 读取 JSON 文件内容
                string jsonText = File.ReadAllText(_configFilePath);
                var config = JsonSerializer.Deserialize<ModelParserConfig>(jsonText, JsonOptions);

                // 若反序列化无效则返回出厂默认配置
                if (config == null)
                {
                    return ModelParserConfig.CreateDefault();
                }

                // 自动将旧版内置模式与代号映射等价迁移为纯正则/固定值规则
                bool migrated = NormalizeAndMigrateConfig(config);
                if (migrated)
                {
                    // 静默回写迁移后的新格式配置至磁盘
                    SaveConfig(config);
                }

                return config;
            }
            catch
            {
                // 异常兜底返回默认配置
                return ModelParserConfig.CreateDefault();
            }
        }

        /// <summary>
        /// 保存配置至本地 JSON 文件
        /// </summary>
        public bool SaveConfig(ModelParserConfig config)
        {
            try
            {
                if (config == null) return false;
                // 保存前先规整字段与规则模式
                NormalizeAndMigrateConfig(config);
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
        /// 重置为出厂默认配置
        /// </summary>
        public ModelParserConfig ResetToDefault()
        {
            // 构造出厂默认配置
            var defaultConfig = ModelParserConfig.CreateDefault();
            // 保存至本地磁盘
            SaveConfig(defaultConfig);
            // 返回默认对象
            return defaultConfig;
        }

        /// <summary>
        /// 实时测试单条型号识别效果 (沙盒测试)
        /// </summary>
        public ParseResultDto TestParse(string rawModel, ModelParserConfig config)
        {
            // 若未传入配置则使用当前最新已保存配置
            var activeConfig = config ?? LoadConfig();
            // 统一规范化极数/电流格式与迁移规则
            NormalizeAndMigrateConfig(activeConfig);
            // 调用公共服务层单条解析逻辑
            return ExcelServices.ParseSingleModel(rawModel, activeConfig);
        }

        /// <summary>
        /// 触发 Excel 批量识别回填
        /// </summary>
        public BatchParseResult ExecuteBatch(ModelParserConfig config)
        {
            // 若传入配置，先规整并保存配置
            if (config != null)
            {
                SaveConfig(config);
            }

            var activeConfig = config ?? LoadConfig();
            // 调用公共服务层执行二维数组内存批量回填
            return ExcelServices.ExecuteBatchModelParse(activeConfig);
        }

        /// <summary>
        /// 触发 Excel 直接基于已有电流极数脱扣反查物料库与多列批量回填 (含“点击查询”淡黄底色)
        /// </summary>
        public BatchMatchExecuteResult ExecuteBatchMatchWithDb(ComponentMatchColumnConfig? colConfig = null)
        {
            // 调用业务服务层执行按 S/T/U 列参数反查物料库与二维数组整块回填
            return ExcelServices.ExecuteBatchMatchWithColumnConfig(colConfig);
        }

        /// <summary>
        /// 从 Excel 当前用户选择区域一键导入元器件分类与系列特征代号库 (第一行是类别名称，下方是代号)
        /// </summary>
        public (bool Success, string Message, Dictionary<string, List<string>>? CategoryDict) ImportCategoryFromSelection()
        {
            // 调用公共服务层读取 Excel 选区
            var dict = ExcelServices.ImportCategoryDictFromExcelSelection(out string msg);
            // 校验导入结果是否有效
            if (dict != null && dict.Count > 0)
            {
                // 读取当前配置并更新字典
                var currentConfig = LoadConfig();
                currentConfig.CategoryDict = dict;
                // 保存更新后的配置到磁盘
                SaveConfig(currentConfig);
                // 返回成功结果
                return (true, msg, dict);
            }
            // 导入失败或未选有效区域
            return (false, msg, null);
        }

        /// <summary>
        /// 规范化配置并把历史旧版规则模式等价迁移为 CustomRegex / FixedValue
        /// </summary>
        public static bool NormalizeAndMigrateConfig(ModelParserConfig config)
        {
            // 空对象无需迁移
            if (config == null) return false;
            bool changed = false;

            // 1. 强制固定极数/电流输出格式并清空废弃的最大电流列
            if (!string.Equals(config.PoleFormat, "NumberOnly", StringComparison.Ordinal))
            {
                config.PoleFormat = "NumberOnly"; // --硬编码-- 极数统一输出纯数字及复合去P格式
                changed = true;
            }
            if (!string.Equals(config.CurrentFormat, "NumberOnly", StringComparison.Ordinal))
            {
                config.CurrentFormat = "NumberOnly"; // --硬编码-- 电流统一输出纯数字
                changed = true;
            }
            if (!string.IsNullOrEmpty(config.MaxCurrentColumn))
            {
                config.MaxCurrentColumn = string.Empty;
                changed = true;
            }

            // 2. 规整极数白名单：统一去除 P、+、空格并去重
            if (config.PoleAllowedValues != null)
            {
                var normalizedAllow = new List<string>();
                foreach (var val in config.PoleAllowedValues)
                {
                    string clean = NormalizePoleToken(val);
                    if (!string.IsNullOrEmpty(clean) && !normalizedAllow.Contains(clean, StringComparer.OrdinalIgnoreCase))
                    {
                        normalizedAllow.Add(clean);
                    }
                    if (!string.Equals(val, clean, StringComparison.Ordinal))
                    {
                        changed = true;
                    }
                }
                config.PoleAllowedValues = normalizedAllow;
            }

            // 3. 迁移极数、电流、脱扣三条流水线规则
            if (MigratePipelineList(config.PolePipeline, "pole")) changed = true;
            if (MigratePipelineList(config.CurrentPipeline, "current")) changed = true;
            if (MigratePipelineList(config.TripModePipeline, "trip")) changed = true;

            return changed;
        }

        /// <summary>
        /// 规范化极数文本 (二次清理：仅保留数字和字母 N，剔除其余符号)
        /// </summary>
        private static string NormalizePoleToken(string? raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return string.Empty;
            // 统一转大写后仅保留 0-9 和 N
            return Regex.Replace(raw.Trim().ToUpperInvariant(), @"[^0-9N]", "");
        }

        /// <summary>
        /// 将指定通道流水线中的历史旧模式转换为 CustomRegex 或 FixedValue，并清除极数/电流的映射输出值
        /// </summary>
        private static bool MigratePipelineList(List<PipelineRuleItem>? list, string channel)
        {
            if (list == null || list.Count == 0) return false;
            bool changed = false;
            var migrated = new List<PipelineRuleItem>();

            foreach (var rule in list)
            {
                if (rule == null) continue;
                string mode = (rule.Mode ?? string.Empty).Trim();

                // 已是仅保留的两种目标模式
                if (mode == "CustomRegex" || mode == "FixedValue")
                {
                    // 极数通道固定值同步规整输出格式
                    if (channel == "pole" && mode == "FixedValue")
                    {
                        string cleanFix = NormalizePoleToken(rule.FixedValue);
                        if (!string.Equals(rule.FixedValue, cleanFix, StringComparison.Ordinal))
                        {
                            rule.FixedValue = cleanFix;
                            changed = true;
                        }
                    }

                    // 极数通道正则：升级消费型边界正则，并去除 OutputValue（改为捕获组直接提取）
                    if (channel == "pole" && mode == "CustomRegex")
                    {
                        if (string.Equals(rule.CustomRegex, @"(?i)(?:^|[^a-zA-Z0-9])([1-4]\s*P(?:\s*\+\s*N)?)(?:[^a-zA-Z0-9]|$)", StringComparison.Ordinal))
                        {
                            rule.CustomRegex = @"(?i)(?<![a-zA-Z0-9])[1-4]\s*P(?:\s*\+\s*N)?(?![a-zA-Z0-9])";
                            changed = true;
                        }
                        else if (string.Equals(rule.CustomRegex, @"\/([1-4])(?:\s|$|[A-Za-z])", StringComparison.Ordinal))
                        {
                            rule.CustomRegex = @"\/[1-4](?=\s|$|[A-Za-z])";
                            changed = true;
                        }

                        if (!string.IsNullOrEmpty(rule.OutputValue))
                        {
                            string targetDigit = NormalizePoleToken(rule.OutputValue);
                            // 尝试把旧映射正则 (?:33002|3300|3320|3P) 升级为首数字捕获组 (3)(?:3002|300|320|P)
                            if (TryUpgradeDigitPrefixRegex(rule.CustomRegex, targetDigit, out string upgradedRegex))
                            {
                                rule.CustomRegex = upgradedRegex;
                            }
                            rule.OutputValue = string.Empty;
                            changed = true;
                        }
                    }

                    // 电流通道已取消映射输出，统一清空 OutputValue
                    if (channel == "current" && !string.IsNullOrEmpty(rule.OutputValue))
                    {
                        rule.OutputValue = string.Empty;
                        changed = true;
                    }

                    migrated.Add(rule);
                    continue;
                }

                // 发生旧模式迁移
                changed = true;
                if (mode == "CodeMapping")
                {
                    // 按映射目标值分组展开为正交的 CustomRegex 规则
                    var groups = new Dictionary<string, List<string>>(StringComparer.Ordinal);
                    if (rule.Mapping != null)
                    {
                        foreach (var kvp in rule.Mapping)
                        {
                            string key = (kvp.Key ?? string.Empty).Trim();
                            if (string.IsNullOrEmpty(key)) continue;
                            string target = channel == "pole" ? NormalizePoleToken(kvp.Value) : (kvp.Value ?? string.Empty).Trim();
                            if (string.IsNullOrEmpty(target)) continue;
                            if (!groups.ContainsKey(target))
                            {
                                groups[target] = new List<string>();
                            }
                            if (!groups[target].Contains(key))
                            {
                                groups[target].Add(key);
                            }
                        }
                    }

                    foreach (var grp in groups)
                    {
                        // 长关键词优先排列，避免短词截断长词
                        var orderedKeys = grp.Value.OrderByDescending(k => k.Length).ToList();
                        string joined = orderedKeys.Count == 1
                            ? Regex.Escape(orderedKeys[0])
                            : "(?:" + string.Join("|", orderedKeys.Select(Regex.Escape)) + ")";
                        string finalRegex = joined;
                        // 极数映射尽量转为无映射输出的首数字捕获组正则
                        if (channel == "pole" && TryUpgradeDigitPrefixKeys(orderedKeys, grp.Key, out string upgradedFromKeys))
                        {
                            finalRegex = upgradedFromKeys;
                        }
                        migrated.Add(new PipelineRuleItem
                        {
                            Id = Guid.NewGuid().ToString("N"),
                            Title = channel == "trip"
                                ? $"正则映射 ({string.Join("/", orderedKeys)} -> {grp.Key})"
                                : $"正则提取 ({string.Join("/", orderedKeys)})",
                            Enabled = rule.Enabled,
                            Mode = "CustomRegex",
                            CustomRegex = finalRegex,
                            // 仅脱扣通道保留映射输出值，极数与电流通道一律置空
                            OutputValue = channel == "trip" ? grp.Key : string.Empty
                        });
                    }
                    continue;
                }

                // 其余内置模式一一映射为等价正则
                string? regexPattern = MapLegacyModeToRegex(channel, mode);
                if (!string.IsNullOrEmpty(regexPattern))
                {
                    migrated.Add(new PipelineRuleItem
                    {
                        Id = string.IsNullOrWhiteSpace(rule.Id) ? Guid.NewGuid().ToString("N") : rule.Id,
                        Title = string.IsNullOrWhiteSpace(rule.Title) ? $"正则规则 ({mode})" : rule.Title,
                        Enabled = rule.Enabled,
                        Mode = "CustomRegex",
                        CustomRegex = regexPattern,
                        OutputValue = channel == "trip" ? (rule.OutputValue ?? string.Empty) : string.Empty
                    });
                }
            }

            if (changed)
            {
                list.Clear();
                list.AddRange(migrated);
            }
            return changed;
        }

        /// <summary>
        /// 尝试将形如 (?:33002|3300|3320|3P) 的旧极数映射正则升级为带首数字捕获组的正则 (3)(?:3002|300|320|P)
        /// </summary>
        private static bool TryUpgradeDigitPrefixRegex(string? rawRegex, string targetDigit, out string upgradedRegex)
        {
            upgradedRegex = string.Empty;
            if (string.IsNullOrWhiteSpace(rawRegex) || targetDigit.Length != 1 || !char.IsDigit(targetDigit[0]))
            {
                return false;
            }

            // 剥离外层可选非捕获组 (?: ... )
            string inner = rawRegex.Trim();
            if (inner.StartsWith("(?:", StringComparison.Ordinal) && inner.EndsWith(")", StringComparison.Ordinal))
            {
                inner = inner.Substring(3, inner.Length - 4);
            }

            var parts = inner.Split('|');
            var cleanKeys = new List<string>();
            foreach (var part in parts)
            {
                // 还原转义斜杠等常见字面量，若仍含复杂正则元字符则放弃自动改写
                string unescaped = part.Replace(@"\/", "/");
                if (Regex.IsMatch(unescaped, @"[\\\[\]\(\)\*\+\?\{\}\^\$]"))
                {
                    return false;
                }
                cleanKeys.Add(unescaped);
            }

            return TryUpgradeDigitPrefixKeys(cleanKeys, targetDigit, out upgradedRegex);
        }

        /// <summary>
        /// 尝试将一组字面量关键词升级为带首数字捕获组的极数提取正则
        /// </summary>
        private static bool TryUpgradeDigitPrefixKeys(List<string> keys, string targetDigit, out string upgradedRegex)
        {
            upgradedRegex = string.Empty;
            if (keys == null || keys.Count == 0 || targetDigit.Length != 1 || !char.IsDigit(targetDigit[0]))
            {
                return false;
            }

            bool hasSlash = false;
            var suffixes = new List<string>();
            foreach (var rawKey in keys)
            {
                string k = rawKey.Trim();
                if (k.StartsWith("/", StringComparison.Ordinal))
                {
                    hasSlash = true;
                    k = k.Substring(1);
                }
                // 要求每个关键词均以目标数字开头，以便提取首数字捕获组
                if (!k.StartsWith(targetDigit, StringComparison.Ordinal))
                {
                    return false;
                }
                string suffix = Regex.Escape(k.Substring(targetDigit.Length));
                if (!string.IsNullOrEmpty(suffix) && !suffixes.Contains(suffix))
                {
                    suffixes.Add(suffix);
                }
            }

            if (suffixes.Count == 0) return false;
            string prefixSlash = hasSlash ? @"\/?" : string.Empty;
            string suffixGroup = suffixes.Count == 1 ? suffixes[0] : "(?:" + string.Join("|", suffixes) + ")";
            upgradedRegex = $"{prefixSlash}({targetDigit}){suffixGroup}";
            return true;
        }

        /// <summary>
        /// 获取历史内置模式对应的等价正则表达式
        /// </summary>
        private static string? MapLegacyModeToRegex(string channel, string mode)
        {
            if (channel == "pole")
            {
                return mode switch
                {
                    "FindBeforeP" or "NumberWithP" => @"(?i)(?<![a-zA-Z0-9])[1-4]\s*P(?:\s*\+\s*N)?(?![a-zA-Z0-9])",
                    "SpaceNumberSpace" => @"(?:^|\s)([1-4])(?:\s|$)",
                    "FindBeforeJi" => @"[1-4]\s*极",
                    "FrameCode" => @"\/[1-4](?=\s|$|[A-Za-z])",
                    _ => null
                };
            }
            if (channel == "current")
            {
                return mode switch
                {
                    "NumberWithA" => @"(?i)(?:^|[^a-zA-Z0-9\.])(\d+(?:\.\d+)?)\s*A(?:[^a-zA-Z0-9]|$)",
                    "CurveLetterNumber" => @"(?i)(?:^|[^a-zA-Z0-9])[CDKZ](\d+(?:\.\d+)?)(?:[^\d\.]|$)",
                    "CurrentRange" => @"(?i)(\d+(?:\.\d+)?\s*[-~～至]\s*\d+(?:\.\d+)?)\s*A?",
                    "SpaceNumberSpace" => @"(?:^|\s)(\d+(?:\.\d+)?)(?:\s|$)",
                    "TrailingNumber" => @"(?i)(?:^|\s|-|_|/)(\d+(?:\.\d+)?)\s*$",
                    _ => null
                };
            }
            if (channel == "trip")
            {
                return mode switch
                {
                    "CurveLetter" => @"(?i)(?:^|[^a-zA-Z0-9])([CDBKZ])\d+(?:[^\d\.]|$)",
                    _ => null
                };
            }
            return null;
        }
    }
}


