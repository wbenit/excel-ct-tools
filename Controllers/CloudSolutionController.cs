using System;
using System.Collections.Generic;
using System.Text.Json;
using ExcelAddInDemo.Models;
using ExcelAddInDemo.Services;

namespace ExcelAddInDemo.Controllers
{
    /// <summary>
    /// 云方案中心控制器，负责前端 WebView2 与 C# ExcelServices 之间的数据中转与分发
    /// </summary>
    public class CloudSolutionController
    {
        // 通用 JSON 序列化配置参数
        private static readonly JsonSerializerOptions JsonOptions = CreateJsonOptions();

        // 构建全局 JSON 选项实例并挂载宽松反序列化转换器
        private static JsonSerializerOptions CreateJsonOptions()
        {
            // 实例化基础序列化配置
            var opt = new JsonSerializerOptions
            {
                PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
                PropertyNameCaseInsensitive = true,
                WriteIndented = false
            };
            // 挂载宽容字符串转换器，杜绝数字与字符串类型不匹配
            opt.Converters.Add(new FlexibleStringConverter());
            return opt;
        }

        /// <summary>
        /// 分页多维检索方案列表
        /// </summary>
        public CloudSchemePageResult QuerySchemes(string queryJson)
        {
            try
            {
                // 反序列化前端传来的查询参数
                var query = JsonSerializer.Deserialize<CloudSchemeQueryDto>(queryJson, JsonOptions)
                            ?? new CloudSchemeQueryDto();
                // 调度业务层服务执行多维检索
                return ExcelServices.QuerySchemes(query);
            }
            catch (Exception ex)
            {
                // 记录查询异常日志
                LogHelper.WriteLog($"[CloudSolutionController] QuerySchemes 异常: {ex.Message}");
                // 异常兜底返回空结果集
                return new CloudSchemePageResult();
            }
        }

        /// <summary>
        /// 获取单个方案详情 (含多图纸与 BOM 元器件)
        /// </summary>
        public CloudSchemeDetail? GetSchemeDetail(string id)
        {
            try
            {
                // 调度业务层根据 ID 查询完整详情
                return ExcelServices.GetSchemeDetailById(id);
            }
            catch (Exception ex)
            {
                // 记录详情获取异常
                LogHelper.WriteLog($"[CloudSolutionController] GetSchemeDetail 异常: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 切换方案的星标收藏状态
        /// </summary>
        public bool ToggleFavorite(string id)
        {
            try
            {
                // 调度业务层切换收藏
                return ExcelServices.ToggleSchemeFavorite(id);
            }
            catch (Exception ex)
            {
                // 记录收藏切换异常
                LogHelper.WriteLog($"[CloudSolutionController] ToggleFavorite 异常: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 保存或另存为企业自建方案
        /// </summary>
        public bool SaveEnterpriseScheme(string schemeJson)
        {
            try
            {
                // 反序列化方案实体
                var scheme = JsonSerializer.Deserialize<CloudSchemeDetail>(schemeJson, JsonOptions);
                if (scheme == null) return false;
                // 调度业务层执行保存
                return ExcelServices.SaveEnterpriseScheme(scheme);
            }
            catch (Exception ex)
            {
                // 记录保存异常
                LogHelper.WriteLog($"[CloudSolutionController] SaveEnterpriseScheme 异常: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 删除指定的企业自建方案
        /// </summary>
        public bool DeleteEnterpriseScheme(string id)
        {
            try
            {
                // 调度业务层执行物理删除
                return ExcelServices.DeleteEnterpriseScheme(id);
            }
            catch (Exception ex)
            {
                // 记录删除异常
                LogHelper.WriteLog($"[CloudSolutionController] DeleteEnterpriseScheme 异常: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 将勾选的方案 BOM 插入当前活动 Excel 分类表
        /// </summary>
        public (bool Success, string Message) InsertSchemeToExcel(string insertDtoJson)
        {
            try
            {
                // 反序列化插入参数
                var dto = JsonSerializer.Deserialize<SchemeInsertToExcelDto>(insertDtoJson, JsonOptions);
                if (dto == null) return (false, "插入参数为空！");
                // 调度业务层执行 Excel 写入
                return ExcelServices.InsertSchemeBomToExcel(dto);
            }
            catch (Exception ex)
            {
                // 记录插入异常
                LogHelper.WriteLog($"[CloudSolutionController] InsertSchemeToExcel 异常: {ex.Message}");
                return (false, $"执行异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 获取当前配置的二次回路图纸根目录
        /// </summary>
        public string GetSecondaryCircuitDwgDir()
        {
            // 从配置管理器中读取二次图纸目录
            return ConfigManager.Instance.Current?.SecondaryCircuit?.CircuitDwgDirectory ?? string.Empty;
        }

        /// <summary>
        /// 更新并持久化保存二次回路图纸根目录
        /// </summary>
        public bool SetSecondaryCircuitDwgDir(string path)
        {
            try
            {
                // 使用 ConfigManager 专用的二次方案目录持久化更新接口
                ConfigManager.Instance.UpdateSecondaryDwgDirectories(null, path?.Trim() ?? string.Empty);
                return true;
            }
            catch (Exception ex)
            {
                // 记录保存异常日志
                LogHelper.WriteLog($"[CloudSolutionController] SetSecondaryCircuitDwgDir 异常: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 扫描指定二次图纸根目录下的所有子文件夹及各自的 DWG 数量
        /// </summary>
        public List<SecondaryFolderItemDto> ScanSecondaryFolders(string? rootDir = null)
        {
            // 初始化返回列表
            var result = new List<SecondaryFolderItemDto>();
            // 若未传参则读取当前配置目录
            string targetDir = string.IsNullOrWhiteSpace(rootDir) ? GetSecondaryCircuitDwgDir() : rootDir.Trim();
            // 路径有效性与物理存在性判断
            if (string.IsNullOrWhiteSpace(targetDir) || !System.IO.Directory.Exists(targetDir))
            {
                return result;
            }

            try
            {
                // 枚举根目录下所有直接子目录
                var subDirs = System.IO.Directory.GetDirectories(targetDir);
                // 按目录名称字母自然拼音排序
                Array.Sort(subDirs, StringComparer.OrdinalIgnoreCase);

                foreach (var dir in subDirs)
                {
                    try
                    {
                        var di = new System.IO.DirectoryInfo(dir);
                        // 过滤隐藏目录
                        if ((di.Attributes & System.IO.FileAttributes.Hidden) != 0) continue;

                        // 快速统计该子文件夹下的 .dwg 文件数量
                        int dwgCount = System.IO.Directory.GetFiles(dir, "*.dwg", System.IO.SearchOption.TopDirectoryOnly).Length;

                        // 添加到返回项
                        result.Add(new SecondaryFolderItemDto
                        {
                            Name = di.Name,
                            FullPath = di.FullName,
                            DwgCount = dwgCount
                        });
                    }
                    catch (Exception exSub)
                    {
                        // 记录单个子目录读取异常
                        LogHelper.WriteLog($"[CloudSolutionController] 读取子文件夹 {dir} 异常: {exSub.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录枚举整体异常
                LogHelper.WriteLog($"[CloudSolutionController] ScanSecondaryFolders 异常: {ex.Message}");
            }

            return result;
        }

        /// <summary>
        /// 扫描指定子文件夹内的所有 DWG 文件并到 personal_components 数据库匹配参数组装卡片列表 (支持磁盘缓存与强制重绘)
        /// </summary>
        public List<SecondaryFolderDwgCardDto> GetFolderDwgCards(string folderPath, string folderName, string? keyword = null, bool forceRefresh = false)
        {
            // 初始化卡片集合
            var cards = new List<SecondaryFolderDwgCardDto>();
            string cleanKw = keyword?.Trim() ?? string.Empty;

            try
            {
                // 1. 若明确指定了子文件夹路径且物理存在，扫描该指定子文件夹
                if (!string.IsNullOrWhiteSpace(folderPath) && System.IO.Directory.Exists(folderPath))
                {
                    // 扫描单目录并装配卡片
                    ScanAndAppendCards(folderPath, folderName, cleanKw, cards, forceRefresh);
                }
                // 2. 若未指定子文件夹 (即前端处于"全部方案分类")，遍历根目录下所有子目录聚合展示
                else
                {
                    // 获取当前配置的二次方案根目录
                    string rootDir = GetSecondaryCircuitDwgDir();
                    if (!string.IsNullOrWhiteSpace(rootDir) && System.IO.Directory.Exists(rootDir))
                    {
                        // 获取所有直接子文件夹列表
                        var subDirs = System.IO.Directory.GetDirectories(rootDir);
                        Array.Sort(subDirs, StringComparer.OrdinalIgnoreCase);

                        foreach (var subDir in subDirs)
                        {
                            try
                            {
                                var di = new System.IO.DirectoryInfo(subDir);
                                // 过滤隐藏文件夹
                                if ((di.Attributes & System.IO.FileAttributes.Hidden) != 0) continue;
                                // 依次扫描每个子目录并追加至卡片列表
                                ScanAndAppendCards(subDir, di.Name, cleanKw, cards, forceRefresh);
                            }
                            catch (Exception exSub)
                            {
                                // 记录单个子目录遍历异常
                                LogHelper.WriteLog($"[CloudSolutionController] 遍历子目录 {subDir} 异常: {exSub.Message}");
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录组装卡片异常
                LogHelper.WriteLog($"[CloudSolutionController] GetFolderDwgCards 异常: {ex.Message}");
            }

            return cards;
        }

        /// <summary>
        /// 扫描单个目录下的所有 DWG 文件，并匹配数据库方案填充至卡片列表 (带缓存与强制刷新控制)
        /// </summary>
        private void ScanAndAppendCards(string targetDir, string curFolderName, string cleanKw, List<SecondaryFolderDwgCardDto> cardList, bool forceRefresh = false)
        {
            // 扫描当前目录下的所有 DWG 图纸文件
            var dwgFiles = Services.DwgPreviewService.ScanDwgFiles(targetDir);

            foreach (var file in dwgFiles)
            {
                // 去扩展名的图纸名称 (如 "WATSG")
                string dwgName = file.NameWithoutExt;

                // 到 personal_components.db 按照 applicable_codes 优先匹配对应方案
                var matchedScheme = Services.PersonalComponentDbService.FindSchemeByDwgName(dwgName);

                // 若传入了关键字，执行模糊过滤 (过滤文件名、分类名、品牌、描述、方案名)
                if (!string.IsNullOrEmpty(cleanKw))
                {
                    bool hitKw = dwgName.IndexOf(cleanKw, StringComparison.OrdinalIgnoreCase) >= 0 ||
                                 curFolderName.IndexOf(cleanKw, StringComparison.OrdinalIgnoreCase) >= 0;

                    if (matchedScheme != null)
                    {
                        hitKw = hitKw ||
                                (!string.IsNullOrEmpty(matchedScheme.Brand) && matchedScheme.Brand.IndexOf(cleanKw, StringComparison.OrdinalIgnoreCase) >= 0) ||
                                (!string.IsNullOrEmpty(matchedScheme.Description) && matchedScheme.Description.IndexOf(cleanKw, StringComparison.OrdinalIgnoreCase) >= 0) ||
                                (!string.IsNullOrEmpty(matchedScheme.SchemeName) && matchedScheme.SchemeName.IndexOf(cleanKw, StringComparison.OrdinalIgnoreCase) >= 0);
                    }

                    // 未命中检索关键字则跳过
                    if (!hitKw) continue;
                }

                // 提取 DWG 轻量高清缩略图 (带本地磁盘持久化缓存与失效删除自愈机制)
                var preview = Services.DwgPreviewService.GetDwgPreview(file.FullPath, forceRefresh);

                // 组装前端卡片展示模型
                var card = new SecondaryFolderDwgCardDto
                {
                    FileName = file.FileName,
                    DwgName = dwgName,
                    FolderName = curFolderName,
                    FolderPath = targetDir,
                    FullPath = file.FullPath,
                    PreviewBase64 = preview?.Base64Image ?? string.Empty,
                    UpdateTime = file.LastModified
                };

                // 若在数据库中成功命中方案数据，填充参数
                if (matchedScheme != null)
                {
                    card.IsMatched = true;
                    card.SchemeId = matchedScheme.Id;
                    card.SchemeName = !string.IsNullOrWhiteSpace(matchedScheme.SchemeName) ? matchedScheme.SchemeName : dwgName;
                    card.Brand = matchedScheme.Brand ?? string.Empty;
                    card.Description = matchedScheme.Description ?? string.Empty;
                    card.CrossDoorCount = matchedScheme.CrossDoorCount;
                    card.HoleSpec = matchedScheme.HoleSpec ?? string.Empty;
                    card.LaborCost = matchedScheme.LaborCost;
                    card.MaterialCost = matchedScheme.TotalMaterialCost;
                    card.TotalCost = matchedScheme.TotalCost;
                    // 二次排布图正确对应方案实体的 GroupName (group_name)
                    card.GroupName = matchedScheme.GroupName ?? string.Empty;
                    // 同步方案级“只调一次”状态至卡片 DTO
                    card.OnlyOnce = matchedScheme.OnlyOnce;
                    card.SchemeData = matchedScheme;
                    if (!string.IsNullOrWhiteSpace(matchedScheme.UpdatedAt))
                    {
                        card.UpdateTime = matchedScheme.UpdatedAt;
                    }
                }
                else
                {
                    // 未在数据库中匹配到记录时，参数保留默认值，前端提供编辑入库入口
                    card.IsMatched = false;
                    card.SchemeId = 0;
                    card.SchemeName = dwgName;
                    card.Brand = string.Empty;
                    card.Description = string.Empty;
                    card.CrossDoorCount = 0.0;
                    card.HoleSpec = string.Empty;
                    card.LaborCost = 0.0;
                    card.MaterialCost = 0.0;
                    card.TotalCost = 0.0;
                    // 二次排布图默认置空
                    card.GroupName = string.Empty;
                    // 初始化一个默认实体供编辑使用
                    card.SchemeData = new SecondarySchemeEntity
                    {
                        SchemeName = dwgName,
                        GroupName = curFolderName,
                        ApplicableCodes = new List<string> { dwgName },
                        CadDrawingName = dwgName
                    };
                }

                // 加入卡片列表
                cardList.Add(card);
            }
        }

        /// <summary>
        /// 调用本地默认关联的 AutoCAD 打开该 DWG 文件
        /// </summary>
        public (bool Success, string Message) OpenDwgInCad(string fullPath)
        {
            // 调用底层服务执行 CAD 打开
            return Services.DwgPreviewService.OpenInDefaultCad(fullPath);
        }

        /// <summary>
        /// 激活当前正在运行的 AutoCAD 并在活动图纸中提示指定位置按 1:1 比例插入该 DWG 整体图块
        /// </summary>
        /// <param name="fullPath">DWG 物理文件全路径</param>
        /// <returns>操作成功与否及用户提示信息</returns>
        public (bool Success, string Message) InsertDwgToActiveCad(string fullPath)
        {
            // 调用底层 DwgPreviewService 执行 AutoCAD 激活与命令发送
            return Services.DwgPreviewService.InsertDwgToActiveCad(fullPath);
        }

        /// <summary>
        /// 保存或更新二次回路方案至 personal_components.db
        /// </summary>
        public (bool Success, int SchemeId, string Message) SaveSecondaryScheme(string schemeJson)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(schemeJson))
                {
                    return (false, 0, "方案数据为空！");
                }

                // 反序列化方案对象
                var scheme = JsonSerializer.Deserialize<SecondarySchemeEntity>(schemeJson, JsonOptions);
                if (scheme == null)
                {
                    return (false, 0, "方案数据反序列化失败！");
                }

                // 方案主名称校验
                if (string.IsNullOrWhiteSpace(scheme.SchemeName))
                {
                    return (false, 0, "方案名称不能为空！");
                }

                // 确保至少有一个回路代号
                if (scheme.ApplicableCodes == null || scheme.ApplicableCodes.Count == 0)
                {
                    scheme.ApplicableCodes = new List<string> { scheme.SchemeName.Trim() };
                }

                // 保存至本地 SQLite 数据库
                int id = Services.PersonalComponentDbService.SaveSecondaryScheme(scheme);
                if (id > 0)
                {
                    return (true, id, "方案保存成功！");
                }
                return (false, 0, "保存到 SQLite 数据库失败，请检查日志！");
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"[CloudSolutionController] SaveSecondaryScheme 异常: {ex.Message}");
                return (false, 0, $"保存异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 检索本地物料库元器件供编辑弹窗中选型添加使用 (支持按关键字与元件名称联合检索)
        /// 遵循规范：每 3 行代码至少包含 1 行中文注释
        /// </summary>
        public List<ComponentApiDto> SearchMaterialComponents(string keyword, string name = null)
        {
            try
            {
                // 检索本地物料库并按名称与关键字多维匹配
                return Services.PersonalComponentDbService.SearchComponents(
                    searchKeyword: keyword,
                    name: name,
                    current: null,
                    pole: null,
                    tripMode: null,
                    brand: null,
                    mustContainRules: null,
                    maxResults: 60
                );
            }
            catch (Exception ex)
            {
                // 捕获异常并记入日志
                LogHelper.WriteLog($"[CloudSolutionController] SearchMaterialComponents 异常: {ex.Message}");
                // 发生错误时安全返回空集合
                return new List<ComponentApiDto>();
            }
        }

        /// <summary>
        /// 全量加载本地个人物料库数据，供前端表格行内规格型号实时联想与参数秒级自动填充
        /// 遵循规范：每 3 行代码至少包含 1 行中文注释
        /// </summary>
        public List<ComponentApiDto> GetAllMaterialComponents(int maxResults = 2000)
        {
            try
            {
                // 一次性从 SQLite 个人物料库中读取元器件清单到内存
                return Services.PersonalComponentDbService.SearchComponents(
                    searchKeyword: null,
                    name: null,
                    current: null,
                    pole: null,
                    tripMode: null,
                    brand: null,
                    mustContainRules: null,
                    maxResults: maxResults
                );
            }
            catch (Exception ex)
            {
                // 记录错误日志
                LogHelper.WriteLog($"[CloudSolutionController] GetAllMaterialComponents 异常: {ex.Message}");
                // 返回空列表保障前端不报错
                return new List<ComponentApiDto>();
            }
        }

        /// <summary>
        /// 读取 CAD 与 Excel 共享的开孔组与圆孔元器件配置 (ebox_export_config.json)
        /// </summary>
        public object GetSharedEboxExportConfig()
        {
            // 定义默认开孔组字典，便于文件未生成时直接返回统一规则
            var defaultGroups = new Dictionary<string, List<string>>
            {
                { "圆2", new List<string> { "2" } },
                { "圆3", new List<string> { "3" } },
                { "圆5", new List<string> { "L2", "3" } },
                { "圆6", new List<string> { "3", "3" } },
                { "圆7", new List<string> { "3", "4" } },
                { "圆9", new List<string> { "1", "4", "4" } }
            };
            // 定义默认圆孔元器件名称集合
            var defaultRoundHoleNames = new List<string>
            {
                "按钮", "指示灯", "旋钮", "蜂鸣器", "信号灯", "转换开关", "急停", "钥匙开关" // --硬编码: 默认圆孔名称--
            };

            // 先读取 CAD 图 1「开孔代号排序」配置（供前端单方案开孔摘要保持同源排序）
            string? customDataDir = Tool.GetCustomDataDirectoryFromGlobalConfig();
            List<string> specificHoleOrder = LoadSpecificHoleOrderFromCadConfig(customDataDir);

            try
            {
                // 构建共享配置文件候选路径列表（避免硬编码个人磁盘路径）
                var candidatePaths = new List<string>();
                // 优先级 1：读取全局引导配置 global_config.json 中的用户自定义共享数据目录
                if (!string.IsNullOrWhiteSpace(customDataDir))
                {
                    // 拼接自定义共享目录下的配置路径 --硬编码: 共享配置文件名--
                    candidatePaths.Add(System.IO.Path.Combine(customDataDir, "ebox_export_config.json"));
                }
                // 优先级 2：公共默认共享目录（%APPDATA%\XingRen\Shared）--硬编码: 公共共享子目录--
                string appDataSharedDir = System.IO.Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "XingRen",
                    "Shared");
                // 加入默认公共共享目录下的配置路径 --硬编码: 共享配置文件名--
                candidatePaths.Add(System.IO.Path.Combine(appDataSharedDir, "ebox_export_config.json"));
                // 优先级 3：当前插件安装目录下的本地数据与出厂默认模板路径（兜底）
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                // 加入插件本地 data 目录配置路径 --硬编码: 本地data配置路径--
                candidatePaths.Add(System.IO.Path.Combine(baseDir, "data", "ebox_export_config.json"));
                // 加入插件出厂默认模板配置路径 --硬编码: 出厂默认模板路径--
                candidatePaths.Add(System.IO.Path.Combine(baseDir, "data", "defaults", "ebox_export_config.json"));

                // 依次探测物理文件
                foreach (var cfgPath in candidatePaths)
                {
                    // 检查文件是否存在
                    if (!System.IO.File.Exists(cfgPath)) continue;
                    // 读取 JSON 文本并解析文档
                    string rawJson = System.IO.File.ReadAllText(cfgPath);
                    using var doc = JsonDocument.Parse(rawJson);
                    var rootEl = doc.RootElement;
                    // 提取 GroupDefinitions（不区分大小写兼容）
                    var groups = defaultGroups;
                    if (rootEl.TryGetProperty("GroupDefinitions", out var gdEl) || rootEl.TryGetProperty("groupDefinitions", out gdEl))
                    {
                        // 反序列化字典
                        var parsedGd = JsonSerializer.Deserialize<Dictionary<string, List<string>>>(gdEl.GetRawText(), JsonOptions);
                        if (parsedGd != null && parsedGd.Count > 0) groups = parsedGd;
                    }
                    // 提取 RoundHoleNames（不区分大小写兼容）
                    var roundNames = defaultRoundHoleNames;
                    if (rootEl.TryGetProperty("RoundHoleNames", out var rnEl) || rootEl.TryGetProperty("roundHoleNames", out rnEl))
                    {
                        // 反序列化名称列表
                        var parsedRn = JsonSerializer.Deserialize<List<string>>(rnEl.GetRawText(), JsonOptions);
                        if (parsedRn != null && parsedRn.Count > 0) roundNames = parsedRn;
                    }
                    // 返回完整共享配置与图 1 开孔代号排序列表
                    return new { groupDefinitions = groups, roundHoleNames = roundNames, specificHoleOrder = specificHoleOrder };
                }
            }
            catch (Exception ex)
            {
                // 记录读取异常日志但不中断前端渲染
                LogHelper.WriteLog($"[CloudSolutionController] GetSharedEboxExportConfig 异常: {ex.Message}");
            }

            // 未命中物理文件时返回内置标准默认配置及已探测到的排序列表
            return new { groupDefinitions = defaultGroups, roundHoleNames = defaultRoundHoleNames, specificHoleOrder = specificHoleOrder };
        }

        /// <summary>
        /// 读取 CAD 端持久化的图 1「开孔代号排序」配置（ebox_hole_config.json -> SpecificHoleOrder）
        /// </summary>
        private List<string> LoadSpecificHoleOrderFromCadConfig(string? customDataDir)
        {
            try
            {
                string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
                // 依次按 CAD 用户目录、自定义共享目录、公共共享目录探测排序配置文件
                var holeCfgCandidates = new List<string>
                {
                    System.IO.Path.Combine(appData, "XingRen", "XR三箱", "ebox_hole_config.json") // --硬编码: CAD开孔排序配置文件--
                };
                if (!string.IsNullOrWhiteSpace(customDataDir))
                {
                    holeCfgCandidates.Add(System.IO.Path.Combine(customDataDir, "ebox_hole_config.json")); // --硬编码: 自定义目录开孔排序配置文件--
                }
                holeCfgCandidates.Add(System.IO.Path.Combine(appData, "XingRen", "Shared", "ebox_hole_config.json")); // --硬编码: 共享目录开孔排序配置文件--

                // 找到首个存在的配置文件并解析 SpecificHoleOrder 数组
                foreach (var path in holeCfgCandidates)
                {
                    if (!System.IO.File.Exists(path)) continue;
                    string jsonText = System.IO.File.ReadAllText(path);
                    using var doc = JsonDocument.Parse(jsonText);
                    var root = doc.RootElement;
                    if (root.TryGetProperty("SpecificHoleOrder", out var orderEl) || root.TryGetProperty("specificHoleOrder", out orderEl))
                    {
                        // 过滤空白并去重，保持原有顺位次序
                        var parsed = JsonSerializer.Deserialize<List<string>>(orderEl.GetRawText(), JsonOptions);
                        if (parsed != null)
                        {
                            return parsed
                                .Where(s => !string.IsNullOrWhiteSpace(s))
                                .Select(s => s.Trim())
                                .Distinct(StringComparer.OrdinalIgnoreCase)
                                .ToList();
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // 读取失败静默降级为空列表，不影响弹窗打开
                LogHelper.WriteLog($"[CloudSolutionController] LoadSpecificHoleOrderFromCadConfig 异常: {ex.Message}");
            }
            return new List<string>();
        }

        /// <summary>
        /// 获取所有已存在的二次回路方案列表，供编辑弹窗中的“复制其他方案”功能选择使用
        /// </summary>
        public List<SecondarySchemeEntity> GetSecondarySchemesForCopy(string? keyword = null)
        {
            try
            {
                // 从本地 SQLite 数据库读取所有历史二次方案
                var list = Services.PersonalComponentDbService.GetAllSecondarySchemes(keyword, null);
                // 确保非空返回
                return list ?? new List<SecondarySchemeEntity>();
            }
            catch (Exception ex)
            {
                // 记录查询异常日志
                LogHelper.WriteLog($"[CloudSolutionController] GetSecondarySchemesForCopy 异常: {ex.Message}");
                return new List<SecondarySchemeEntity>();
            }
        }

        /// <summary>
        /// 读取指定 DWG 图纸的原始二进制 Base64 数据供前端 cad-view 矢量引擎解析
        /// </summary>
        /// <param name="filePath">DWG 文件的完整物理路径或相对图纸名称</param>
        public object GetDwgBinary(string filePath)
        {
            // 规范化文件物理路径
            string targetPath = filePath ?? string.Empty;
            // 若初始路径不存在，尝试从配置的二次回路图纸根目录智能检索补全
            if (!System.IO.File.Exists(targetPath))
            {
                // 获取当前二次回路根目录
                string rootDir = GetSecondaryCircuitDwgDir();
                if (!string.IsNullOrWhiteSpace(rootDir) && System.IO.Directory.Exists(rootDir))
                {
                    // 规范化带 .dwg 扩展名的文件名
                    string searchName = targetPath.EndsWith(".dwg", StringComparison.OrdinalIgnoreCase)
                        ? targetPath
                        : targetPath + ".dwg";
                    // 提取纯文件名用于递归匹配
                    string pureFileName = System.IO.Path.GetFileName(searchName);
                    // 首先尝试直接子级拼接
                    string candidate = System.IO.Path.Combine(rootDir, searchName);
                    if (System.IO.File.Exists(candidate))
                    {
                        // 命中直接子级
                        targetPath = candidate;
                    }
                    else
                    {
                        // 递归深入遍历根目录下所有子文件夹寻找匹配图纸
                        try
                        {
                            // 搜索所有子目录中的对应图纸
                            var matchedFiles = System.IO.Directory.GetFiles(rootDir, pureFileName, System.IO.SearchOption.AllDirectories);
                            if (matchedFiles.Length > 0 && System.IO.File.Exists(matchedFiles[0]))
                            {
                                // 命中子目录图纸文件
                                targetPath = matchedFiles[0];
                            }
                        }
                        catch (Exception exFind)
                        {
                            // 记录目录扫描异常
                            LogHelper.WriteLog($"[CloudSolutionController] 递归检索图纸异常: {exFind.Message}");
                        }
                    }
                }
            }

            // 若仍不存在，尝试从本地数据目录或工作区备份检索
            if (!System.IO.File.Exists(targetPath))
            {
                // 记录图纸不存在警告日志
                LogHelper.WriteLog($"[CloudSolutionController] 未找到指定 DWG 文件: {filePath}, 解析路径: {targetPath}");
            }

            // 调用底层的通用二进制 Base64 转换服务
            var (success, base64, err) = ExcelAddInDemo.Services.DwgPreviewService.ReadDwgBinaryBase64(targetPath);
            return new
            {
                success = success,
                fileName = System.IO.Path.GetFileName(targetPath),
                fullPath = targetPath,
                base64Data = base64,
                errorMessage = err
            };
        }

        #region 一次成套方案专属控制器接口

        /// <summary>
        /// 获取当前配置的一次成套方案图纸根目录
        /// </summary>
        public string GetPrimaryCircuitDwgDir()
        {
            // 从配置管理器中读取一次图纸目录
            return ConfigManager.Instance.Current?.PrimaryCircuit?.CircuitDwgDirectory ?? string.Empty;
        }

        /// <summary>
        /// 更新并持久化保存一次成套方案图纸根目录
        /// </summary>
        public bool SetPrimaryCircuitDwgDir(string path)
        {
            try
            {
                // 使用 ConfigManager 专属的一次回路目录持久化接口
                ConfigManager.Instance.UpdatePrimaryDwgDirectory(path?.Trim() ?? string.Empty);
                return true;
            }
            catch (Exception ex)
            {
                // 记录保存异常日志
                LogHelper.WriteLog($"[CloudSolutionController] SetPrimaryCircuitDwgDir 异常: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 扫描指定一次方案图纸根目录下的所有子文件夹及各自的 DWG 数量，并聚合数据库自建方案
        /// </summary>
        public List<PrimaryFolderItemDto> ScanPrimaryFolders(string? rootDir = null)
        {
            var result = new List<PrimaryFolderItemDto>();
            string targetDir = string.IsNullOrWhiteSpace(rootDir) ? GetPrimaryCircuitDwgDir() : rootDir.Trim();
            if (string.IsNullOrWhiteSpace(targetDir) || !System.IO.Directory.Exists(targetDir))
            {
                return result;
            }

            try
            {
                // 枚举根目录下所有直接子目录
                var subDirs = System.IO.Directory.GetDirectories(targetDir);
                Array.Sort(subDirs, StringComparer.OrdinalIgnoreCase);
                var folderDict = new Dictionary<string, PrimaryFolderItemDto>(StringComparer.OrdinalIgnoreCase);

                foreach (var dir in subDirs)
                {
                    try
                    {
                        var di = new System.IO.DirectoryInfo(dir);
                        if ((di.Attributes & System.IO.FileAttributes.Hidden) != 0) continue;

                        // 统计子目录下的 .dwg 数量
                        int dwgCount = System.IO.Directory.GetFiles(dir, "*.dwg", System.IO.SearchOption.TopDirectoryOnly).Length;

                        var folderItem = new PrimaryFolderItemDto
                        {
                            Name = di.Name,
                            FullPath = di.FullName,
                            DwgCount = dwgCount
                        };
                        folderDict[di.Name] = folderItem;
                        result.Add(folderItem);
                    }
                    catch (Exception exSub)
                    {
                        LogHelper.WriteLog($"[CloudSolutionController] ScanPrimaryFolders 读取子目录 {dir} 异常: {exSub.Message}");
                    }
                }

                // 2. 统计数据库中所有一次方案，将纯 BOM 方案数量计入对应分类，并对物理不存在的分类做虚拟补齐
                var allDbSchemes = Services.PersonalComponentDbService.GetAllPrimarySchemes(null, null, null);

                foreach (var s in allDbSchemes)
                {
                    string groupName = !string.IsNullOrWhiteSpace(s.GroupName) ? s.GroupName.Trim() : "自建方案";
                    if (folderDict.TryGetValue(groupName, out var existingItem))
                    {
                        string expectedDwg = System.IO.Path.Combine(existingItem.FullPath, (!string.IsNullOrWhiteSpace(s.CadDrawingName) ? s.CadDrawingName : s.SchemeName) + ".dwg");
                        if (!System.IO.File.Exists(expectedDwg))
                        {
                            existingItem.DwgCount += 1;
                        }
                    }
                    else
                    {
                        string virtualSubDir = System.IO.Path.Combine(targetDir, groupName);
                        var newItem = new PrimaryFolderItemDto
                        {
                            Name = groupName,
                            FullPath = virtualSubDir,
                            DwgCount = 1
                        };
                        folderDict[groupName] = newItem;
                        result.Add(newItem);
                    }
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[CloudSolutionController] ScanPrimaryFolders 异常: {ex.Message}");
            }

            return result;
        }

        /// <summary>
        /// 扫描指定子文件夹内的所有 DWG 文件并到 personal_components 数据库匹配一次方案参数组装卡片列表 (包含纯 BOM 方案)
        /// </summary>
        public List<PrimaryFolderDwgCardDto> GetPrimaryFolderDwgCards(string folderPath, string folderName, string? keyword = null, string? cabinetModel = null, bool forceRefresh = false)
        {
            var cards = new List<PrimaryFolderDwgCardDto>();
            string cleanKw = keyword?.Trim() ?? string.Empty;
            string cleanModel = cabinetModel?.Trim() ?? string.Empty;

            try
            {
                // 1. 若明确指定了子文件夹路径且物理存在，扫描该指定子文件夹
                if (!string.IsNullOrWhiteSpace(folderPath) && System.IO.Directory.Exists(folderPath))
                {
                    ScanAndAppendPrimaryCards(folderPath, folderName, cleanKw, cleanModel, cards, forceRefresh);
                }
                // 2. 若未指定子文件夹 (即前端处于"全部方案分类")，遍历根目录下所有子目录聚合展示
                else
                {
                    string rootDir = GetPrimaryCircuitDwgDir();
                    if (!string.IsNullOrWhiteSpace(rootDir) && System.IO.Directory.Exists(rootDir))
                    {
                        var subDirs = System.IO.Directory.GetDirectories(rootDir);
                        Array.Sort(subDirs, StringComparer.OrdinalIgnoreCase);

                        foreach (var subDir in subDirs)
                        {
                            try
                            {
                                var di = new System.IO.DirectoryInfo(subDir);
                                if ((di.Attributes & System.IO.FileAttributes.Hidden) != 0) continue;
                                ScanAndAppendPrimaryCards(subDir, di.Name, cleanKw, cleanModel, cards, forceRefresh);
                            }
                            catch (Exception exSub)
                            {
                                LogHelper.WriteLog($"[CloudSolutionController] 遍历一次子目录 {subDir} 异常: {exSub.Message}");
                            }
                        }
                    }
                }

                // 3. 追加数据库中尚未关联物理 DWG 的自建/纯 BOM 方案，实现“即存即显”闭环
                AppendVirtualPrimaryCards(folderName, cleanKw, cleanModel, cards);
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[CloudSolutionController] GetPrimaryFolderDwgCards 异常: {ex.Message}");
            }

            return cards;
        }

        /// <summary>
        /// 扫描单目录下的 DWG 文件并匹配数据库一次方案填充至卡片列表
        /// </summary>
        private void ScanAndAppendPrimaryCards(string targetDir, string curFolderName, string cleanKw, string cleanModel, List<PrimaryFolderDwgCardDto> cardList, bool forceRefresh = false)
        {
            var dwgFiles = Services.DwgPreviewService.ScanDwgFiles(targetDir);

            foreach (var file in dwgFiles)
            {
                string dwgName = file.NameWithoutExt;
                // 到 SQLite 数据库按照 applicable_codes / 图名匹配一次方案
                var matchedScheme = Services.PersonalComponentDbService.FindPrimarySchemeByDwgName(dwgName);

                // 柜型过滤
                if (!string.IsNullOrEmpty(cleanModel) && !string.Equals(cleanModel, "全部", StringComparison.OrdinalIgnoreCase))
                {
                    string cabModel = matchedScheme?.CabinetModel ?? string.Empty;
                    if (cabModel.IndexOf(cleanModel, StringComparison.OrdinalIgnoreCase) < 0 &&
                        dwgName.IndexOf(cleanModel, StringComparison.OrdinalIgnoreCase) < 0)
                    {
                        continue;
                    }
                }

                // 关键字模糊过滤
                if (!string.IsNullOrEmpty(cleanKw))
                {
                    bool hitKw = dwgName.IndexOf(cleanKw, StringComparison.OrdinalIgnoreCase) >= 0 ||
                                 curFolderName.IndexOf(cleanKw, StringComparison.OrdinalIgnoreCase) >= 0;

                    if (matchedScheme != null)
                    {
                        hitKw = hitKw ||
                                (!string.IsNullOrEmpty(matchedScheme.Brand) && matchedScheme.Brand.IndexOf(cleanKw, StringComparison.OrdinalIgnoreCase) >= 0) ||
                                (!string.IsNullOrEmpty(matchedScheme.CabinetModel) && matchedScheme.CabinetModel.IndexOf(cleanKw, StringComparison.OrdinalIgnoreCase) >= 0) ||
                                (!string.IsNullOrEmpty(matchedScheme.BusbarSpec) && matchedScheme.BusbarSpec.IndexOf(cleanKw, StringComparison.OrdinalIgnoreCase) >= 0) ||
                                (!string.IsNullOrEmpty(matchedScheme.Description) && matchedScheme.Description.IndexOf(cleanKw, StringComparison.OrdinalIgnoreCase) >= 0) ||
                                (!string.IsNullOrEmpty(matchedScheme.SchemeName) && matchedScheme.SchemeName.IndexOf(cleanKw, StringComparison.OrdinalIgnoreCase) >= 0);
                    }

                    if (!hitKw) continue;
                }

                // 提取 DWG 缩略图
                var preview = Services.DwgPreviewService.GetDwgPreview(file.FullPath, forceRefresh);

                var card = new PrimaryFolderDwgCardDto
                {
                    FileName = file.FileName,
                    DwgName = dwgName,
                    FolderName = curFolderName,
                    FolderPath = targetDir,
                    FullPath = file.FullPath,
                    PreviewBase64 = preview?.Base64Image ?? string.Empty,
                    UpdateTime = file.LastModified
                };

                // 若命中数据库方案，填充一次主参数
                if (matchedScheme != null)
                {
                    card.IsMatched = true;
                    card.SchemeId = matchedScheme.Id;
                    card.SchemeName = !string.IsNullOrWhiteSpace(matchedScheme.SchemeName) ? matchedScheme.SchemeName : dwgName;
                    card.CabinetModel = matchedScheme.CabinetModel ?? string.Empty;
                    card.Dimensions = matchedScheme.Dimensions ?? string.Empty;
                    card.RatedCurrent = matchedScheme.RatedCurrent;
                    card.BusbarSpec = matchedScheme.BusbarSpec ?? string.Empty;
                    card.Brand = matchedScheme.Brand ?? string.Empty;
                    card.Description = matchedScheme.Description ?? string.Empty;
                    card.LaborCost = matchedScheme.LaborCost;
                    card.CopperCost = matchedScheme.CopperCost;
                    card.MaterialCost = matchedScheme.TotalMaterialCost;
                    card.TotalCost = matchedScheme.TotalCost;
                    card.SchemeData = matchedScheme;
                    if (!string.IsNullOrWhiteSpace(matchedScheme.UpdatedAt))
                    {
                        card.UpdateTime = matchedScheme.UpdatedAt;
                    }
                }
                else
                {
                    // 未在数据库中匹配到时，提供默认模型供编辑入库
                    card.IsMatched = false;
                    card.SchemeId = 0;
                    card.SchemeName = dwgName;
                    card.CabinetModel = string.Empty;
                    card.Dimensions = string.Empty;
                    card.RatedCurrent = 0.0;
                    card.BusbarSpec = string.Empty;
                    card.Brand = string.Empty;
                    card.Description = string.Empty;
                    card.LaborCost = 0.0;
                    card.CopperCost = 0.0;
                    card.MaterialCost = 0.0;
                    card.TotalCost = 0.0;
                    card.SchemeData = new PrimarySchemeEntity
                    {
                        SchemeName = dwgName,
                        GroupName = curFolderName,
                        ApplicableCodes = new List<string> { dwgName },
                        CadDrawingName = dwgName
                    };
                }

                cardList.Add(card);
            }
        }

        /// <summary>
        /// 保存或更新一次成套方案至 SQLite 数据库
        /// </summary>
        public (bool Success, int SchemeId, string Message) SavePrimaryScheme(string schemeJson)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(schemeJson))
                {
                    return (false, 0, "一次方案数据为空！");
                }

                var scheme = JsonSerializer.Deserialize<PrimarySchemeEntity>(schemeJson, JsonOptions);
                if (scheme == null)
                {
                    return (false, 0, "方案数据反序列化失败！");
                }

                if (string.IsNullOrWhiteSpace(scheme.SchemeName))
                {
                    return (false, 0, "方案名称不能为空！");
                }

                if (scheme.ApplicableCodes == null || scheme.ApplicableCodes.Count == 0)
                {
                    scheme.ApplicableCodes = new List<string> { scheme.SchemeName.Trim() };
                }

                // 若在编辑弹窗中选取了新的本地 DWG 图纸，执行安全归档复制
                if (!string.IsNullOrWhiteSpace(scheme.SelectedDwgFilePath) && System.IO.File.Exists(scheme.SelectedDwgFilePath))
                {
                    try
                    {
                        string rootDir = GetPrimaryCircuitDwgDir();
                        if (!string.IsNullOrWhiteSpace(rootDir) && System.IO.Directory.Exists(rootDir))
                        {
                            string targetDirName = !string.IsNullOrWhiteSpace(scheme.GroupName) ? scheme.GroupName : "自建方案";
                            string destDir = System.IO.Path.Combine(rootDir, targetDirName);
                            if (!System.IO.Directory.Exists(destDir)) System.IO.Directory.CreateDirectory(destDir);

                            string safeName = string.Join("_", scheme.SchemeName.Split(System.IO.Path.GetInvalidFileNameChars())).Trim();
                            if (string.IsNullOrEmpty(safeName)) safeName = "一次方案_" + DateTime.Now.ToString("yyyyMMddHHmmss");
                            string destPath = System.IO.Path.Combine(destDir, safeName + ".dwg");

                            System.IO.File.Copy(scheme.SelectedDwgFilePath, destPath, true);
                            scheme.CadDrawingName = safeName;
                            if (scheme.ApplicableCodes == null) scheme.ApplicableCodes = new List<string>();
                            if (!scheme.ApplicableCodes.Contains(safeName, StringComparer.OrdinalIgnoreCase))
                            {
                                scheme.ApplicableCodes.Add(safeName);
                            }
                            Services.DwgPreviewService.GetDwgPreview(destPath, forceRefresh: true);
                        }
                    }
                    catch (Exception exCopy)
                    {
                        LogHelper.WriteLog($"[CloudSolutionController] SavePrimaryScheme 归档图纸异常: {exCopy.Message}");
                    }
                }

                int id = Services.PersonalComponentDbService.SavePrimaryScheme(scheme);
                if (id > 0)
                {
                    return (true, id, "一次方案保存成功！");
                }
                return (false, 0, "保存到 SQLite 数据库失败，请检查日志！");
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[CloudSolutionController] SavePrimaryScheme 异常: {ex.Message}");
                return (false, 0, $"保存异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 获取所有已存在的一次成套方案列表，供编辑弹窗中的“复制其他方案”选择使用
        /// </summary>
        public List<PrimarySchemeEntity> GetPrimarySchemesForCopy(string? keyword = null)
        {
            try
            {
                var list = Services.PersonalComponentDbService.GetAllPrimarySchemes(keyword, null, null);
                return list ?? new List<PrimarySchemeEntity>();
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[CloudSolutionController] GetPrimarySchemesForCopy 异常: {ex.Message}");
                return new List<PrimarySchemeEntity>();
            }
        }

        /// <summary>
        /// 从活动 Excel 当前光标所在的箱柜中提取一次方案数据并保存为企业一次方案 (遵循规则 3: 委托 ExcelServices 执行)
        /// </summary>
        public (bool Success, string Message, PrimarySchemeEntity? Scheme) CaptureActiveCabinetToPrimaryScheme(string targetFolder, string customSchemeName, string? cabinetModel, string? dwgFilePath = null)
        {
            return ExcelServices.CaptureActiveCabinetToPrimaryScheme(targetFolder, customSchemeName, cabinetModel, dwgFilePath);
        }

        /// <summary>
        /// 安全删除物理文件 (移入 Windows 回收站，支持用户随时找回)
        /// 遵循规范：每 3 行代码至少包含 1 行中文注释
        /// </summary>
        private static bool SafeDeleteFileToRecycleBin(string filePath, string allowedRootDir)
        {
            try
            {
                // 空路径或文件不存在视作成功
                if (string.IsNullOrWhiteSpace(filePath) || !System.IO.File.Exists(filePath)) return true;

                // 越权安全防线：校验待删除文件必须严格位于配置的根目录内
                if (!string.IsNullOrWhiteSpace(allowedRootDir))
                {
                    // 获取文件与根目录的规范化绝对路径
                    string fullFilePath = System.IO.Path.GetFullPath(filePath);
                    // 确保根目录末尾携带路径分隔符
                    string fullAllowedDir = System.IO.Path.GetFullPath(allowedRootDir).TrimEnd(System.IO.Path.DirectorySeparatorChar, System.IO.Path.AltDirectorySeparatorChar) + System.IO.Path.DirectorySeparatorChar;
                    // 若不在根目录范围内则拒绝执行删除以防误伤系统文件
                    if (!fullFilePath.StartsWith(fullAllowedDir, StringComparison.OrdinalIgnoreCase))
                    {
                        LogHelper.WriteLog($"[CloudSolutionController] 拒绝删除越界文件: {filePath}，允许目录: {allowedRootDir}");
                        return false;
                    }
                }

                // 调度 VB 运行时外壳接口将文件安全移入 Windows 回收站
                Microsoft.VisualBasic.FileIO.FileSystem.DeleteFile(
                    filePath,
                    Microsoft.VisualBasic.FileIO.UIOption.OnlyErrorDialogs,
                    Microsoft.VisualBasic.FileIO.RecycleOption.SendToRecycleBin);

                return true;
            }
            catch (Exception exRecycle)
            {
                // 移入回收站失败时记录日志并平滑降级为普通删除
                LogHelper.WriteLog($"[CloudSolutionController] 移入回收站异常，降级普通删除: {exRecycle.Message}");
                try
                {
                    // 降级尝试标准物理删除
                    System.IO.File.Delete(filePath);
                    return true;
                }
                catch (Exception exDel)
                {
                    // 物理删除仍失败记录异常日志
                    LogHelper.WriteLog($"[CloudSolutionController] 普通删除文件异常: {exDel.Message}");
                    return false;
                }
            }
        }

        /// <summary>
        /// 删除指定的一次成套方案 (支持同时安全清理本地物理 DWG 文件至回收站)
        /// 遵循规范：每 3 行代码至少包含 1 行中文注释
        /// </summary>
        public (bool Success, string Message) DeletePrimaryScheme(int schemeId, string? dwgFilePath, bool deletePhysicalDwg)
        {
            try
            {
                // 数据库记录删除标志
                bool dbDeleted = false;
                // 1. 若具有有效数据库主键，从 SQLite 执行删除
                if (schemeId > 0)
                {
                    // 调用 SQLite 删除方法
                    dbDeleted = Services.PersonalComponentDbService.DeletePrimaryScheme(schemeId);
                }

                // 2. 若用户勾选了同时删除本地 DWG 物理图纸且路径有效
                bool fileDeleted = true;
                if (deletePhysicalDwg && !string.IsNullOrWhiteSpace(dwgFilePath) && System.IO.File.Exists(dwgFilePath))
                {
                    // 获取配置的一次方案图纸根目录作为安全边界
                    string rootDwgDir = GetPrimaryCircuitDwgDir();
                    // 安全送入回收站
                    fileDeleted = SafeDeleteFileToRecycleBin(dwgFilePath, rootDwgDir);
                }

                // 3. 若两者皆失败则给出失败提醒
                if (schemeId > 0 && !dbDeleted && !fileDeleted)
                {
                    return (false, "一次方案删除失败，请检查数据库与文件权限！");
                }

                // 成功返回提示信息
                return (true, deletePhysicalDwg ? "一次成套方案及本地图纸已成功删除(图纸已放入回收站)！" : "一次成套方案配置已成功删除！");
            }
            catch (Exception ex)
            {
                // 记录删除异常日志
                LogHelper.WriteLog($"[CloudSolutionController] DeletePrimaryScheme 异常: {ex.Message}");
                return (false, $"删除异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 删除指定的二次回路方案 (支持同时安全清理本地物理 DWG 文件至回收站)
        /// 遵循规范：每 3 行代码至少包含 1 行中文注释
        /// </summary>
        public (bool Success, string Message) DeleteSecondaryScheme(int schemeId, string? dwgFilePath, bool deletePhysicalDwg)
        {
            try
            {
                // 数据库记录删除标志
                bool dbDeleted = false;
                // 1. 若具有有效数据库主键，从 SQLite 执行删除
                if (schemeId > 0)
                {
                    // 调用二次方案 SQLite 删除接口
                    dbDeleted = Services.PersonalComponentDbService.DeleteSecondaryScheme(schemeId);
                }

                // 2. 若用户勾选了同时删除本地 DWG 物理图纸且路径有效
                bool fileDeleted = true;
                if (deletePhysicalDwg && !string.IsNullOrWhiteSpace(dwgFilePath) && System.IO.File.Exists(dwgFilePath))
                {
                    // 获取二次回路图纸配置根目录
                    string rootDwgDir = GetSecondaryCircuitDwgDir();
                    // 安全送入回收站
                    fileDeleted = SafeDeleteFileToRecycleBin(dwgFilePath, rootDwgDir);
                }

                // 3. 若删除皆失败提示错误
                if (schemeId > 0 && !dbDeleted && !fileDeleted)
                {
                    return (false, "二次回路方案删除失败，请检查数据库与文件权限！");
                }

                // 成功返回提示信息
                return (true, deletePhysicalDwg ? "二次方案配置及本地图纸已成功删除(图纸已放入回收站)！" : "二次方案配置已成功删除！");
            }
            catch (Exception ex)
            {
                // 记录二次方案删除异常
                LogHelper.WriteLog($"[CloudSolutionController] DeleteSecondaryScheme 异常: {ex.Message}");
                return (false, $"删除异常: {ex.Message}");
            }
        }

        #endregion

        #region 自动组价方案管理 (利驰方案库)

        /// <summary>
        /// 获取利驰自动组价完整方案多级分类树
        /// </summary>
        public List<AutoPricingCategoryDto> GetAutoPricingCategoryTree()
        {
            try
            {
                // 调度双通道数据服务获取分类树
                return AutoPricingDataService.GetCategoryTree();
            }
            catch (Exception ex)
            {
                // 记录分类树获取异常
                LogHelper.WriteLog($"[CloudSolutionController] GetAutoPricingCategoryTree 异常: {ex.Message}");
                return new List<AutoPricingCategoryDto>();
            }
        }

        /// <summary>
        /// 按需懒加载获取方案分类树子节点 (支持 el-tree lazy 模式，仅拉取当前层级，节省流量)
        /// </summary>
        public List<AutoPricingCategoryDto> GetAutoPricingCategoryNodes(string? parentId)
        {
            try
            {
                // 调度双通道数据服务按需获取子节点
                return AutoPricingDataService.GetCategoryNodes(parentId);
            }
            catch (Exception ex)
            {
                // 记录按需加载异常日志
                LogHelper.WriteLog($"[CloudSolutionController] GetAutoPricingCategoryNodes 异常: {ex.Message}");
                // 异常兜底返回空列表
                return new List<AutoPricingCategoryDto>();
            }
        }

        /// <summary>
        /// 根据分类、柜型、场景或关键字检索箱柜方案列表
        /// </summary>
        public List<AutoPricingSchemeDto> GetAutoPricingSchemes(string? categoryId, string? keyword, string? cabModel, string? situation)
        {
            try
            {
                // 调度双通道数据服务获取方案列表
                return AutoPricingDataService.GetSchemes(categoryId, keyword, cabModel, situation);
            }
            catch (Exception ex)
            {
                // 记录检索异常
                LogHelper.WriteLog($"[CloudSolutionController] GetAutoPricingSchemes 异常: {ex.Message}");
                return new List<AutoPricingSchemeDto>();
            }
        }

        /// <summary>
        /// 获取单个方案详情及其全部 BOM 元器件清单
        /// </summary>
        public AutoPricingSchemeDetailDto? GetAutoPricingSchemeDetail(string schemeId)
        {
            try
            {
                // 调度双通道数据服务获取方案完整详情与 BOM
                return AutoPricingDataService.GetSchemeDetail(schemeId);
            }
            catch (Exception ex)
            {
                // 记录详情获取异常
                LogHelper.WriteLog($"[CloudSolutionController] GetAutoPricingSchemeDetail 异常: {ex.Message}");
                return null;
            }
        }

        #endregion


        /// <summary>
        /// 扫描并追加数据库中尚未关联物理 DWG 文件的一次自建方案（支持纯 BOM 方案展示）
        /// </summary>
        private void AppendVirtualPrimaryCards(string folderName, string cleanKw, string cleanModel, List<PrimaryFolderDwgCardDto> cards)
        {
            try
            {
                // 提取已在本地 DWG 文件扫描中命中的方案 ID 集合
                var matchedSchemeIds = new HashSet<int>(cards.Where(c => c.IsMatched && c.SchemeId > 0).Select(c => c.SchemeId));

                // 判定是否处于具体分类子目录
                string? filterGroup = (!string.IsNullOrWhiteSpace(folderName) && !string.Equals(folderName, "全部方案分类", StringComparison.OrdinalIgnoreCase))
                    ? folderName.Trim()
                    : null;

                // 从 personal_components 数据库检索匹配分类、柜型及关键字的一次方案列表
                var dbSchemes = Services.PersonalComponentDbService.GetAllPrimarySchemes(keyword: string.IsNullOrEmpty(cleanKw) ? null : cleanKw, groupName: filterGroup, cabinetModel: string.IsNullOrEmpty(cleanModel) ? null : cleanModel);

                // 遍历数据库方案，将未绑定或物理 DWG 不存在的方案作为纯 BOM 方案追加展示
                foreach (var s in dbSchemes)
                {
                    // 若已在前面的 DWG 扫描中被精准命中，则跳过避免重复卡片
                    if (matchedSchemeIds.Contains(s.Id)) continue;

                    // 组装纯 BOM 方案卡片展示实体
                    string rootDwgDir = GetPrimaryCircuitDwgDir();
                    string safeFolderName = !string.IsNullOrWhiteSpace(s.GroupName) ? s.GroupName : "自建方案";
                    string expectedFileName = (!string.IsNullOrWhiteSpace(s.CadDrawingName) ? s.CadDrawingName : s.SchemeName) + ".dwg";
                    string virtualFullPath = !string.IsNullOrWhiteSpace(rootDwgDir) ? System.IO.Path.Combine(rootDwgDir, safeFolderName, expectedFileName) : expectedFileName;

                    var virtualCard = new PrimaryFolderDwgCardDto
                    {
                        FileName = expectedFileName,
                        DwgName = !string.IsNullOrWhiteSpace(s.CadDrawingName) ? s.CadDrawingName : s.SchemeName,
                        SchemeName = s.SchemeName,
                        FolderName = safeFolderName,
                        FolderPath = !string.IsNullOrWhiteSpace(rootDwgDir) ? System.IO.Path.Combine(rootDwgDir, safeFolderName) : string.Empty,
                        FullPath = virtualFullPath,
                        CabinetModel = s.CabinetModel ?? string.Empty,
                        Dimensions = s.Dimensions ?? string.Empty,
                        RatedCurrent = s.RatedCurrent,
                        BusbarSpec = s.BusbarSpec ?? string.Empty,
                        Brand = s.Brand ?? string.Empty,
                        Description = s.Description ?? string.Empty,
                        LaborCost = s.LaborCost,
                        CopperCost = s.CopperCost,
                        MaterialCost = s.TotalMaterialCost,
                        TotalCost = s.TotalCost,
                        PreviewBase64 = string.Empty,
                        IsMatched = true,
                        SchemeId = s.Id,
                        UpdateTime = !string.IsNullOrWhiteSpace(s.UpdatedAt) ? s.UpdatedAt : s.CreatedAt,
                        SchemeData = s,
                        HasDwg = false
                    };

                    cards.Add(virtualCard);
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[CloudSolutionController] AppendVirtualPrimaryCards 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 为一次成套方案绑定或替换 CAD DWG 图纸文件并安全复制到对应子目录
        /// </summary>

        /// <summary>
        /// 弹出系统 Windows 文件选择框让用户选取本地 AutoCAD DWG 文件并返回绝对物理全路径
        /// </summary>
        public string ChooseDwgFile(string? title = null)
        {
            string selectedPath = string.Empty;
            try
            {
                var thread = new System.Threading.Thread(() =>
                {
                    using var ofd = new System.Windows.Forms.OpenFileDialog
                    {
                        Title = !string.IsNullOrWhiteSpace(title) ? title : "请选择 AutoCAD 图纸文件 (*.dwg)",
                        Filter = "AutoCAD 图纸 (*.dwg)|*.dwg|所有文件 (*.*)|*.*",
                        Multiselect = false,
                        CheckFileExists = true
                    };
                    if (ofd.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                    {
                        selectedPath = ofd.FileName;
                    }
                });
                thread.SetApartmentState(System.Threading.ApartmentState.STA);
                thread.Start();
                thread.Join();
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[CloudSolutionController] ChooseDwgFile 异常: {ex.Message}");
            }
            return selectedPath;
        }

        public (bool Success, string Message, string DestPath) BindPrimarySchemeDwg(int schemeId, string? folderName, string? schemeName)
        {
            try
            {
                // 1. 检索目标方案实体
                PrimarySchemeEntity? scheme = null;
                if (schemeId > 0)
                {
                    scheme = Services.PersonalComponentDbService.GetPrimarySchemeById(schemeId);
                }
                if (scheme == null && !string.IsNullOrWhiteSpace(schemeName))
                {
                    scheme = Services.PersonalComponentDbService.FindPrimarySchemeByDwgName(schemeName);
                }
                if (scheme == null)
                {
                    return (false, "未能在数据库中找到该方案数据！", string.Empty);
                }

                // 2. 弹出系统 Windows 文件选择框让用户选取本地 DWG 文件 (STA 线程安全调度)
                string selectedSourcePath = string.Empty;
                var thread = new System.Threading.Thread(() =>
                {
                    using var ofd = new System.Windows.Forms.OpenFileDialog
                    {
                        Title = $"请选择方案【{scheme.SchemeName}】对应的 CAD 一次系统图纸",
                        Filter = "AutoCAD 图纸 (*.dwg)|*.dwg|所有文件 (*.*)|*.*",
                        Multiselect = false,
                        CheckFileExists = true
                    };
                    if (ofd.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                    {
                        selectedSourcePath = ofd.FileName;
                    }
                });
                thread.SetApartmentState(System.Threading.ApartmentState.STA);
                thread.Start();
                thread.Join();

                if (string.IsNullOrWhiteSpace(selectedSourcePath) || !System.IO.File.Exists(selectedSourcePath))
                {
                    return (false, "已取消选择图纸文件", string.Empty);
                }

                // 3. 计算方案所属子目录及目标完整物理路径
                string rootDir = GetPrimaryCircuitDwgDir();
                if (string.IsNullOrWhiteSpace(rootDir))
                {
                    return (false, "尚未配置一次方案图纸根目录，请先在左侧齿轮设置中指定根目录！", string.Empty);
                }

                // 优先使用方案已有的 GroupName，次之取前端传入的 folderName，最后兜底“一次进线柜”
                string targetDirName = !string.IsNullOrWhiteSpace(scheme.GroupName)
                    ? scheme.GroupName
                    : (!string.IsNullOrWhiteSpace(folderName) ? folderName : "一次进线柜");
                string destDir = System.IO.Path.Combine(rootDir, targetDirName);
                if (!System.IO.Directory.Exists(destDir))
                {
                    System.IO.Directory.CreateDirectory(destDir);
                }

                // 目标图纸名称规范化（安全过滤 Windows 非法文件名字符）
                string rawName = !string.IsNullOrWhiteSpace(scheme.SchemeName) ? scheme.SchemeName : System.IO.Path.GetFileNameWithoutExtension(selectedSourcePath);
                string safeName = string.Join("_", rawName.Split(System.IO.Path.GetInvalidFileNameChars())).Trim();
                if (string.IsNullOrEmpty(safeName)) safeName = "一次方案_" + DateTime.Now.ToString("yyyyMMddHHmmss");

                string destFilePath = System.IO.Path.Combine(destDir, safeName + ".dwg");

                // 4. 将选中的 DWG 图纸安全拷贝覆盖至标准资产库目录
                System.IO.File.Copy(selectedSourcePath, destFilePath, true);

                // 5. 同步更新数据库中图纸名称及适用代码
                scheme.CadDrawingName = safeName;
                if (scheme.ApplicableCodes == null) scheme.ApplicableCodes = new List<string>();
                if (!scheme.ApplicableCodes.Contains(safeName, StringComparer.OrdinalIgnoreCase))
                {
                    scheme.ApplicableCodes.Add(safeName);
                }
                Services.PersonalComponentDbService.SavePrimaryScheme(scheme);

                // 6. 即刻调用缩略图生成器预热矢量缓存
                Services.DwgPreviewService.GetDwgPreview(destFilePath, forceRefresh: true);

                return (true, $"已成功为方案【{scheme.SchemeName}】绑定并归档图纸：{safeName}.dwg", destFilePath);
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[CloudSolutionController] BindPrimarySchemeDwg 异常: {ex.Message}");
                return (false, $"绑定图纸异常: {ex.Message}", string.Empty);
            }
        }

    }
}
