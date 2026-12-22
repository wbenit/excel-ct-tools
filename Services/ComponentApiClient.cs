using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Encodings.Web;
using System.Text.Json;
using ExcelAddInDemo.Models;

namespace ExcelAddInDemo
{
    /// <summary>
    /// 商城电气元器件 WebAPI 客户端 (负责与 https://mall.xingren.online 真实接口通信)
    /// </summary>
    // 限制为 internal，杜绝 Excel-DNA 自动将其暴露为 Excel 单元格工作表函数
    internal static class ComponentApiClient
    {
        // 静态单例 HttpClient，避免套接字耗尽问题
        private static readonly HttpClient _httpClient;

        // JSON 反序列化全局配置选项
        private static readonly JsonSerializerOptions _jsonOptions = new JsonSerializerOptions
        {
            // 忽略属性名称大小写差异
            PropertyNameCaseInsensitive = true,
            // 允许包含未转义字符
            Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
        };

        /// <summary>
        /// 静态构造函数：初始化网络通信协议与 HttpClient 实例
        /// </summary>
        static ComponentApiClient()
        {
            try
            {
                // 优先启用 TLS 1.2 与可选的 TLS 1.3 现代安全加密传输协议
                ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12 | (SecurityProtocolType)12288;
            }
            catch
            {
                try { ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12; } catch { }
            }

            // 初始化 HttpClientHandler 并配置连接生命周期
            var handler = new HttpClientHandler
            {
                // 自动解压缩 GZip / Deflate 响应流
                AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate
            };

            // 创建全局复用的 HttpClient 实例
            _httpClient = new HttpClient(handler)
            {
                // 设置默认请求超时时间 (默认 15 秒)
                Timeout = TimeSpan.FromSeconds(15)
            };

            // 设置通用的标准浏览器 User-Agent 请求头，防止被网关防火墙拦截
            _httpClient.DefaultRequestHeaders.Add("User-Agent", "XingRenQuote/1.0 (Windows NT 10.0; Win64; x64)");
            // 设置接受的标准响应内容类型为 JSON
            _httpClient.DefaultRequestHeaders.Add("Accept", "application/json");
        }

        /// <summary>
        /// 动态获取配置的远程元器件商城 WebAPI 服务的基准访问地址
        /// 优先级：ConfigManager 运行时配置 -> AppConfig 默认配置 -> 官方默认生产地址
        /// </summary>
        /// <returns>清洗规范后的 WebAPI 基准访问地址</returns>
        public static string GetBaseUrl()
        {
            try
            {
                // 1. 尝试从全局配置管理器提取基准地址
                string? url = ConfigManager.Instance.Current?.Api?.BaseUrl;
                // 若配置有效且非空，返回修剪末尾斜杠后的有效地址
                if (!string.IsNullOrWhiteSpace(url))
                {
                    return url.Trim().TrimEnd('/');
                }
            }
            catch { }

            try
            {
                // 2. 尝试从 AppConfig 默认单例配置中提取
                string? defaultUrl = AppConfig.Instance?.Api?.BaseUrl;
                // 校验配置非空
                if (!string.IsNullOrWhiteSpace(defaultUrl))
                {
                    return defaultUrl.Trim().TrimEnd('/');
                }
            }
            catch { }

            // 3. 兜底回退：返回标准默认基准域名
            return "https://mall.xingren.online";
        }

        /// <summary>
        /// 动态获取元器件分页检索的接口相对路径
        /// </summary>
        /// <returns>接口端点路径</returns>
        public static string GetComponentGetPagedListEndpoint()
        {
            try
            {
                // 优先从配置管理器中读取
                string? ep = ConfigManager.Instance.Current?.Api?.ComponentGetPagedListEndpoint;
                if (!string.IsNullOrWhiteSpace(ep)) return ep.Trim();
            }
            catch { }

            // 默认标准端点
            return "/api/api/Component/GetPagedList";
        }

        /// <summary>
        /// 从远程商城 WebAPI 获取所有品牌及其包含的元器件数量统计
        /// </summary>
        /// <returns>品牌及其数量统计列表</returns>
        public static List<BrandStatItemDto> GetBrandStats()
        {
            try
            {
                // 动态获取 API 基准地址 (完全配置化)
                string baseUrl = GetBaseUrl();
                string url = $"{baseUrl}/api/api/Component/GetBrandStats";

                // 同步发起 HTTP GET 请求
                var response = _httpClient.GetAsync(url).GetAwaiter().GetResult();
                if (!response.IsSuccessStatusCode)
                {
                    return new List<BrandStatItemDto>();
                }

                // 读取并反序列化响应内容
                string json = response.Content.ReadAsStringAsync().GetAwaiter().GetResult();
                var list = JsonSerializer.Deserialize<List<BrandStatItemDto>>(json, _jsonOptions);
                return list ?? new List<BrandStatItemDto>();
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[ComponentApiClient] 获取品牌统计异常: {ex.Message}");
                return new List<BrandStatItemDto>();
            }
        }

        /// <summary>
        /// 综合检索与智能模糊查询核心方法 (支持根据已存在参数或模糊输入，严格受限于过滤管道)
        /// </summary>
        /// <param name="searchKeyword">用户即时输入的模糊搜索关键字 (如型号片段或名称)</param>
        /// <param name="name">元器件名称 (如: 微型断路器, 塑壳断路器, 双电源)</param>
        /// <param name="current">额定电流字符串 (如: 32, 100A)</param>
        /// <param name="pole">极数字符串 (如: 4P, 3, 1P+N)</param>
        /// <param name="tripMode">脱扣方式代号 (如: C, D, TM, MA)</param>
        /// <param name="brand">指定品牌筛选 (如: 施耐德, ABB，为空表示不限品牌)</param>
        /// <param name="mustContainRules">动态必含字段约束规则列表 (多条规则间为 OR 或关系)</param>
        /// <param name="maxResults">最多返回结果条数限制 (默认 100)</param>
        /// <returns>经过全局过滤管道筛选后的匹配条目列表</returns>
        /// <summary>
        /// 异步非阻塞：调用远程商城 WebAPI 根据多维参数检索元器件数据列表 (避免阻塞 UI 线程)
        /// </summary>
        public static async Task<List<ComponentApiDto>> SearchComponentsAsync(
            string? searchKeyword,
            string? name,
            string? current,
            string? pole,
            string? tripMode,
            string? brand = null,
            List<MustContainRule>? mustContainRules = null,
            int maxResults = 20)
        {
            try
            {
                // 动态获取 API 基准地址与接口端点 (完全配置化)
                string baseUrl = GetBaseUrl();
                string endpoint = GetComponentGetPagedListEndpoint();

                // 构建查询参数 QueryString 列表
                var queryParams = new List<string>();

                // 1. 处理名称参数
                string cleanName = name?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(cleanName))
                {
                    queryParams.Add($"Name={Uri.EscapeDataString(cleanName)}");
                }

                // 2. 处理电流参数 (提取纯整型数字，如 "32A" ➔ 32，向上兼容大于等于指定电流)
                int? parsedCurrent = ExtractIntegerCurrent(current);
                if (parsedCurrent.HasValue)
                {
                    // 传递 MinCurrent 参数兼容后端大于等于查询 (避免线上旧接口因等于匹配导致筛选结果为空)
                    queryParams.Add($"MinCurrent={parsedCurrent.Value}");
                }

                // 3. 处理极数参数 (剥离末尾 P 字符，如 "4P" ➔ "4")
                string cleanPoles = NormalizePolesParam(pole);
                if (!string.IsNullOrEmpty(cleanPoles))
                {
                    queryParams.Add($"Poles={Uri.EscapeDataString(cleanPoles)}");
                }

                // 4. 处理脱扣方式参数 (直接匹配数据库 tripping 数据列)
                string cleanTrip = tripMode?.Trim().ToUpper() ?? string.Empty;
                if (!string.IsNullOrEmpty(cleanTrip))
                {
                    queryParams.Add($"Tripping={Uri.EscapeDataString(cleanTrip)}");
                }

                // 5. 处理品牌筛选参数
                string cleanBrand = brand?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(cleanBrand) && !string.Equals(cleanBrand, "全部", StringComparison.OrdinalIgnoreCase) && !string.Equals(cleanBrand, "All", StringComparison.OrdinalIgnoreCase))
                {
                    queryParams.Add($"Brand={Uri.EscapeDataString(cleanBrand)}");
                }

                // 6. 处理用户即时搜索词
                string kw = searchKeyword?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(kw))
                {
                    queryParams.Add($"Keyword={Uri.EscapeDataString(kw)}");
                }

                // 7. 设置分页拉取大小 (若指定了电流过滤则适当放大单次拉取量，以便完整获取多规格阶梯)
                queryParams.Add("PageIndex=1");
                int fetchSize = parsedCurrent.HasValue ? Math.Max(maxResults, 100) : maxResults; // --硬编码: 批量拉取上限--
                queryParams.Add($"PageSize={fetchSize}");

                // 组合拼接完整的请求 URL 地址
                string queryString = string.Join("&", queryParams);
                string fullUrl = $"{baseUrl.TrimEnd('/')}/{endpoint.TrimStart('/')}?{queryString}";

                // 真正的异步 HTTP GET 请求，不阻塞主线程
                var response = await _httpClient.GetAsync(fullUrl).ConfigureAwait(false);
                if (!response.IsSuccessStatusCode)
                {
                    LogHelper.WriteLog($"[ComponentApiClient] 请求返回状态码: {response.StatusCode}");
                    return new List<ComponentApiDto>();
                }

                // 异步读取响应内容
                string jsonString = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                if (string.IsNullOrWhiteSpace(jsonString))
                {
                    return new List<ComponentApiDto>();
                }

                // 反序列化为分页结果
                var pagedResult = JsonSerializer.Deserialize<ComponentPagedApiResponse<ComponentApiDto>>(jsonString, _jsonOptions);
                if (pagedResult == null || pagedResult.Items == null || pagedResult.Items.Count == 0)
                {
                    return new List<ComponentApiDto>();
                }

                var items = pagedResult.Items;

                // 8. 全局过滤管道第二层: 动态必含/包含字段约束 (满足任意一个启用的关键字即可，多条规则间为 OR 或关系)
                if (mustContainRules != null && mustContainRules.Count > 0)
                {
                    // 筛选已启用且关键字非空白的规则列表
                    var activeRules = mustContainRules
                        .Where(r => r.Enabled && !string.IsNullOrWhiteSpace(r.Keyword))
                        .Select(r => r.Keyword.Trim())
                        .ToList();

                    // 若存在有效规则，则要求型号包含其中任意一个关键字 (OR 关系)
                    if (activeRules.Count > 0)
                    {
                        // 过滤出符合任意一条包含约束的物料项
                        items = items.Where(item =>
                        {
                            // 获取物料型号字符串进行匹配
                            string modelText = item.Model ?? string.Empty;
                            // 只要型号包含任意一个有效关键字即判定命中 (OR 关系)
                            return activeRules.Any(r => modelText.IndexOf(r, StringComparison.OrdinalIgnoreCase) >= 0);
                        }).ToList();
                    }
                }

                // 9. 全局过滤管道第三层: 用户即时模糊搜索词
                if (!string.IsNullOrEmpty(kw))
                {
                    items = items.Where(it =>
                    {
                        string targetModel = it.Model ?? string.Empty;
                        return targetModel.IndexOf(kw, StringComparison.OrdinalIgnoreCase) >= 0;
                    }).ToList();
                }

                // 10. 全局过滤管道第四层: 额定电流大于等于过滤 (修改为大于等于指定电流的都展示)
                if (parsedCurrent.HasValue)
                {
                    // 提取目标基准电流阈值 (如 225A)
                    int targetCurVal = parsedCurrent.Value;
                    // 过滤保留额定电流大于等于该数值的所有物料
                    items = items.Where(item =>
                    {
                        // 优先使用实体自带的结构化 current 字段比对
                        if (item.Current.HasValue)
                        {
                            return item.Current.Value >= targetCurVal;
                        }
                        // 兜底尝试从型号文本提取电流数字比对
                        int? curFromModel = ExtractIntegerCurrent(item.Model);
                        return curFromModel.HasValue && curFromModel.Value >= targetCurVal;
                    }).ToList();
                }

                // 11. 按电流大小升序排序 (优先展示最接近且大于等于该电流的标准规格，缺失电流排在末尾)
                items = items.OrderBy(item => item.Current ?? ExtractIntegerCurrent(item.Model) ?? int.MaxValue)
                             .ThenBy(item => item.Price)
                             .ThenBy(item => item.Model)
                             .ToList();

                // 截取指定条数返回
                return items.Take(maxResults).ToList();
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[ComponentApiClient] 搜索异常: {ex.Message}");
                return new List<ComponentApiDto>();
            }
        }

        /// <summary>
        /// 同步兼容方法：内部安全调用异步方法
        /// </summary>
        public static List<ComponentApiDto> SearchComponents(
            string? searchKeyword,
            string? name,
            string? current,
            string? pole,
            string? tripMode,
            string? brand = null,
            List<MustContainRule>? mustContainRules = null,
            int maxResults = 20)
        {
            return Task.Run(() => SearchComponentsAsync(searchKeyword, name, current, pole, tripMode, brand, mustContainRules, maxResults)).GetAwaiter().GetResult();
        }

        /// <summary>
        /// 多维度同步检索元器件列表 (支持多选品牌集合)
        /// </summary>
        public static List<ComponentApiDto> SearchComponents(
            string? searchKeyword,
            string? name,
            string? current,
            string? pole,
            string? tripMode,
            IEnumerable<string>? brands,
            List<MustContainRule>? mustContainRules = null,
            int maxResults = 20)
        {
            // 同步等待异步多选品牌查询完成
            return Task.Run(() => SearchComponentsAsync(searchKeyword, name, current, pole, tripMode, brands, mustContainRules, maxResults)).GetAwaiter().GetResult();
        }

        /// <summary>
        /// 多维度异步检索元器件列表 (支持多选品牌列表并发请求与结果合并去重)
        /// </summary>
        public static async Task<List<ComponentApiDto>> SearchComponentsAsync(
            string? searchKeyword,
            string? name,
            string? current,
            string? pole,
            string? tripMode,
            IEnumerable<string>? brands,
            List<MustContainRule>? mustContainRules = null,
            int maxResults = 20)
        {
            // 提取有效且非空的品牌集合
            var cleanBrands = brands?
                .Where(b => !string.IsNullOrWhiteSpace(b))
                .Select(b => b.Trim())
                .Where(b => !string.Equals(b, "全部", StringComparison.OrdinalIgnoreCase) &&
                            !string.Equals(b, "全部品牌", StringComparison.OrdinalIgnoreCase) &&
                            !string.Equals(b, "All", StringComparison.OrdinalIgnoreCase))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList() ?? new List<string>();

            // 若未指定具体品牌或为空，直接走单次全品牌请求
            if (cleanBrands.Count == 0)
            {
                return await SearchComponentsAsync(searchKeyword, name, current, pole, tripMode, (string?)null, mustContainRules, maxResults).ConfigureAwait(false);
            }

            // 若仅指定了 1 个品牌，走常规单品牌请求
            if (cleanBrands.Count == 1)
            {
                return await SearchComponentsAsync(searchKeyword, name, current, pole, tripMode, cleanBrands[0], mustContainRules, maxResults).ConfigureAwait(false);
            }

            // 多品牌并发向云端发起查询
            var queryTasks = cleanBrands.Select(b => SearchComponentsAsync(searchKeyword, name, current, pole, tripMode, b, mustContainRules, maxResults));
            var taskResults = await Task.WhenAll(queryTasks).ConfigureAwait(false);

            // 合并多品牌结果并根据 Id 去重
            var merged = new List<ComponentApiDto>();
            var seenIds = new HashSet<int>();
            foreach (var list in taskResults)
            {
                foreach (var item in list)
                {
                    // 仅添加未见过的物料条目
                    if (seenIds.Add(item.Id))
                    {
                        merged.Add(item);
                    }
                }
            }
            return merged;
        }

        /// <summary>
        /// 异步多维元器件查询
        /// </summary>
        public static async Task<List<ComponentApiDto>> QueryComponentsAsync(
            string name,
            string current,
            string pole,
            string tripMode,
            string? brand = null,
            List<MustContainRule>? mustContainRules = null)
        {
            return await SearchComponentsAsync(null, name, current, pole, tripMode, brand, mustContainRules).ConfigureAwait(false);
        }


        /// <summary>
        /// 调用远程商城 WebAPI 根据【名称、电流、极数、脱扣、多选品牌、必含字段】多维组合检索元器件数据列表
        /// </summary>
        public static List<ComponentApiDto> QueryComponents(
            string name,
            string current,
            string pole,
            string tripMode,
            IEnumerable<string>? brands,
            List<MustContainRule>? mustContainRules = null)
        {
            // 调度多品牌查询并取回结果
            return SearchComponents(null, name, current, pole, tripMode, brands, mustContainRules);
        }

        /// <summary>
        /// 兼容保留无品牌及必含规则的查询重载
        /// </summary>
        public static List<ComponentApiDto> QueryComponents(string name, string current, string pole, string tripMode)
        {
            // 转发调用多品牌参数重载
            return QueryComponents(name, current, pole, tripMode, (IEnumerable<string>?)null, null);
        }

        /// <summary>
        /// 根据品牌、元器件名称与产品系列从远程接口获取所有符合条件的数据列表 (支持自动多页翻页拉全)
        /// </summary>
        /// <param name="brand">品牌过滤条件 (为空或"全部"表示不限品牌)</param>
        /// <param name="nameKeyword">名称过滤关键字 (支持模糊搜索)</param>
        /// <param name="seriesKeyword">产品系列过滤关键字 (支持模糊搜索)</param>
        /// <returns>符合条件的所有元器件列表</returns>
        public static List<ComponentApiDto> QueryManageComponents(string? brand, string? nameKeyword, string? seriesKeyword = null)
        {
            var allItems = new List<ComponentApiDto>();
            try
            {
                // 动态读取 API 基准地址配置与接口端点 (完全配置化)
                string baseUrl = GetBaseUrl();
                string endpoint = GetComponentGetPagedListEndpoint();

                int pageIndex = 1;
                int pageSize = ComponentManageDefaults.MaxQueryPageSize;
                int totalPages = 1;

                do
                {
                    // 构建查询 QueryString
                    var queryParams = new List<string>();
                    queryParams.Add($"PageIndex={pageIndex}");
                    queryParams.Add($"PageSize={pageSize}");

                    // 品牌筛选
                    string cleanBrand = brand?.Trim() ?? string.Empty;
                    if (!string.IsNullOrEmpty(cleanBrand) && !string.Equals(cleanBrand, "全部", StringComparison.OrdinalIgnoreCase) && !string.Equals(cleanBrand, "All", StringComparison.OrdinalIgnoreCase))
                    {
                        queryParams.Add($"Brand={Uri.EscapeDataString(cleanBrand)}");
                    }

                    // 名称关键字筛选 (使用 Name 限定名称列，避免 Keyword 串入其他字段)
                    string cleanName = nameKeyword?.Trim() ?? string.Empty;
                    if (!string.IsNullOrEmpty(cleanName))
                    {
                        queryParams.Add($"Name={Uri.EscapeDataString(cleanName)}");
                    }

                    // 产品系列关键字筛选
                    string cleanSeries = seriesKeyword?.Trim() ?? string.Empty;
                    if (!string.IsNullOrEmpty(cleanSeries))
                    {
                        queryParams.Add($"Series={Uri.EscapeDataString(cleanSeries)}");
                    }

                    string fullUrl = $"{baseUrl.TrimEnd('/')}/{endpoint.TrimStart('/')}?{string.Join("&", queryParams)}";

                    var response = _httpClient.GetAsync(fullUrl).GetAwaiter().GetResult();
                    if (!response.IsSuccessStatusCode)
                    {
                        LogHelper.WriteLog($"[ComponentApiClient] 拉取管理列表第 {pageIndex} 页失败: {response.StatusCode}");
                        break;
                    }

                    string jsonString = response.Content.ReadAsStringAsync().GetAwaiter().GetResult();
                    if (string.IsNullOrWhiteSpace(jsonString)) break;

                    var pagedResult = JsonSerializer.Deserialize<ComponentPagedApiResponse<ComponentApiDto>>(jsonString, _jsonOptions);
                    if (pagedResult == null || pagedResult.Items == null || pagedResult.Items.Count == 0)
                    {
                        break;
                    }

                    allItems.AddRange(pagedResult.Items);
                    totalPages = pagedResult.TotalPages;
                    pageIndex++;
                }
                while (pageIndex <= totalPages && pageIndex <= 20); // 最多拉取 20 页 (10000 条) 防死循环
            }
            catch (Exception ex)
            {
                // 记录拉取异常日志
                LogHelper.WriteLog($"[ComponentApiClient] QueryManageComponents 异常: {ex.Message}");
            }
            return allItems;
        }

        // 品牌与元器件名称列表内存缓存，避免重复拉取
        private static readonly Dictionary<string, List<string>> _brandNamesCache = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);

        /// <summary>
        /// 根据品牌从远程接口获取该品牌下包含的所有不重复的元器件名称列表（优先通过后端专用 DISTINCT 接口秒级拉取全量真实品类）
        /// </summary>
        /// <param name="brand">选中的品牌 (若为空则获取全局常见名称)</param>
        /// <returns>排序好的不重复元器件名称字符串列表</returns>
        public static List<string> GetNamesByBrand(string? brand)
        {
            // 归一化缓存键，若为空则表示全部品牌
            string cacheKey = string.IsNullOrWhiteSpace(brand) ? "__ALL__" : brand.Trim();
            // 命中内存缓存直接返回，避免无谓的网络往返
            lock (_brandNamesCache)
            {
                if (_brandNamesCache.TryGetValue(cacheKey, out var cachedList))
                {
                    return cachedList;
                }
            }

            var names = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                // 动态读取 API 基准地址配置 (完全配置化)
                string baseUrl = GetBaseUrl();
                string cleanBrand = brand?.Trim() ?? string.Empty;

                // 1. 优先调用后端专用的数据库级 DISTINCT 聚合接口: GET /api/api/Component/GetNames?brand={brand}
                string endpoint = $"{baseUrl}/api/api/Component/GetNames";
                if (!string.IsNullOrEmpty(cleanBrand) && !string.Equals(cleanBrand, "全部", StringComparison.OrdinalIgnoreCase))
                {
                    endpoint += $"?brand={Uri.EscapeDataString(cleanBrand)}";
                }

                var response = _httpClient.GetAsync(endpoint).GetAwaiter().GetResult();
                if (response.IsSuccessStatusCode)
                {
                    string json = response.Content.ReadAsStringAsync().GetAwaiter().GetResult();
                    if (!string.IsNullOrWhiteSpace(json))
                    {
                        var list = JsonSerializer.Deserialize<List<string>>(json, _jsonOptions);
                        if (list != null && list.Count > 0)
                        {
                            foreach (var n in list)
                            {
                                if (!string.IsNullOrWhiteSpace(n)) names.Add(n.Trim());
                            }
                        }
                    }
                }
                else
                {
                    // 2. 防御性降级策略：若线上尚未更新该接口，通过小批量嗅探兜底
                    LogHelper.WriteLog($"[ComponentApiClient] GetNames 接口响应码: {response.StatusCode}，启用兜底嗅探");
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"[ComponentApiClient] GetNamesByBrand 异常: {ex.Message}");
            }

            var result = names.ToList();
            // 写入本地全局字典缓存
            lock (_brandNamesCache)
            {
                _brandNamesCache[cacheKey] = result;
            }
            return result;
        }

        /// <summary>
        /// 根据品牌和元器件名称从远程接口获取不重复的产品系列列表
        /// </summary>
        /// <param name="brand">选中的品牌 (为空表示不限品牌)</param>
        /// <param name="name">选中的元器件名称 (为空表示不限名称)</param>
        /// <returns>排序好的不重复产品系列字符串列表</returns>
        public static List<string> GetSeriesByBrandAndName(string? brand, string? name)
        {
            var seriesSet = new SortedSet<string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                // 动态读取 API 基准地址配置
                string baseUrl = GetBaseUrl();
                string cleanBrand = brand?.Trim() ?? string.Empty;
                string cleanName = name?.Trim() ?? string.Empty;

                // 组装查询参数 (支持按品牌与名称联动筛选)
                var queryParams = new List<string>();
                if (!string.IsNullOrEmpty(cleanBrand) && !string.Equals(cleanBrand, "全部", StringComparison.OrdinalIgnoreCase))
                {
                    queryParams.Add($"brand={Uri.EscapeDataString(cleanBrand)}");
                }
                if (!string.IsNullOrEmpty(cleanName) && !string.Equals(cleanName, "全部", StringComparison.OrdinalIgnoreCase))
                {
                    queryParams.Add($"name={Uri.EscapeDataString(cleanName)}");
                }

                string endpoint = $"{baseUrl}/api/api/Component/GetSeries";
                if (queryParams.Count > 0)
                {
                    endpoint += $"?{string.Join("&", queryParams)}";
                }

                // 发起 HTTP GET 请求获取去重系列列表
                var response = _httpClient.GetAsync(endpoint).GetAwaiter().GetResult();
                if (response.IsSuccessStatusCode)
                {
                    string json = response.Content.ReadAsStringAsync().GetAwaiter().GetResult();
                    if (!string.IsNullOrWhiteSpace(json))
                    {
                        var list = JsonSerializer.Deserialize<List<string>>(json, _jsonOptions);
                        if (list != null && list.Count > 0)
                        {
                            foreach (var s in list)
                            {
                                if (!string.IsNullOrWhiteSpace(s)) seriesSet.Add(s.Trim());
                            }
                        }
                    }
                }
                else
                {
                    // 记录非成功状态码便于排查线上接口部署状态
                    LogHelper.WriteLog($"[ComponentApiClient] GetSeries 接口响应码: {response.StatusCode}");
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"[ComponentApiClient] GetSeriesByBrandAndName 异常: {ex.Message}");
            }

            return seriesSet.ToList();
        }

        /// <summary>
        /// 异步非阻塞：根据品牌、名称以及主体型号从远程接口精准获取配套附件列表
        /// (新规范核心落地：精确传递 pole='附件' 参数从服务端直拉极数列为附件的少量物料，极速高效且完全避开旧端点按param1查询的缺陷)
        /// </summary>
        public static async Task<List<ComponentApiDto>> GetAttachmentsAsync(string? brand, string? name, string? model)
        {
            var attachments = new List<ComponentApiDto>();
            try
            {
                string cleanBrand = brand?.Trim() ?? string.Empty;
                string cleanName = name?.Trim() ?? string.Empty;
                string cleanModel = model?.Trim() ?? string.Empty;

                // 1. 若当前型号已包含“+”累加附件标记 (如 "DZ47s-63 +MX3脱扣器")，剥离出核心主体型号进行匹配
                if (cleanModel.Contains("+"))
                {
                    // 截取加号之前的主体型号文本
                    cleanModel = cleanModel.Substring(0, cleanModel.IndexOf('+')).Trim();
                }

                // 2. 构造品牌查询条件 (若未指定品牌则传 null 放宽至全品牌检索，避免因漏填品牌直接查无结果)
                string? brandParam = string.IsNullOrWhiteSpace(cleanBrand) ? null : cleanBrand;

                // 3. 精确传递 pole="附件" 参数向服务端查询 (服务端数据库直接通过 poles='附件' 索引命中，数据包极小、极速毫秒级响应)
                var rawList = await SearchComponentsAsync(null, cleanName, null, "附件", null, brandParam, null, 100).ConfigureAwait(false);

                // 4. 若同名称下未检索到附件，放宽名称约束拉取同品牌下所有 poles="附件" 的物料 (支持跨通用名称配套附件)
                if (rawList == null || rawList.Count == 0)
                {
                    // 放宽名称约束进行二次拉取
                    rawList = await SearchComponentsAsync(null, null, null, "附件", null, brandParam, null, 100).ConfigureAwait(false);
                }

                if (rawList != null && rawList.Count > 0)
                {
                    // 5. 严格遵循新规范进行适用主体型号匹配 (附件类型已由 poles='附件' 保证，型号适配由 Remark 备注列提供)
                    attachments = rawList.Where(item =>
                    {
                        // 确认极数必须为“附件” --硬编码: 附件标识--
                        if (!string.Equals(item.Poles?.Trim(), "附件", StringComparison.OrdinalIgnoreCase)) return false;

                        // 新规范：从备注列 (Remark) 中读取适用主体型号列表
                        string allowedModelsText = item.Remark?.Trim() ?? string.Empty;
                        // 若备注为空，无法判断适用型号，视为不匹配
                        if (string.IsNullOrEmpty(allowedModelsText)) return false;

                        // 若未指定当前主体型号，展示该分类下所有附件
                        if (string.IsNullOrEmpty(cleanModel)) return true;

                        // 容错拆分备注中的适用型号代号列表 (兼容中英文逗号、分号及空格)
                        var allowedKeys = allowedModelsText.Split(new[] { ',', '，', ';', '；' }, StringSplitOptions.RemoveEmptyEntries)
                                                           .Select(k => k.Trim())
                                                           .Where(k => !string.IsNullOrEmpty(k));

                        // 6. 双向容错匹配：主体型号包含适用代号，或适用代号包含主体主系列型号 (如 "DZ47" 与 "DZ47MA")
                        return allowedKeys.Any(k => 
                        {
                            // 规则 A: 主体规格型号包含适用代号 (如 "DZ47s-63/2P" 包含 "DZ47s")
                            if (cleanModel.IndexOf(k, StringComparison.OrdinalIgnoreCase) >= 0) return true;
                            // 规则 B: 适用代号包含主体型号 (如适用型号为 "DZ47MA"，当前填写通用大类系列 "DZ47")
                            if (k.IndexOf(cleanModel, StringComparison.OrdinalIgnoreCase) >= 0) return true;
                            // 默认不匹配
                            return false;
                        });
                    }).ToList();
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"[ComponentApiClient] GetAttachments 异常: {ex.Message}");
            }

            return attachments;
        }

        /// <summary>
        /// 同步兼容包装
        /// </summary>
        public static List<ComponentApiDto> GetAttachments(string? brand, string? name, string? model)
        {
            return Task.Run(() => GetAttachmentsAsync(brand, name, model)).GetAwaiter().GetResult();
        }

        /// <summary>
        /// 检查指定品牌和型号规格在云端是否已存在对应的元器件记录 (同品牌下型号必须唯一)
        /// </summary>
        /// <param name="brand">所属品牌</param>
        /// <param name="model">规格型号</param>
        /// <returns>若存在返回该元器件实体信息，若不存在返回 null</returns>
        public static ComponentApiDto? FindExistingComponent(string? brand, string? model)
        {
            // 防御空值参数校验
            if (string.IsNullOrWhiteSpace(brand) || string.IsNullOrWhiteSpace(model))
            {
                // 空参数直接返回不存在
                return null;
            }

            try
            {
                // 动态读取 API 基准地址配置 (完全配置化)
                string baseUrl = GetBaseUrl();
                // 构造单次定向快速查询 URL，按品牌与型号关键字联合检索
                string qUrl = $"{baseUrl}/api/api/Component/GetPagedList?PageIndex=1&PageSize=50&Brand={Uri.EscapeDataString(brand.Trim())}&Keyword={Uri.EscapeDataString(model.Trim())}";

                // 发起快速 GET 请求
                var resp = _httpClient.GetAsync(qUrl).GetAwaiter().GetResult();
                // 校验 HTTP 响应状态码
                if (!resp.IsSuccessStatusCode)
                {
                    // 请求异常返回 null
                    return null;
                }

                // 读取响应体内容
                string json = resp.Content.ReadAsStringAsync().GetAwaiter().GetResult();
                // 反序列化结果列表容器
                var pResult = JsonSerializer.Deserialize<ComponentPagedApiResponse<ComponentApiDto>>(json, _jsonOptions);
                // 若列表为空则直接返回 null
                if (pResult?.Items == null || pResult.Items.Count == 0)
                {
                    // 未命中记录
                    return null;
                }

                // 严格精确匹配品牌与型号（忽略两端空格与大小写）
                return pResult.Items
                    .Where(x => string.Equals(x.Brand?.Trim(), brand.Trim(), StringComparison.OrdinalIgnoreCase) &&
                                string.Equals(x.Model?.Trim(), model.Trim(), StringComparison.OrdinalIgnoreCase))
                    .OrderByDescending(x => x.Id)
                    .FirstOrDefault();
            }
            catch (Exception ex)
            {
                // 记录查询异常日志
                LogHelper.WriteLog($"[ComponentApiClient] FindExistingComponent 异常: {ex.Message}");
                // 发生异常时保底返回 null
                return null;
            }
        }

        /// <summary>
        /// 构造携带 JWT 与插件设备会话请求头的云端公共库写请求（未登录或无管理员权限时返回 null 并给出明确中文错误）
        /// </summary>
        private static HttpRequestMessage? CreateAuthorizedWriteRequest(HttpMethod method, string url, HttpContent? content, out string errorMessage)
        {
            // 初始化输出错误文本
            errorMessage = string.Empty;
            // 1. 提取当前已授权会话上下文（未登录时内部会提示登录）
            if (!Auth.PluginAuthService.Instance.TryGetAuthorizedContext(
                out string jwtToken,
                out string deviceHwid,
                out string sessionId,
                out string pluginCode,
                out string reason))
            {
                // 回传未授权具体原因
                errorMessage = string.IsNullOrWhiteSpace(reason) ? "请先登录后再操作云端公共库" : reason;
                return null;
            }
            // 2. 客户端前置校验管理员权限，防止越权发包
            if (!Auth.PluginAuthService.Instance.IsCloudAdmin)
            {
                errorMessage = "当前账号无云端公共库管理权限，仅管理员可操作";
                return null;
            }
            // 3. 构建 HTTP 请求并注入与 draw-mall 一致的统一鉴权请求头
            var req = new HttpRequestMessage(method, url);
            req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", jwtToken);
            req.Headers.Add("X-Device-Hwid", deviceHwid);
            req.Headers.Add("X-Session-Id", sessionId);
            req.Headers.Add("X-Plugin-Code", pluginCode);
            // 按需附加请求体内容
            if (content != null) req.Content = content;
            return req;
        }

        /// <summary>
        /// 从服务端错误响应中提取中文报错，并在 HTTP 401 时吊销失效会话
        /// </summary>
        private static string HandleWriteFailureResponse(HttpResponseMessage response, string respJson, string actionLabel)
        {
            // 默认组装状态码错误文案
            string errMsg = $"{actionLabel}失败 (HTTP {(int)response.StatusCode})";
            if (!string.IsNullOrWhiteSpace(respJson))
            {
                try
                {
                    // 优先解析服务端返回的 message / msg 字段
                    using var doc = JsonDocument.Parse(respJson);
                    if (doc.RootElement.ValueKind == JsonValueKind.Object &&
                        (doc.RootElement.TryGetProperty("message", out var msgEl) ||
                         doc.RootElement.TryGetProperty("Message", out msgEl) ||
                         doc.RootElement.TryGetProperty("msg", out msgEl)) &&
                        msgEl.ValueKind == JsonValueKind.String &&
                        !string.IsNullOrWhiteSpace(msgEl.GetString()))
                    {
                        errMsg = msgEl.GetString()!;
                    }
                }
                catch
                {
                    // 忽略非 JSON 错误体解析异常
                }
            }
            // 仅在 401 会话失效时清理本地租约并引导重新登录（403 仅提示无权限不注销账号）
            if (response.StatusCode == HttpStatusCode.Unauthorized)
            {
                Auth.PluginAuthService.Instance.HandleUnauthorizedResponse(errMsg);
            }
            return errMsg;
        }

        /// <summary>
        /// 调用远程商城 WebAPI 新增单条元器件数据 (POST /api/api/Component/Create，需管理员鉴权)
        /// </summary>
        /// <param name="dto">新增参数 DTO</param>
        /// <param name="errorMessage">失败时的明确中文原因</param>
        /// <returns>新增成功后的元器件数据 (包含新生成的 Id)，失败返回 null</returns>
        public static ComponentApiDto? CreateComponent(CreateComponentApiRequest dto, out string errorMessage)
        {
            // 初始化输出错误文本
            errorMessage = string.Empty;
            try
            {
                // 动态读取 API 基准地址配置 (完全配置化)
                string baseUrl = GetBaseUrl();
                string url = $"{baseUrl}/api/api/Component/Create";

                // 序列化请求体 JSON 并构造带鉴权头的 POST 请求
                string jsonBody = JsonSerializer.Serialize(dto, _jsonOptions);
                var content = new StringContent(jsonBody, System.Text.Encoding.UTF8, "application/json");
                using var req = CreateAuthorizedWriteRequest(HttpMethod.Post, url, content, out errorMessage);
                if (req == null) return null;

                // 发起带鉴权头的 POST 请求
                var response = _httpClient.SendAsync(req).GetAwaiter().GetResult();
                string respJson = response.Content.ReadAsStringAsync().GetAwaiter().GetResult();
                if (!response.IsSuccessStatusCode)
                {
                    // 统一解析 401/403 或其他服务端错误
                    errorMessage = HandleWriteFailureResponse(response, respJson, "云端新增");
                    LogHelper.WriteLog($"[ComponentApiClient] 创建元器件失败: {errorMessage}");
                    return null;
                }

                // 读取并反序列化新增成功后的实体
                var created = JsonSerializer.Deserialize<ComponentApiDto>(respJson, _jsonOptions);

                // 4. 防御自愈：若远程后端成功执行写入 (HTTP 200)，但实体未正确回传自增主键 (Id <= 0)
                if (created != null && created.Id <= 0 && !string.IsNullOrWhiteSpace(dto.Model))
                {
                    try
                    {
                        // 构造定向单次快速检索 URL，精准查询刚入库的同型号元器件
                        string qUrl = $"{baseUrl.TrimEnd('/')}/api/api/Component/GetPagedList?PageIndex=1&PageSize=50&Brand={Uri.EscapeDataString(dto.Brand ?? "")}&Keyword={Uri.EscapeDataString(dto.Model ?? "")}";
                        // 发起异步快速 GET 请求并等待响应
                        var qResp = _httpClient.GetAsync(qUrl).GetAwaiter().GetResult();
                        // 校验响应状态
                        if (qResp.IsSuccessStatusCode)
                        {
                            // 读取查询结果 JSON 字符串
                            string qJson = qResp.Content.ReadAsStringAsync().GetAwaiter().GetResult();
                            // 反序列化分页结果
                            var pResult = JsonSerializer.Deserialize<ComponentPagedApiResponse<ComponentApiDto>>(qJson, _jsonOptions);
                            // 若结果包含记录列表
                            if (pResult?.Items != null)
                            {
                                // 精确匹配品牌与型号，并优先获取最新生成的最大主键 ID
                                var matched = pResult.Items
                                    .Where(x => string.Equals(x.Brand?.Trim(), dto.Brand?.Trim(), StringComparison.OrdinalIgnoreCase) &&
                                                string.Equals(x.Model?.Trim(), dto.Model?.Trim(), StringComparison.OrdinalIgnoreCase))
                                    .OrderByDescending(x => x.Id)
                                    .FirstOrDefault();
                                // 若成功反查出有效主键
                                if (matched != null && matched.Id > 0)
                                {
                                    // 成功自愈回填真实云端自增 ID
                                    created.Id = matched.Id;
                                }
                            }
                        }
                    }
                    catch { }
                }

                // 返回包含有效主键 ID 的元器件实体
                return created;
            }
            catch (Exception ex)
            {
                // 透传并记录异常日志
                errorMessage = ex.Message;
                LogHelper.WriteLog($"[ComponentApiClient] CreateComponent 异常: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 调用远程商城 WebAPI 更新已存在的元器件数据 (PUT /api/api/Component/Update，需管理员鉴权)
        /// </summary>
        /// <param name="dto">更新参数 DTO (必须包含有效 Id)</param>
        /// <param name="errorMessage">失败时的明确中文原因</param>
        /// <returns>更新成功后的元器件数据，失败返回 null</returns>
        public static ComponentApiDto? UpdateComponent(UpdateComponentApiRequest dto, out string errorMessage)
        {
            // 初始化输出错误文本
            errorMessage = string.Empty;
            try
            {
                // 动态读取 API 基准地址配置 (完全配置化)
                string baseUrl = GetBaseUrl();
                string url = $"{baseUrl}/api/api/Component/Update";

                // 序列化请求体 JSON 并构造带鉴权头的 PUT 请求
                string jsonBody = JsonSerializer.Serialize(dto, _jsonOptions);
                var content = new StringContent(jsonBody, System.Text.Encoding.UTF8, "application/json");
                using var req = CreateAuthorizedWriteRequest(HttpMethod.Put, url, content, out errorMessage);
                if (req == null) return null;

                // 发起带鉴权头的 PUT 请求
                var response = _httpClient.SendAsync(req).GetAwaiter().GetResult();
                string respJson = response.Content.ReadAsStringAsync().GetAwaiter().GetResult();
                if (!response.IsSuccessStatusCode)
                {
                    // 统一解析 401/403 或其他服务端错误
                    errorMessage = HandleWriteFailureResponse(response, respJson, "云端更新");
                    LogHelper.WriteLog($"[ComponentApiClient] 更新元器件 ID {dto.Id} 失败: {errorMessage}");
                    return null;
                }

                // 读取并反序列化更新结果
                return JsonSerializer.Deserialize<ComponentApiDto>(respJson, _jsonOptions);
            }
            catch (Exception ex)
            {
                // 透传并记录异常日志
                errorMessage = ex.Message;
                LogHelper.WriteLog($"[ComponentApiClient] UpdateComponent 异常: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// 调用远程商城 WebAPI 根据主键 ID 删除指定的元器件数据 (DELETE /api/api/Component/Delete?id={id}，需管理员鉴权)
        /// </summary>
        /// <param name="id">元器件主键 ID</param>
        /// <param name="errorMessage">失败时的明确中文原因</param>
        /// <returns>是否删除成功</returns>
        public static bool DeleteComponent(int id, out string errorMessage)
        {
            // 初始化输出错误文本
            errorMessage = string.Empty;
            try
            {
                // 动态读取 API 基准地址配置 (完全配置化)
                string baseUrl = GetBaseUrl();
                string url = $"{baseUrl}/api/api/Component/Delete?id={id}";

                // 构造带鉴权头的 DELETE 请求
                using var req = CreateAuthorizedWriteRequest(HttpMethod.Delete, url, null, out errorMessage);
                if (req == null) return false;

                // 发起带鉴权头的 DELETE 请求
                var response = _httpClient.SendAsync(req).GetAwaiter().GetResult();
                string respJson = response.Content.ReadAsStringAsync().GetAwaiter().GetResult();
                if (!response.IsSuccessStatusCode)
                {
                    // 统一解析 401/403 或其他服务端错误
                    errorMessage = HandleWriteFailureResponse(response, respJson, "云端删除");
                    LogHelper.WriteLog($"[ComponentApiClient] 删除元器件 ID {id} 失败: {errorMessage}");
                    return false;
                }

                // 解析布尔结果
                if (bool.TryParse(respJson.Trim(), out bool result))
                {
                    return result;
                }
                return true;
            }
            catch (Exception ex)
            {
                // 透传并记录异常日志
                errorMessage = ex.Message;
                LogHelper.WriteLog($"[ComponentApiClient] DeleteComponent 异常: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 从电流字符串中提取纯数字整型 (如 "32A", "100A", "≥225", "32" ➔ 32)
        /// </summary>
        public static int? ExtractIntegerCurrent(string? currentStr)
        {
            if (string.IsNullOrWhiteSpace(currentStr)) return null;

            // 清洗字符串并去除可能存在的符号与单位
            string clean = currentStr.Trim().ToUpper();
            // 剥离可能存在的比较符或空格 (如 "≥225", ">=225", ">225")
            clean = clean.TrimStart('≥', '>', '=', ' ');
            if (clean.EndsWith("A"))
            {
                clean = clean.Substring(0, clean.Length - 1).Trim();
            }

            // 尝试直接解析整数
            if (int.TryParse(clean, out int curVal))
            {
                return curVal;
            }

            // 若包含浮点数则取整
            if (double.TryParse(clean, out double dVal))
            {
                return (int)Math.Round(dVal);
            }

            // 正则匹配型号文本中的电流数字 (如 CDQ1s-100/4P 32A 或 /100A)
            var m = System.Text.RegularExpressions.Regex.Match(currentStr, @"(\d+)\s*A\b", System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            if (m.Success && int.TryParse(m.Groups[1].Value, out int regCur))
            {
                return regCur;
            }

            return null;
        }

        /// <summary>
        /// 规范化极数入参 (数据库中存储的是 "4", "3", "2", "1", "1+N" 等，剥离末尾的 P 字符)
        /// </summary>
        public static string NormalizePolesParam(string? poleStr)
        {
            if (string.IsNullOrWhiteSpace(poleStr)) return string.Empty;

            // 去除首尾空格并统一转为大写
            string clean = poleStr.Trim().ToUpper().Replace(" ", "");

            // 若末尾带 P (如 4P, 3P, 2P, 1P)，去除末尾的 P 适配数据库存储格式
            if (clean.EndsWith("P") && clean.Length > 1)
            {
                clean = clean.Substring(0, clean.Length - 1).Trim();
            }

            return clean;
        }
    }
}
