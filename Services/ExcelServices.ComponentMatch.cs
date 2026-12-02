using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text.Json;
using ExcelAddInDemo.Forms;
using ExcelAddInDemo.Models;
using ExcelAddInDemo.Services;

namespace ExcelAddInDemo
{
    /// <summary>
    /// ExcelServices 公共服务类分部类: 基于名称、电流、极数、脱扣、品牌及必含约束反查物料库并批量回填与智能下拉联想
    /// </summary>
    public static partial class ExcelServices
    {
        // 本地保存物料匹配过滤配置的文件路径
        private static readonly string FilterConfigFilePath = Path.Combine(Tool.GetAppDataDirectory(), "component_match_filter_config.json");

        // 内存配置缓存
        private static ComponentMatchFilterConfig? _cachedFilterConfig;

        // 智能联想下拉悬浮窗全局静态单例
        private static ComponentMatchOverlayForm? _matchOverlayForm;

        // 物料匹配设置窗口静态单例引用 (可空)
        private static ComponentMatchForm? _matchSettingForm;

        /// <summary>
        /// 启动并弹出基于 WebView2 + Vue 3 的“元器件物料匹配与品牌规则设置”窗口
        /// </summary>
        public static void ShowComponentMatchDialog()
        {
            try
            {
                // 以非模态方式展示物料匹配设置窗口，保持 Excel 处于可交互编辑状态
                ShowModelessForm(ref _matchSettingForm, () => new ComponentMatchForm());

                // 强制将设置窗口设为最前端并激活，确保不被置顶下拉悬浮窗遮蔽
                if (_matchSettingForm != null && !_matchSettingForm.IsDisposed)
                {
                    // 开启置顶
                    _matchSettingForm.TopMost = true;
                    // 置于前台
                    _matchSettingForm.BringToFront();
                    // 激活焦点
                    _matchSettingForm.Activate();
                }
            }
            catch (Exception ex)
            {
                // 记录打开弹窗异常日志
                LogHelper.WriteLog($"ShowComponentMatchDialog 异常: {ex.Message}");
            }
        }

        // 多工作表元器件行区间高速内存缓存 (零 COM 耗时，毫秒级瞬发)
        // Key: 工作表名称，Value: (缓存产生时间戳, 该表所有箱柜的 (起始行, 终止行) 区间列表)
        private static readonly Dictionary<string, (DateTime CacheTime, List<(int StartRow, int EndRow)> Ranges)> _categoryRangesSheetCache =
            new Dictionary<string, (DateTime, List<(int, int)>)>(StringComparer.OrdinalIgnoreCase);

        // 缓存有效期设为 5 分钟 (配合写操作与整行事件主动失效，彻底消除频繁穿透扫 COM)
        private static readonly TimeSpan CategoryRangesCacheExpiry = TimeSpan.FromMinutes(5);

        /// <summary>
        /// 清空分类表元器件行区间缓存 (当工作表插入行、删除分类或新建箱柜时主动调用)
        /// </summary>
        /// <param name="sheetName">指定失效的工作表名称 (传空则清空全簿所有工作表缓存)</param>
        public static void InvalidateCategoryRowCache(string? sheetName = null)
        {
            if (string.IsNullOrEmpty(sheetName))
            {
                // 清空全簿所有工作表缓存
                _categoryRangesSheetCache.Clear();
                // 同步清空项目分类工作表白名单缓存
                Tool.InvalidateProjectCategorySheetCache();
            }
            else
            {
                // 收集并移除匹配的工作表缓存 (兼容纯表名与带工作簿前缀的复合键)
                var keysToRemove = new List<string>();
                foreach (var k in _categoryRangesSheetCache.Keys)
                {
                    if (string.Equals(k, sheetName, StringComparison.OrdinalIgnoreCase) ||
                        k.EndsWith($"::{sheetName}", StringComparison.OrdinalIgnoreCase))
                    {
                        keysToRemove.Add(k);
                    }
                }
                // 执行内存键值移除
                foreach (var k in keysToRemove)
                {
                    _categoryRangesSheetCache.Remove(k);
                }
            }
        }

        /// <summary>
        /// 在后台或空闲时预热物料智能联想悬浮窗单例，使 WebView2 内核与前端页面提前就绪 (消除用户首次点击冷启动延迟)
        /// </summary>
        public static void PreloadComponentMatchOverlay()
        {
            try
            {
                // 仅在单例未创建或已释放时执行预热
                if (_matchOverlayForm == null || _matchOverlayForm.IsDisposed)
                {
                    // 实例化窗口单例
                    _matchOverlayForm = new Forms.ComponentMatchOverlayForm();
                    // 启动后台静默热备
                    _matchOverlayForm.WarmUp();
                }
            }
            catch (Exception ex)
            {
                // 记录预热异常日志
                LogHelper.WriteLog($"PreloadComponentMatchOverlay 预热异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 判定指定工作表的某一行是否处于分类明细表的有效元器件行区间 (严格遵循规则 6 架构)
        /// 规则 6: Cab_Det_k.Row + 2 为元器件起始行，Cab_Subsum_k.Row - 1 为元器件终止行
        /// 内置 5 分钟多工作表内存高速缓存，仅针对项目白名单分类表生效
        /// </summary>
        /// <param name="sheet">目标工作表 COM 句柄</param>
        /// <param name="row">待检测的目标行物理行号</param>
        /// <returns>若处于有效箱柜元器件行区间返回 true，否则返回 false</returns>
        public static bool IsCategoryComponentRow(dynamic sheet, int row)
        {
            // 校验工作表与行号有效性
            if (sheet == null || row <= 0) return false;

            try
            {
                // 获取当前工作表名称
                string sheetName = Convert.ToString(sheet.Name)?.Trim() ?? string.Empty;
                if (string.IsNullOrEmpty(sheetName)) return false;

                // 快速过滤系统隐藏表、字典表或选择表
                if (sheetName.StartsWith("_") || string.Equals(sheetName, "选择表", StringComparison.OrdinalIgnoreCase))
                {
                    return false;
                }

                // 核心安全守门：仅对【项目信息】白名单内的分类表生效，非白名单及系统保留表直接拦截
                if (!Tool.IsProjectCategorySheet((object)sheet))
                {
                    return false;
                }

                var now = DateTime.UtcNow;

                // 提取所属工作簿标识 (支持多工作簿缓存隔离与后续复用箱柜缓存)
                dynamic? pWb = null;
                string wbKey = string.Empty;
                try
                {
                    // 向上获取父工作簿对象
                    pWb = sheet.Parent;
                    if (pWb != null)
                    {
                        // 优先提取工作簿完整路径，未保存时取名称
                        wbKey = Convert.ToString(pWb.FullName) ?? Convert.ToString(pWb.Name) ?? string.Empty;
                    }
                }
                catch { }

                // 组装带工作簿隔离维度的复合缓存键
                string cacheKey = string.IsNullOrEmpty(wbKey) ? sheetName : $"{wbKey}::{sheetName}";

                // 1. 【高速多表内存缓存命中 (0ms)】：按工作簿隔离键查缓存，未命中区间直接返回 false
                if (_categoryRangesSheetCache.TryGetValue(cacheKey, out var cachedEntry) &&
                    (now - cachedEntry.CacheTime) < CategoryRangesCacheExpiry)
                {
                    // 纯内存比较，0 次 COM 调用
                    foreach (var range in cachedEntry.Ranges)
                    {
                        // 若命中任一箱柜元器件有效行区间
                        if (row >= range.StartRow && row <= range.EndRow)
                        {
                            return true;
                        }
                    }
                    // 有效期内未命中任何元器件区间，直接短路返回 false
                    return false;
                }

                // 2. 缓存未命中：直接复用 Tool.GetSheetValidCabinets 缓存派生元器件行区间 (规则 6: Det + 2 到 Subsum - 1)
                var newRanges = new List<(int StartRow, int EndRow)>();
                var validCabinets = Tool.GetSheetValidCabinets((object)sheet, (object?)pWb, allowAutoRebuild: false);
                if (validCabinets != null && validCabinets.Count > 0)
                {
                    foreach (var kvp in validCabinets)
                    {
                        var anc = kvp.Value;
                        if (anc == null) continue;
                        // 优先读取纯内存缓存行号，仅在为 0 时才回退读取 COM Range.Row
                        int detR = anc.DetRow;
                        if (detR <= 0 && anc.Det != null) { try { detR = Convert.ToInt32(anc.Det.Row); } catch { } }
                        int subR = anc.SubsumRow;
                        if (subR <= 0 && anc.Subsum != null) { try { subR = Convert.ToInt32(anc.Subsum.Row); } catch { } }
                        // 规则 6: Det + 2 到 Subsum - 1 为有效元器件行区间
                        if (detR > 0 && subR > 0)
                        {
                            int cStart = detR + 2, cEnd = subR - 1;
                            if (cEnd >= cStart) newRanges.Add((cStart, cEnd));
                        }
                    }
                }

                // 仅按工作簿隔离键写入缓存 (即便是空列表也缓存，杜绝重复派生)
                _categoryRangesSheetCache[cacheKey] = (now, newRanges);

                // 纯内存比对当前行
                foreach (var range in newRanges)
                {
                    if (row >= range.StartRow && row <= range.EndRow)
                    {
                        return true;
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录判定异常日志
                LogHelper.WriteLog($"[ComponentMatch] IsCategoryComponentRow 判定异常: {ex.Message}");
            }

            // 落在汇总区、信息行、计费区或小计总计行时返回 false
            return false;
        }

        /// <summary>
        /// 从本地持久化文件中加载物料匹配过滤配置
        /// </summary>
        public static ComponentMatchFilterConfig LoadComponentMatchFilterConfig()
        {
            try
            {
                if (_cachedFilterConfig != null) return _cachedFilterConfig;

                // 判断本地配置文件是否存在
                if (File.Exists(FilterConfigFilePath))
                {
                    string json = File.ReadAllText(FilterConfigFilePath);
                    var cfg = JsonSerializer.Deserialize<ComponentMatchFilterConfig>(json);
                    if (cfg != null)
                    {
                        _cachedFilterConfig = cfg;
                        return cfg;
                    }
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"加载物料匹配配置异常: {ex.Message}");
            }
            // 默认返回初始配置
            _cachedFilterConfig = ComponentMatchFilterConfig.CreateDefault();
            return _cachedFilterConfig;
        }

        /// <summary>
        /// 将物料匹配过滤配置保存至本地磁盘
        /// </summary>
        public static void SaveComponentMatchFilterConfig(ComponentMatchFilterConfig config)
        {
            try
            {
                _cachedFilterConfig = config;

                // 确保父目录存在
                string dir = Path.GetDirectoryName(FilterConfigFilePath)!;
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);

                // 序列化并写入文件
                string json = JsonSerializer.Serialize(config, new JsonSerializerOptions { WriteIndented = true });
                File.WriteAllText(FilterConfigFilePath, json);
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"保存物料匹配配置异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 热重载物料匹配浮窗配置缓存
        /// </summary>
        /// <param name="config">最新的物料匹配配置对象</param>
        public static void ReloadComponentMatchOverlayConfig(ComponentMatchFilterConfig config)
        {
            // 更新服务层静态内存配置缓存
            _cachedFilterConfig = config;
            try
            {
                // 若浮窗已实例化且未释放，记录配置更新日志
                if (_matchOverlayForm != null && !_matchOverlayForm.IsDisposed)
                {
                    // 记录配置已成功热重载日志
                    LogHelper.WriteLog("物料匹配浮窗配置已成功热重载");
                }
            }
            catch (Exception ex)
            {
                // 记录热重载浮窗配置异常
                LogHelper.WriteLog($"ReloadComponentMatchOverlayConfig 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 统一执行带名称约束的物料检索 (方式 C: 原名称非空时按原名称查库再按约束过滤；原名称为空时按选中名称列表逐一查询并合并去重)
        /// </summary>
        public static List<ComponentApiDto> QueryWithNameConstraint(
            string? searchKeyword,
            string? rawName,
            string? current,
            string? pole,
            string? tripMode,
            IEnumerable<string>? brands,
            List<MustContainRule>? mustContainRules,
            IEnumerable<string>? selectedNames,
            string dataSource)
        {
            // 判断当前是否使用本地个人物料库
            bool isPersonal = string.Equals(dataSource, "personal", StringComparison.OrdinalIgnoreCase);

            // 清洗有效的名称约束列表 (OR 关系)
            var cleanNames = selectedNames?
                .Where(n => !string.IsNullOrWhiteSpace(n))
                .Select(n => n.Trim())
                .Where(n => !string.Equals(n, "全部", StringComparison.OrdinalIgnoreCase) &&
                            !string.Equals(n, "全部名称", StringComparison.OrdinalIgnoreCase) &&
                            !string.Equals(n, "All", StringComparison.OrdinalIgnoreCase))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList() ?? new List<string>();

            // 辅助局部函数：执行单次数据源检索
            List<ComponentApiDto> ExecuteSingleQuery(string? queryName)
            {
                // 分流本地个人库与云端 WebAPI 检索
                return isPersonal
                    ? PersonalComponentDbService.SearchComponents(searchKeyword, queryName, current, pole, tripMode, brands, mustContainRules)
                    : ComponentApiClient.SearchComponents(searchKeyword, queryName, current, pole, tripMode, brands, mustContainRules);
            }

            // 情况 1: 未配置名称约束，直接按原名称检索
            if (cleanNames.Count == 0)
            {
                return ExecuteSingleQuery(rawName);
            }

            // 情况 2: 原名称非空 (方式 A 过滤)，先按原名称查库再限定结果必须在选中名称集合内
            if (!string.IsNullOrWhiteSpace(rawName))
            {
                // 执行原始检索并构建不区分大小写的白名单集合
                var rawResults = ExecuteSingleQuery(rawName);
                var allowedSet = new HashSet<string>(cleanNames, StringComparer.OrdinalIgnoreCase);
                // 仅保留物料名称命中任一约束名称的记录
                return rawResults.Where(item => !string.IsNullOrWhiteSpace(item.Name) && allowedSet.Contains(item.Name.Trim())).ToList();
            }

            // 情况 3: 原名称为空 (方式 C 兜底)，按选中的名称列表逐个查询并合并去重 (OR 关系)
            var merged = new List<ComponentApiDto>();
            var seenKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var targetName in cleanNames)
            {
                // 逐个约束名称查库并去重汇总
                var partItems = ExecuteSingleQuery(targetName);
                foreach (var item in partItems)
                {
                    // 优先以主键 ID 去重，无 ID 时退化为品牌+名称+型号联合键
                    string dedupKey = item.Id > 0
                        ? $"ID:{item.Id}"
                        : $"{item.Brand?.Trim()}|{item.Name?.Trim()}|{item.Model?.Trim()}";
                    if (seenKeys.Add(dedupKey))
                    {
                        merged.Add(item);
                    }
                }
            }

            // 返回合并去重后的候选集合
            return merged;
        }

        /// <summary>
        /// 在活动单元格 (D 列) 位置智能激活并贴合弹出物料联想下拉框 (类似 SmartInput 交互)
        /// </summary>
        /// <param name="activeCell">当前选中的活动单元格 COM 句柄</param>
        /// <param name="isCategoryRowValidated">是否已经前置校验过属于有效元器件行 (默认 false，为 true 时跳过二次判定)</param>
        public static void ShowComponentMatchOverlay(dynamic activeCell, bool isCategoryRowValidated = false)
        {
            if (activeCell == null) return;

            // 核心门控: 若当前下拉悬浮窗已处于显示且被用户“固定置顶”，绝不重新搜索覆盖现有结果
            if (_matchOverlayForm != null && !_matchOverlayForm.IsDisposed && _matchOverlayForm.Visible && _matchOverlayForm.IsPinned)
            {
                // 仅更新目标活动单元格引用，确保后续直接点击候选条目时精准回填至最新行
                _matchOverlayForm.ShowAtCell(activeCell, null, new CellParamsContext(), null!);
                return;
            }

            try
            {
                // 1. 获取当前活动单元格的行号、列号与所属工作表
                int col = 0;
                try { col = Convert.ToInt32(activeCell.Column); } catch { }
                int row = 0;
                try { row = Convert.ToInt32(activeCell.Row); } catch { }
                if (row <= 0 || col <= 0) return;

                // 获取所属工作表对象
                dynamic sheet = activeCell.Worksheet;
                if (sheet == null) return;

                // 判断是否为“元件汇总表”
                string sheetName = Convert.ToString(sheet.Name)?.Trim() ?? string.Empty;
                bool isSummarySheet = string.Equals(sheetName, ComponentMatchDefaults.ComponentSummarySheetName, StringComparison.OrdinalIgnoreCase);

                // 2. 校验触发列与工作表类型匹配:
                //    - 元件汇总表: 必须在 D 列 (第 4 列: 规格型号)
                //    - 常规分类明细表: 必须在 C 列 (第 3 列: 规格型号)，且必须处于有效箱柜元器件行区间 (规则 6)
                if (isSummarySheet)
                {
                    // 汇总表非 D 列不弹出
                    if (col != 4)
                    {
                        HideComponentMatchOverlay();
                        return;
                    }
                }
                else
                {
                    // 分类明细表非 C 列不弹出
                    if (col != 3)
                    {
                        HideComponentMatchOverlay();
                        return;
                    }

                    // 严格门控：校验是否处于当前表箱柜元器件插槽行 (Cab_Det+2 至 Cab_Subsum-1)
                    // 若调用方已前置校验通过，直接跳过；否则校验
                    if (!isCategoryRowValidated && !IsCategoryComponentRow(sheet, row))
                    {
                        // 落在汇总区、信息行或计费区域时隐藏浮窗
                        HideComponentMatchOverlay();
                        return;
                    }
                }

                // 3. 加载当前生效的全局过滤管道配置
                var filterConfig = LoadComponentMatchFilterConfig();

                // 核心门控: 若用户明确关闭了搜索浮窗，且当前单元格内容不含“点击查询”，才静默隐藏
                // 若单元格内容包含“点击查询”，始终允许弹出浮窗供用户选择候选物料
                string activeCellVal = Convert.ToString(activeCell.Value2)?.Trim() ?? string.Empty;
                bool isMultipleCandidates = activeCellVal.Contains(ComponentMatchDefaults.MultipleCandidatesText);
                if (!filterConfig.EnableSearchOverlay && !isMultipleCandidates)
                {
                    HideComponentMatchOverlay();
                    return;
                }

                // 4. 提取当前行参数与上下文
                string rawName = string.Empty;
                string rawCur = string.Empty;
                string rawPole = string.Empty;
                string rawTrip = string.Empty;
                string rawModel = string.Empty;
                string rawPriceFormula = string.Empty;
                string rawParam1 = string.Empty;
                string rawParam2 = string.Empty;
                var brandsToUse = new List<string>();

                if (isSummarySheet)
                {
                    // 【元件汇总表】一次性向量读取 B~Y 列 (第 2 列至第 25 列，仅 1 次 COM 往返)
                    dynamic summaryRowRange = sheet.Range[$"B{row}:Y{row}"];
                    object[,] sData = ConvertTo2DArray(summaryRowRange.Value2, 1);

                    // B 列 (偏移 1) = 名称
                    rawName = sData[1, 1]?.ToString()?.Trim() ?? string.Empty;
                    // D 列 (偏移 3: 4-2+1=3) = 规格型号
                    rawModel = sData[1, 3]?.ToString()?.Trim() ?? string.Empty;
                    // C 列 (偏移 2: 3-2+1=2) = 原型号参考
                    string refModel = sData[1, 2]?.ToString()?.Trim() ?? string.Empty;
                    if (string.IsNullOrEmpty(rawModel) || string.Equals(rawModel, ComponentMatchDefaults.MultipleCandidatesText, StringComparison.OrdinalIgnoreCase))
                    {
                        rawModel = refModel;
                    }

                    // I 列 (偏移 8: 9-2+1=8) = 品牌/厂家
                    string brandVal = sData[1, 8]?.ToString()?.Trim() ?? string.Empty;
                    if (!string.IsNullOrEmpty(brandVal))
                    {
                        brandsToUse.Add(brandVal);
                    }
                    else
                    {
                        brandsToUse.AddRange(filterConfig.GetEffectiveBrands());
                    }

                    // T/U/V 列 (偏移 19, 20, 21: 20-2+1=19) = 电流、极数、脱扣
                    rawCur = sData[1, 19]?.ToString()?.Trim() ?? string.Empty;
                    rawPole = sData[1, 20]?.ToString()?.Trim() ?? string.Empty;
                    rawTrip = sData[1, 21]?.ToString()?.Trim() ?? string.Empty;

                    // X/Y 列 (偏移 23, 24: 24-2+1=23) = Param1, Param2
                    rawParam1 = sData[1, 23]?.ToString()?.Trim() ?? string.Empty;
                    rawParam2 = sData[1, 24]?.ToString()?.Trim() ?? string.Empty;

                    // L 列 (偏移 11: 12-2+1=11) = 本体表价
                    rawPriceFormula = sData[1, 11]?.ToString()?.Trim() ?? string.Empty;
                }
                else
                {
                    // 【分类明细表】一次性向量读取 B~AB 列 (第 2 列至第 28 列，仅 1 次 COM 往返，提速 90%！)
                    dynamic catRowRange = sheet.Range[$"B{row}:AB{row}"];
                    object[,] cData = ConvertTo2DArray(catRowRange.Value2, 1);

                    // B 列 (偏移 1) = 名称
                    rawName = cData[1, 1]?.ToString()?.Trim() ?? string.Empty;
                    // C 列 (偏移 2) = 规格型号
                    rawModel = cData[1, 2]?.ToString()?.Trim() ?? string.Empty;

                    // D 列 (偏移 3) = 品牌/厂家
                    string brandVal = cData[1, 3]?.ToString()?.Trim() ?? string.Empty;
                    if (!string.IsNullOrEmpty(brandVal))
                    {
                        brandsToUse.Add(brandVal);
                    }
                    else
                    {
                        brandsToUse.AddRange(filterConfig.GetEffectiveBrands());
                    }

                    // M 列 (偏移 12: 13-2+1=12) = 基准表价
                    rawPriceFormula = cData[1, 12]?.ToString()?.Trim() ?? string.Empty;

                    // W/X/Y 列 (偏移 22, 23, 24: 23-2+1=22) = 电流、极数、脱扣
                    rawCur = cData[1, 22]?.ToString()?.Trim() ?? string.Empty;
                    rawPole = cData[1, 23]?.ToString()?.Trim() ?? string.Empty;
                    rawTrip = cData[1, 24]?.ToString()?.Trim() ?? string.Empty;

                    // AA/AB 列 (偏移 26, 27: 27-2+1=26) = Param1, Param2
                    rawParam1 = cData[1, 26]?.ToString()?.Trim() ?? string.Empty;
                    rawParam2 = cData[1, 27]?.ToString()?.Trim() ?? string.Empty;
                }

                // 构造上下文参数 (带上 Param1、Param2 与工作表标识)
                var cellParams = new CellParamsContext
                {
                    Name = rawName,
                    Current = rawCur,
                    Pole = rawPole,
                    TripMode = rawTrip,
                    CurrentModel = rawModel,
                    CurrentPrice = rawPriceFormula,
                    Param1 = rawParam1,
                    Param2 = rawParam2,
                    IsCategorySheet = !isSummarySheet,
                    Brands = brandsToUse
                };

                // 5. 初始化或复用下拉悬浮窗实例
                if (_matchOverlayForm == null || _matchOverlayForm.IsDisposed)
                {
                    // 创建悬浮窗单例
                    _matchOverlayForm = new ComponentMatchOverlayForm();
                }

                // 6. 在当前单元格下方贴合弹出 (传 null 触发后台异步非阻塞拉取数据)
                _matchOverlayForm.ShowAtCell(activeCell, null, cellParams, filterConfig);
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"ShowComponentMatchOverlay 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 在活动单元格 (或当前行 D 列) 位置一键弹出配套附件选配浮窗 (供右键菜单【选配配套附件...】调用)
        /// </summary>
        /// <param name="targetCell">目标单元格 COM 句柄 (为空则自动采用 Application.ActiveCell)</param>
        public static void ShowComponentAttachmentOverlay(dynamic? targetCell = null)
        {
            try
            {
                // 获取 Excel 应用程序实例
                dynamic? app = ExcelDna.Integration.ExcelDnaUtil.Application;
                if (app == null) return;

                // 获取活动单元格
                dynamic activeCell = targetCell ?? app.ActiveCell;
                if (activeCell == null) return;

                // 获取当前行号与所属工作表
                int row = 0;
                try { row = Convert.ToInt32(activeCell.Row); } catch { }
                if (row <= 0) return;

                dynamic sheet = activeCell.Worksheet;
                if (sheet == null) return;

                // 判断是否为“元件汇总表”
                string sheetName = Convert.ToString(sheet.Name)?.Trim() ?? string.Empty;
                bool isSummarySheet = string.Equals(sheetName, ComponentMatchDefaults.ComponentSummarySheetName, StringComparison.OrdinalIgnoreCase);

                // 获取当前活动行型号所在单元格 (汇总表对齐 D 列，分类明细表对齐 C 列)
                string modelCol = isSummarySheet ? "D" : "C";
                dynamic targetModelCell = sheet.Range[$"{modelCol}{row}"];

                // 加载当前生效的全局过滤管道配置
                var filterConfig = LoadComponentMatchFilterConfig();

                string rawName = string.Empty;
                string rawCur = string.Empty;
                string rawPole = string.Empty;
                string rawTrip = string.Empty;
                string rawModel = string.Empty;
                string rawPriceFormula = string.Empty;
                string rawParam1 = string.Empty;
                string rawParam2 = string.Empty;
                var brandsToUse = new List<string>();

                if (isSummarySheet)
                {
                    // 汇总表提取
                    rawName = Convert.ToString(sheet.Range[$"B{row}"].Value2)?.Trim() ?? string.Empty;
                    rawModel = Convert.ToString(sheet.Range[$"D{row}"].Value2)?.Trim() ?? string.Empty;
                    string refModel = Convert.ToString(sheet.Range[$"C{row}"].Value2)?.Trim() ?? string.Empty;
                    if (string.IsNullOrEmpty(rawModel) || string.Equals(rawModel, ComponentMatchDefaults.MultipleCandidatesText, StringComparison.OrdinalIgnoreCase))
                    {
                        rawModel = refModel;
                    }

                    string brandVal = Convert.ToString(sheet.Range[$"I{row}"].Value2)?.Trim() ?? string.Empty;
                    if (!string.IsNullOrEmpty(brandVal))
                    {
                        brandsToUse.Add(brandVal);
                    }
                    else
                    {
                        brandsToUse.AddRange(filterConfig.GetEffectiveBrands());
                    }

                    rawCur = Convert.ToString(sheet.Range[$"T{row}"].Value2)?.Trim() ?? string.Empty;
                    rawPole = Convert.ToString(sheet.Range[$"U{row}"].Value2)?.Trim() ?? string.Empty;
                    rawTrip = Convert.ToString(sheet.Range[$"V{row}"].Value2)?.Trim() ?? string.Empty;
                    rawParam1 = Convert.ToString(sheet.Range[$"X{row}"].Value2)?.Trim() ?? string.Empty;
                    rawParam2 = Convert.ToString(sheet.Range[$"Y{row}"].Value2)?.Trim() ?? string.Empty;

                    rawPriceFormula = Convert.ToString(sheet.Range[$"L{row}"].Formula)?.Trim() ?? string.Empty;
                    if (string.IsNullOrEmpty(rawPriceFormula))
                    {
                        rawPriceFormula = Convert.ToString(sheet.Range[$"L{row}"].Value2)?.Trim() ?? string.Empty;
                    }
                }
                else
                {
                    // 分类明细表提取
                    rawName = Convert.ToString(sheet.Range[$"B{row}"].Value2)?.Trim() ?? string.Empty;
                    rawModel = Convert.ToString(sheet.Range[$"C{row}"].Value2)?.Trim() ?? string.Empty;

                    string brandVal = Convert.ToString(sheet.Range[$"D{row}"].Value2)?.Trim() ?? string.Empty;
                    if (!string.IsNullOrEmpty(brandVal))
                    {
                        brandsToUse.Add(brandVal);
                    }
                    else
                    {
                        brandsToUse.AddRange(filterConfig.GetEffectiveBrands());
                    }

                    rawCur = Convert.ToString(sheet.Range[$"W{row}"].Value2)?.Trim() ?? string.Empty;
                    rawPole = Convert.ToString(sheet.Range[$"X{row}"].Value2)?.Trim() ?? string.Empty;
                    rawTrip = Convert.ToString(sheet.Range[$"Y{row}"].Value2)?.Trim() ?? string.Empty;
                    rawParam1 = Convert.ToString(sheet.Range[$"AA{row}"].Value2)?.Trim() ?? string.Empty;
                    rawParam2 = Convert.ToString(sheet.Range[$"AB{row}"].Value2)?.Trim() ?? string.Empty;

                    rawPriceFormula = Convert.ToString(sheet.Range[$"M{row}"].Formula)?.Trim() ?? string.Empty;
                    if (string.IsNullOrEmpty(rawPriceFormula))
                    {
                        rawPriceFormula = Convert.ToString(sheet.Range[$"M{row}"].Value2)?.Trim() ?? string.Empty;
                    }
                }

                // 构造上下文参数
                var cellParams = new CellParamsContext
                {
                    Name = rawName,
                    Current = rawCur,
                    Pole = rawPole,
                    TripMode = rawTrip,
                    CurrentModel = rawModel,
                    CurrentPrice = rawPriceFormula,
                    Param1 = rawParam1,
                    Param2 = rawParam2,
                    IsCategorySheet = !isSummarySheet,
                    Brands = brandsToUse
                };

                // 若当前型号为空，友好提示用户先填写或选择型号
                if (string.IsNullOrWhiteSpace(rawModel))
                {
                    System.Windows.Forms.MessageBox.Show(
                        "当前行尚未填写或匹配元器件规格型号，请先输入或选择物料型号后再配置配套附件！",
                        "提示",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Information
                    );
                    // 顺畅弹起常规物料选择框引导用户先选型号
                    ShowComponentMatchOverlay(targetModelCell);
                    return;
                }

                // 初始化或复用下拉悬浮窗实例
                if (_matchOverlayForm == null || _matchOverlayForm.IsDisposed)
                {
                    _matchOverlayForm = new ComponentMatchOverlayForm();
                }

                // 直接进入配套附件选配模式展示 (贴合在目标型号所在单元格)
                _matchOverlayForm.ShowAttachmentsAtCell(targetModelCell, cellParams, filterConfig);
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"ShowComponentAttachmentOverlay 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 隐藏物料联想下拉悬浮框
        /// </summary>
        /// <param name="force">是否强制隐藏 (忽略置顶固定状态)</param>
        public static void HideComponentMatchOverlay(bool force = false)
        {
            try
            {
                // 校验悬浮窗对象存活与可见状态
                if (_matchOverlayForm != null && !_matchOverlayForm.IsDisposed && _matchOverlayForm.Visible)
                {
                    // 若已被用户“固定置顶”在前端且非强制关闭，绝不自动隐藏
                    if (!force && _matchOverlayForm.IsPinned)
                    {
                        return;
                    }
                    // 隐匿悬浮窗
                    _matchOverlayForm.Hide();
                }
            }
            catch { }
        }

        /// <summary>
        /// 在活动单元格 (或当前行型号列) 弹出物料联想与查价悬浮窗，并强制切入指定数据源 (个人库 vs 云库)
        /// 供右键菜单【搜索价格 ➔ 个人库 / 云库】调用
        /// </summary>
        /// <param name="dataSource">目标物料数据源: "personal"(本地个人库) 或 "cloud"(云端公共库)</param>
        public static void ShowPriceSearchOverlay(string dataSource)
        {
            try
            {
                // 1. 获取 Excel 宿主应用程序实例
                dynamic? app = ExcelDna.Integration.ExcelDnaUtil.Application;
                // 应用程序未就绪则直接退出
                if (app == null) return;

                // 2. 获取当前活动单元格句柄
                dynamic activeCell = app.ActiveCell;
                // 活动单元格为空则退出
                if (activeCell == null) return;

                // 3. 读取当前行号与所属工作表
                int row = 0;
                // 提取物理行号
                try { row = Convert.ToInt32(activeCell.Row); } catch { }
                // 行号不合法直接返回
                if (row <= 0) return;

                // 获取所属工作表对象
                dynamic sheet = activeCell.Worksheet;
                // 工作表不存在直接退出
                if (sheet == null) return;

                // 4. 判定当前工作表是否为元件汇总表
                string sheetName = Convert.ToString(sheet.Name)?.Trim() ?? string.Empty;
                // 比对表名是否与汇总表一致
                bool isSummarySheet = string.Equals(sheetName, ComponentMatchDefaults.ComponentSummarySheetName, StringComparison.OrdinalIgnoreCase);

                // 5. 校验行有效性: 若非汇总表，检查是否落在有效箱柜元器件行区间 (规则 6)
                if (!isSummarySheet && !IsCategoryComponentRow(sheet, row))
                {
                    // 非有效元器件行区间不执行弹出
                    return;
                }

                // 6. 定位当前行型号所在单元格 (汇总表对齐 D 列，分类明细表对齐 C 列)
                string modelCol = isSummarySheet ? "D" : "C";
                // 锚定目标型号单元格区域
                dynamic targetModelCell = sheet.Range[$"{modelCol}{row}"];

                // 7. 加载物料匹配配置并更新数据源与开关
                var filterConfig = LoadComponentMatchFilterConfig();
                // 确保开启搜索下拉悬浮框开关
                filterConfig.EnableSearchOverlay = true;
                // 根据参数设定数据源 ("personal" 对应本地个人库，其余对应云端公共库)
                filterConfig.DataSource = string.Equals(dataSource, "personal", StringComparison.OrdinalIgnoreCase) ? "personal" : "cloud";
                // 持久化保存最新配置
                SaveComponentMatchFilterConfig(filterConfig);

                // 8. 确保悬浮窗单例重置，避免旧数据源缓存干扰
                if (_matchOverlayForm != null && !_matchOverlayForm.IsDisposed && _matchOverlayForm.Visible)
                {
                    // 强制隐藏并重置旧悬浮窗
                    HideComponentMatchOverlay(force: true);
                }

                // 9. 贴合目标型号单元格激活弹出物料搜索下拉悬浮窗
                ShowComponentMatchOverlay(targetModelCell, isCategoryRowValidated: true);
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"ShowPriceSearchOverlay 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 快速关闭物料搜索功能 (供右键菜单【搜索价格 ➔ 关闭搜索】调用)
        /// 停用单元格点击自动弹窗并立即隐藏当前正在显示的物料搜索悬浮窗
        /// </summary>
        public static void DisablePriceSearch()
        {
            try
            {
                // 1. 读取当前生效的物料匹配过滤配置
                var filterConfig = LoadComponentMatchFilterConfig();
                // 2. 将搜索悬浮窗开关置为关闭
                filterConfig.EnableSearchOverlay = false;
                // 3. 持久化保存关闭后的配置
                SaveComponentMatchFilterConfig(filterConfig);

                // 4. 强制隐藏当前可能正在显示的物料搜索下拉悬浮窗
                HideComponentMatchOverlay(force: true);

                // 5. 在 Excel 底部状态栏给出轻量操作成功提示
                dynamic? app = ExcelDna.Integration.ExcelDnaUtil.Application;
                // 状态栏回显提示
                if (app != null)
                {
                    // 设置状态栏文本
                    app.StatusBar = "已快速关闭物料搜索功能 (再次使用可通过右键菜单【搜索价格】重新开启)"; // --硬编码: 状态栏提示文本--
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"DisablePriceSearch 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 将选中的标准物料项自动回填至当前活动行
        /// 在“元件汇总表”中：汇总表自身已内嵌所有公式，仅将本体价格填在 L 列 (本体表价)，M 列折扣补 1，绝不重写公式
        /// </summary>
        /// <param name="item">用户选中的标准元器件物料 DTO</param>
        /// <param name="targetCell">目标单元格 COM 句柄 (为空则使用当前活动单元格)</param>
        public static bool FillSelectedComponentToActiveRow(ComponentApiDto item, dynamic? targetCell = null)
        {
            if (item == null) return false;

            try
            {
                dynamic? app = ExcelDna.Integration.ExcelDnaUtil.Application;
                if (app == null) return false;

                // 确定目标单元格
                dynamic cell = targetCell ?? app.ActiveCell;
                if (cell == null) return false;

                dynamic sheet = cell.Worksheet;
                if (sheet == null) return false;

                int row = Convert.ToInt32(cell.Row);
                if (row <= 0) return false;

                // 判断当前是否在“元件汇总表”中
                string sheetName = Convert.ToString(sheet.Name) ?? string.Empty;
                bool isSummarySheet = string.Equals(sheetName.Trim(), ComponentMatchDefaults.ComponentSummarySheetName, StringComparison.OrdinalIgnoreCase);

                // 定义当前操作将涉及的所有列字段及是否捕获底色的映射配置
                var targetColumns = isSummarySheet
                    ? new (string Col, bool HasColor)[]
                    {
                        ("B", false), ("D", true), ("I", false), ("L", false), ("M", false),
                        ("P", false), ("T", false), ("U", false), ("V", false), ("W", false),
                        ("X", false), ("Y", false)
                    }
                    : new (string Col, bool HasColor)[]
                    {
                        ("B", false), ("C", true), ("D", true), ("M", false), ("W", false),
                        ("X", false), ("Y", false), ("Z", false), ("AA", false), ("AB", false)
                    };

                // 在修改前集中捕获涉及字段的原值与底色切片
                var singleRowSlices = new List<RangeDeltaSlice>();
                foreach (var itemCol in targetColumns)
                {
                    singleRowSlices.Add(CaptureSingleCellSlice(sheet, sheetName, itemCol.Col, row, itemCol.HasColor));
                }

                // 1. 回填 B 列 (标准名称)
                if (!string.IsNullOrEmpty(item.Name))
                {
                    // 将标准名称写入 B 列
                    sheet.Range[$"B{row}"].Value2 = item.Name;
                }

                // 2. 根据工作表类型执行差异化回填
                if (isSummarySheet)
                {
                    // 在“元件汇总表”中：
                    // D 列 (第 4 列) = 标准型号 (覆盖原有提示)
                    sheet.Range[$"D{row}"].Value2 = item.Model ?? string.Empty;

                    // I 列 (第 9 列) = 品牌/生产厂家
                    sheet.Range[$"I{row}"].Value2 = item.Brand ?? string.Empty;

                    // L 列 (第 12 列) = 本体表价 (汇总表自带公式计算销售单价与总价)
                    sheet.Range[$"L{row}"].Value2 = item.Price > 0 ? (object)(double)item.Price : string.Empty;

                    // 若 M 列 (本体折扣) 当前为空或 0，则默认补 1 保障公式有效
                    string curM = Convert.ToString(sheet.Range[$"M{row}"].Value2)?.Trim() ?? string.Empty;
                    if (string.IsNullOrEmpty(curM) || curM == "0")
                    {
                        // 补齐本体折扣为 1
                        sheet.Range[$"M{row}"].Value2 = 1;
                    }

                    // P 列 (第 16 列) = 备注
                    if (!string.IsNullOrEmpty(item.Remark))
                    {
                        // 写入备注信息至 P 列
                        sheet.Range[$"P{row}"].Value2 = item.Remark;
                    }

                    // T 列 (第 20 列) = 额定电流数值
                    sheet.Range[$"T{row}"].Value2 = item.Current.HasValue && item.Current.Value > 0 ? (object)item.Current.Value : string.Empty;

                    // U 列 (第 21 列) = 极数 (如 "3", "4", "3P")
                    sheet.Range[$"U{row}"].Value2 = item.Poles ?? string.Empty;

                    // V 列 (第 22 列) = 脱扣方式 (如 "TM", "C", "D")
                    sheet.Range[$"V{row}"].Value2 = item.Tripping ?? string.Empty;

                    // W 列 (第 23 列) = 附件列 (重置清空，等待选附件时填入附件脱扣方式)
                    sheet.Range[$"W{row}"].Value2 = string.Empty;

                    // X 列 (第 24 列) = 扩展参数1 (如 "6kA", 结构尺寸等)
                    sheet.Range[$"X{row}"].Value2 = item.Param1 ?? string.Empty;

                    // Y 列 (第 25 列) = 扩展参数2 (如 "400V", 分类说明等)
                    sheet.Range[$"Y{row}"].Value2 = item.Param2 ?? string.Empty;

                    // 清除 D 列单元格的淡黄底色 (重置为无填充 xlNone)
                    dynamic cellD = sheet.Range[$"D{row}"];
                    cellD.Interior.ColorIndex = ComponentMatchDefaults.XlNoneColorIndex;
                }
                else
                {
                    // 在【常规分类明细表】中（按图片标准）：
                    // C 列 (第 3 列) = 标准规格型号
                    sheet.Range[$"C{row}"].Value2 = item.Model ?? string.Empty;

                    // D 列 (第 4 列) = 生产厂家/品牌
                    sheet.Range[$"D{row}"].Value2 = item.Brand ?? string.Empty;

                    // M 列 (第 13 列) = 表价 (本体基准价)
                    sheet.Range[$"M{row}"].Value2 = item.Price > 0 ? (object)(double)item.Price : string.Empty;

                    // W 列 (第 23 列) = Current 额定电流
                    sheet.Range[$"W{row}"].Value2 = item.Current.HasValue && item.Current.Value > 0 ? (object)item.Current.Value : string.Empty;

                    // X 列 (第 24 列) = Poles 极数 (如 "3", "4", "1P")
                    sheet.Range[$"X{row}"].Value2 = item.Poles ?? string.Empty;

                    // Y 列 (第 25 列) = trip 脱扣方式 (如 "D", "C")
                    sheet.Range[$"Y{row}"].Value2 = item.Tripping ?? string.Empty;

                    // Z 列 (第 26 列) = Accessory 附件 (置空，等待选附件时填入)
                    sheet.Range[$"Z{row}"].Value2 = string.Empty;

                    // AA 列 (第 27 列) = BlockName 块名/扩展参数1
                    sheet.Range[$"AA{row}"].Value2 = item.Param1 ?? string.Empty;

                    // AB 列 (第 28 列) = BlockCategory 块类别/扩展参数2
                    sheet.Range[$"AB{row}"].Value2 = item.Param2 ?? string.Empty;

                    // 清除 C 列与 D 列的可能残留底色
                    try
                    {
                        // 重置 C 列背景为无填充
                        sheet.Range[$"C{row}"].Interior.ColorIndex = ComponentMatchDefaults.XlNoneColorIndex;
                        // 重置 D 列背景为无填充
                        sheet.Range[$"D{row}"].Interior.ColorIndex = ComponentMatchDefaults.XlNoneColorIndex;
                    }
                    catch { }
                }

                // 统一补充并完成新值与新底色切片收集
                for (int i = 0; i < targetColumns.Length; i++)
                {
                    FinalizeSingleCellSlice(sheet, singleRowSlices[i], targetColumns[i].HasColor);
                }

                // 创建单行物料回填的撤销命令并推入撤销栈
                string modelDesc = !string.IsNullOrWhiteSpace(item.Model) ? item.Model : item.Name;
                var fillCommand = new RangeDeltaCommand($"物料回填: {modelDesc}", singleRowSlices);
                UndoRedoManager.Instance.PushCommand(fillCommand);

                return true;
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"FillSelectedComponentToActiveRow 回填异常: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// 捕获单个单元格的原始差量切片数据包 (支持底色快照)
        /// </summary>
        private static RangeDeltaSlice CaptureSingleCellSlice(dynamic sheet, string sheetName, string col, int row, bool includeColor = false)
        {
            // 获取目标单元格对象
            dynamic cell = sheet.Range[$"{col}{row}"];
            // 提取修改前的值
            object oldVal = cell.Value2;
            // 实例化切片数据对象
            var slice = new RangeDeltaSlice
            {
                SheetName = sheetName,
                RangeAddress = $"{col}{row}",
                OldValues = new object[,] { { oldVal } }
            };

            // 若需捕获底色，记录原始 ColorIndex 与 Color
            if (includeColor)
            {
                slice.OldColorIndexes = new int[,] { { (int)cell.Interior.ColorIndex } };
                slice.OldColors = new int[,] { { (int)cell.Interior.Color } };
            }

            return slice;
        }

        /// <summary>
        /// 封装并补充单个单元格的新值与新底色切片
        /// </summary>
        private static void FinalizeSingleCellSlice(dynamic sheet, RangeDeltaSlice slice, bool includeColor = false)
        {
            // 获取目标单元格对象
            dynamic cell = sheet.Range[slice.RangeAddress];
            // 写入最新的值
            slice.NewValues = new object[,] { { cell.Value2 } };

            // 若需捕获底色，记录最新 ColorIndex 与 Color
            if (includeColor)
            {
                slice.NewColorIndexes = new int[,] { { (int)cell.Interior.ColorIndex } };
                slice.NewColors = new int[,] { { (int)cell.Interior.Color } };
            }
        }

        /// <summary>
        /// 用户选中配套附件后：D 列追加“+附件型号”（若数量大于1则为“+附件型号*数量”）
        /// 汇总表中附件填 N 列（多附件加法公式），常规表中本体和附件在 M 列进行加法公式连加
        /// </summary>
        /// <param name="attachment">选中的附件元器件物料 DTO</param>
        /// <param name="targetCell">目标单元格 COM 句柄</param>
        /// <param name="quantity">选定的附件数量，默认为 1</param>
        /// <returns>回填是否成功</returns>
        public static bool FillSelectedAttachmentToActiveRow(ComponentApiDto attachment, dynamic? targetCell = null, int quantity = 1)
        {
            // 校验附件物料对象非空
            if (attachment == null) return false;
            // 约束数量最小为 1
            if (quantity <= 0) quantity = 1;

            try
            {
                // 获取 Excel 宿主应用程序实例
                dynamic? app = ExcelDna.Integration.ExcelDnaUtil.Application;
                if (app == null) return false;

                // 获取活动单元格 COM 句柄
                dynamic cell = targetCell ?? app.ActiveCell;
                if (cell == null) return false;

                // 获取所在工作表
                dynamic sheet = cell.Worksheet;
                if (sheet == null) return false;

                // 获取当前物理行号
                int row = Convert.ToInt32(cell.Row);
                if (row <= 0) return false;

                // 判断是否在“元件汇总表”工作表中
                string sheetName = Convert.ToString(sheet.Name) ?? string.Empty;
                bool isSummarySheet = string.Equals(sheetName.Trim(), ComponentMatchDefaults.ComponentSummarySheetName, StringComparison.OrdinalIgnoreCase);

                // 1. 获取型号所在列 (汇总表为 D 列，常规明细表为 C 列)
                string modelCol = isSummarySheet ? "D" : "C";
                string oldModel = Convert.ToString(sheet.Range[$"{modelCol}{row}"].Value2)?.Trim() ?? string.Empty;
                // 若原单元格内容为初始提示词“点击查询”，则清空
                if (string.Equals(oldModel, "点击查询", StringComparison.OrdinalIgnoreCase))
                {
                    // 重置为空文本
                    oldModel = string.Empty;
                }

                // 附件基础型号
                string attachModel = attachment.Model?.Trim() ?? string.Empty;
                // 若数量大于 1，则格式化为 "附件型号*数量" (如 "MX*2")，否则保持 "附件型号"
                string attachModelWithQty = quantity > 1 ? $"{attachModel}*{quantity}" : attachModel;

                // 拼接新型号文本：“原内容+附件型号[*数量]”
                string newModel;
                if (string.IsNullOrEmpty(oldModel))
                {
                    // 原内容为空时直接作为新型号
                    newModel = attachModelWithQty;
                }
                else
                {
                    // 消除首尾已有的加号字符，防止出现连续的 "++" 符号
                    string trimmedOld = oldModel.TrimEnd('+', '＋');
                    string trimmedAttach = attachModelWithQty.TrimStart('+', '＋');
                    newModel = $"{trimmedOld}+{trimmedAttach}";
                }

                // 回填到对应型号列
                sheet.Range[$"{modelCol}{row}"].Value2 = newModel;

                // 2. 处理附件价格回填逻辑
                decimal attachPrice = attachment.Price > 0 ? attachment.Price : 0m;
                if (attachPrice > 0)
                {
                    // 格式化价格单项表达式：数量大于 1 时为 "单价*数量" (如 "336.2*2")，否则为纯单价 (如 "336.2")
                    string priceTerm = quantity > 1 ? $"{attachPrice:0.##}*{quantity}" : $"{attachPrice:0.##}";

                    if (isSummarySheet)
                    {
                        // 在“元件汇总表”中：附件价格填入 N 列 (附件表价)，多个附件用加法公式连接
                        string oldFormulaN = Convert.ToString(sheet.Range[$"N{row}"].Formula)?.Trim() ?? string.Empty;
                        string oldValN = Convert.ToString(sheet.Range[$"N{row}"].Value2)?.Trim() ?? string.Empty;

                        // 若此前 N 列没有任何价格数据
                        if (string.IsNullOrEmpty(oldFormulaN) && string.IsNullOrEmpty(oldValN))
                        {
                            if (quantity > 1)
                            {
                                // 数量大于 1 时以乘法公式写入，例如 "=336.2*2"
                                sheet.Range[$"N{row}"].Formula = $"={priceTerm}";
                            }
                            else
                            {
                                // 单件直接填入数值
                                sheet.Range[$"N{row}"].Value2 = (double)attachPrice;
                            }
                        }
                        // 若此前已有公式 (以 '=' 开头)，直接在原公式末尾累加 "+价格表达式"
                        else if (!string.IsNullOrEmpty(oldFormulaN) && oldFormulaN.StartsWith("="))
                        {
                            sheet.Range[$"N{row}"].Formula = $"{oldFormulaN}+{priceTerm}";
                        }
                        // 若此前为纯数值 (例如 49)，升级为加法公式 (例如 =49+336.2*2)
                        else
                        {
                            string baseNum = !string.IsNullOrEmpty(oldValN) ? oldValN : oldFormulaN;
                            sheet.Range[$"N{row}"].Formula = $"={baseNum}+{priceTerm}";
                        }

                        // 若 O 列 (附件折扣) 为空或 0，默认填入 1，保障表格自带内置公式计算有效
                        string curO = Convert.ToString(sheet.Range[$"O{row}"].Value2)?.Trim() ?? string.Empty;
                        if (string.IsNullOrEmpty(curO) || curO == "0")
                        {
                            sheet.Range[$"O{row}"].Value2 = 1;
                        }
                    }
                    else
                    {
                        // 常规分类明细表中：本体和附件在 M 列 (表价) 连加 (如 =447.01+336.2*2 或 =447.01+150+60*2)
                        string oldFormulaM = Convert.ToString(sheet.Range[$"M{row}"].Formula)?.Trim() ?? string.Empty;
                        string oldValM = Convert.ToString(sheet.Range[$"M{row}"].Value2)?.Trim() ?? string.Empty;

                        string newFormulaM;
                        // 若此前 M 列无任何数据，直接写公式 "=价格表达式"
                        if (string.IsNullOrEmpty(oldFormulaM) && string.IsNullOrEmpty(oldValM))
                        {
                            newFormulaM = $"={priceTerm}";
                        }
                        // 若此前已有公式 (以 '=' 开头)，直接在原公式末尾连加 "+价格表达式"
                        else if (!string.IsNullOrEmpty(oldFormulaM) && oldFormulaM.StartsWith("="))
                        {
                            newFormulaM = $"{oldFormulaM}+{priceTerm}";
                        }
                        // 若此前为本体纯数值 (如 447.01)，升级为连加公式 (如 =447.01+336.2*2)
                        else
                        {
                            string basePriceStr = !string.IsNullOrEmpty(oldValM) ? oldValM : oldFormulaM;
                            newFormulaM = $"={basePriceStr}+{priceTerm}";
                        }

                        // 写入 M 列公式
                        sheet.Range[$"M{row}"].Formula = newFormulaM;
                    }
                }

                // 3. 处理附件信息列回填 (汇总表填入 W 列，常规分类明细表填入 Z 列 Accessory)
                string attachCol = isSummarySheet ? "W" : "Z";
                // 提取当前选中附件的脱扣方式 (如 "MX", "OF", "MN" 等)
                string attachTripping = attachment.Tripping?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(attachTripping))
                {
                    // 获取当前行附件列原有内容
                    string oldTrip = Convert.ToString(sheet.Range[$"{attachCol}{row}"].Value2)?.Trim() ?? string.Empty;
                    if (string.IsNullOrEmpty(oldTrip))
                    {
                        // 若附件列为空则直接写入附件脱扣方式
                        sheet.Range[$"{attachCol}{row}"].Value2 = attachTripping;
                    }
                    else
                    {
                        // 若已有内容则以“+”连接追加
                        string trimmedOldTrip = oldTrip.TrimEnd('+', '＋');
                        string trimmedAttachTrip = attachTripping.TrimStart('+', '＋');
                        sheet.Range[$"{attachCol}{row}"].Value2 = $"{trimmedOldTrip}+{trimmedAttachTrip}";
                    }
                }

                // 4. 处理扩展参数1与扩展参数2回填 (汇总表填入 X/Y 列，常规分类明细表填入 AA/AB 列)
                // 确定参数1与参数2所在的目标列号 (汇总表 X/Y，分类明细表 AA/AB) --硬编码: 参数列位--
                string colParam1 = isSummarySheet ? "X" : "AA";
                string colParam2 = isSummarySheet ? "Y" : "AB";

                // 处理扩展参数1: 若选中的附件具备 Param1，按“+”规则拼接写入参数1列
                string attachParam1 = attachment.Param1?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(attachParam1))
                {
                    // 获取当前行参数1列的原有单元格内容
                    string oldParam1 = Convert.ToString(sheet.Range[$"{colParam1}{row}"].Value2)?.Trim() ?? string.Empty;
                    if (string.IsNullOrEmpty(oldParam1))
                    {
                        // 原内容为空时直接写入附件扩展参数1
                        sheet.Range[$"{colParam1}{row}"].Value2 = attachParam1;
                    }
                    else
                    {
                        // 原内容已有值时以“+”连接追加，并清洗两端多余加号
                        string trimmedOldP1 = oldParam1.TrimEnd('+', '＋');
                        string trimmedAttachP1 = attachParam1.TrimStart('+', '＋');
                        // 组合写入拼接后的参数1文本
                        sheet.Range[$"{colParam1}{row}"].Value2 = $"{trimmedOldP1}+{trimmedAttachP1}";
                    }
                }

                // 处理扩展参数2: 若选中的附件具备 Param2，按“+”规则拼接写入参数2列
                string attachParam2 = attachment.Param2?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(attachParam2))
                {
                    // 获取当前行参数2列的原有单元格内容
                    string oldParam2 = Convert.ToString(sheet.Range[$"{colParam2}{row}"].Value2)?.Trim() ?? string.Empty;
                    if (string.IsNullOrEmpty(oldParam2))
                    {
                        // 原内容为空时直接写入附件扩展参数2
                        sheet.Range[$"{colParam2}{row}"].Value2 = attachParam2;
                    }
                    else
                    {
                        // 原内容已有值时以“+”连接追加，并清洗两端多余加号
                        string trimmedOldP2 = oldParam2.TrimEnd('+', '＋');
                        string trimmedAttachP2 = attachParam2.TrimStart('+', '＋');
                        // 组合写入拼接后的参数2文本
                        sheet.Range[$"{colParam2}{row}"].Value2 = $"{trimmedOldP2}+{trimmedAttachP2}";
                    }
                }

                // 5. 清除底色 (C 列与 D 列)
                try
                {
                    // 清除型号列底色
                    sheet.Range[$"{modelCol}{row}"].Interior.ColorIndex = ComponentMatchDefaults.XlNoneColorIndex;
                    // 清除 D 列底色
                    sheet.Range[$"D{row}"].Interior.ColorIndex = ComponentMatchDefaults.XlNoneColorIndex;
                }
                catch { }

                return true;
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"FillSelectedAttachmentToActiveRow 异常: {ex.Message}");
                return false;
            }
        }
    }
}
