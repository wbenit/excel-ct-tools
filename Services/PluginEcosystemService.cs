using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Net.Http;
using System.Reflection;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Threading.Tasks;
using Microsoft.Win32;
using QRCoder;

namespace ExcelAddInDemo.Services
{
    /// <summary>
    /// 远程 releases.json 清单 DTO（对应官网单一真源）
    /// </summary>
    public class EcosystemManifestDto
    {
        // 清单协议版本号
        [JsonPropertyName("schemaVersion")]
        public int SchemaVersion { get; set; } = 1;

        // 清单最后更新时间戳
        [JsonPropertyName("updatedAt")]
        public string UpdatedAt { get; set; } = string.Empty;

        // 官网首页地址
        [JsonPropertyName("portalUrl")]
        public string PortalUrl { get; set; } = string.Empty;

        // 官网下载页地址
        [JsonPropertyName("downloadsPageUrl")]
        public string DownloadsPageUrl { get; set; } = string.Empty;

        // 三款桌面插件发布元数据列表
        [JsonPropertyName("plugins")]
        public List<EcosystemPluginRemoteDto> Plugins { get; set; } = new List<EcosystemPluginRemoteDto>();

        // 三个云端平台元数据列表
        [JsonPropertyName("platforms")]
        public List<EcosystemPlatformRemoteDto> Platforms { get; set; } = new List<EcosystemPlatformRemoteDto>();
    }

    /// <summary>
    /// 远程单个插件发布条目 DTO
    /// </summary>
    public class EcosystemPluginRemoteDto
    {
        // 插件唯一编码（EXCEL_CT / CAD_2 / CAD_ELEC）
        [JsonPropertyName("pluginCode")]
        public string PluginCode { get; set; } = string.Empty;

        // 对应官网产品 ID
        [JsonPropertyName("productId")]
        public string ProductId { get; set; } = string.Empty;

        // 插件中文简称
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        // 宿主环境描述
        [JsonPropertyName("host")]
        public string Host { get; set; } = string.Empty;

        // Inno Setup 安装包唯一 AppId GUID
        [JsonPropertyName("appId")]
        public string AppId { get; set; } = string.Empty;

        // 最新正式语义版本号
        [JsonPropertyName("latestVersion")]
        public string LatestVersion { get; set; } = string.Empty;

        // 发布日期文本
        [JsonPropertyName("releaseDate")]
        public string ReleaseDate { get; set; } = string.Empty;

        // 最新安装包文件名
        [JsonPropertyName("fileName")]
        public string FileName { get; set; } = string.Empty;

        // 安装包大小文本
        [JsonPropertyName("size")]
        public string Size { get; set; } = string.Empty;

        // 安装包直链下载地址
        [JsonPropertyName("downloadUrl")]
        public string DownloadUrl { get; set; } = string.Empty;

        // 最新版本更新要点
        [JsonPropertyName("changelog")]
        public List<string> Changelog { get; set; } = new List<string>();
    }

    /// <summary>
    /// 远程单个云端平台条目 DTO
    /// </summary>
    public class EcosystemPlatformRemoteDto
    {
        // 平台稳定键值
        [JsonPropertyName("key")]
        public string Key { get; set; } = string.Empty;

        // 对应官网产品 ID
        [JsonPropertyName("productId")]
        public string ProductId { get; set; } = string.Empty;

        // 短名称（用于 Ribbon 按钮）
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        // 完整显示名称
        [JsonPropertyName("fullName")]
        public string FullName { get; set; } = string.Empty;

        // 平台一句话说明
        [JsonPropertyName("desc")]
        public string Desc { get; set; } = string.Empty;

        // PC 端默认浏览器访问地址
        [JsonPropertyName("url")]
        public string Url { get; set; } = string.Empty;

        // 移动端微信扫码地址
        [JsonPropertyName("qrUrl")]
        public string QrUrl { get; set; } = string.Empty;
    }

    /// <summary>
    /// 本地更新状态持久化模型（update_state.json）
    /// </summary>
    public class EcosystemUpdateStateFile
    {
        // 用户点击“跳过此版本”的版本号
        [JsonPropertyName("skippedVersion")]
        public string SkippedVersion { get; set; } = string.Empty;

        // 已在启动时弹出过一次非模态提醒的版本号
        [JsonPropertyName("notifiedVersion")]
        public string NotifiedVersion { get; set; } = string.Empty;

        // 最近一次成功拉取清单的 UTC 时间
        [JsonPropertyName("lastCheckedUtc")]
        public DateTime? LastCheckedUtc { get; set; }

        // 最近一次成功拉取的远程清单缓存快照
        [JsonPropertyName("cachedManifest")]
        public EcosystemManifestDto? CachedManifest { get; set; }
    }

    /// <summary>
    /// 前端展示用：单个插件版本矩阵视图模型
    /// </summary>
    public class EcosystemPluginViewItem
    {
        // 插件编码
        [JsonPropertyName("pluginCode")]
        public string PluginCode { get; set; } = string.Empty;

        // 插件中文名称
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        // 宿主环境说明
        [JsonPropertyName("host")]
        public string Host { get; set; } = string.Empty;

        // 是否为当前正在运行的插件
        [JsonPropertyName("isCurrent")]
        public bool IsCurrent { get; set; }

        // 本机已安装版本（未安装时为空）
        [JsonPropertyName("installedVersion")]
        public string InstalledVersion { get; set; } = string.Empty;

        // 远程最新正式版本
        [JsonPropertyName("latestVersion")]
        public string LatestVersion { get; set; } = string.Empty;

        // 三态标识：installed_latest / update_available / not_installed
        [JsonPropertyName("status")]
        public string Status { get; set; } = "not_installed";

        // 发布日期
        [JsonPropertyName("releaseDate")]
        public string ReleaseDate { get; set; } = string.Empty;

        // 安装包文件名
        [JsonPropertyName("fileName")]
        public string FileName { get; set; } = string.Empty;

        // 安装包体积
        [JsonPropertyName("size")]
        public string Size { get; set; } = string.Empty;

        // 下载目标 URL（优先直链，否则官网下载页）
        [JsonPropertyName("downloadUrl")]
        public string DownloadUrl { get; set; } = string.Empty;

        // 是否配置了直链下载
        [JsonPropertyName("hasDirectDownload")]
        public bool HasDirectDownload { get; set; }

        // 最新更新日志列表
        [JsonPropertyName("changelog")]
        public List<string> Changelog { get; set; } = new List<string>();
    }

    /// <summary>
    /// 前端展示用：单个云端平台卡片视图模型
    /// </summary>
    public class EcosystemPlatformViewItem
    {
        // 平台唯一键
        [JsonPropertyName("key")]
        public string Key { get; set; } = string.Empty;

        // 短名称
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        // 完整标题
        [JsonPropertyName("fullName")]
        public string FullName { get; set; } = string.Empty;

        // 简介
        [JsonPropertyName("desc")]
        public string Desc { get; set; } = string.Empty;

        // 电脑浏览器直达地址
        [JsonPropertyName("url")]
        public string Url { get; set; } = string.Empty;

        // 手机微信扫码地址
        [JsonPropertyName("qrUrl")]
        public string QrUrl { get; set; } = string.Empty;

        // 离线生成的 PNG 二维码 DataURL
        [JsonPropertyName("qrImageDataUrl")]
        public string QrImageDataUrl { get; set; } = string.Empty;
    }

    /// <summary>
    /// 前端展示用：生态版本与平台总览快照 DTO
    /// </summary>
    public class EcosystemSnapshotDto
    {
        // 当前插件编码
        [JsonPropertyName("currentPluginCode")]
        public string CurrentPluginCode { get; set; } = string.Empty;

        // 当前插件名称
        [JsonPropertyName("currentPluginName")]
        public string CurrentPluginName { get; set; } = string.Empty;

        // 当前运行版本号
        [JsonPropertyName("currentVersion")]
        public string CurrentVersion { get; set; } = string.Empty;

        // 当前插件构建时间
        [JsonPropertyName("buildTime")]
        public string BuildTime { get; set; } = string.Empty;

        // 当前宿主版本说明
        [JsonPropertyName("hostVersion")]
        public string HostVersion { get; set; } = string.Empty;

        // 当前用户数据目录
        [JsonPropertyName("userDataDirectory")]
        public string UserDataDirectory { get; set; } = string.Empty;

        // 当前是否已授权
        [JsonPropertyName("isAuthorized")]
        public bool IsAuthorized { get; set; }

        // 当前登录账号
        [JsonPropertyName("account")]
        public string Account { get; set; } = string.Empty;

        // 授权到期文本
        [JsonPropertyName("expireAtText")]
        public string ExpireAtText { get; set; } = string.Empty;

        // 当前运行插件是否存在未跳过的新版本
        [JsonPropertyName("hasCurrentUpdate")]
        public bool HasCurrentUpdate { get; set; }

        // 当前插件远程最新版本号
        [JsonPropertyName("currentLatestVersion")]
        public string CurrentLatestVersion { get; set; } = string.Empty;

        // 当前插件更新说明列表
        [JsonPropertyName("currentReleaseNotes")]
        public List<string> CurrentReleaseNotes { get; set; } = new List<string>();

        // 当前插件下载入口地址
        [JsonPropertyName("currentDownloadUrl")]
        public string CurrentDownloadUrl { get; set; } = string.Empty;

        // 是否应该触发本次启动的首次轻量提示
        [JsonPropertyName("shouldShowStartupToast")]
        public bool ShouldShowStartupToast { get; set; }

        // 是否为启动自动弹出的提醒模式
        [JsonPropertyName("startupToastMode")]
        public bool StartupToastMode { get; set; }

        // 最近一次检查时间格式化文本
        [JsonPropertyName("lastCheckedText")]
        public string LastCheckedText { get; set; } = string.Empty;

        // 本次远程拉取是否成功
        [JsonPropertyName("remoteFetchOk")]
        public bool RemoteFetchOk { get; set; }

        // 远程拉取失败时的简短提示
        [JsonPropertyName("remoteFetchError")]
        public string RemoteFetchError { get; set; } = string.Empty;

        // 官网首页地址
        [JsonPropertyName("portalUrl")]
        public string PortalUrl { get; set; } = string.Empty;

        // 官网下载页地址
        [JsonPropertyName("downloadsPageUrl")]
        public string DownloadsPageUrl { get; set; } = string.Empty;

        // 客服电话
        [JsonPropertyName("supportPhone")]
        public string SupportPhone { get; set; } = string.Empty;

        // 客服微信
        [JsonPropertyName("supportWechat")]
        public string SupportWechat { get; set; } = string.Empty;

        // 客服邮箱
        [JsonPropertyName("supportEmail")]
        public string SupportEmail { get; set; } = string.Empty;

        // 客服工作时间
        [JsonPropertyName("supportWorkHours")]
        public string SupportWorkHours { get; set; } = string.Empty;

        // 3 款插件版本矩阵
        [JsonPropertyName("plugins")]
        public List<EcosystemPluginViewItem> Plugins { get; set; } = new List<EcosystemPluginViewItem>();

        // 3 个云端平台入口列表
        [JsonPropertyName("platforms")]
        public List<EcosystemPlatformViewItem> Platforms { get; set; } = new List<EcosystemPlatformViewItem>();
    }

    /// <summary>
    /// 宿主传入生态服务的配置选项（彻底解耦 Excel / CAD 具体依赖与硬编码）
    /// </summary>
    public class EcosystemHostOptions
    {
        // 当前插件编码（EXCEL_CT / CAD_2 / CAD_ELEC）
        public string CurrentPluginCode { get; set; } = string.Empty;

        // 当前插件展示名称
        public string CurrentPluginName { get; set; } = string.Empty;

        // 当前插件主程序集引用
        public Assembly? CurrentAssembly { get; set; }

        // 宿主环境文本（如 Excel 64位 / AutoCAD 2024）
        public string HostVersion { get; set; } = string.Empty;

        // 用户数据目录（用于关于页展示与打开目录）
        public string UserDataDirectory { get; set; } = string.Empty;

        // 状态持久化文件完整路径（update_state.json）
        public string StateFilePath { get; set; } = string.Empty;

        // 远程 releases.json 清单地址（从各插件配置文件读取）
        public string ReleasesManifestUrl { get; set; } = string.Empty;

        // 默认官网首页地址
        public string DefaultPortalUrl { get; set; } = string.Empty;

        // 默认官网下载页地址
        public string DefaultDownloadsPageUrl { get; set; } = string.Empty;

        // 默认平台 URL 字典（key -> url）
        public Dictionary<string, string> DefaultPlatformUrls { get; set; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        // 默认平台扫码 URL 字典（key -> qrUrl）
        public Dictionary<string, string> DefaultPlatformQrUrls { get; set; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        // 客服联系信息
        public string SupportPhone { get; set; } = string.Empty;
        public string SupportWechat { get; set; } = string.Empty;
        public string SupportEmail { get; set; } = string.Empty;
        public string SupportWorkHours { get; set; } = string.Empty;
    }

    /// <summary>
    /// 鑫壬三端插件生态与版本检查公共服务（纯 .NET Framework 4.8，无宿主 COM 依赖）
    /// 供 XR成套报价 (excel-ct-tools) 与 XR三箱 (cad-net_1) 直接共享复用
    /// </summary>
    public static class PluginEcosystemService
    {
        // 共享 HttpClient，设置 5 秒超时确保启动静默检查不拖慢宿主
        private static readonly HttpClient SharedHttpClient = new HttpClient
        {
            Timeout = TimeSpan.FromSeconds(5)
        };

        // 统一 JSON 序列化配置（忽略大小写并保持可读缩进）
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true,
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            WriteIndented = true
        };

        // 缓存已生成的二维码 Base64 DataURL，避免重复编码开销
        private static readonly ConcurrentDictionary<string, string> QrCache = new ConcurrentDictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        // 文件读写互斥锁，避免并发写坏 update_state.json
        private static readonly object StateFileLock = new object();

        // 3 款插件固定展示顺序与 Inno Setup 注册表 AppId 清单（非外网 URL）
        private static readonly (string Code, string Name, string Host, string AppId)[] KnownPlugins =
        {
            ("EXCEL_CT", "XR成套报价", "Excel 64位", "{8A2B3C4D-5E6F-47A8-9B0C-1D2E3F4A5B6C}"),
            ("CAD_2", "XR三箱", "AutoCAD 2021-2024", "{C9D0E1F2-3A4B-4C5D-8E6F-7A8B9C0D1E2F}"),
            ("CAD_ELEC", "XR电气", "AutoCAD 2021-2024", "{E5F6A1B2-C3D4-5E6F-7A8B-9C0D1E2F3A4B}")
        };

        // 3 个平台固定展示元信息（URL 全部由配置文件或远程 releases.json 提供）
        private static readonly (string Key, string Name, string FullName, string Desc)[] KnownPlatforms =
        {
            ("xingren_service", "无代码平台", "鑫壬服务 · 无代码平台", "DIY 表单、产品微页面、一物一码与生产流转"),
            ("xingren_mall", "鑫壬商城", "鑫壬商城 · 工业电气商城", "WMS 实时库存镜像、工业型号分词检索"),
            ("ele_flat", "电气共享平台", "电气共享平台 · 工程协同网络", "成套设计/接线/调试任务发包与认证结算")
        };

        /// <summary>
        /// 归一化版本号文本为三段语义版本（如 v1.0.2.0 -> 1.0.2）
        /// </summary>
        public static string NormalizeVersionString(string? rawVersion)
        {
            // 空值直接返回空串
            if (string.IsNullOrWhiteSpace(rawVersion)) return string.Empty;
            string cleaned = rawVersion!.Trim().TrimStart('v', 'V');
            // 去掉可能的预发布或构建后缀（如 -beta / +abc）
            int suffixIdx = cleaned.IndexOfAny(new[] { '-', '+', ' ' });
            if (suffixIdx > 0) cleaned = cleaned.Substring(0, suffixIdx);
            if (Version.TryParse(cleaned, out var parsed))
            {
                int build = parsed.Build >= 0 ? parsed.Build : 0;
                return $"{parsed.Major}.{parsed.Minor}.{build}";
            }
            return cleaned;
        }

        /// <summary>
        /// 精确比较两个版本号（返回 >0 表示 left 新于 right，<0 表示旧于，0 表示相等）
        /// </summary>
        public static int CompareVersions(string? leftVersion, string? rightVersion)
        {
            // 先统一归一化并解析为 System.Version
            string l = NormalizeVersionString(leftVersion);
            string r = NormalizeVersionString(rightVersion);
            bool lok = Version.TryParse(l, out var lv);
            bool rok = Version.TryParse(r, out var rv);
            if (!lok && !rok) return 0;
            if (!lok) return -1;
            if (!rok) return 1;
            // 仅比对前三段 Major.Minor.Build，避免 1.0.2 与 1.0.2.0 误判
            var l3 = new Version(lv.Major, lv.Minor, lv.Build >= 0 ? lv.Build : 0);
            var r3 = new Version(rv.Major, rv.Minor, rv.Build >= 0 ? rv.Build : 0);
            return l3.CompareTo(r3);
        }

        /// <summary>
        /// 探测指定插件在本机的已安装版本号（当前运行插件优先读程序集，兄弟插件读注册表）
        /// </summary>
        public static string DetectInstalledVersion(string pluginCode, string appId, bool isCurrent, Assembly? currentAssembly)
        {
            // 1. 当前正在运行的插件直接读取主程序集版本，确保开发态 NETLOAD 与正式态均真实
            if (isCurrent && currentAssembly != null)
            {
                try
                {
                    var asmVer = currentAssembly.GetName().Version;
                    if (asmVer != null)
                    {
                        return NormalizeVersionString(asmVer.ToString());
                    }
                }
                catch { }
            }

            // 2. 兄弟插件按 Inno Setup {AppId}_is1 规则扫描 4 组注册表视图
            if (string.IsNullOrWhiteSpace(appId)) return string.Empty;
            string subKeyPath = $@"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\{appId}_is1";
            var hives = new[] { RegistryHive.LocalMachine, RegistryHive.CurrentUser };
            var views = new[] { RegistryView.Registry64, RegistryView.Registry32 };

            foreach (var hive in hives)
            {
                foreach (var view in views)
                {
                    try
                    {
                        using var baseKey = RegistryKey.OpenBaseKey(hive, view);
                        using var key = baseKey.OpenSubKey(subKeyPath, false);
                        if (key == null) continue;
                        string? displayVer = key.GetValue("DisplayVersion") as string;
                        string normalized = NormalizeVersionString(displayVer);
                        if (!string.IsNullOrWhiteSpace(normalized))
                        {
                            return normalized;
                        }
                    }
                    catch
                    {
                        // 单组注册表无权限或不存在时继续探测下一组
                    }
                }
            }

            // 未命中任何安装记录则返回空串表示未安装
            return string.Empty;
        }

        /// <summary>
        /// 校验外部地址是否符合 https://*.xingren.online 安全白名单
        /// </summary>
        public static bool ValidateOfficialHttpsUrl(string? url, out string errorMessage)
        {
            errorMessage = string.Empty;
            // 空地址直接拦截
            if (string.IsNullOrWhiteSpace(url))
            {
                errorMessage = "跳转地址为空，请检查配置文件。";
                return false;
            }
            if (!Uri.TryCreate(url!.Trim(), UriKind.Absolute, out var uri))
            {
                errorMessage = "跳转地址格式无效。";
                return false;
            }
            // 强制要求 HTTPS 协议
            if (!string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
            {
                errorMessage = "仅允许打开官方 HTTPS 加密链接。";
                return false;
            }
            // 强制校验域名归属 xingren.online 或其子域
            string host = uri.Host ?? string.Empty;
            bool isAllowed = string.Equals(host, "xingren.online", StringComparison.OrdinalIgnoreCase) ||
                             host.EndsWith(".xingren.online", StringComparison.OrdinalIgnoreCase);
            if (!isAllowed)
            {
                errorMessage = $"已拦截非官方域名跳转：{host}";
                return false;
            }
            return true;
        }

        /// <summary>
        /// 通过白名单校验后调用系统默认浏览器打开目标地址
        /// </summary>
        public static bool OpenOfficialUrl(string? url, out string errorMessage)
        {
            if (!ValidateOfficialHttpsUrl(url, out errorMessage))
            {
                return false;
            }
            try
            {
                // 使用 ShellExecute 交由系统默认浏览器打开，零内存占用且复用登录态
                Process.Start(new ProcessStartInfo
                {
                    FileName = url!.Trim(),
                    UseShellExecute = true
                });
                return true;
            }
            catch (Exception ex)
            {
                errorMessage = $"打开浏览器失败：{ex.Message}";
                return false;
            }
        }

        /// <summary>
        /// 使用 QRCoder 离线生成 PNG 二维码 DataURL（带内存缓存）
        /// </summary>
        public static string GenerateQrDataUrl(string? content)
        {
            if (string.IsNullOrWhiteSpace(content)) return string.Empty;
            string key = content!.Trim();
            return QrCache.GetOrAdd(key, text =>
            {
                try
                {
                    using var generator = new QRCodeGenerator();
                    using var data = generator.CreateQrCode(text, QRCodeGenerator.ECCLevel.M);
                    var pngQr = new PngByteQRCode(data);
                    byte[] bytes = pngQr.GetGraphic(6);
                    return "data:image/png;base64," + Convert.ToBase64String(bytes);
                }
                catch
                {
                    // 二维码生成异常时返回空串，前端展示地址兜底
                    return string.Empty;
                }
            });
        }

        /// <summary>
        /// 读取本地 update_state.json 状态缓存（不存在或损坏时返回空对象）
        /// </summary>
        public static EcosystemUpdateStateFile LoadState(string stateFilePath)
        {
            if (string.IsNullOrWhiteSpace(stateFilePath)) return new EcosystemUpdateStateFile();
            lock (StateFileLock)
            {
                try
                {
                    if (!File.Exists(stateFilePath)) return new EcosystemUpdateStateFile();
                    string json = File.ReadAllText(stateFilePath, Encoding.UTF8);
                    if (string.IsNullOrWhiteSpace(json)) return new EcosystemUpdateStateFile();
                    return JsonSerializer.Deserialize<EcosystemUpdateStateFile>(json, JsonOptions) ?? new EcosystemUpdateStateFile();
                }
                catch
                {
                    return new EcosystemUpdateStateFile();
                }
            }
        }

        /// <summary>
        /// 持久化写入本地 update_state.json 状态缓存
        /// </summary>
        public static void SaveState(string stateFilePath, EcosystemUpdateStateFile state)
        {
            if (string.IsNullOrWhiteSpace(stateFilePath) || state == null) return;
            lock (StateFileLock)
            {
                try
                {
                    string? dir = Path.GetDirectoryName(stateFilePath);
                    if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                    {
                        Directory.CreateDirectory(dir);
                    }
                    string json = JsonSerializer.Serialize(state, JsonOptions);
                    File.WriteAllText(stateFilePath, json, new UTF8Encoding(false));
                }
                catch
                {
                    // 静默忽略非关键缓存写入失败，避免影响主流程
                }
            }
        }

        /// <summary>
        /// 记录“已弹出过一次启动提醒”的新版本号
        /// </summary>
        public static void MarkNotified(string stateFilePath, string version)
        {
            var state = LoadState(stateFilePath);
            state.NotifiedVersion = NormalizeVersionString(version);
            SaveState(stateFilePath, state);
        }

        /// <summary>
        /// 记录用户选择“跳过此版本”的新版本号
        /// </summary>
        public static void SkipVersion(string stateFilePath, string version)
        {
            var state = LoadState(stateFilePath);
            state.SkippedVersion = NormalizeVersionString(version);
            SaveState(stateFilePath, state);
        }

        /// <summary>
        /// 从缓存清单或配置默认值中解析指定平台的跳转地址
        /// </summary>
        public static string ResolvePlatformUrl(EcosystemHostOptions options, string platformKey)
        {
            if (options == null || string.IsNullOrWhiteSpace(platformKey)) return string.Empty;
            var state = LoadState(options.StateFilePath);
            var remote = state.CachedManifest?.Platforms?
                .FirstOrDefault(p => string.Equals(p.Key, platformKey, StringComparison.OrdinalIgnoreCase));
            if (remote != null && !string.IsNullOrWhiteSpace(remote.Url))
            {
                return remote.Url.Trim();
            }
            if (options.DefaultPlatformUrls != null &&
                options.DefaultPlatformUrls.TryGetValue(platformKey, out var defaultUrl))
            {
                return defaultUrl?.Trim() ?? string.Empty;
            }
            return string.Empty;
        }

        /// <summary>
        /// 异步刷新生态版本与平台快照（支持启动静默模式与手动强制检查模式）
        /// </summary>
        public static async Task<EcosystemSnapshotDto> RefreshSnapshotAsync(
            EcosystemHostOptions options,
            bool forceRemote,
            bool isStartupSilent,
            bool isAuthorized = false,
            string account = "",
            string expireAtText = "")
        {
            // 先加载本地持久化状态与历史缓存清单
            var state = LoadState(options.StateFilePath);
            EcosystemManifestDto? manifest = state.CachedManifest;
            bool fetchOk = false;
            string fetchError = string.Empty;

            // 判断是否需要发起远程 GET 拉取
            bool shouldFetch = forceRemote || manifest == null ||
                               !state.LastCheckedUtc.HasValue ||
                               (DateTime.UtcNow - state.LastCheckedUtc.Value).TotalMinutes >= 10;

            if (shouldFetch && !string.IsNullOrWhiteSpace(options.ReleasesManifestUrl))
            {
                try
                {
                    // 拼接时间戳防止 CDN/代理返回陈旧 JSON
                    long ts = DateTimeOffset.UtcNow.ToUnixTimeMilliseconds();
                    string sep = options.ReleasesManifestUrl.Contains("?") ? "&" : "?";
                    string reqUrl = $"{options.ReleasesManifestUrl.Trim()}{sep}t={ts}";
                    if (!ValidateOfficialHttpsUrl(reqUrl, out var urlErr))
                    {
                        fetchError = urlErr;
                    }
                    else
                    {
                        using var resp = await SharedHttpClient.GetAsync(reqUrl).ConfigureAwait(false);
                        resp.EnsureSuccessStatusCode();
                        string json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
                        var parsed = JsonSerializer.Deserialize<EcosystemManifestDto>(json, JsonOptions);
                        if (parsed != null && (parsed.Plugins?.Count > 0 || parsed.Platforms?.Count > 0))
                        {
                            manifest = parsed;
                            state.CachedManifest = parsed;
                            state.LastCheckedUtc = DateTime.UtcNow;
                            SaveState(options.StateFilePath, state);
                            fetchOk = true;
                        }
                        else
                        {
                            fetchError = "远程版本清单格式不完整";
                        }
                    }
                }
                catch (Exception ex)
                {
                    // 启动静默检查不弹窗报错，仅在结果对象记录简要原因
                    fetchError = isStartupSilent ? string.Empty : $"检查更新失败：{ex.Message}";
                }
            }
            else if (manifest != null)
            {
                fetchOk = true;
            }

            // 构建官网首页与下载中心地址（优先远程清单，回退配置默认值）
            string portalUrl = !string.IsNullOrWhiteSpace(manifest?.PortalUrl)
                ? manifest!.PortalUrl.Trim()
                : (options.DefaultPortalUrl ?? string.Empty);
            string downloadsUrl = !string.IsNullOrWhiteSpace(manifest?.DownloadsPageUrl)
                ? manifest!.DownloadsPageUrl.Trim()
                : (options.DefaultDownloadsPageUrl ?? portalUrl);

            // 组装 3 款插件版本矩阵，并将当前运行插件置顶
            var pluginViews = new List<EcosystemPluginViewItem>();
            foreach (var kp in KnownPlugins)
            {
                bool isCurrent = string.Equals(kp.Code, options.CurrentPluginCode, StringComparison.OrdinalIgnoreCase);
                var remote = manifest?.Plugins?.FirstOrDefault(p =>
                    string.Equals(p.PluginCode, kp.Code, StringComparison.OrdinalIgnoreCase));

                string appId = !string.IsNullOrWhiteSpace(remote?.AppId) ? remote!.AppId : kp.AppId;
                string installedVer = DetectInstalledVersion(kp.Code, appId, isCurrent, options.CurrentAssembly);
                string latestVer = NormalizeVersionString(remote?.LatestVersion);
                if (string.IsNullOrWhiteSpace(latestVer) && isCurrent)
                {
                    latestVer = installedVer;
                }

                // 计算三态：未安装 / 发现新版 / 已是最新
                string status;
                if (string.IsNullOrWhiteSpace(installedVer))
                {
                    status = "not_installed";
                }
                else if (!string.IsNullOrWhiteSpace(latestVer) && CompareVersions(latestVer, installedVer) > 0)
                {
                    status = "update_available";
                }
                else
                {
                    status = "installed_latest";
                }

                // 解析下载目标：有直链则用直链，否则回退官网下载页
                string rawDownloadUrl = remote?.DownloadUrl?.Trim() ?? string.Empty;
                bool hasDirect = !string.IsNullOrWhiteSpace(rawDownloadUrl);
                string finalDownloadUrl = hasDirect ? rawDownloadUrl : downloadsUrl;

                pluginViews.Add(new EcosystemPluginViewItem
                {
                    PluginCode = kp.Code,
                    Name = !string.IsNullOrWhiteSpace(remote?.Name) ? remote!.Name : kp.Name,
                    Host = !string.IsNullOrWhiteSpace(remote?.Host) ? remote!.Host : kp.Host,
                    IsCurrent = isCurrent,
                    InstalledVersion = installedVer,
                    LatestVersion = latestVer,
                    Status = status,
                    ReleaseDate = remote?.ReleaseDate ?? string.Empty,
                    FileName = remote?.FileName ?? string.Empty,
                    Size = remote?.Size ?? string.Empty,
                    DownloadUrl = finalDownloadUrl,
                    HasDirectDownload = hasDirect,
                    Changelog = remote?.Changelog ?? new List<string>()
                });
            }

            // 将当前运行插件置顶，其余按固定生态顺序排列
            pluginViews = pluginViews.OrderByDescending(p => p.IsCurrent).ToList();

            // 组装 3 个云端平台卡片与离线二维码 DataURL
            var platformViews = new List<EcosystemPlatformViewItem>();
            foreach (var plat in KnownPlatforms)
            {
                var remote = manifest?.Platforms?.FirstOrDefault(p =>
                    string.Equals(p.Key, plat.Key, StringComparison.OrdinalIgnoreCase));
                string url = !string.IsNullOrWhiteSpace(remote?.Url)
                    ? remote!.Url.Trim()
                    : (options.DefaultPlatformUrls != null && options.DefaultPlatformUrls.TryGetValue(plat.Key, out var dUrl) ? dUrl : string.Empty);
                string qrUrl = !string.IsNullOrWhiteSpace(remote?.QrUrl)
                    ? remote!.QrUrl.Trim()
                    : (options.DefaultPlatformQrUrls != null && options.DefaultPlatformQrUrls.TryGetValue(plat.Key, out var dQr) ? dQr : url);

                platformViews.Add(new EcosystemPlatformViewItem
                {
                    Key = plat.Key,
                    Name = !string.IsNullOrWhiteSpace(remote?.Name) ? remote!.Name : plat.Name,
                    FullName = !string.IsNullOrWhiteSpace(remote?.FullName) ? remote!.FullName : plat.FullName,
                    Desc = !string.IsNullOrWhiteSpace(remote?.Desc) ? remote!.Desc : plat.Desc,
                    Url = url,
                    QrUrl = qrUrl,
                    QrImageDataUrl = GenerateQrDataUrl(qrUrl)
                });
            }

            // 计算当前运行插件是否存在未跳过的新版本以及是否需首次弹窗
            var currentItem = pluginViews.FirstOrDefault(p => p.IsCurrent);
            string currentVer = currentItem?.InstalledVersion ?? string.Empty;
            string currentLatest = currentItem?.LatestVersion ?? currentVer;
            bool isNewer = currentItem != null && currentItem.Status == "update_available";
            bool isSkipped = isNewer && !string.IsNullOrWhiteSpace(state.SkippedVersion) &&
                             CompareVersions(currentLatest, state.SkippedVersion) <= 0;
            bool hasCurrentUpdate = isNewer && !isSkipped;
            bool shouldToast = hasCurrentUpdate &&
                               (string.IsNullOrWhiteSpace(state.NotifiedVersion) ||
                                CompareVersions(currentLatest, state.NotifiedVersion) > 0);

            // 读取当前程序集构建时间
            string buildTime = "-";
            try
            {
                if (options.CurrentAssembly != null && !string.IsNullOrWhiteSpace(options.CurrentAssembly.Location) && File.Exists(options.CurrentAssembly.Location))
                {
                    buildTime = File.GetLastWriteTime(options.CurrentAssembly.Location).ToString("yyyy-MM-dd HH:mm:ss");
                }
            }
            catch { }

            return new EcosystemSnapshotDto
            {
                CurrentPluginCode = options.CurrentPluginCode,
                CurrentPluginName = options.CurrentPluginName,
                CurrentVersion = currentVer,
                BuildTime = buildTime,
                HostVersion = options.HostVersion,
                UserDataDirectory = options.UserDataDirectory,
                IsAuthorized = isAuthorized,
                Account = account ?? string.Empty,
                ExpireAtText = expireAtText ?? string.Empty,
                HasCurrentUpdate = hasCurrentUpdate,
                CurrentLatestVersion = currentLatest,
                CurrentReleaseNotes = currentItem?.Changelog ?? new List<string>(),
                CurrentDownloadUrl = currentItem?.DownloadUrl ?? downloadsUrl,
                ShouldShowStartupToast = shouldToast,
                LastCheckedText = state.LastCheckedUtc.HasValue
                    ? state.LastCheckedUtc.Value.ToLocalTime().ToString("yyyy-MM-dd HH:mm:ss")
                    : "尚未检查",
                RemoteFetchOk = fetchOk,
                RemoteFetchError = fetchError,
                PortalUrl = portalUrl,
                DownloadsPageUrl = downloadsUrl,
                SupportPhone = options.SupportPhone ?? string.Empty,
                SupportWechat = options.SupportWechat ?? string.Empty,
                SupportEmail = options.SupportEmail ?? string.Empty,
                SupportWorkHours = options.SupportWorkHours ?? string.Empty,
                Plugins = pluginViews,
                Platforms = platformViews
            };
        }
    }
}
