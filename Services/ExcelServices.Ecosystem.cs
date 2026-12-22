using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelAddInDemo.Forms;
using ExcelAddInDemo.Services;
using ExcelDna.Integration;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 核心业务服务分部类：三端插件生态版本检查、平台直达与关于窗体管理
    /// 遵循规范：所有业务与配置聚合均归口 ExcelServices，窗体类仅负责视图呈现
    /// </summary>
    public static partial class ExcelServices
    {
        // 记录当前运行插件是否存在未跳过的远程新版本
        private static bool _hasPendingPluginUpdate;

        // 记录待提醒的远程最新版本号
        private static string _pendingUpdateVersion = string.Empty;

        // 防止单次会话内并发重复启动后台检查
        private static bool _ecosystemCheckStarted;

        // 缓存「关于与更新」非模态单例窗体引用，供 ShowModelessForm 托管 Owner 句柄与回收
        private static AboutEcosystemForm? _aboutEcosystemForm;

        /// <summary>
        /// 只读属性：当前 XR成套报价 插件是否检测到未跳过的新版本
        /// </summary>
        public static bool HasPendingPluginUpdate => _hasPendingPluginUpdate;

        /// <summary>
        /// 只读属性：待提醒的最新版本号
        /// </summary>
        public static string PendingUpdateVersion => _pendingUpdateVersion;

        /// <summary>
        /// 从 auth_config.json 构建共享生态服务的宿主配置项（零硬编码）
        /// </summary>
        public static EcosystemHostOptions GetEcosystemOptions()
        {
            // 读取插件授权配置文件（含 releasesManifestUrl 与平台默认地址）
            var cfg = Auth.PluginAuthService.Instance.GetAuthConfig();
            var platformUrls = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                ["xingren_service"] = cfg.PlatformServiceUrl ?? string.Empty,
                ["xingren_mall"] = cfg.PlatformMallUrl ?? string.Empty,
                ["ele_flat"] = cfg.PlatformFlatUrl ?? string.Empty
            };
            var platformQrUrls = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                ["xingren_service"] = cfg.PlatformServiceQrUrl ?? string.Empty,
                ["xingren_mall"] = cfg.PlatformMallQrUrl ?? string.Empty,
                ["ele_flat"] = cfg.PlatformFlatQrUrl ?? string.Empty
            };

            return new EcosystemHostOptions
            {
                CurrentPluginCode = string.IsNullOrWhiteSpace(cfg.PluginCode) ? "EXCEL_CT" : cfg.PluginCode,
                CurrentPluginName = "XR成套报价",
                CurrentAssembly = typeof(ExcelServices).Assembly,
                HostVersion = Environment.Is64BitProcess ? "Microsoft Excel (64位)" : "Microsoft Excel (32位)",
                UserDataDirectory = Tool.GetUserDataDirectory(),
                StateFilePath = Tool.GetUserDataDirectory("update_state.json"),
                ReleasesManifestUrl = cfg.ReleasesManifestUrl ?? string.Empty,
                DefaultPortalUrl = cfg.PortalUrl ?? string.Empty,
                DefaultDownloadsPageUrl = cfg.DownloadsPageUrl ?? string.Empty,
                DefaultPlatformUrls = platformUrls,
                DefaultPlatformQrUrls = platformQrUrls,
                SupportPhone = cfg.SupportPhone ?? string.Empty,
                SupportWechat = cfg.SupportWechat ?? string.Empty,
                SupportEmail = cfg.SupportEmail ?? string.Empty,
                SupportWorkHours = cfg.SupportWorkHours ?? string.Empty
            };
        }

        /// <summary>
        /// 获取当前生态版本与平台快照（供 AboutEcosystemForm 调用）
        /// </summary>
        public static async Task<EcosystemSnapshotDto> GetEcosystemSnapshotAsync(bool forceRemote, bool startupToastMode = false)
        {
            // 读取当前授权会话快照用于关于页展示
            bool isAuth = Auth.PluginAuthService.Instance.IsAuthorized;
            string account = string.Empty;
            string expireText = string.Empty;
            try
            {
                var snap = Auth.PluginAuthService.Instance.GetStatusSnapshot();
                if (snap != null)
                {
                    var t = snap.GetType();
                    account = t.GetProperty("account")?.GetValue(snap) as string ?? string.Empty;
                    expireText = t.GetProperty("expireAtText")?.GetValue(snap) as string ?? string.Empty;
                }
            }
            catch { }

            var opts = GetEcosystemOptions();
            var dto = await PluginEcosystemService.RefreshSnapshotAsync(opts, forceRemote, isStartupSilent: false, isAuth, account, expireText).ConfigureAwait(false);
            dto.StartupToastMode = startupToastMode;

            // 同步刷新 Ribbon 上的“发现新版”红点状态
            _hasPendingPluginUpdate = dto.HasCurrentUpdate;
            _pendingUpdateVersion = dto.HasCurrentUpdate ? dto.CurrentLatestVersion : string.Empty;
            try { ExcelAsyncUtil.QueueAsMacro(RibbonController.InvalidateRibbon); } catch { }
            return dto;
        }

        /// <summary>
        /// 标记跳过指定新版本并立即刷新 Ribbon 提醒状态
        /// </summary>
        public static void SkipEcosystemVersion(string version)
        {
            var opts = GetEcosystemOptions();
            PluginEcosystemService.SkipVersion(opts.StateFilePath, version);
            _hasPendingPluginUpdate = false;
            _pendingUpdateVersion = string.Empty;
            try { ExcelAsyncUtil.QueueAsMacro(RibbonController.InvalidateRibbon); } catch { }
        }

        /// <summary>
        /// 启动后后台异步静默检查一次版本（失败静默不打扰用户）
        /// </summary>
        public static void StartBackgroundVersionCheckAsync()
        {
            if (_ecosystemCheckStarted) return;
            _ecosystemCheckStarted = true;

            Task.Run(async () =>
            {
                try
                {
                    // 延迟 3 秒避开 Excel 启动初始化高峰
                    await Task.Delay(3000).ConfigureAwait(false);
                    var opts = GetEcosystemOptions();
                    var dto = await PluginEcosystemService.RefreshSnapshotAsync(opts, forceRemote: true, isStartupSilent: true).ConfigureAwait(false);

                    // 同步全局更新状态标记并切回 Excel 主线程重绘 Ribbon
                    _hasPendingPluginUpdate = dto.HasCurrentUpdate;
                    _pendingUpdateVersion = dto.HasCurrentUpdate ? dto.CurrentLatestVersion : string.Empty;
                    ExcelAsyncUtil.QueueAsMacro(() =>
                    {
                        RibbonController.InvalidateRibbon();
                        // 仅当当前插件存在新版且尚未弹过首次提示时弹出非模态轻提醒
                        if (dto.ShouldShowStartupToast && !string.IsNullOrWhiteSpace(dto.CurrentLatestVersion))
                        {
                            PluginEcosystemService.MarkNotified(opts.StateFilePath, dto.CurrentLatestVersion);
                            ShowAboutEcosystemDialog(startupToastMode: true);
                        }
                    });
                }
                catch
                {
                    // 启动静默检查异常绝不打扰用户
                }
            });
        }

        /// <summary>
        /// 在系统默认浏览器中打开指定鑫壬云端平台（免授权放行，严格校验官方 HTTPS 白名单）
        /// </summary>
        public static void OpenEcosystemPlatform(string platformKey)
        {
            var opts = GetEcosystemOptions();
            string url = PluginEcosystemService.ResolvePlatformUrl(opts, platformKey);
            if (!PluginEcosystemService.OpenOfficialUrl(url, out string err))
            {
                MessageBox.Show(err, "打开平台失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        /// <summary>
        /// 在 Windows 资源管理器中打开当前插件用户数据目录
        /// </summary>
        public static void OpenPluginUserDataDirectory()
        {
            try
            {
                string dir = Tool.GetUserDataDirectory();
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                Process.Start(new ProcessStartInfo
                {
                    FileName = dir,
                    UseShellExecute = true
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show($"打开数据目录失败：{ex.Message}", "系统提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 打开或置顶非模态「关于与更新 · XR成套报价」WebView2 窗体
        /// </summary>
        public static void ShowAboutEcosystemDialog(bool startupToastMode = false)
        {
            try
            {
                // 记录展示前是否已有存活实例，以便复用时主动推送刷新
                bool wasAlive = _aboutEcosystemForm != null && !_aboutEcosystemForm.IsDisposed;
                // 统一复用 ShowModelessForm 绑定 Excel 主窗口 Owner 句柄并处理僵尸窗体回收
                ShowModelessForm(ref _aboutEcosystemForm, () => new AboutEcosystemForm(startupToastMode));
                if (wasAlive)
                {
                    _aboutEcosystemForm?.RefreshForReopen(startupToastMode);
                }
            }
            catch (Exception ex)
            {
                // 捕获弹窗异常防止击穿 Excel 进程
                MessageBox.Show($"打开关于与更新窗口失败：{ex.Message}", "系统提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
