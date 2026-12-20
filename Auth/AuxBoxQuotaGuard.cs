using System;
using System.Drawing;
using System.Windows.Forms;

namespace ExcelAddInDemo.Auth
{
    /// <summary>
    /// 辅材壳体填写（excel_auto_aux_box）统一权限与每日试用额度守卫
    /// 对齐 CAD 端 DdoorQuotaGuard，正式授权离线放行，未开通每日默认 10 次（可后台配置）
    /// </summary>
    internal static class AuxBoxQuotaGuard
    {
        // 主题绿蓝配色与计量单位常量 --硬编码: 主题色与提示文案--
        private static readonly Color PrimaryColor = ColorTranslator.FromHtml("#009688");
        private static readonly Color PrimaryDarkColor = ColorTranslator.FromHtml("#00796B");
        private static readonly Color SoftBgColor = ColorTranslator.FromHtml("#E0F2F1");
        private static readonly Color BorderColor = ColorTranslator.FromHtml("#B2DFDB");
        private const string UnitLabel = "次";

        /// <summary>
        /// 前置权限与当日额度核验（不扣次；正式授权离线放行，0 额度或禁用提前弹窗拦截）
        /// </summary>
        public static bool TryPrepareQuota(out PluginModuleQuotaDto? quota, out string blockMessage)
        {
            // 初始化输出参数
            quota = null;
            blockMessage = string.Empty;

            try
            {
                // 拉取最新模块权限与当日额度（已开通正式模块直接本地离线放行）
                quota = PluginModuleQuotaClient.Instance.GetQuotaStatusForCheck(
                    PluginModuleQuotaClient.ModuleCodeExcelAutoAuxBox);

                if (quota != null && quota.IsAuthorized)
                    return true;

                // 后台禁用试用或当日剩余次数归零时提前弹出扫码付费解锁窗
                if (quota != null && (quota.TrialDisabled || quota.RemainingToday <= 0))
                {
                    blockMessage = ResolveExceedMessage(quota, string.Empty);
                    if (ShowQuotaExceededDialog(quota, blockMessage))
                    {
                        quota = PluginModuleQuotaClient.Instance.GetQuotaStatusForCheck(
                            PluginModuleQuotaClient.ModuleCodeExcelAutoAuxBox);
                        blockMessage = string.Empty;
                        return true;
                    }
                    return false;
                }
                return true;
            }
            catch (PluginModuleQuotaExceededException qex)
            {
                // 收到 402 超限响应时弹出扫码付费解锁窗（不吊销本地登录态）
                blockMessage = ResolveExceedMessage(qex.Quota, qex.Message);
                if (ShowQuotaExceededDialog(qex.Quota, blockMessage))
                {
                    quota = PluginModuleQuotaClient.Instance.GetQuotaStatusForCheck(
                        PluginModuleQuotaClient.ModuleCodeExcelAutoAuxBox);
                    blockMessage = string.Empty;
                    return true;
                }
                return false;
            }
            catch (UnauthorizedAccessException uex)
            {
                // 未登录或授权失效时返回提示消息（登录引导已在底层触发）
                blockMessage = string.IsNullOrWhiteSpace(uex.Message) ? "请先登录并激活鑫壬报价授权。" : uex.Message;
                return false;
            }
            catch (Exception ex)
            {
                // 试用用户断网或服务不可达时拦截并提示需联网核验
                blockMessage = $"试用模式需联网核验当日剩余次数，请检查网络连接后重试（{ex.Message}）。";
                MessageBox.Show(blockMessage, "试用核验提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
        }

        /// <summary>
        /// 单次辅材壳体填写原子扣减（扣 1 次，仅在实际写入前调用）
        /// </summary>
        public static bool TryConsumeSingle(string actionName, PluginModuleQuotaDto? quota, out string blockMessage)
        {
            // 初始化输出提示
            blockMessage = string.Empty;

            // 正式授权用户不限次且无需联网扣减
            if (quota != null && quota.IsAuthorized)
                return true;

            try
            {
                // 向服务端发起单次原子扣减，成功后再由调用方写入工作表
                PluginModuleQuotaClient.Instance.Consume(
                    PluginModuleQuotaClient.ModuleCodeExcelAutoAuxBox,
                    actionName,
                    1);
                return true;
            }
            catch (PluginModuleQuotaExceededException qex)
            {
                // 额度已耗尽或禁用时弹出扫码付费解锁窗，支付成功后直接放行本次写入
                blockMessage = ResolveExceedMessage(qex.Quota, qex.Message);
                if (ShowQuotaExceededDialog(qex.Quota, blockMessage))
                {
                    blockMessage = string.Empty;
                    return true;
                }
                return false;
            }
            catch (UnauthorizedAccessException uex)
            {
                // 登录态失效时返回提示消息并中止写入
                blockMessage = string.IsNullOrWhiteSpace(uex.Message) ? "授权已失效，请重新登录。" : uex.Message;
                return false;
            }
            catch (Exception ex)
            {
                // 网络异常导致无法完成扣次记账时中止写入
                blockMessage = $"无法连接服务核验试用次数，本次填写已取消（{ex.Message}）。";
                MessageBox.Show(blockMessage, "试用扣次提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }
        }

        /// <summary>
        /// 组合执行前置核验与单次原子扣减（供各类填写执行入口统一调用）
        /// </summary>
        public static bool TryPrepareAndConsumeSingle(string actionName, out string blockMessage)
        {
            // 先核验额度与授权，通过后再扣减 1 次
            if (!TryPrepareQuota(out var quota, out blockMessage))
                return false;

            return TryConsumeSingle(actionName, quota, out blockMessage);
        }

        /// <summary>
        /// 弹出微信 Native 扫码续费弹窗（支持 1个月/1年/3年），支付成功后自动刷新租约解锁；返回 true 表示已解锁
        /// </summary>
        public static bool ShowQuotaExceededDialog(PluginModuleQuotaDto? quota, string customMessage = "")
        {
            string mainTip = ResolveExceedMessage(quota, customMessage);
            try
            {
                return PluginPayDialog.ShowAndAwaitUnlock(mainTip);
            }
            catch
            {
                // 弹窗构建异常时兜底使用原生 MessageBox 提示
                MessageBox.Show(
                    mainTip,
                    "辅材壳体填写试用提示",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return false;
            }
        }

        private static void _UnusedLegacyDialogPlaceholder(PluginModuleQuotaDto? quota, string customMessage = "")
        {
            try
            {
                // 读取账号与插件编码信息供用户复制联系客服
                bool disabled = quota != null && quota.TrialDisabled;
                string title = disabled
                    ? $"「{PluginModuleQuotaClient.ModuleNameExcelAutoAuxBox}」试用权限未开启"
                    : $"今日「{PluginModuleQuotaClient.ModuleNameExcelAutoAuxBox}」试用额度已用完";
                string mainTip = ResolveExceedMessage(quota, customMessage);

                string accountText = string.IsNullOrWhiteSpace(PluginAuthService.Instance.CurrentAccount)
                    ? "未获取"
                    : PluginAuthService.Instance.CurrentAccount;
                string pluginText = "EXCEL_CT"; // --硬编码: 默认插件编码--
                try
                {
                    string cfgCode = PluginAuthService.Instance.GetAuthConfig().PluginCode;
                    if (!string.IsNullOrWhiteSpace(cfgCode)) pluginText = cfgCode;
                }
                catch { }

                // 构建轻量级 WinForms 引导弹窗
                using var form = new Form
                {
                    Text = title,
                    ClientSize = new Size(440, 320),
                    FormBorderStyle = FormBorderStyle.FixedDialog,
                    StartPosition = FormStartPosition.CenterScreen,
                    MaximizeBox = false,
                    MinimizeBox = false,
                    ShowInTaskbar = false,
                    BackColor = Color.White,
                    // 不使用系统级全局 TopMost，依托 Excel Owner 浮于 Excel 之上且失焦时不遮挡其他应用
                    TopMost = false
                };

                // 顶部绿蓝主题横幅
                var header = new Panel
                {
                    Dock = DockStyle.Top,
                    Height = 68,
                    BackColor = PrimaryColor,
                    Padding = new Padding(18, 12, 18, 10)
                };
                header.Controls.Add(new Label
                {
                    Text = $"正式授权可解锁「{PluginModuleQuotaClient.ModuleNameExcelAutoAuxBox}」不限次数使用",
                    ForeColor = Color.FromArgb(224, 242, 241),
                    Font = new Font("Microsoft YaHei UI", 9F),
                    Dock = DockStyle.Bottom,
                    Height = 20
                });
                header.Controls.Add(new Label
                {
                    Text = title,
                    ForeColor = Color.White,
                    Font = new Font("Microsoft YaHei UI", 11.5F, FontStyle.Bold),
                    Dock = DockStyle.Top,
                    Height = 26
                });

                // 正文说明文本
                var tipLabel = new Label
                {
                    Text = mainTip,
                    Location = new Point(20, 82),
                    Size = new Size(400, 48),
                    Font = new Font("Microsoft YaHei UI", 9.5F),
                    ForeColor = Color.FromArgb(30, 41, 59)
                };

                // 额度与账号信息摘要卡片
                string quotaText = quota == null
                    ? "已达到每日试用上限"
                    : (disabled ? "管理员暂未开放每日免费试用" : $"已用 {quota.UsedToday}/{quota.DailyLimit} {UnitLabel}（剩余 {Math.Max(0, quota.RemainingToday)} {UnitLabel}）");
                string resetText = string.IsNullOrWhiteSpace(quota?.ResetAt) ? "次日 00:00" : quota!.ResetAt;

                var card = new Panel
                {
                    Location = new Point(20, 138),
                    Size = new Size(400, 114),
                    BackColor = SoftBgColor,
                    BorderStyle = BorderStyle.FixedSingle
                };
                card.Controls.Add(new Label
                {
                    Text = $"模块编码：{PluginModuleQuotaClient.ModuleCodeExcelAutoAuxBox}\r\n" +
                           $"当前账号：{accountText}（{pluginText}）\r\n" +
                           $"今日额度：{quotaText}\r\n" +
                           $"重置时间：{resetText}",
                    Location = new Point(12, 10),
                    Size = new Size(376, 94),
                    Font = new Font("Microsoft YaHei UI", 9F),
                    ForeColor = PrimaryDarkColor
                });

                // 底部按钮行：复制账号信息 + 知道了
                var copyTipLabel = new Label
                {
                    Text = string.Empty,
                    Location = new Point(20, 274),
                    Size = new Size(140, 24),
                    Font = new Font("Microsoft YaHei UI", 8.5F),
                    ForeColor = PrimaryDarkColor
                };

                var btnCopy = new Button
                {
                    Text = "复制账号信息",
                    Location = new Point(194, 268),
                    Size = new Size(120, 32),
                    FlatStyle = FlatStyle.Flat,
                    BackColor = Color.White,
                    ForeColor = PrimaryDarkColor,
                    Font = new Font("Microsoft YaHei UI", 9F)
                };
                btnCopy.FlatAppearance.BorderColor = BorderColor;
                btnCopy.Click += (_, _) =>
                {
                    try
                    {
                        // 复制账号与模块编码到剪贴板方便发给客服开通
                        Clipboard.SetText($"账号: {accountText}\r\n插件: {pluginText}\r\n模块: {PluginModuleQuotaClient.ModuleCodeExcelAutoAuxBox}");
                        copyTipLabel.Text = "已复制到剪贴板";
                    }
                    catch { }
                };

                var btnOk = new Button
                {
                    Text = "知道了",
                    Location = new Point(324, 268),
                    Size = new Size(96, 32),
                    FlatStyle = FlatStyle.Flat,
                    BackColor = PrimaryColor,
                    ForeColor = Color.White,
                    Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold),
                    DialogResult = DialogResult.OK
                };
                btnOk.FlatAppearance.BorderSize = 0;

                // 组装控件并模态展示
                form.Controls.Add(header);
                form.Controls.Add(tipLabel);
                form.Controls.Add(card);
                form.Controls.Add(copyTipLabel);
                form.Controls.Add(btnCopy);
                form.Controls.Add(btnOk);
                form.AcceptButton = btnOk;
                // 获取当前活动 Excel 主窗口句柄并作为 Owner 模态展示
                IntPtr excelHwnd = ExcelDnaSafeAccessor.GetWindowHandle();
                if (excelHwnd != IntPtr.Zero)
                {
                    // 依托 Excel Owner 模态弹出，失焦随 Excel 退后
                    form.ShowDialog(new ExcelServices.ExcelWin32Window(excelHwnd));
                }
                else
                {
                    // 无有效主句柄时降级默认模态显示
                    form.ShowDialog();
                }
            }
            catch
            {
                // 弹窗构建异常时兜底使用原生 MessageBox 提示
                MessageBox.Show(
                    ResolveExceedMessage(quota, customMessage),
                    "辅材壳体填写试用提示",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
        }

        /// <summary>
        /// 组装友好的超限或试用禁用说明文本
        /// </summary>
        private static string ResolveExceedMessage(PluginModuleQuotaDto? quota, string customMessage)
        {
            // 优先使用服务端下发提示或自定义异常信息
            if (!string.IsNullOrWhiteSpace(customMessage))
                return customMessage;
            if (!string.IsNullOrWhiteSpace(quota?.UpgradeTip))
                return quota!.UpgradeTip;

            if (quota != null && quota.TrialDisabled)
                return $"当前账号暂未开放「{PluginModuleQuotaClient.ModuleNameExcelAutoAuxBox}」每日免费试用，请联系管理员开通正式模块权限。";

            return $"今日「{PluginModuleQuotaClient.ModuleNameExcelAutoAuxBox}」免费试用额度已用完，请联系客服开通正式模块解锁不限次使用。";
        }
    }
}
