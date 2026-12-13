using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using QRCoder;

namespace ExcelAddInDemo.Auth
{
    /// <summary>
    /// 桌面插件统一微信 Native 扫码续费弹窗（WebView2 现代界面，支持 1个月 / 1年 / 3年，支付后自动刷新租约解锁）
    /// </summary>
    internal sealed class PluginPayDialog : Form
    {
        private static readonly HttpClient Http = new HttpClient { Timeout = TimeSpan.FromSeconds(15) };
        private static readonly JsonSerializerOptions JsonOpts = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true,
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase
        };

        private readonly string _mallBaseUrl;
        private readonly string _jwtToken;
        private readonly string _pluginCode;
        private readonly string _account;
        private readonly string _reasonTip;
        private readonly Func<Task<bool>> _onPaidRefreshLeaseAsync;

        private readonly WebView2 _webView;
        private readonly System.Windows.Forms.Timer _pollTimer;
        private readonly System.Windows.Forms.Timer _countdownTimer;

        private List<PlanItem> _plans = new List<PlanItem>();
        private PlanItem? _selectedPlan;
        private string _currentOrderId = string.Empty;
        private string _currentOrderNo = string.Empty;
        private int _remainingSeconds;
        private bool _isBusy;
        private bool _isPaidUnlocked;
        private bool _isWebViewReady;
        private bool _hasCreatedOrder;
        private bool _pendingCloseSent;

        public bool PaidUnlocked => _isPaidUnlocked;

        private sealed class PlanItem
        {
            public string Id { get; set; } = string.Empty;
            public string PlanCode { get; set; } = string.Empty;
            public string Name { get; set; } = string.Empty;
            public string DurationLabel { get; set; } = string.Empty;
            public decimal Price { get; set; }
        }

        private sealed class CreateOrderResult
        {
            public string OrderId { get; set; } = string.Empty;
            public string OrderNo { get; set; } = string.Empty;
            public string PlanName { get; set; } = string.Empty;
            public decimal Amount { get; set; }
            public string CodeUrl { get; set; } = string.Empty;
            public int ExpireSeconds { get; set; } = 300;
        }

        private sealed class OrderStatusResult
        {
            public bool Paid { get; set; }
            public DateTime? NewExpireAt { get; set; }
            public string Message { get; set; } = string.Empty;
        }

        /// <summary>
        /// 弹出扫码支付窗口并在支付成功后自动刷新租约；返回 true 表示已成功解锁
        /// </summary>
        public static bool ShowAndAwaitUnlock(string reasonTip)
        {
            if (!PluginAuthService.Instance.TryGetPaymentContext(
                out string mallBaseUrl,
                out string jwtToken,
                out string pluginCode,
                out string account))
            {
                MessageBox.Show(
                    "请先登录账号后再进行购买或续费，支付订单将自动同步至「库存直通车商城-我的订单」。",
                    "请先登录",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return false;
            }

            using var dlg = new PluginPayDialog(
                mallBaseUrl,
                jwtToken,
                pluginCode,
                account,
                reasonTip,
                () => PluginAuthService.Instance.ForceRefreshLeaseAsync());
            dlg.ShowDialog();
            return dlg.PaidUnlocked;
        }

        private PluginPayDialog(
            string mallBaseUrl,
            string jwtToken,
            string pluginCode,
            string account,
            string reasonTip,
            Func<Task<bool>> onPaidRefreshLeaseAsync)
        {
            _mallBaseUrl = mallBaseUrl.TrimEnd('/');
            _jwtToken = jwtToken;
            _pluginCode = pluginCode;
            _account = account;
            _reasonTip = string.IsNullOrWhiteSpace(reasonTip)
                ? "试用额度已用完或授权已到期，请选择套餐微信扫码开通，支付后立即自动解锁。"
                : reasonTip;
            _onPaidRefreshLeaseAsync = onPaidRefreshLeaseAsync;

            Text = "开通/续费正式授权 - 微信扫码支付";
            AutoScaleMode = AutoScaleMode.Dpi;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowIcon = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(520, 620);
            BackColor = Color.FromArgb(240, 242, 245);
            DoubleBuffered = true;

            // 支持 ESC 快捷关闭
            KeyPreview = true;
            KeyDown += (_, e) =>
            {
                if (e.KeyCode == Keys.Escape)
                {
                    e.Handled = true;
                    DialogResult = _isPaidUnlocked ? DialogResult.OK : DialogResult.Cancel;
                    Close();
                }
            };

            _webView = new WebView2
            {
                Dock = DockStyle.Fill,
                DefaultBackgroundColor = Color.FromArgb(240, 242, 245)
            };
            Controls.Add(_webView);

            _pollTimer = new System.Windows.Forms.Timer { Interval = 2000 };
            _pollTimer.Tick += async (_, _) => await PollOrderStatusAsync(false);

            _countdownTimer = new System.Windows.Forms.Timer { Interval = 1000 };
            _countdownTimer.Tick += (_, _) =>
            {
                if (_remainingSeconds > 0)
                {
                    _remainingSeconds--;
                    PostToWeb(new { type = "COUNTDOWN", remainingSeconds = _remainingSeconds });
                }
                else
                {
                    _countdownTimer.Stop();
                    _pollTimer.Stop();
                    PostToWeb(new { type = "QR_EXPIRED", text = "二维码已过期，请点击刷新重新生成" });
                }
            };

            Load += OnFormLoadAsync;
            FormClosing += (_, _) =>
            {
                _pollTimer.Stop();
                _countdownTimer.Stop();
                TriggerClosePendingOrdersIfNeeded();
            };
        }

        private async void OnFormLoadAsync(object? sender, EventArgs e)
        {
            try
            {
                string userDataFolder = Tool.GetWebView2UserDataFolder();
                Directory.CreateDirectory(userDataFolder);
                var env = await CoreWebView2Environment.CreateAsync(null, userDataFolder);
                await _webView.EnsureCoreWebView2Async(env);
                if (IsDisposed || _webView.CoreWebView2 == null) return;

                var settings = _webView.CoreWebView2.Settings;
                settings.AreDefaultContextMenusEnabled = false;
                settings.AreDevToolsEnabled = false;
                settings.IsZoomControlEnabled = false;
                settings.IsStatusBarEnabled = false;

                _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;
                _isWebViewReady = true;

                string htmlPath = ResolvePayHtmlPath();
                if (!File.Exists(htmlPath))
                {
                    MessageBox.Show($"未找到支付前端页面：{htmlPath}", "系统提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    Close();
                    return;
                }

                string resDir = Path.GetDirectoryName(htmlPath) ?? AppDomain.CurrentDomain.BaseDirectory;
                _webView.CoreWebView2.SetVirtualHostNameToFolderMapping(
                    "xingrenquote.local", resDir, CoreWebView2HostResourceAccessKind.Allow);
                _webView.CoreWebView2.Navigate($"https://xingrenquote.local/{Path.GetFileName(htmlPath)}");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"初始化扫码支付窗口失败: {ex.Message}", "系统提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                Close();
            }
        }

        private static string ResolvePayHtmlPath()
        {
            var candidates = new List<string>();

            // 1. 优先从 Excel-DNA XLL 所在目录查找（Excel 打包运行环境下 Assembly.Location 为空字符串）
            try
            {
                string xllPath = ExcelDna.Integration.ExcelDnaUtil.XllPath;
                if (!string.IsNullOrWhiteSpace(xllPath))
                {
                    string? xllDir = Path.GetDirectoryName(xllPath);
                    if (!string.IsNullOrWhiteSpace(xllDir))
                    {
                        candidates.Add(Path.Combine(xllDir, "Resources", "plugin_pay.html"));
                    }
                }
            }
            catch { }

            // 2. AppDomain.BaseDirectory
            if (!string.IsNullOrWhiteSpace(AppDomain.CurrentDomain.BaseDirectory))
            {
                candidates.Add(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Resources", "plugin_pay.html"));
            }

            // 3. 程序集物理路径（仅在非内存加载且非空时调用 Path.GetDirectoryName，避免 .NET 4.8 抛路径形式不合法）
            try
            {
                string asmLoc = typeof(PluginPayDialog).Assembly.Location;
                if (!string.IsNullOrWhiteSpace(asmLoc))
                {
                    string? asmDir = Path.GetDirectoryName(asmLoc);
                    if (!string.IsNullOrWhiteSpace(asmDir))
                    {
                        candidates.Add(Path.Combine(asmDir, "Resources", "plugin_pay.html"));
                    }
                }
            }
            catch { }

            // 4. 当前工作目录及开发期源码兜底
            try
            {
                string cwd = Directory.GetCurrentDirectory();
                if (!string.IsNullOrWhiteSpace(cwd))
                {
                    candidates.Add(Path.Combine(cwd, "Resources", "plugin_pay.html"));
                }
            }
            catch { }

            candidates.Add(@"E:\Ace\excel-ct-tools\Resources\plugin_pay.html");

            foreach (var p in candidates)
            {
                if (!string.IsNullOrWhiteSpace(p) && File.Exists(p))
                {
                    return p;
                }
            }
            return candidates.Count > 0 ? candidates[0] : string.Empty;
        }

        private async void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                string raw = e.TryGetWebMessageAsString();
                if (string.IsNullOrWhiteSpace(raw)) return;

                using var doc = JsonDocument.Parse(raw);
                var root = doc.RootElement;
                string action = root.TryGetProperty("action", out var actEl) ? (actEl.GetString() ?? string.Empty) : string.Empty;

                switch (action.ToUpperInvariant())
                {
                    case "READY":
                        PostToWeb(new
                        {
                            type = "INIT",
                            account = _account,
                            pluginCode = _pluginCode,
                            reasonTip = _reasonTip
                        });
                        await LoadPlansAsync();
                        break;

                    case "SELECT_PLAN":
                        if (root.TryGetProperty("planId", out var pidEl))
                        {
                            string planId = pidEl.GetString() ?? string.Empty;
                            var target = _plans.Find(p => string.Equals(p.Id, planId, StringComparison.OrdinalIgnoreCase));
                            if (target != null)
                            {
                                await SelectPlanAsync(target);
                            }
                        }
                        break;

                    case "REFRESH_QR":
                        if (_selectedPlan != null && !_isBusy && !_isPaidUnlocked)
                        {
                            await CreateOrderAndShowQrAsync(_selectedPlan);
                        }
                        break;

                    case "CHECK_NOW":
                        await PollOrderStatusAsync(true);
                        break;

                    case "CLOSE":
                        DialogResult = _isPaidUnlocked ? DialogResult.OK : DialogResult.Cancel;
                        Close();
                        break;

                    case "OPEN_ORDER":
                        OpenMallOrderInBrowser(_currentOrderId);
                        break;
                }
            }
            catch
            {
                // 忽略异常前端消息
            }
        }

        private void PostToWeb(object payload)
        {
            if (!_isWebViewReady || IsDisposed || _webView.CoreWebView2 == null) return;
            try
            {
                string json = JsonSerializer.Serialize(payload, JsonOpts);
                if (InvokeRequired)
                {
                    BeginInvoke(new Action(() =>
                    {
                        if (!IsDisposed && _webView.CoreWebView2 != null)
                        {
                            _webView.CoreWebView2.PostWebMessageAsJson(json);
                        }
                    }));
                }
                else
                {
                    _webView.CoreWebView2.PostWebMessageAsJson(json);
                }
            }
            catch
            {
                // 窗体销毁期间静默忽略
            }
        }

        private async Task LoadPlansAsync()
        {
            try
            {
                string url = $"{_mallBaseUrl}/api/api/PluginOrder/Plans?pluginCode={Uri.EscapeDataString(_pluginCode)}";
                using var req = new HttpRequestMessage(HttpMethod.Get, url);
                req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", _jwtToken);
                using var resp = await Http.SendAsync(req);
                string body = await resp.Content.ReadAsStringAsync();

                if (!resp.IsSuccessStatusCode)
                {
                    PostToWeb(new { type = "STATUS_MSG", text = $"加载套餐失败: {ExtractError(body)}", isError = true });
                    return;
                }

                var list = UnwrapData<List<PlanItem>>(body) ?? new List<PlanItem>();
                _plans = list;
                if (_plans.Count == 0)
                {
                    PostToWeb(new { type = "STATUS_MSG", text = "暂无可售套餐，请联系管理员配置 PluginPlan", isError = true });
                    return;
                }

                PostToWeb(new { type = "PLANS", plans = _plans });
                await SelectPlanAsync(_plans[0]);
            }
            catch (Exception ex)
            {
                PostToWeb(new { type = "STATUS_MSG", text = $"网络异常: {ex.Message}", isError = true });
            }
        }

        private async Task SelectPlanAsync(PlanItem plan)
        {
            if (_isBusy || _isPaidUnlocked) return;
            _selectedPlan = plan;
            await CreateOrderAndShowQrAsync(plan);
        }

        private async Task CreateOrderAndShowQrAsync(PlanItem plan)
        {
            if (_isBusy) return;
            _isBusy = true;
            _pollTimer.Stop();
            _countdownTimer.Stop();

            PostToWeb(new
            {
                type = "LOADING_QR",
                planId = plan.Id,
                text = $"正在生成【{plan.DurationLabel}】微信收款二维码..."
            });

            try
            {
                string url = $"{_mallBaseUrl}/api/api/PluginOrder/Create";
                string json = JsonSerializer.Serialize(new { planId = plan.Id });
                using var req = new HttpRequestMessage(HttpMethod.Post, url)
                {
                    Content = new StringContent(json, Encoding.UTF8, "application/json")
                };
                req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", _jwtToken);

                using var resp = await Http.SendAsync(req);
                string body = await resp.Content.ReadAsStringAsync();
                if (!resp.IsSuccessStatusCode)
                {
                    PostToWeb(new { type = "STATUS_MSG", text = $"生成二维码失败: {ExtractError(body)}", isError = true });
                    return;
                }

                var result = UnwrapData<CreateOrderResult>(body);
                if (result == null || string.IsNullOrWhiteSpace(result.CodeUrl))
                {
                    PostToWeb(new { type = "STATUS_MSG", text = "未获取到有效微信二维码链接，请重试", isError = true });
                    return;
                }

                _currentOrderId = result.OrderId;
                _currentOrderNo = result.OrderNo;
                _hasCreatedOrder = true;
                _remainingSeconds = result.ExpireSeconds > 0 ? result.ExpireSeconds : 300;

                // 使用 QRCoder 生成无 GDI 句柄泄漏的 PNG Base64
                string qrDataUrl;
                using (var qrGenerator = new QRCodeGenerator())
                using (var qrData = qrGenerator.CreateQrCode(result.CodeUrl, QRCodeGenerator.ECCLevel.M))
                using (var pngQr = new PngByteQRCode(qrData))
                {
                    byte[] bytes = pngQr.GetGraphic(8);
                    qrDataUrl = "data:image/png;base64," + Convert.ToBase64String(bytes);
                }

                PostToWeb(new
                {
                    type = "QR_READY",
                    planId = plan.Id,
                    orderNo = _currentOrderNo,
                    amount = result.Amount.ToString("0.00"),
                    durationLabel = plan.DurationLabel,
                    qrDataUrl,
                    expireSeconds = _remainingSeconds
                });

                _countdownTimer.Start();
                _pollTimer.Start();
            }
            catch (Exception ex)
            {
                PostToWeb(new { type = "STATUS_MSG", text = $"下单异常: {ex.Message}", isError = true });
            }
            finally
            {
                _isBusy = false;
            }
        }

        private async Task PollOrderStatusAsync(bool manualTrigger)
        {
            if (string.IsNullOrWhiteSpace(_currentOrderId) || _isPaidUnlocked) return;

            try
            {
                string url = $"{_mallBaseUrl}/api/api/PluginOrder/Status?orderId={Uri.EscapeDataString(_currentOrderId)}";
                using var req = new HttpRequestMessage(HttpMethod.Get, url);
                req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", _jwtToken);
                using var resp = await Http.SendAsync(req);
                string body = await resp.Content.ReadAsStringAsync();
                if (!resp.IsSuccessStatusCode) return;

                var status = UnwrapData<OrderStatusResult>(body);
                if (status != null && status.Paid)
                {
                    _pollTimer.Stop();
                    _countdownTimer.Stop();
                    _isPaidUnlocked = true;

                    PostToWeb(new { type = "PAID_UNLOCKING", text = "支付成功！正在刷新本地授权并解锁功能..." });

                    await _onPaidRefreshLeaseAsync();

                    string expireText = status.NewExpireAt.HasValue
                        ? status.NewExpireAt.Value.ToString("yyyy-MM-dd HH:mm")
                        : "已续期生效";

                    PostToWeb(new
                    {
                        type = "PAID_SUCCESS",
                        orderNo = _currentOrderNo,
                        expireText
                    });
                }
                else if (manualTrigger)
                {
                    PostToWeb(new { type = "STATUS_MSG", text = "暂未收到付款确认，请确认微信支付完成后再试", isError = false });
                }
            }
            catch
            {
                // 静默忽略单次轮询网络抖动
            }
        }

        private void TriggerClosePendingOrdersIfNeeded()
        {
            if (!_hasCreatedOrder || _isPaidUnlocked || _pendingCloseSent) return;
            _pendingCloseSent = true;

            string baseUrl = _mallBaseUrl;
            string token = _jwtToken;
            string pluginCode = _pluginCode;

            _ = Task.Run(async () =>
            {
                try
                {
                    using var cts = new System.Threading.CancellationTokenSource(TimeSpan.FromSeconds(5));
                    string url = $"{baseUrl}/api/api/PluginOrder/ClosePending";
                    string json = JsonSerializer.Serialize(new { pluginCode });
                    using var req = new HttpRequestMessage(HttpMethod.Post, url)
                    {
                        Content = new StringContent(json, Encoding.UTF8, "application/json")
                    };
                    req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
                    using var _ = await Http.SendAsync(req, cts.Token);
                }
                catch
                {
                    // 关闭弹窗时静默忽略网络异常，不阻塞关闭体验
                }
            });
        }

        private static void OpenMallOrderInBrowser(string orderId)
        {
            try
            {
                string url = string.IsNullOrWhiteSpace(orderId)
                    ? "https://mall.xingren.online/orders"
                    : $"https://mall.xingren.online/orders/{Uri.EscapeDataString(orderId)}";
                System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                {
                    FileName = url,
                    UseShellExecute = true
                });
            }
            catch (Exception ex)
            {
                MessageBox.Show($"打开商城订单页失败: {ex.Message}", "系统提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private static T? UnwrapData<T>(string rawJson)
        {
            using var doc = JsonDocument.Parse(rawJson);
            var root = doc.RootElement;
            if (root.ValueKind == JsonValueKind.Object && root.TryGetProperty("data", out var dataElem))
            {
                return JsonSerializer.Deserialize<T>(dataElem.GetRawText(), JsonOpts);
            }
            return JsonSerializer.Deserialize<T>(rawJson, JsonOpts);
        }

        private static string ExtractError(string rawBody)
        {
            if (string.IsNullOrWhiteSpace(rawBody)) return "服务异常";
            try
            {
                using var doc = JsonDocument.Parse(rawBody);
                if (doc.RootElement.ValueKind == JsonValueKind.Object)
                {
                    if (doc.RootElement.TryGetProperty("message", out var m)) return m.GetString() ?? rawBody;
                    if (doc.RootElement.TryGetProperty("msg", out var m2)) return m2.GetString() ?? rawBody;
                }
            }
            catch { }
            return rawBody.Length > 80 ? rawBody.Substring(0, 80) : rawBody;
        }
    }
}
