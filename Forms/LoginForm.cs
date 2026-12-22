using System;
using System.IO;
using System.Drawing;
using System.Text.Json;
using System.Windows.Forms;
using Microsoft.Web.WebView2.WinForms;
using Microsoft.Web.WebView2.Core;
using ExcelAddInDemo.Controllers;

namespace ExcelAddInDemo
{
    /// <summary>
    /// 基于 WebView2 + Vue 3 的用户登录与配置宿主窗口
    /// </summary>
    public class LoginForm : Form
    {
        // 声明 WebView2 浏览器控件实例对象
        private readonly WebView2 _webView;

        // 声明后端 AuthController 身份验证控制器
        private readonly AuthController _authController;

        /// <summary>
        /// 构造函数：初始化窗体与 WebView2 控件属性
        /// </summary>
        public LoginForm()
        {
            // 实例化 Backend 认证控制器对象
            _authController = new AuthController();

            // 实例化 WebView2 嵌入式浏览器控件
            _webView = new WebView2();

            // 设置登录配置窗体的基本属性
            InitializeFormProperties();

            // 初始化 WebView2 控件并加入窗体控件集合
            InitializeWebViewControl();
        }

        /// <summary>
        /// 配置窗体几何参数与外观样式
        /// </summary>
        private void InitializeFormProperties()
        {
            // 设置窗体标题文本（与 CAD 授权中心风格保持一致）
            this.Text = "鑫壬报价 账号登录与授权";

            // 设置紧凑尺寸大小（390x480 像素，适配浅灰授权卡片布局）
            this.ClientSize = new Size(390, 480);

            // 设置窗体在屏幕中央弹出显示
            this.StartPosition = FormStartPosition.CenterScreen;

            // 禁止用户随意调整登录窗口大小
            this.FormBorderStyle = FormBorderStyle.FixedDialog;

            // 隐藏最大化按钮以保证最佳美观度
            this.MaximizeBox = false;

            // 允许显示最小化按钮
            this.MinimizeBox = true;

            // 设置窗体背景颜色为浅灰 #F0F2F5，与 CAD 登录页一致，杜绝加载过程色差闪烁
            this.BackColor = Color.FromArgb(240, 242, 245);
        }

        /// <summary>
        /// 初始化 WebView2 控件布局并设置事件回调
        /// </summary>
        private void InitializeWebViewControl()
        {
            // 设置 WebView2 控件充满整个窗体容器
            _webView.Dock = DockStyle.Fill;

            // 将 WebView2 控件添加至当前窗体的控件列表
            this.Controls.Add(_webView);

            // 注册窗体加载事件以便完成异步 WebView2 环境初始化
            this.Load += OnFormLoadAsync;
        }

        /// <summary>
        /// 窗体加载异步事件：初始化 WebView2 Core 并加载前端 HTML
        /// </summary>
        private async void OnFormLoadAsync(object? sender, EventArgs e)
        {
            try
            {
                // 获取统一归口的本机 WebView2 缓存目录 (%LOCALAPPDATA%\XingRen\XR成套报价)
                string userDataFolder = Tool.GetWebView2UserDataFolder();

                // 创建包含完整读写权限的缓存文件夹目录
                Directory.CreateDirectory(userDataFolder);

                // 创建具有特定用户数据路径的 CoreWebView2Environment 运行环境
                var webViewEnv = await CoreWebView2Environment.CreateAsync(null, userDataFolder);

                // 使用指定的安全环境对象初始化 WebView2 运行环境
                await _webView.EnsureCoreWebView2Async(webViewEnv);

                // 注册监听 Vue 3 前端发出的消息事件回调
                _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;

                // 统一复用工程资源寻址定位 login.html
                string htmlPath = Tool.ResolveHtmlResourcePath("login.html");

                // 导航 WebView2 页面至本地 Vue 3 HTML 文件
                _webView.Source = new Uri(htmlPath);
            }
            catch (Exception ex)
            {
                // 弹出异常错误提示框
                MessageBox.Show($"初始化 WebView2 控件失败: {ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 响应 Vue 3 前端发来的 JSON 消息事件
        /// </summary>
        private async void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                // 双轨安全提取消息文本：优先作为原生 JSON 提取，若为空再尝试字符串
                string messageJson = string.Empty;
                try
                {
                    // 前端传递原生 JS 对象时，直接读取 WebMessageAsJson 属性以防 ArgumentException
                    messageJson = e.WebMessageAsJson;
                }
                catch { }

                // 若原生 JSON 为空，则降级尝试作为纯字符串提取
                if (string.IsNullOrWhiteSpace(messageJson))
                {
                    try
                    {
                        // 提取前端可能传入的纯字符串消息
                        messageJson = e.TryGetWebMessageAsString();
                    }
                    catch { }
                }

                // 校验消息体有效性，若皆为空则直接忽略退出
                if (string.IsNullOrWhiteSpace(messageJson)) return;

                // 使用 JsonDocument 解析 JSON 格式数据
                using var doc = JsonDocument.Parse(messageJson);

                // 获取 RootElement 数据节点
                var root = doc.RootElement;

                // 检查动作类型
                if (!root.TryGetProperty("action", out var actionProp)) return;
                string action = actionProp.GetString() ?? string.Empty;

                // 动作 1：获取当前会话状态与授权快照
                if (action == "getSession")
                {
                    var sessionInfo = _authController.GetCurrentSessionInfo();
                    var authStatus = Auth.PluginAuthService.Instance.GetStatusSnapshot();
                    PostWebMessageSafe(JsonSerializer.Serialize(new { action = "sessionInfo", data = sessionInfo, authStatus = authStatus }));
                    return;
                }

                // 动作 1.1：立即发起后台心跳同步并返回最新授权快照
                if (action == "heartbeatNow")
                {
                    await Auth.PluginAuthService.Instance.HeartbeatOnceAsync();
                    var authStatus = Auth.PluginAuthService.Instance.GetStatusSnapshot();
                    PostWebMessageSafe(JsonSerializer.Serialize(new { action = "heartbeatResult", success = true, authStatus = authStatus }));
                    return;
                }

                // 动作 1.2：关闭登录窗口
                if (action == "closeWindow")
                {
                    SafeInvoke(() => this.Close());
                    return;
                }

                // 动作 1.3：校验官方 HTTPS 白名单并使用默认浏览器打开外链
                if (action == "openUrl")
                {
                    string targetUrl = root.TryGetProperty("url", out var urlProp)
                        ? (urlProp.GetString() ?? string.Empty).Trim() : string.Empty;
                    // 仅放行 https://*.xingren.online 及主域名，防止恶意跳转
                    if (!IsOfficialHttpsUrl(targetUrl, out Uri? parsedUri) || parsedUri == null)
                    {
                        PostWebMessageSafe(JsonSerializer.Serialize(new { action = "openUrlResult", success = false, message = "仅支持打开官方安全链接" }));
                        return;
                    }
                    // 拉起系统默认浏览器访问官方页面
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                    {
                        FileName = parsedUri.AbsoluteUri,
                        UseShellExecute = true
                    });
                    PostWebMessageSafe(JsonSerializer.Serialize(new { action = "openUrlResult", success = true }));
                    return;
                }

                // 动作 1.4：主动拉起微信 Native 扫码购买/续费弹窗
                if (action == "openPay")
                {
                    // 校验是否持有登录 JWT（允许已登录但租约刚过期时继续续费）
                    bool hasLogin = Auth.PluginAuthService.Instance.TryGetPaymentContext(out _, out _, out _, out _);
                    if (!hasLogin)
                    {
                        // 未登录时由前端轻提示先登录，不弹系统 MessageBox
                        PostWebMessageSafe(JsonSerializer.Serialize(new { action = "openPayResult", success = false, message = "请先登录账号后再进行购买或续费" }));
                        return;
                    }
                    // 立即应答前端避免等待扫码期间状态异常
                    PostWebMessageSafe(JsonSerializer.Serialize(new { action = "openPayResult", success = true }));
                    // 必须使用 BeginInvoke 异步脱离 WebMessageReceived 回调栈再弹出模态支付窗口，
                    // 否则同步嵌套 ShowDialog 会触发 WebView2 COM 重入死锁，导致支付弹窗白屏
                    if (!this.IsDisposed && this.IsHandleCreated)
                    {
                        this.BeginInvoke(new Action(() =>
                        {
                            if (this.IsDisposed) return;
                            bool paid = Auth.PluginPayDialog.ShowAndAwaitUnlock(
                                "请选择套餐微信扫码购买或续费，支付后授权有效期将自动顺延。");
                            var authStatus = Auth.PluginAuthService.Instance.GetStatusSnapshot();
                            PostWebMessageSafe(JsonSerializer.Serialize(new { action = "authStatePush", paidUnlocked = paid, authStatus = authStatus }));
                        }));
                    }
                    return;
                }

                // 动作 1.5：读取随附唯一真源 EULA.txt 正文并下发前端弹窗展示
                if (action == "getEula")
                {
                    string eulaPath = Tool.ResolveHtmlResourcePath("EULA.txt");
                    if (!File.Exists(eulaPath))
                    {
                        // 文件缺失时直接报错，不返回伪造协议文本
                        PostWebMessageSafe(JsonSerializer.Serialize(new { action = "eulaResult", success = false, message = $"未找到用户许可协议文件：{eulaPath}" }));
                        return;
                    }
                    // 使用 UTF-8 读取协议正文（自动去 BOM）
                    string eulaText = File.ReadAllText(eulaPath, System.Text.Encoding.UTF8);
                    PostWebMessageSafe(JsonSerializer.Serialize(new { action = "eulaResult", success = true, content = eulaText }));
                    return;
                }

                // 动作 2：注销当前账号
                if (action == "logout")
                {
                    _authController.Logout();
                    var authStatus = Auth.PluginAuthService.Instance.GetStatusSnapshot();
                    PostWebMessageSafe(JsonSerializer.Serialize(new { action = "logoutResult", success = true, message = "已安全退出当前账号！", authStatus = authStatus }));
                    return;
                }

                // 动作 3：执行登录认证
                if (action == "login")
                {
                    // 解析获取输入的用户名参数
                    string username = root.GetProperty("username").GetString() ?? string.Empty;

                    // 解析获取输入的密码参数
                    string password = root.GetProperty("password").GetString() ?? string.Empty;

                    // 解析获取 RememberMe 复选框勾选状态
                    bool rememberMe = root.TryGetProperty("rememberMe", out var remProp) && remProp.GetBoolean();

                    // 封装构造登录请求数据结构
                    var request = new LoginRequest
                    {
                        Username = username,
                        Password = password,
                        RememberMe = rememberMe
                    };

                    // 调用 Backend WebAPI 控制器接口执行异步校验
                    LoginResponse response = await _authController.LoginAsync(request);

                    // 构造回发数据
                    var resObj = new
                    {
                        action = "loginResult",
                        Success = response.Success,
                        Message = response.Message,
                        Token = response.Token,
                        UserId = response.UserId,
                        DisplayName = response.DisplayName,
                        NeedSelectGroup = response.NeedSelectGroup,
                        IsPersonalMode = response.IsPersonalMode,
                        SelectedGroupId = response.SelectedGroupId,
                        SelectedGroupName = response.SelectedGroupName,
                        Groups = response.Groups
                    };

                    // 将包含状态信息的响应结果发回给 Vue 3 界面显示 (跨线程安全)
                    PostWebMessageSafe(JsonSerializer.Serialize(resObj));

                    // 若登录校验成功且无需选择工作组，等待 800ms 关闭窗口
                    if (response.Success && !response.NeedSelectGroup)
                    {
                        await System.Threading.Tasks.Task.Delay(800);
                        SafeInvoke(() => this.Close());
                    }
                    return;
                }

                // 动作 4：用户手动选择并确认工作组
                if (action == "selectGroup")
                {
                    string token = root.GetProperty("token").GetString() ?? string.Empty;
                    string userId = root.GetProperty("userId").GetString() ?? string.Empty;
                    string userName = root.GetProperty("userName").GetString() ?? string.Empty;
                    string displayName = root.GetProperty("displayName").GetString() ?? string.Empty;
                    int groupId = root.GetProperty("groupId").GetInt32();
                    string groupName = root.TryGetProperty("groupName", out var gnProp) ? (gnProp.GetString() ?? string.Empty) : string.Empty;
                    bool rememberMe = root.TryGetProperty("rememberMe", out var remProp) && remProp.GetBoolean();

                    var selectReq = new SelectGroupRequest
                    {
                        Token = token,
                        UserId = userId,
                        UserName = userName,
                        DisplayName = displayName,
                        GroupId = groupId,
                        GroupName = groupName,
                        RememberMe = rememberMe
                    };

                    LoginResponse selectRes = await _authController.SelectGroupAsync(selectReq);

                    var resObj = new
                    {
                        action = "selectGroupResult",
                        Success = selectRes.Success,
                        Message = selectRes.Message,
                        SelectedGroupId = selectRes.SelectedGroupId,
                        SelectedGroupName = selectRes.SelectedGroupName
                    };

                    PostWebMessageSafe(JsonSerializer.Serialize(resObj));

                    if (selectRes.Success)
                    {
                        await System.Threading.Tasks.Task.Delay(800);
                        SafeInvoke(() => this.Close());
                    }
                }
            }
            catch (Exception ex)
            {
                // 记录详细异常日志便于在 debug.log 中追溯
                LogHelper.WriteLog($"[LoginForm] WebMessage 处理异常: {ex}");

                // 异常时提示失败信息给前端 (跨线程安全)
                var errResponse = new
                {
                    action = "error",
                    Success = false,
                    Message = $"处理异常: {ex.Message}"
                };

                // 将异常响应序列化并回发
                PostWebMessageSafe(JsonSerializer.Serialize(errResponse));
            }
        }

        /// <summary>
        /// 校验外部跳转地址是否属于官方 https://*.xingren.online 白名单
        /// </summary>
        private static bool IsOfficialHttpsUrl(string url, out Uri? parsedUri)
        {
            // 解析绝对 URI 并严格限定为 HTTPS 协议
            parsedUri = null;
            if (!Uri.TryCreate(url, UriKind.Absolute, out Uri? uri)) return false;
            if (!string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase)) return false;
            // 仅放行 xingren.online 主域及其子域
            bool allowed = uri.Host.EndsWith(".xingren.online", StringComparison.OrdinalIgnoreCase)
                || string.Equals(uri.Host, "xingren.online", StringComparison.OrdinalIgnoreCase);
            if (!allowed) return false;
            parsedUri = uri;
            return true;
        }

        /// <summary>
        /// 跨线程安全向 WebView2 发送 JSON 消息
        /// </summary>
        private void PostWebMessageSafe(string json)
        {
            // 在 UI 线程中调度发送
            SafeInvoke(() =>
            {
                // 确保 WebView2 控件及其内核有效
                if (!this.IsDisposed && _webView?.CoreWebView2 != null)
                {
                    // 向前端页面发送 JSON 消息
                    _webView.CoreWebView2.PostWebMessageAsJson(json);
                }
            });
        }

        /// <summary>
        /// 安全跨线程调度 UI 动作，防止在句柄未创建或窗体已被释放时调用 Invoke 抛出 InvalidOperationException
        /// </summary>
        private void SafeInvoke(Action action)
        {
            // 校验窗体句柄有效性与释放状态
            if (this.IsDisposed || !this.IsHandleCreated) return;

            // 根据是否跨线程选择 Invoke 或直接执行
            if (this.InvokeRequired)
            {
                // 跨线程安全调度
                this.Invoke(action);
            }
            else
            {
                // 主 UI 线程直接同步执行
                action();
            }
        }
    }
}
