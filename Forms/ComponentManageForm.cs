using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Windows.Forms;
using ExcelAddInDemo.Controllers;
using ExcelAddInDemo.Models;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace ExcelAddInDemo.Forms
{
    /// <summary>
    /// 基于 WebView2 + Vue 3 的元器件数据管理操作悬浮窗
    /// 遵循规范：C# (Excel-DNA) + WebView2 + Vue 3 + Element Plus，主色调 #009688，非模态显示
    /// </summary>
    public class ComponentManageForm : Form
    {
        // WebView2 浏览器控件实例
        private readonly WebView2 _webView;

        // 业务控制器实例
        private readonly ComponentManageController _controller;

        // 通用迷你悬浮条辅助器
        private readonly MiniWindowHelper _miniHelper;

        // JSON 序列化通用选项
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = false
        };

        #region Windows API 窗口无边框拖拽支持

        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int vKey);

        private const int VK_LBUTTON = 0x01; // 物理鼠标左键虚拟键码
        private const int WM_NCLBUTTONDOWN = 0xA1;
        private const int HTCAPTION = 0x2;

        #endregion

        /// <summary>
        /// 构造函数：初始化无边框置顶窗口与 WebView2
        /// </summary>
        public ComponentManageForm()
        {
            _controller = new ComponentManageController();
            _webView = new WebView2();

            // 配置窗体几何与外观属性 (350x650 像素，窄屏瀑布式悬浮面板，兼容系列过滤筛选行)
            this.Text = "元器件数据管理";
            // 设置窗体尺寸为 350x650 --硬编码--
            this.ClientSize = new Size(350, 650);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.None;
            // 全程隐藏任务栏独立图标
            this.ShowInTaskbar = false;
            // 不使用系统级全局 TopMost，依托 Excel Owner 浮于 Excel 之上且失焦时不遮挡其他应用
            this.TopMost = false;
            this.BackColor = Color.White;

            // 填充布局
            _webView.Dock = DockStyle.Fill;
            this.Controls.Add(_webView);

            // 绑定通用 160x30px 迷你悬浮条辅助器（隐藏任务栏并支持拖动放置）
            _miniHelper = new MiniWindowHelper(this, _webView);

            // 订阅授权会话变更事件，窗口打开期间实时同步云端管理员权限
            Auth.PluginAuthService.Instance.AuthSessionChanged += OnAuthSessionChanged;

            // 注册生命周期事件
            this.Load += OnFormLoadAsync;
        }

        /// <summary>
        /// 授权会话变化回调：实时向前端推送最新云端公共库管理权限
        /// </summary>
        private void OnAuthSessionChanged()
        {
            // 重新读取受签名租约保护的管理员权限并推送前端刷新界面
            PostMessageToWeb(new
            {
                action = "authStateChanged",
                isCloudAdmin = Auth.PluginAuthService.Instance.IsCloudAdmin
            });
        }

        /// <summary>
        /// 判断当前请求的数据源是否为云端公共库且当前账号无管理权限
        /// </summary>
        private static bool IsCloudDenied(string dataSource)
        {
            // 仅当明确请求云端库且非管理员时拦截拒绝
            return string.Equals(dataSource, "cloud", StringComparison.OrdinalIgnoreCase)
                && !Auth.PluginAuthService.Instance.IsCloudAdmin;
        }

        /// <summary>
        /// 异步加载 WebView2 环境并导航加载 component_manage.html
        /// </summary>
        private async void OnFormLoadAsync(object? sender, EventArgs e)
        {
            try
            {
                // 1. 获取系统本地 LocalApplicationData 专有缓存目录，避免污染用户业务配置或网盘同步
                string userDataDir = Tool.GetWebView2UserDataFolder("WebView2_ComponentManage");
                // 2. 异步创建 CoreWebView2 运行环境
                var env = await CoreWebView2Environment.CreateAsync(null, userDataDir);
                // 3. 确保 WebView2 核心就绪
                await _webView.EnsureCoreWebView2Async(env);

                // 禁用默认右键菜单与底部状态栏
                _webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = false;
                _webView.CoreWebView2.Settings.IsStatusBarEnabled = false;

                // 注册 Web 消息接收事件
                _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;

                // 检索 HTML 页面资源路径
                string appDir = Tool.GetAppDirectory();
                string htmlPath = Path.Combine(appDir, "Resources", "component_manage.html");
                if (!File.Exists(htmlPath))
                {
                    htmlPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Resources", "component_manage.html");
                }

                if (File.Exists(htmlPath))
                {
                    _webView.CoreWebView2.Navigate(new Uri(htmlPath).AbsoluteUri);
                }
                else
                {
                    MessageBox.Show($"未找到元器件数据管理页面: {htmlPath}", "错误提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[ComponentManageForm] 加载 WebView2 异常: {ex.Message}");
                MessageBox.Show($"初始化元器件管理窗口失败: {ex.Message}", "系统提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 集中处理来自 Vue 3 前端界面的 postMessage 指令
        /// </summary>
        private void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                string rawJson = e.TryGetWebMessageAsString();
                if (string.IsNullOrWhiteSpace(rawJson)) return;

                using var doc = JsonDocument.Parse(rawJson);
                var root = doc.RootElement;
                if (!root.TryGetProperty("action", out var actionProp)) return;

                string action = actionProp.GetString() ?? string.Empty;

                switch (action)
                {
                    // 1. 前端就绪，初始化权限状态、品牌列表、名称与系列列表并探测当前选区
                    case "ready":
                        bool isCloudAdmin = Auth.PluginAuthService.Instance.IsCloudAdmin;
                        // 非管理员强制锁定为本地个人库，避免首次初始化暴露云端公共库
                        string initDs = isCloudAdmin
                            ? (root.TryGetProperty("dataSource", out var initDsp) ? initDsp.GetString() ?? "personal" : "personal")
                            : "personal";
                        var brands = _controller.GetBrandStats(initDs);
                        var defaultNames = _controller.GetNamesByBrand(null, initDs);
                        var defaultSeries = _controller.GetSeriesByBrandAndName(null, null, initDs);
                        var selection = _controller.DetectSelection();
                        PostMessageToWeb(new
                        {
                            action = "initData",
                            isCloudAdmin,
                            dataSource = initDs,
                            brands,
                            names = defaultNames,
                            series = defaultSeries,
                            selection
                        });
                        break;

                    // 1.1 切换数据源 (云端 vs 本地个人库)
                    case "changeDataSource":
                        string newDs = root.TryGetProperty("dataSource", out var ndsp) ? ndsp.GetString() ?? "personal" : "personal";
                        // 非管理员请求切换至云端公共库时直接拒绝并同步权限状态
                        if (IsCloudDenied(newDs))
                        {
                            PostMessageToWeb(new
                            {
                                action = "authStateChanged",
                                isCloudAdmin = false,
                                message = "当前账号无云端公共库管理权限，仅可管理本地个人库"
                            });
                            break;
                        }
                        var dsBrands = _controller.GetBrandStats(newDs);
                        var dsNames = _controller.GetNamesByBrand(null, newDs);
                        var dsSeries = _controller.GetSeriesByBrandAndName(null, null, newDs);
                        PostMessageToWeb(new
                        {
                            action = "dataSourceChanged",
                            dataSource = newDs,
                            brands = dsBrands,
                            names = dsNames,
                            series = dsSeries
                        });
                        break;

                    // 1.2 根据品牌获取对应的所有元器件名称及联动产品系列
                    case "getNamesByBrand":
                        string queryBrand = root.TryGetProperty("brand", out var qbp) ? qbp.GetString() ?? "" : "";
                        string dsName = root.TryGetProperty("dataSource", out var dsn) ? dsn.GetString() ?? "personal" : "personal";
                        // 非管理员禁止从数据管理窗口拉取云端名称清单
                        if (IsCloudDenied(dsName))
                        {
                            PostMessageToWeb(new
                            {
                                action = "namesResult",
                                brand = queryBrand,
                                names = new List<string>(),
                                series = new List<string>()
                            });
                            break;
                        }
                        var brandNames = _controller.GetNamesByBrand(queryBrand, dsName);
                        var brandSeries = _controller.GetSeriesByBrandAndName(queryBrand, null, dsName);
                        PostMessageToWeb(new
                        {
                            action = "namesResult",
                            brand = queryBrand,
                            names = brandNames,
                            series = brandSeries
                        });
                        break;

                    // 1.3 根据品牌与元器件名称联动获取所有不重复的产品系列列表
                    case "getSeriesByFilter":
                        string filterBrand = root.TryGetProperty("brand", out var fbp) ? fbp.GetString() ?? "" : "";
                        string filterName = root.TryGetProperty("name", out var fnp) ? fnp.GetString() ?? "" : "";
                        string dsSeriesName = root.TryGetProperty("dataSource", out var dss) ? dss.GetString() ?? "personal" : "personal";
                        // 非管理员禁止从数据管理窗口拉取云端系列清单
                        if (IsCloudDenied(dsSeriesName))
                        {
                            PostMessageToWeb(new
                            {
                                action = "seriesResult",
                                brand = filterBrand,
                                name = filterName,
                                series = new List<string>()
                            });
                            break;
                        }
                        var filteredSeries = _controller.GetSeriesByBrandAndName(filterBrand, filterName, dsSeriesName);
                        PostMessageToWeb(new
                        {
                            action = "seriesResult",
                            brand = filterBrand,
                            name = filterName,
                            series = filteredSeries
                        });
                        break;

                    // 2. 探测当前 Excel 选区
                    case "detectSelection":
                        var selRes = _controller.DetectSelection();
                        PostMessageToWeb(new
                        {
                            action = "selectionResult",
                            selection = selRes
                        });
                        break;

                    // 3. 根据筛选条件拉取数据灌入 Excel 表格 (支持云端与个人库)
                    case "loadComponents":
                        string brand = root.TryGetProperty("brand", out var bp) ? bp.GetString() ?? "" : "";
                        string keyword = root.TryGetProperty("keyword", out var kp) ? kp.GetString() ?? "" : "";
                        string seriesKeyword = root.TryGetProperty("series", out var sp) ? sp.GetString() ?? "" : "";
                        string loadDs = root.TryGetProperty("dataSource", out var lds) ? lds.GetString() ?? "personal" : "personal";
                        // 非管理员明确请求云端时直接报错，不做静默替换
                        var loadRes = IsCloudDenied(loadDs)
                            ? new ComponentManageActionResult { Success = false, Message = "当前账号无云端公共库管理权限，仅可管理本地个人库！" }
                            : _controller.LoadComponents(brand, keyword, loadDs, seriesKeyword);
                        PostMessageToWeb(new
                        {
                            action = "loadResult",
                            result = loadRes
                        });
                        break;

                    // 4. 选中行精准【更新】(支持云端与个人库)
                    case "updateSelected":
                        string updDs = root.TryGetProperty("dataSource", out var uds) ? uds.GetString() ?? "personal" : "personal";
                        // 非管理员明确请求更新云端时直接拦截报错
                        var updateRes = IsCloudDenied(updDs)
                            ? new ComponentManageActionResult { Success = false, Message = "当前账号无云端公共库管理权限，仅可管理本地个人库！" }
                            : _controller.UpdateSelected(updDs);
                        PostMessageToWeb(new
                        {
                            action = "actionResult",
                            op = "update",
                            result = updateRes
                        });
                        break;

                    // 5. 选中行精准【新增】(支持云端与个人库)
                    case "createSelected":
                        string crtDs = root.TryGetProperty("dataSource", out var cds) ? cds.GetString() ?? "personal" : "personal";
                        // 非管理员明确请求新增至云端时直接拦截报错
                        var createRes = IsCloudDenied(crtDs)
                            ? new ComponentManageActionResult { Success = false, Message = "当前账号无云端公共库管理权限，仅可管理本地个人库！" }
                            : _controller.CreateSelected(crtDs);
                        PostMessageToWeb(new
                        {
                            action = "actionResult",
                            op = "create",
                            result = createRes
                        });
                        break;

                    // 6. 选中行精准【删除】(支持云端与个人库)
                    case "deleteSelected":
                        string delDs = root.TryGetProperty("dataSource", out var dds) ? dds.GetString() ?? "personal" : "personal";
                        // 非管理员明确请求删除云端时直接拦截报错
                        var deleteRes = IsCloudDenied(delDs)
                            ? new ComponentManageActionResult { Success = false, Message = "当前账号无云端公共库管理权限，仅可管理本地个人库！" }
                            : _controller.DeleteSelected(delDs);
                        PostMessageToWeb(new
                        {
                            action = "actionResult",
                            op = "delete",
                            result = deleteRes
                        });
                        break;

                    // 7. 窗口平滑位移拖拽 (基于物理屏幕增量，纯非模态调度，彻底杜绝 Win32 模态循环死锁导致 Excel 崩溃)
                    case "moveWindow":
                        // 提取水平物理位移增量 deltaX
                        int deltaX = root.TryGetProperty("deltaX", out var dxp) ? dxp.GetInt32() : 0;
                        // 提取垂直物理位移增量 deltaY
                        int deltaY = root.TryGetProperty("deltaY", out var dyp) ? dyp.GetInt32() : 0;
                        // 仅当发生有效位移时调整窗口位置
                        if (deltaX != 0 || deltaY != 0)
                        {
                            SafeInvoke(() =>
                            {
                                // 直接更新窗体屏幕坐标，微秒级响应且绝不挂起 STA 消息泵
                                this.Location = new Point(this.Left + deltaX, this.Top + deltaY);
                            });
                        }
                        break;

                    // 7.1 旧版窗口拖拽指令兼容兜底 (带物理按键校验)
                    case "dragWindow":
                        SafeInvoke(() =>
                        {
                            // 物理校验：若用户在消息派发延迟期间已松开鼠标左键，直接丢弃，绝不触发系统模态拖拽死锁
                            if ((GetAsyncKeyState(VK_LBUTTON) & 0x8000) == 0)
                            {
                                return;
                            }

                            // 释放当前鼠标捕获
                            ReleaseCapture();
                            // 发送 WM_NCLBUTTONDOWN 触发原生移动循环
                            SendMessage(this.Handle, WM_NCLBUTTONDOWN, (IntPtr)HTCAPTION, IntPtr.Zero);
                        });
                        break;

                    // 8. 最小化窗口（切换为可拖动 160x30px 迷你悬浮条）
                    case "minimizeWindow":
                        _miniHelper.EnterMiniMode();
                        break;

                    // 9. 关闭窗口
                    case "closeWindow":
                        SafeInvoke(this.Close);
                        break;
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[ComponentManageForm] 处理 Web 消息异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 向 Vue 3 前端安全推送 JSON 消息
        /// </summary>
        public void PostMessageToWeb(object data)
        {
            SafeInvoke(() =>
            {
                try
                {
                    if (_webView?.CoreWebView2 != null)
                    {
                        string json = JsonSerializer.Serialize(data, JsonOptions);
                        _webView.CoreWebView2.PostWebMessageAsString(json);
                    }
                }
                catch (Exception ex)
                {
                    LogHelper.WriteLog($"[ComponentManageForm] PostMessageToWeb 异常: {ex.Message}");
                }
            });
        }

        /// <summary>
        /// 线程安全调用辅助函数
        /// </summary>
        private void SafeInvoke(System.Action action)
        {
            try
            {
                if (this.IsDisposed || !this.IsHandleCreated) return;
                if (this.InvokeRequired)
                {
                    this.BeginInvoke(action);
                }
                else
                {
                    action();
                }
            }
            catch { }
        }

        /// <summary>
        /// 窗体关闭时显式释放 WebView2 控件资源，杜绝进程残留与 Excel 退出阻塞
        /// </summary>
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            try
            {
                // 解绑授权会话变更监听防止窗体关闭后内存泄漏
                Auth.PluginAuthService.Instance.AuthSessionChanged -= OnAuthSessionChanged;
                // 解绑 WebMessageReceived 事件防止悬空引用
                if (_webView?.CoreWebView2 != null)
                {
                    _webView.CoreWebView2.WebMessageReceived -= OnWebMessageReceived;
                }
                // 显式销毁 WebView2 控件释放底层 Chromium 句柄
                _webView?.Dispose();
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[ComponentManageForm] OnFormClosing 释放异常: {ex.Message}");
            }
            base.OnFormClosing(e);
        }
    }
}
