using System;
using System.Collections.Generic;
using System.Diagnostics;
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
    /// 基于 WebView2 + Vue 3 的元器件物料匹配与品牌必含约束规则配置弹窗
    /// </summary>
    public class ComponentMatchForm : Form, IKeepAliveModelessForm
    {
        // 声明 WebView2 浏览器控件实例
        private readonly WebView2 _webView;

        // 声明业务控制器对象
        private readonly ComponentMatchController _controller;

        // 通用迷你悬浮条辅助器（支持最小化为 160x30px 可拖动悬浮条并随动 Excel）
        private readonly MiniWindowHelper _miniHelper;

        // 强制退出销毁标记（仅插件卸载或宿主关闭时置 true，平时用户关闭仅隐藏保活）
        private bool _forceClose = false;

        // JSON 序列化通用配置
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

        private const int WM_NCLBUTTONDOWN = 0xA1;
        private const int HTCAPTION = 0x2;

        // 展开态窗口默认宽度 --硬编码: 窗口宽度 280--
        private const int DefaultWindowWidth = 280;
        // 展开态窗口默认高度 --硬编码: 窗口高度 650--
        private const int DefaultWindowHeight = 650;
        // 折叠态悬浮条高度 --硬编码: 折叠态高度 52--
        private const int CollapsedWindowHeight = 52;

        #endregion

        /// <summary>
        /// 构造函数：初始化窗口外观尺寸与 WebView2 控件
        /// </summary>
        public ComponentMatchForm()
        {
            _controller = new ComponentMatchController();
            _webView = new WebView2();

            // 配置窗体基础属性 (280x650 像素无边框精致悬浮窗)
            this.Text = "元器件物料匹配与品牌规则设置";
            this.ClientSize = new Size(DefaultWindowWidth, DefaultWindowHeight);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.None;
            // 全程隐藏任务栏独立图标，避免最小化为迷你悬浮条时任务栏残留
            this.ShowInTaskbar = false;
            // 不使用系统级全局 TopMost，依托 Owner 仅浮于 Excel 之上，避免 Excel 失焦后仍遮挡其他软件
            this.TopMost = false;
            this.BackColor = Color.FromArgb(248, 250, 252);

            // 配置 WebView2 填充布局
            _webView.Dock = DockStyle.Fill;
            this.Controls.Add(_webView);

            // 绑定通用 160x30px 迷你悬浮条辅助器（隐藏任务栏并支持拖动放置）
            _miniHelper = new MiniWindowHelper(this, _webView);

            // 注册加载与关闭生命周期事件
            this.Load += OnFormLoadAsync;
        }

        /// <summary>
        /// 异步加载 WebView2 环境并导航加载 HTML
        /// </summary>
        private async void OnFormLoadAsync(object? sender, EventArgs e)
        {
            try
            {
                // 1. 获取系统本地 LocalApplicationData 专有缓存目录，避免污染用户业务配置或网盘同步
                string userDataDir = Tool.GetWebView2UserDataFolder("WebView2_MatchProfile");
                // 2. 异步创建 CoreWebView2 运行环境
                var env = await CoreWebView2Environment.CreateAsync(null, userDataDir);
                // 3. 确保 WebView2 核心就绪
                await _webView.EnsureCoreWebView2Async(env);

                // 配置 WebView2 运行环境与右键上下文菜单禁用
                _webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = false;
                _webView.CoreWebView2.Settings.IsStatusBarEnabled = false;

                // 注册 Web 消息监听事件
                _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;

                // 定位前端 HTML 物理文件路径
                string appDir = Tool.GetAppDirectory();
                string htmlPath = Path.Combine(appDir, "Resources", "component_match_dialog.html");

                // 若发布目录不存在，回退查找本地项目源码目录
                if (!File.Exists(htmlPath))
                {
                    htmlPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Resources", "component_match_dialog.html");
                }

                if (File.Exists(htmlPath))
                {
                    _webView.CoreWebView2.Navigate(new Uri(htmlPath).AbsoluteUri);
                }
                else
                {
                    _webView.CoreWebView2.NavigateToString("<h3 style='color:red;padding:20px;'>未找到前端页面模板 component_match_dialog.html</h3>");
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"ComponentMatchForm 初始化异常: {ex.Message}");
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
                    // 1. 前端加载就绪，下发品牌列表、名称列表与当前保存的配置
                    case "ready":
                        RefreshInitDataToWeb();
                        break;

                    // 2. 切换物料数据源 (云端公共库 vs 本地个人物料库)
                    case "changeDataSource":
                        string targetDs = root.TryGetProperty("dataSource", out var dsProp) ? dsProp.GetString() ?? "cloud" : "cloud";
                        var dsBrands = _controller.GetBrandStats(targetDs);
                        // 切换数据源时同步拉取该库全部品牌下的名称列表
                        var dsNames = _controller.GetNamesByBrands(null, targetDs);
                        PostMessageToWeb(new
                        {
                            action = "brandsLoaded",
                            dataSource = targetDs,
                            brands = dsBrands,
                            names = dsNames
                        });
                        break;

                    // 2.1 根据前端当前选中的品牌列表动态拉取名称列表
                    case "getNamesByBrands":
                        string nDs = root.TryGetProperty("dataSource", out var ndsProp) ? ndsProp.GetString() ?? "cloud" : "cloud";
                        // 解析前端传来的多选品牌数组
                        List<string>? nBrands = null;
                        if (root.TryGetProperty("brands", out var nbProp) && nbProp.ValueKind == JsonValueKind.Array)
                        {
                            nBrands = JsonSerializer.Deserialize<List<string>>(nbProp.GetRawText(), JsonOptions);
                        }
                        // 聚合查询去重后的名称列表并回传前端
                        var matchedNames = _controller.GetNamesByBrands(nBrands, nDs);
                        PostMessageToWeb(new
                        {
                            action = "namesLoaded",
                            names = matchedNames
                        });
                        break;

                    // 3. 打开元器件数据管理窗口 (图2)
                    case "openComponentManage":
                        SafeInvoke(() =>
                        {
                            ExcelServices.ShowComponentManageDialog();
                        });
                        break;

                    // 4. 保存配置并关闭界面 (响应用户点击保存关闭该界面需求)
                    case "saveConfig":
                        if (root.TryGetProperty("config", out var saveCfgProp))
                        {
                            var saveCfg = JsonSerializer.Deserialize<ComponentMatchFilterConfig>(saveCfgProp.GetRawText(), JsonOptions);
                            if (saveCfg != null)
                            {
                                // 若设置弹窗未显式提交 autoShowAttachments，则保留磁盘中已持久化的附件弹窗开关状态
                                if (!saveCfgProp.TryGetProperty("autoShowAttachments", out _))
                                {
                                    var existingCfg = _controller.LoadConfig();
                                    saveCfg.AutoShowAttachments = existingCfg.AutoShowAttachments;
                                }
                                // 持久化保存配置至本地磁盘
                                _controller.SaveConfig(saveCfg);
                                // 同步热刷新物料匹配浮窗配置 (使多品牌与搜索设置即时生效)
                                ExcelServices.ReloadComponentMatchOverlayConfig(saveCfg);
                                // 通知前端保存成功 (兼顾未及时关闭时的状态)
                                PostMessageToWeb(new { action = "saveSuccess" });
                                // 满足用户指令：点击保存后立即平滑关闭当前设置窗口
                                SafeInvoke(this.Close);
                            }
                        }
                        break;

                    // 4.1 静默自动保存配置 (重选品牌、名称或约束变更后即时持久化并热重载，不关闭窗口)
                    case "autoSaveConfig":
                        if (root.TryGetProperty("config", out var autoSaveCfgProp))
                        {
                            // 反序列化前端最新规则配置
                            var autoSaveCfg = JsonSerializer.Deserialize<ComponentMatchFilterConfig>(autoSaveCfgProp.GetRawText(), JsonOptions);
                            if (autoSaveCfg != null)
                            {
                                // 若设置弹窗未显式提交 autoShowAttachments，则保留磁盘中已持久化的附件弹窗开关状态
                                if (!autoSaveCfgProp.TryGetProperty("autoShowAttachments", out _))
                                {
                                    var existingCfg = _controller.LoadConfig();
                                    autoSaveCfg.AutoShowAttachments = existingCfg.AutoShowAttachments;
                                }
                                // 持久化保存配置至本地磁盘
                                _controller.SaveConfig(autoSaveCfg);
                                // 同步热刷新物料匹配浮窗配置
                                ExcelServices.ReloadComponentMatchOverlayConfig(autoSaveCfg);
                                // 通知前端显示轻量自动保存提示
                                PostMessageToWeb(new { action = "autoSaveSuccess" });
                            }
                        }
                        break;

                    // 5. 运行单条模拟测试 (支持多选品牌列表与云端/个人库)
                    case "testMatch":
                        string tName = root.TryGetProperty("name", out var np) ? np.GetString() ?? "" : "";
                        string tCur = root.TryGetProperty("current", out var cp) ? cp.GetString() ?? "" : "";
                        string tPole = root.TryGetProperty("pole", out var pp) ? pp.GetString() ?? "" : "";
                        string tTrip = root.TryGetProperty("tripMode", out var tp) ? tp.GetString() ?? "" : "";
                        string tDs = root.TryGetProperty("dataSource", out var tdsp) ? tdsp.GetString() ?? "cloud" : "cloud";

                        // 解析多选品牌列表
                        List<string>? tBrands = null;
                        if (root.TryGetProperty("brands", out var bsp) && bsp.ValueKind == JsonValueKind.Array)
                        {
                            // 直接反序列化前端传来的多选品牌字符串数组
                            tBrands = JsonSerializer.Deserialize<List<string>>(bsp.GetRawText(), JsonOptions);
                        }

                        List<MustContainRule>? rules = null;
                        if (root.TryGetProperty("rules", out var rp))
                        {
                            rules = JsonSerializer.Deserialize<List<MustContainRule>>(rp.GetRawText(), JsonOptions);
                        }

                        // 解析多选名称约束列表
                        List<string>? tSelectedNames = null;
                        if (root.TryGetProperty("selectedNames", out var snp) && snp.ValueKind == JsonValueKind.Array)
                        {
                            tSelectedNames = JsonSerializer.Deserialize<List<string>>(snp.GetRawText(), JsonOptions);
                        }

                        var sw = Stopwatch.StartNew();
                        // 调用控制器执行多品牌与名称约束模拟检索测试
                        var testItems = _controller.TestMatch(tName, tCur, tPole, tTrip, tBrands, rules, tDs, tSelectedNames);
                        sw.Stop();

                        PostMessageToWeb(new
                        {
                            action = "testResult",
                            items = testItems,
                            duration = sw.ElapsedMilliseconds
                        });
                        break;

                    // 7. 窗口平滑位移拖拽 (基于非模态物理增量，彻底杜绝 Win32 模态循环死锁导致 Excel 崩溃)
                    case "moveWindow":
                        int deltaX = root.TryGetProperty("deltaX", out var dxProp) ? dxProp.GetInt32() : 0;
                        int deltaY = root.TryGetProperty("deltaY", out var dyProp) ? dyProp.GetInt32() : 0;
                        if (deltaX != 0 || deltaY != 0)
                        {
                            SafeInvoke(() =>
                            {
                                // 直接更新窗体屏幕坐标，微秒级响应且绝不挂起 STA 消息泵
                                this.Location = new Point(this.Left + deltaX, this.Top + deltaY);
                            });
                        }
                        break;

                    // 7.1 窗口拖拽 (旧版兼容兜底)
                    case "dragWindow":
                        SafeInvoke(() =>
                        {
                            ReleaseCapture();
                            SendMessage(this.Handle, WM_NCLBUTTONDOWN, (IntPtr)HTCAPTION, IntPtr.Zero);
                        });
                        break;

                    // 7.2 最小化窗口（切换为 Excel 左下角可拖动 160x30px 迷你悬浮条）
                    case "minimizeWindow":
                    case "minimize":
                        // 调用通用迷你悬浮条辅助器进入迷你模式
                        _miniHelper.EnterMiniMode();
                        break;

                    // 8. 关闭窗口
                    case "closeWindow":
                        SafeInvoke(this.Close);
                        break;

                    // 7. 切换折叠/展开状态并动态调整宿主窗口高度
                    case "setCollapseState":
                        bool isCol = root.TryGetProperty("collapsed", out var colProp) && colProp.GetBoolean();
                        SafeInvoke(() =>
                        {
                            // 依据常量同步切换折叠态(280x52)与展开态(280x650)尺寸
                            this.ClientSize = new Size(DefaultWindowWidth, isCol ? CollapsedWindowHeight : DefaultWindowHeight);
                        });
                        break;
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"ComponentMatchForm 消息分发异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 安全向 WebView2 前端推送 JSON 消息
        /// </summary>
        private void PostMessageToWeb(object data)
        {
            SafeInvoke(() =>
            {
                if (_webView?.CoreWebView2 != null)
                {
                    string json = JsonSerializer.Serialize(data, JsonOptions);
                    _webView.CoreWebView2.PostWebMessageAsString(json);
                }
            });
        }

        /// <summary>
        /// 跨线程安全调度至 UI 主线程
        /// </summary>
        private void SafeInvoke(Action action)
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

        /// <summary>
        /// 向前端推送最新品牌列表、名称列表与匹配配置（首次加载与隐藏保活复用均调用）
        /// </summary>
        private void RefreshInitDataToWeb()
        {
            try
            {
                // 重新加载配置并按数据源拉取品牌与名称统计
                var config = _controller.LoadConfig();
                string activeDataSource = config?.DataSource ?? "cloud";
                var brands = _controller.GetBrandStats(activeDataSource);
                var initNames = _controller.GetNamesByBrands(config?.GetEffectiveBrands(), activeDataSource);
                // 推送 initData 到 Vue 前端刷新界面状态
                PostMessageToWeb(new
                {
                    action = "initData",
                    brands,
                    names = initNames,
                    config
                });
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[ComponentMatchForm] 刷新初始化数据异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 从隐藏保活态再次打开时触发：向前端刷新最新匹配规则与物料统计
        /// </summary>
        public void OnReuseShow()
        {
            // 若当前停留在迷你悬浮条模式，再次打开时先恢复正常窗口尺寸
            if (_miniHelper.IsMiniMode) _miniHelper.ExitMiniMode();
            // 内核已就绪时直接下发最新配置，实现 0ms 瞬开
            if (_webView?.CoreWebView2 != null) RefreshInitDataToWeb();
        }

        /// <summary>
        /// 插件卸载或 Excel 退出时强制彻底关闭并释放底层 WebView2 资源
        /// </summary>
        public void ForceCloseForShutdown()
        {
            // 允许 OnFormClosing 执行真实销毁流程
            _forceClose = true;
            if (this.IsDisposed) return;
            if (this.IsHandleCreated)
                SafeInvoke(() => { if (!this.IsDisposed) this.Close(); });
            else
                this.Dispose();
        }

        /// <summary>
        /// 用户主动关闭时改为隐藏保活；真正关闭时仅解绑事件（防止 WebMessageReceived 内同步释放死锁）
        /// </summary>
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            // 用户主动关闭时取消销毁改为隐藏，保留 WebView2 实例以实现二次瞬开
            if (!_forceClose && e.CloseReason == CloseReason.UserClosing)
            {
                // 隐藏前若处于迷你悬浮条模式则先退出，防止随动定时器将隐藏窗体重新显示
                if (_miniHelper.IsMiniMode) _miniHelper.ExitMiniMode();
                e.Cancel = true;
                this.Hide();
                return;
            }

            try
            {
                // 真正销毁前解绑消息监听，防止悬空引用
                if (_webView?.CoreWebView2 != null)
                {
                    _webView.CoreWebView2.WebMessageReceived -= OnWebMessageReceived;
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[ComponentMatchForm] OnFormClosing 异常: {ex.Message}");
            }
            base.OnFormClosing(e);
        }

        /// <summary>
        /// 窗体完全退出后安全释放 WebView2 控件资源
        /// </summary>
        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            try
            {
                // 脱离视口后释放底层 Chromium 资源
                _webView?.Dispose();
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[ComponentMatchForm] OnFormClosed 释放异常: {ex.Message}");
            }
            base.OnFormClosed(e);
        }
    }
}
