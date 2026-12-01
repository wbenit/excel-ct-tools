using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text.Json;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using ExcelAddInDemo.Controllers;

namespace ExcelAddInDemo.Forms
{
    /// <summary>
    /// 基于 WebView2 + Vue 3 + Element Plus 的“二次元器件汇总分类选择”向导窗口
    /// 遵循主色调 #009688、弹性布局、无水平滚动条与安全拖拽解耦规范
    /// </summary>
    public class SecondaryComponentSummaryForm : Form
    {
        // 声明 WebView2 浏览器核心控件
        private readonly WebView2 _webView;

        // 声明二次元器件汇总业务控制器实例
        private readonly SecondaryComponentSummaryController _controller;

        // 导入 Windows 原生 user32.dll 接口用于支持原生无边框拖拽
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        // 导入 SendMessage 原生消息接口
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        // 导入 GetAsyncKeyState 接口检测物理按键状态 (防范幽灵鼠标捕获死锁)
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int vKey);

        // 鼠标左键与系统标题栏拖拽常量 --硬编码: Win32窗口拖拽常量--
        private const int VK_LBUTTON = 0x01;
        private const int WM_NCLBUTTONDOWN = 0xA1;
        private const int HTCAPTION = 0x2;

        // 通用 JSON 序列化配置
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true
        };

        /// <summary>
        /// 构造函数：初始化控制器、WebView2 控件及窗体外观
        /// </summary>
        public SecondaryComponentSummaryForm()
        {
            // 实例化业务控制器并注入当前窗体引用
            _controller = new SecondaryComponentSummaryController(this);

            // 实例化 WebView2 控件
            _webView = new WebView2();

            // 配置 Form 窗体尺寸与外观属性
            InitializeFormProperties();

            // 配置并挂载 WebView2 控件
            InitializeWebViewControl();
        }

        /// <summary>
        /// 配置窗体基本外观与尺寸 (500x480 像素，弹性自适应)
        /// </summary>
        private void InitializeFormProperties()
        {
            // 窗体标题 --硬编码: 窗体标题--
            this.Text = "二次元器件汇总 - 选择分类明细";
            // 设定适宜分类列表与排序选项展示的宽高尺寸
            this.ClientSize = new Size(500, 480);
            // 屏幕居中弹出
            this.StartPosition = FormStartPosition.CenterScreen;
            // 设为无边框现代扁平样式
            this.FormBorderStyle = FormBorderStyle.None;
            // 禁用最大化与最小化
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            // 背景填充纯白
            this.BackColor = Color.White;
        }

        /// <summary>
        /// 初始化 WebView2 控件布局与加载事件监听
        /// </summary>
        private void InitializeWebViewControl()
        {
            // 铺满宿主窗体工作区
            _webView.Dock = DockStyle.Fill;
            // 挂载至 Controls 控件集合
            this.Controls.Add(_webView);
            // 绑定 Form Load 异步初始化回调
            this.Load += OnFormLoadAsync;
        }

        /// <summary>
        /// 窗体加载触发的异步 WebView2 环境初始化逻辑
        /// </summary>
        private async void OnFormLoadAsync(object? sender, EventArgs e)
        {
            try
            {
                // 获取本地独立缓存目录
                string webViewCacheDir = Tool.GetWebView2UserDataFolder("WebView2_SecondaryComponents");
                // 异步创建 WebView2 运行环境
                var webViewEnv = await CoreWebView2Environment.CreateAsync(null, webViewCacheDir);

                // 确保 CoreWebView2 核心就绪
                await _webView.EnsureCoreWebView2Async(webViewEnv);

                // 注册前端 postMessage 消息监听
                if (_webView.CoreWebView2 != null)
                {
                    _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;
                }

                // 全局自适应寻址 secondary_components_summary.html 静态资源物理路径
                string htmlPath = Tool.ResolveHtmlResourcePath("secondary_components_summary.html");

                // 导航加载前端 Vue 3 向导页面
                if (!string.IsNullOrWhiteSpace(htmlPath))
                {
                    _webView.CoreWebView2!.Navigate(new Uri(htmlPath).AbsoluteUri);
                }
                else
                {
                    MessageBox.Show("未找到二次元器件汇总向导界面资源文件: secondary_components_summary.html", "资源缺失", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                // 记录初始化异常日志
                LogHelper.WriteLog($"SecondaryComponentSummaryForm 初始化失败: {ex.Message}");
            }
        }

        /// <summary>
        /// 接收前端 Vue 3 postMessage 交互指令的核心路由器
        /// </summary>
        private void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                // 解析前端提交的 JSON 指令报文
                string jsonString = e.WebMessageAsJson;
                using var jsonDoc = JsonDocument.Parse(jsonString);
                var root = jsonDoc.RootElement;

                // 读取动作指令标识
                if (!root.TryGetProperty("action", out var actionProp)) return;
                string action = actionProp.GetString() ?? string.Empty;

                switch (action)
                {
                    // 1. 前端请求加载初始化数据 (分类列表、项目名称及已有表状态)
                    case "getInitData":
                        var initData = _controller.GetInitData();
                        PostWebMessageSafe(JsonSerializer.Serialize(new
                        {
                            action = "initDataLoaded",
                            projectName = initData.ProjectName,
                            categories = initData.Categories,
                            hasExistingSummarySheet = initData.HasExistingSummarySheet
                        }, JsonOptions));
                        break;

                    // 2. 前端提交勾选分类列表与排序方式并开始导出【二次元器件汇总】
                    case "exportSecondarySummary":
                        var selectedCategories = new List<string>();
                        if (root.TryGetProperty("selectedCategories", out var catsProp) && catsProp.ValueKind == JsonValueKind.Array)
                        {
                            foreach (var item in catsProp.EnumerateArray())
                            {
                                string cName = item.GetString() ?? "";
                                if (!string.IsNullOrWhiteSpace(cName))
                                {
                                    selectedCategories.Add(cName);
                                }
                            }
                        }

                        // 读取排序规则参数
                        string sortBy = root.TryGetProperty("sortBy", out var sortProp)
                            ? (sortProp.GetString() ?? "brand_name_model")
                            : "brand_name_model";

                        // 调用控制器执行全静默展开与导出
                        var result = _controller.ExportSummary(selectedCategories, sortBy);

                        // 回传导出状态、统计计数与未匹配图号告警给前端
                        PostWebMessageSafe(JsonSerializer.Serialize(new
                        {
                            action = "exportCompleted",
                            success = result.Success,
                            message = result.Message,
                            itemCount = result.ItemCount,
                            totalQuantity = result.TotalQuantity,
                            unmatchedCodes = result.UnmatchedCodes
                        }, JsonOptions));
                        break;

                    // 3. 原生无边框拖拽指令 (校验左键物理状态防粘连)
                    case "dragWindow":
                        BeginInvoke(new Action(() =>
                        {
                            try
                            {
                                if ((GetAsyncKeyState(VK_LBUTTON) & 0x8000) != 0)
                                {
                                    ReleaseCapture();
                                    SendMessage(this.Handle, WM_NCLBUTTONDOWN, (IntPtr)HTCAPTION, IntPtr.Zero);
                                }
                            }
                            catch (Exception exDrag)
                            {
                                LogHelper.WriteLog($"SecondaryComponentSummaryForm 原生拖拽容错: {exDrag.Message}");
                            }
                        }));
                        break;

                    // 4. 关闭向导窗口
                    case "closeWindow":
                        BeginInvoke(new Action(() =>
                        {
                            try
                            {
                                this.Close();
                            }
                            catch { }
                        }));
                        break;
                }
            }
            catch (Exception exMsg)
            {
                // 记录消息解析异常日志
                LogHelper.WriteLog($"SecondaryComponentSummaryForm OnWebMessageReceived 异常: {exMsg.Message}");
            }
        }

        /// <summary>
        /// 跨线程安全投递 WebMessage 消息至 WebView2 前端页面
        /// </summary>
        private void PostWebMessageSafe(string json)
        {
            if (this.IsDisposed || !this.IsHandleCreated) return;

            // 切回 UI 主线程投递消息
            this.BeginInvoke(new Action(() =>
            {
                try
                {
                    if (_webView != null && _webView.CoreWebView2 != null)
                    {
                        _webView.CoreWebView2.PostWebMessageAsJson(json);
                    }
                }
                catch (Exception exPost)
                {
                    LogHelper.WriteLog($"SecondaryComponentSummaryForm PostWebMessageSafe 投递异常: {exPost.Message}");
                }
            }));
        }
    }
}
