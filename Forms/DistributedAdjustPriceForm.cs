using System;
using System.Drawing;
using System.IO;
using System.Text.Json;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using ExcelAddInDemo.Forms;
using ExcelAddInDemo.Controllers;
using ExcelDna.Integration;

namespace ExcelAddInDemo
{
    /// <summary>
    /// 基于 WebView2 + Vue 3 的“分布调价”无边框模态/非模态宿主窗口
    /// </summary>
    public class DistributedAdjustPriceForm : Form
    {
        // 声明 WebView2 浏览器控件实例
        private readonly WebView2 _webView;

        // 声明分布调价 WebAPI 控制器实例
        private readonly DistributedAdjustPriceController _controller;

        // 通用迷你悬浮条辅助器
        private readonly MiniWindowHelper _miniHelper;

        // 通用 JSON 序列化配置
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = true
        };

        /// <summary>
        /// 构造函数: 初始化控制器与 WebView2 控件属性
        /// </summary>
        public DistributedAdjustPriceForm()
        {
            // 实例化分布调价控制器
            _controller = new DistributedAdjustPriceController();

            // 实例化 WebView2 控件
            _webView = new WebView2();

            // 设置 Form 窗体尺寸与显示几何外观
            InitializeFormProperties();

            // 配置并挂载 WebView2 控件
            InitializeWebViewControl();

            // 绑定通用 160x30px 迷你悬浮条辅助器（隐藏任务栏并支持拖动放置）
            _miniHelper = new MiniWindowHelper(this, _webView);
        }

        /// <summary>
        /// 配置窗体基本外观与尺寸 (720x640 像素)
        /// </summary>
        private void InitializeFormProperties()
        {
            // 设置窗体标题文本
            this.Text = "分布调价";

            // 设定宽 720、高 640 像素
            this.ClientSize = new Size(720, 640);

            // 居中显示
            this.StartPosition = FormStartPosition.CenterScreen;

            // 无边框现代窗口设计
            this.FormBorderStyle = FormBorderStyle.None;

            // 禁用 WinForm 原生最大化
            this.MaximizeBox = false;

            // 禁用原生最小化
            this.MinimizeBox = false;

            // 设置纯白底色
            this.BackColor = Color.White;

            // 不使用系统级全局 TopMost，依托 Excel Owner 浮于 Excel 之上且失焦时不遮挡其他应用
            this.TopMost = false;
        }

        /// <summary>
        /// 初始化 WebView2 控件并注册加载回调
        /// </summary>
        private void InitializeWebViewControl()
        {
            // 充满窗体客户区
            _webView.Dock = DockStyle.Fill;

            // 挂载至 Controls 控件集
            this.Controls.Add(_webView);

            // 绑定 Form Load 异步加载监听
            this.Load += OnFormLoadAsync;
        }

        /// <summary>
        /// 异步加载并初始化 WebView2 核心环境
        /// </summary>
        private async void OnFormLoadAsync(object? sender, EventArgs e)
        {
            try
            {
                // 1. 获取统一隔离的 WebView2 用户运行数据独立缓存目录
                string userDataFolder = Tool.GetWebView2UserDataFolder("WebView2_DistributedAdjustPrice");

                // 异步创建核心运行时环境
                var environment = await CoreWebView2Environment.CreateAsync(null, userDataFolder);

                // 初始化 CoreWebView2 实例
                await _webView.EnsureCoreWebView2Async(environment);

                // 关闭浏览器自带右键上下文菜单
                _webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = false;

                // 关闭浏览器开发人员快捷键 (F12)
                _webView.CoreWebView2.Settings.AreDevToolsEnabled = true;

                // 注册 WebMessage 前后端消息通信接收监听器
                _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;

                // 2. 自适应解析 distributed_adjust_price.html 资源路径
                string htmlPath = Tool.ResolveHtmlResourcePath("distributed_adjust_price.html");

                // 检查本地 HTML 资源文件是否存在
                if (File.Exists(htmlPath))
                {
                    // 提取实际资源文件夹路径
                    string resDir = Path.GetDirectoryName(htmlPath) ?? AppDomain.CurrentDomain.BaseDirectory;

                    // 注册虚拟主机名映射，杜绝跨域拦截
                    _webView.CoreWebView2.SetVirtualHostNameToFolderMapping(
                        "appassets.local",
                        resDir,
                        CoreWebView2HostResourceAccessKind.Allow
                    );

                    // 使用安全域名协议导航加载
                    _webView.Source = new Uri("https://appassets.local/distributed_adjust_price.html");
                }
                else
                {
                    // 弹出未找到资源警告
                    MessageBox.Show($"未找到分布调价界面资源文件: {htmlPath}", "警告", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                // 弹出核心初始化失败异常
                MessageBox.Show($"初始化 WebView2 内核失败: {ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                LogHelper.WriteLog($"[分布调价] WebView2初始化异常: {ex.Message}\r\n{ex.StackTrace}");
            }
        }

        /// <summary>
        /// 统一处理来自 Vue 3 前端的异步通信消息与指令调用
        /// </summary>
        private void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                // 读取收到的原始 JSON 文本
                string jsonString = e.TryGetWebMessageAsString();
                if (string.IsNullOrWhiteSpace(jsonString)) return;

                // 解析顶层 JSON DOM 节点
                using var doc = JsonDocument.Parse(jsonString);
                var root = doc.RootElement;

                // 提取操作类型 action 标识
                string action = root.TryGetProperty("action", out var actionProp) ? actionProp.GetString() ?? "" : "";

                // 根据指令类型进行业务路由分发
                switch (action)
                {
                    // 1. 查询当前工作簿所有分类表及台数列表
                    case "getCategorySheets":
                        HandleGetCategorySheets();
                        break;

                    // 2. 根据用户配置生成【材料分布表】
                    case "generateDistributionSheet":
                        HandleGenerateDistributionSheet(root);
                        break;

                    // 3. 从【材料分布表】一键反向更新数据至各分类表
                    case "updateFromDistributionSheet":
                        HandleUpdateFromDistributionSheet(root);
                        break;

                    // 4. 检查材料分布表是否存在
                    case "checkDistributionSheetExists":
                        HandleCheckDistributionSheetExists();
                        break;

                    // 4.1 获取默认名称排序表及内置初始关键词
                    case "getNameSortTable":
                        HandleGetNameSortTable();
                        break;

                    // 4.2 保存默认名称排序表
                    case "saveNameSortTable":
                        HandleSaveNameSortTable(root);
                        break;

                    // 4.3 恢复内置默认名称排序表
                    case "resetNameSortTable":
                        HandleResetNameSortTable();
                        break;

                    // 4.4 读取当前【元件汇总分布表】关键词分组清单
                    case "getDistributionSortGroups":
                        HandleGetDistributionSortGroups();
                        break;

                    // 4.5 应用拖动排序结果到【元件汇总分布表】并按需增量保存默认表
                    case "applyDistributionDragSort":
                        HandleApplyDistributionDragSort(root);
                        break;

                    // 5. 最小化宿主窗口（切换为可拖动 160x30px 迷你悬浮条）
                    case "minimizeWindow":
                        _miniHelper.EnterMiniMode();
                        break;

                    // 6. 关闭宿主窗口
                    case "closeWindow":
                        this.Close();
                        break;

                    // 7. 标题栏平滑拖拽移动
                    case "moveWindow":
                        if (root.TryGetProperty("deltaX", out var dxProp) && root.TryGetProperty("deltaY", out var dyProp))
                        {
                            int dx = dxProp.GetInt32();
                            int dy = dyProp.GetInt32();
                            this.Location = new Point(this.Location.X + dx, this.Location.Y + dy);
                        }
                        break;

                    // 8. 窗口高度折叠与动态缩放 (支持高度折叠至 100px 或还原为 640px)
                    case "resizeWindow":
                    case "collapseWindow":
                        // 若前端传递了显式高度值则按指定高度重设
                        if (root.TryGetProperty("height", out var hProp))
                        {
                            // 解析目标高度像素
                            int targetH = hProp.GetInt32();
                            // 执行客户区尺寸更新
                            this.ClientSize = new Size(this.ClientSize.Width, targetH);
                        }
                        // 兼容直接传递布尔折叠状态
                        else if (root.TryGetProperty("collapsed", out var cProp))
                        {
                            // 折叠时设定为 100px，展开时还原为 640px
                            bool isCol = cProp.GetBoolean();
                            this.ClientSize = new Size(this.ClientSize.Width, isCol ? 100 : 640);
                        }
                        break;

                    default:
                        LogHelper.WriteLog($"[分布调价] 收到未知指令: {action}");
                        break;
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[分布调价] 处理前端消息异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 响应获取分类工作表与箱柜统计数据请求（在 Excel STA 线程同步获取，规避多线程 COM 限制）
        /// </summary>
        private void HandleGetCategorySheets()
        {
            try
            {
                // 记录调试日志
                LogHelper.WriteLog("[分布调价] 开始获取当前工作簿所有分类表...");
                // 在当前 STA 线程中同步调用控制器获取分类数据 JSON
                string jsonResult = _controller.GetCategorySheetsJson();
                // 记录获取结果日志
                LogHelper.WriteLog($"[分布调价] 获取分类数据完成: {jsonResult}");

                // 封装标准回传报文
                var payload = new
                {
                    // 报文类型标识
                    type = "getCategorySheetsResult",
                    // 解析响应 JSON DOM
                    response = JsonDocument.Parse(jsonResult).RootElement
                };

                // 线程安全回发前端 Vue 3
                PostWebMessageSafe(JsonSerializer.Serialize(payload, JsonOptions));
            }
            catch (Exception ex)
            {
                // 记录异常日志
                LogHelper.WriteLog($"[分布调价] HandleGetCategorySheets 执行异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 响应生成【材料分布表】请求
        /// </summary>
        private void HandleGenerateDistributionSheet(JsonElement root)
        {
            // 提取参数载荷 payload
            string payloadJson = root.TryGetProperty("payload", out var payloadProp) ? payloadProp.GetRawText() : "";

            // 在 Excel 线程宏队列中执行生成逻辑，规避 COM 并发冲突
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                // 调用控制器执行分布表生成
                string jsonResult = _controller.GenerateDistributionSheetJson(payloadJson);

                // 封装回传报文
                var payload = new
                {
                    type = "generateDistributionSheetResult",
                    response = JsonDocument.Parse(jsonResult).RootElement
                };

                // 线程安全回发前端
                PostWebMessageSafe(JsonSerializer.Serialize(payload, JsonOptions));
            });
        }

        /// <summary>
        /// 响应从【材料分布表】一键反向同步更新请求
        /// </summary>
        private void HandleUpdateFromDistributionSheet(JsonElement root)
        {
            // 提取更新参数选项
            string optionsJson = root.TryGetProperty("payload", out var payloadProp) ? payloadProp.GetRawText() : "";

            // 在 Excel 纯净宏上下文中调度反向回写
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                // 定义进度回调委托，向前端推送实时更新百分比与状态文本
                Action<int, string> onProgress = (percent, statusText) =>
                {
                    // 构造进度通知数据包
                    var progressPayload = new
                    {
                        // 消息类型标识
                        type = "updateProgress",
                        // 进度载荷对象
                        payload = new
                        {
                            // 当前完成百分比 (0~100)
                            percent = percent,
                            // 当前执行状态文字说明
                            statusText = statusText
                        }
                    };

                    // 线程安全将进度消息回发前端 WebView2
                    PostWebMessageSafe(JsonSerializer.Serialize(progressPayload, JsonOptions));
                };

                // 调用控制器执行同步回写，并传入进度监听回调
                string jsonResult = _controller.UpdateFromDistributionSheetJson(optionsJson, onProgress);

                // 封装回传消息
                var payload = new
                {
                    type = "updateFromDistributionSheetResult",
                    response = JsonDocument.Parse(jsonResult).RootElement
                };

                // 线程安全回传前端，先恢复前端按钮与进度状态
                PostWebMessageSafe(JsonSerializer.Serialize(payload, JsonOptions));

                // 解析执行结果，仅在更新成功时自动关闭分布调价窗体并弹出统计提示
                bool isSuccess = false;
                string successMsg = "分布调价更新成功！";
                try
                {
                    // 反序列化执行结果提取成功标志与消息文本
                    using var resDoc = JsonDocument.Parse(jsonResult);
                    if (resDoc.RootElement.TryGetProperty("success", out var succElem))
                    {
                        isSuccess = succElem.GetBoolean();
                    }
                    // 读取更新统计说明
                    if (resDoc.RootElement.TryGetProperty("message", out var msgElem))
                    {
                        successMsg = msgElem.GetString() ?? successMsg;
                    }
                }
                catch { }

                // 更新成功时：先切回 UI 线程关闭窗体，再于独立 STA 线程弹窗提示（防阻塞宏队列与 WebView2 IPC）
                if (isSuccess)
                {
                    if (!this.IsDisposed && this.IsHandleCreated)
                    {
                        // 异步切回 WinForms UI 线程关闭窗口
                        this.BeginInvoke(new Action(() =>
                        {
                            if (!this.IsDisposed) this.Close();
                        }));
                    }

                    // 启动独立 STA 线程展示原生成功统计弹窗
                    var notifyThread = new System.Threading.Thread(() =>
                    {
                        try
                        {
                            // 弹出原生成功消息框
                            MessageBox.Show(successMsg, "分布调价更新成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        }
                        catch (Exception msgEx)
                        {
                            // 记录弹窗异常日志
                            LogHelper.WriteLog($"[分布调价] 成功提示弹窗异常: {msgEx.Message}");
                        }
                    });
                    // 设定 STA 单元模式并启动后台通知线程
                    notifyThread.SetApartmentState(System.Threading.ApartmentState.STA);
                    notifyThread.IsBackground = true;
                    notifyThread.Start();
                }
            });
        }

        /// <summary>
        /// 检查材料分布表是否存在
        /// </summary>
        private void HandleCheckDistributionSheetExists()
        {
            // 调用控制器检查状态
            string jsonResult = _controller.CheckDistributionSheetExistsJson();

            // 封装回传报文
            var payload = new
            {
                type = "checkDistributionSheetExistsResult",
                response = JsonDocument.Parse(jsonResult).RootElement
            };

            // 发送给前端
            PostWebMessageSafe(JsonSerializer.Serialize(payload, JsonOptions));
        }

        /// <summary>
        /// 获取默认名称排序表配置并推送给前端
        /// </summary>
        private void HandleGetNameSortTable()
        {
            // 调用控制器读取默认排序表与内置关键词 JSON
            string jsonResult = _controller.GetNameSortTableJson();
            var payload = new
            {
                type = "getNameSortTableResult",
                response = JsonDocument.Parse(jsonResult).RootElement
            };
            // 线程安全回传前端
            PostWebMessageSafe(JsonSerializer.Serialize(payload, JsonOptions));
        }

        /// <summary>
        /// 保存用户编辑的默认名称排序表并回传结果
        /// </summary>
        private void HandleSaveNameSortTable(JsonElement root)
        {
            // 提取前端发送的排序表参数载荷
            string payloadJson = root.TryGetProperty("payload", out var payloadProp) ? payloadProp.GetRawText() : "";
            string jsonResult = _controller.SaveNameSortTableJson(payloadJson);
            var payload = new
            {
                type = "saveNameSortTableResult",
                response = JsonDocument.Parse(jsonResult).RootElement
            };
            // 回传保存结果给前端
            PostWebMessageSafe(JsonSerializer.Serialize(payload, JsonOptions));
        }

        /// <summary>
        /// 一键恢复内置默认名称排序表并回传结果
        /// </summary>
        private void HandleResetNameSortTable()
        {
            // 调用控制器恢复并持久化内置默认排序表
            string jsonResult = _controller.ResetNameSortTableJson();
            var payload = new
            {
                type = "resetNameSortTableResult",
                response = JsonDocument.Parse(jsonResult).RootElement
            };
            // 回传恢复结果给前端
            PostWebMessageSafe(JsonSerializer.Serialize(payload, JsonOptions));
        }

        /// <summary>
        /// 在 Excel 宏线程读取当前【元件汇总分布表】分组清单并回传前端
        /// </summary>
        private void HandleGetDistributionSortGroups()
        {
            // 调度至 Excel 主线程队列，规避跨线程 COM 冲突
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                string jsonResult = _controller.GetDistributionSortGroupsJson();
                var payload = new
                {
                    type = "getDistributionSortGroupsResult",
                    response = JsonDocument.Parse(jsonResult).RootElement
                };
                // 线程安全推送分组数据给前端
                PostWebMessageSafe(JsonSerializer.Serialize(payload, JsonOptions));
            });
        }

        /// <summary>
        /// 在 Excel 宏线程应用拖动排序结果到【元件汇总分布表】并回传结果
        /// </summary>
        private void HandleApplyDistributionDragSort(JsonElement root)
        {
            // 提取拖动排序有序分组及保存选项参数
            string payloadJson = root.TryGetProperty("payload", out var payloadProp) ? payloadProp.GetRawText() : "";
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                string jsonResult = _controller.ApplyDistributionDragSortJson(payloadJson);
                var payload = new
                {
                    type = "applyDistributionDragSortResult",
                    response = JsonDocument.Parse(jsonResult).RootElement
                };
                // 线程安全回传执行结果给前端
                PostWebMessageSafe(JsonSerializer.Serialize(payload, JsonOptions));
            });
        }

        /// <summary>
        /// 线程安全向 WebView2 前端推送消息
        /// </summary>
        private void PostWebMessageSafe(string messageJson)
        {
            try
            {
                // 校验句柄与控件存活状态
                if (this.IsDisposed || !this.IsHandleCreated) return;

                // 若在非 UI 线程则调度至主线程执行
                if (this.InvokeRequired)
                {
                    this.BeginInvoke(new Action(() => PostWebMessageSafe(messageJson)));
                    return;
                }

                // 推送消息给 Vue 3 前端
                _webView.CoreWebView2?.PostWebMessageAsString(messageJson);
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[分布调价] 推送消息给前端异常: {ex.Message}");
            }
        }
    }
}
