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
    /// 基于 WebView2 + Vue 3 的“新建项目”宿主窗口
    /// </summary>
    public class CreateProjectForm : Form
    {
        // 声明 WebView2 浏览器控件
        private readonly WebView2 _webView;

        // 导入 Windows 原生 user32.dll 内存接口，用于支持无边框窗体鼠标按住拖拽
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        // 导入 SendMessage 原生函数发送系统标头拖拽消息
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        // 导入 Windows 原生 user32.dll 接口检测物理鼠标按键状态
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern short GetAsyncKeyState(int vKey);

        // Win32 常量: 鼠标左键虚拟键码
        private const int VK_LBUTTON = 0x01;

        // 声明项目控制器
        private readonly ProjectController _projectController;

        // 声明企业设置控制器，用于读取全局企业名称与报价人
        private readonly EnterpriseSettingsController _settingsController;

        // 全局通用的 JSON 序列化规范，开启驼峰转换与忽略大小写
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true,
            WriteIndented = true
        };

        /// <summary>
        /// 构造函数：初始化控制器与 WebView2 控件
        /// </summary>
        public CreateProjectForm()
        {
            // 实例化新建项目控制器
            _projectController = new ProjectController();

            // 实例化企业设置控制器
            _settingsController = new EnterpriseSettingsController();

            // 实例化 WebView2 浏览器控件
            _webView = new WebView2();

            // 配置新建项目窗口基本外观与几何属性
            InitializeFormProperties();

            // 初始化 WebView2 控件布局并挂载
            InitializeWebViewControl();
        }

        /// <summary>
        /// 配置新建项目窗体无边框/固定尺寸与屏幕居中
        /// </summary>
        private void InitializeFormProperties()
        {
            // 设置窗体标题文本
            this.Text = "新建项目";

            // 默认收起状态的显示尺寸调整为 540x430 像素，消除多余表单移除后的垂直留白
            this.ClientSize = new Size(540, 430);

            // 设置窗体在屏幕中央弹窗
            this.StartPosition = FormStartPosition.CenterScreen;

            // 设置无边框窗口样式，去除 WinForm 原生外边框与标题栏
            this.FormBorderStyle = FormBorderStyle.None;

            // 隐藏最大化按钮
            this.MaximizeBox = false;

            // 开启最小化按钮
            this.MinimizeBox = true;

            // 设置背景填充色
            this.BackColor = Color.White;
        }

        /// <summary>
        /// 初始化 WebView2 控件布局与加载监听
        /// </summary>
        private void InitializeWebViewControl()
        {
            // 控件充满当前工作区
            _webView.Dock = DockStyle.Fill;

            // 添加至 Controls 集合
            this.Controls.Add(_webView);

            // 注册 Form Load 异步处理
            this.Load += OnFormLoadAsync;
        }

        /// <summary>
        /// 窗体加载异步事件：初始化 CoreWebView2 并导航至 create_project.html
        /// </summary>
        private async void OnFormLoadAsync(object? sender, EventArgs e)
        {
            try
            {
                // 若窗体已销毁则立即退出
                if (this.IsDisposed || this.Disposing) return;

                // 计算用户 AppData 本地运行数据缓存路径
                string userDataFolder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "XingRen", "XingRenQuote", "WebView2Data");

                // 创建缓存文件夹
                Directory.CreateDirectory(userDataFolder);

                // 创建 WebView2 环境
                var webViewEnv = await CoreWebView2Environment.CreateAsync(null, userDataFolder);

                // 判断窗体有效性
                if (this.IsDisposed || this.Disposing) return;

                // 初始化 CoreWebView2 核心句柄
                await _webView.EnsureCoreWebView2Async(webViewEnv);

                // 挂载前端 postMessage 消息监听
                if (_webView.CoreWebView2 != null)
                {
                    _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;
                }

                // 拼接目标 HTML 页面物理路径
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                // 获取插件实际安装/运行物理目录
                string appDir = Tool.GetAppDirectory();

                // 计算多层备选寻找路径
                string[] candidatePaths = new string[]
                {
                    // 候选路径 1: 插件运行物理目录下的 Resources
                    Path.Combine(appDir, "Resources", "create_project.html"),
                    // 候选路径 2: 插件运行物理目录
                    Path.Combine(appDir, "create_project.html"),
                    // 候选路径 3: 当前 AppDomain 根路径/Resources
                    Path.Combine(baseDir, "Resources", "create_project.html"),
                    // 候选路径 4: 当前 AppDomain 根路径
                    Path.Combine(baseDir, "create_project.html"),
                    // 候选路径 5: 当前工作目录下的 Resources
                    Path.Combine(Directory.GetCurrentDirectory(), "Resources", "create_project.html")
                };

                // 命中目标路径
                string htmlPath = string.Empty;

                // 循环查找首个存在的文件
                foreach (string candidate in candidatePaths)
                {
                    if (File.Exists(candidate))
                    {
                        htmlPath = candidate;
                        break;
                    }
                }

                // 校验文件有效性并导航
                if (!string.IsNullOrEmpty(htmlPath) && File.Exists(htmlPath))
                {
                    _webView.Source = new Uri(htmlPath);
                }
                else
                {
                    MessageBox.Show($"未找到新建项目界面资源文件: {htmlPath}", "警告", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"初始化 WebView2 控件失败: {ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        /// <summary>
        /// 响应 Vue 3 前端发来的 JSON 交互消息
        /// </summary>
        private async void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                // 声明接收到的消息 JSON 文本
                string messageJson = string.Empty;

                // 独立尝试读取纯文本消息（规避参数类型不符引起的 ArgumentException）
                try
                {
                    messageJson = e.TryGetWebMessageAsString();
                }
                catch (Exception ex)
                {
                    // 记录轻量容错日志
                    LogHelper.WriteLog($"[CreateProjectForm] TryGetWebMessageAsString 容错: {ex.Message}");
                }

                // 若文本为空，尝试降级读取 WebMessageAsJson（独立保护防没有注册类 COM 异常）
                if (string.IsNullOrWhiteSpace(messageJson))
                {
                    try
                    {
                        messageJson = e.WebMessageAsJson;
                    }
                    catch (Exception ex)
                    {
                        // 记录轻量容错日志
                        LogHelper.WriteLog($"[CreateProjectForm] WebMessageAsJson 降级容错: {ex.Message}");
                    }
                }

                // 若依然为空则安全退出
                if (string.IsNullOrWhiteSpace(messageJson)) return;

                // 解析 JSON 文档
                using var doc = JsonDocument.Parse(messageJson);

                // 获取 Root 节点
                var root = doc.RootElement;

                // 获取 action 指令
                string action = root.TryGetProperty("action", out var actProp) ? actProp.GetString() ?? "" : "";

                // 判断动作分支
                switch (action)
                {
                    // 获取窗体初始化所需数据
                    case "getInitData":
                        // 自动生成纯日期结构单号 (例如 261008)
                        string qNum = _projectController.GenerateQuoteNumber();

                        // 优先从全局设置中获取用户自定义的新建项目默认保存目录，未设置时回退至系统桌面
                        string sPath = Tool.GetDefaultProjectDirectory();

                        // 读取“企业设置”中保存的单位名称、英文名称、联系人、电话与报价人
                        EnterpriseSettingsData settingData = await _settingsController.LoadSettingsAsync();

                        // 构造回发给前端的数据包，完整包含当前系统日期、企业中英文名称及联系人信息
                        var initMsg = new
                        {
                            action = "renderInitData",
                            projectDate = DateTime.Now.ToString("yyyy年MM月dd日"),
                            quoteNumber = qNum,
                            savePath = sPath,
                            companyName = settingData.CompanyName,
                            // 同步企业英文名称，保障新建项目回填
                            englishName = settingData.EnglishName,
                            // 同步企业联系人
                            companyContact = settingData.ContactPerson,
                            // 同步企业联系电话
                            companyPhone = settingData.ContactPhone,
                            quoter = settingData.Quoter
                        };

                        // 回发 JSON 给 Vue 3 前端 (跨线程安全)
                        PostWebMessageSafe(JsonSerializer.Serialize(initMsg, JsonOptions));
                        break;

                    // 重新生成报价单号
                    case "refreshQuoteNumber":
                        // 生成新单号
                        string newQNum = _projectController.GenerateQuoteNumber();

                        // 回发 setQuoteNumber (跨线程安全)
                        var qMsg = new { action = "setQuoteNumber", quoteNumber = newQNum };
                        PostWebMessageSafe(JsonSerializer.Serialize(qMsg, JsonOptions));
                        break;

                    // 动态调整窗口高度 (收起 vs 展开)
                    case "toggleExpand":
                        if (root.TryGetProperty("expanded", out var expProp))
                        {
                            bool isExp = expProp.GetBoolean();
                            SafeInvoke(() =>
                            {
                                // 展开状态设为 680 像素高度；精简后收起状态设为 430 像素高度
                                this.ClientSize = isExp ? new Size(540, 680) : new Size(540, 430);
                            });
                        }
                        break;

                    // 选择保存文件夹：接收前端当前输入的保存目录并定位
                    case "selectFolder":
                        string curSavePath = root.TryGetProperty("currentPath", out var pProp) ? pProp.GetString() ?? "" : "";
                        SelectSaveFolder(curSavePath);
                        break;

                    // 提交开始报价：在 Excel 主线程新建 Workbook，复制 CabinetTemplate.xlsx 及其工作表并填入数据
                    case "startQuotation":
                        if (root.TryGetProperty("data", out var dataProp))
                        {
                            // 解析前端提交的新建项目表单数据
                            var model = JsonSerializer.Deserialize<CreateProjectModel>(dataProp.GetRawText(), JsonOptions);
                            if (model != null)
                            {
                                // 调度到主线程安全执行 Excel COM 操作
                                SafeInvoke(() =>
                                {
                                    try
                                    {
                                        // 在主线程同步执行创建项目工作簿、复制工作表与单元格数据填入
                                        bool success = _projectController.CreateProject(model);

                                        // 通知前端操作结果
                                        var resultMsg = new
                                        {
                                            action = "startQuotationResult",
                                            success = success,
                                            message = success ? "项目创建成功" : "创建项目工作簿失败"
                                        };
                                        PostWebMessageSafe(JsonSerializer.Serialize(resultMsg, JsonOptions));

                                        if (success)
                                        {
                                            // 显式关闭当前新建项目弹窗并激活工作簿 (UI 线程执行)
                                            this.Close();
                                            // 检查是否记录了新建的目标工作簿路径
                                            if (!string.IsNullOrEmpty(ProjectController.LastCreatedTargetFilePath))
                                            {
                                                // 立即同步激活新创建的目标工作簿
                                                ExcelServices.ActivateCreatedWorkbook(ProjectController.LastCreatedTargetFilePath);
                                            }
                                        }
                                    }
                                    catch (Exception ex)
                                    {
                                        // 记录异常日志
                                        LogHelper.WriteLog($"执行 startQuotation 异常: {ex.Message}");
                                        // 向前端异步回传失败结果，坚决不调用阻塞式 MessageBox.Show 避免 Chromium IPC 模态死锁
                                        var failMsg = new
                                        {
                                            action = "startQuotationResult",
                                            success = false,
                                            message = $"创建项目发生异常: {ex.Message}"
                                        };
                                        PostWebMessageSafe(JsonSerializer.Serialize(failMsg, JsonOptions));
                                    }
                                });
                            }
                        }
                        break;

                    // 取消动作
                    case "cancel":
                        SafeInvoke(() => this.Close());
                        break;

                    // 响应窗口平滑位移拖拽 (基于非模态物理增量，彻底杜绝 Win32 模态循环死锁导致 Excel 崩溃)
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

                    // 响应 HTML 顶栏拖拽指令 (旧版兼容兜底)
                    case "dragWindow":
                        SafeInvoke(() =>
                        {
                            // 物理校验：若用户在消息派发延迟期间已松开鼠标左键，直接丢弃，绝不触发系统模态拖拽死锁
                            if ((GetAsyncKeyState(VK_LBUTTON) & 0x8000) != 0)
                            {
                                // 释放当前鼠标捕获句柄
                                ReleaseCapture();
                                // 发送 WM_NCLBUTTONDOWN (0xA1) 消息触发原生无边框窗口拖拽
                                SendMessage(this.Handle, 0xA1, (IntPtr)0x2, IntPtr.Zero);
                            }
                        });
                        break;
                }
            }
            catch (Exception ex)
            {
                // 记录异常日志，避免在消息循环抛出阻断性模态弹窗导致死锁
                LogHelper.WriteLog($"[CreateProjectForm] 处理消息发生错误: {ex.Message}");
            }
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

        /// <summary>
        /// 弹出文件夹选择对话框更新保存路径
        /// <summary>
        /// 弹出本地文件夹选择对话框以选定项目新建与出报表的目标路径
        /// 遵循规范：独立 STA 线程异步执行，彻底杜绝模态循环阻塞 WebView2
        /// </summary>
        /// <param name="initialPath">当前界面中填写的保存目录，存在时直接定位至该目录下</param>
        private void SelectSaveFolder(string initialPath = "")
        {
            // 启动独立的 STA 工作线程弹出文件夹对话框
            var dialogThread = new System.Threading.Thread(() =>
            {
                try
                {
                    // 实例化 FolderBrowserDialog 文件夹浏览器
                    using var dialog = new FolderBrowserDialog
                    {
                        // 设置说明提示文本
                        Description = "请选择项目新建与出报表保存目录",
                        // 允许用户创建新文件夹
                        ShowNewFolderButton = true
                    };

                    // 若传入了有效的当前保存目录且物理路径存在，直接默认定位至该目录下
                    if (!string.IsNullOrWhiteSpace(initialPath) && Directory.Exists(initialPath))
                    {
                        // 定位初始浏览路径
                        dialog.SelectedPath = initialPath;
                    }

                    // 独立模态循环执行，绝不阻塞 UI 主线程与 WebView2
                    if (dialog.ShowDialog() == DialogResult.OK && !string.IsNullOrWhiteSpace(dialog.SelectedPath))
                    {
                        string chosenPath = dialog.SelectedPath;
                        // 线程安全切回主线程通知前端
                        SafeInvoke(() =>
                        {
                            var msg = new { action = "setSavePath", savePath = chosenPath };
                            PostWebMessageSafe(JsonSerializer.Serialize(msg, JsonOptions));
                        });
                    }
                }
                catch (Exception ex)
                {
                    // 记录异常日志
                    LogHelper.WriteLog($"[CreateProjectForm] SelectSaveFolder 异常: {ex.Message}");
                }
            });
            // 设定为 STA 单线程单元模式
            dialogThread.SetApartmentState(System.Threading.ApartmentState.STA);
            dialogThread.IsBackground = true;
            dialogThread.Start();
        }

        /// <summary>
        /// 窗体关闭时显式释放 WebView2 控件资源，杜绝进程残留与 Excel 退出阻塞
        /// </summary>
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            try
            {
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
                LogHelper.WriteLog($"[CreateProjectForm] OnFormClosing 释放异常: {ex.Message}");
            }
            base.OnFormClosing(e);
        }
    }
}
