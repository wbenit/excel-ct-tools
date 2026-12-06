using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelAddInDemo.Models;
using ExcelDna.Integration;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace ExcelAddInDemo.Forms
{
    /// <summary>
    /// 基于 WebView2 + Vue 3 的“跨表查找”无边框宿主窗口
    /// 遵循规则 3: 窗口类仅负责宿主容器、系统对话框线程解耦与前后端消息转发，绝不包含任何 Excel COM 操作
    /// </summary>
    public class CrossSheetFindForm : Form
    {
        // WebView2 主渲染控件
        private readonly WebView2 _webView;

        // 当前后台查找任务的取消令牌源
        private CancellationTokenSource? _findCts;

        // 最近一次从 Excel 侧刷新出的已打开工作簿路径缓存 (用于外部文件自动去重)
        private List<string> _cachedOpenedPaths = new List<string>();

        // 上次浏览文件或文件夹的默认起始目录
        private string _lastBrowseDir = string.Empty;

        // Windows 原生拖拽窗口 API 导入
        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        // Windows 原生消息投递 API 导入
        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        // Win32 标题栏拖动及无边框缩放常量 --硬编码: Win32 窗口消息与命中测试常量--
        private const int WM_NCLBUTTONDOWN = 0xA1;
        private const int HTCAPTION = 0x2;
        private const int WM_NCHITTEST = 0x84;
        private const int HTLEFT = 10;
        private const int HTRIGHT = 11;
        private const int HTTOP = 12;
        private const int HTTOPLEFT = 13;
        private const int HTTOPRIGHT = 14;
        private const int HTBOTTOM = 15;
        private const int HTBOTTOMLEFT = 16;
        private const int HTBOTTOMRIGHT = 17;

        // 窗口边缘缩放感应像素宽度 --硬编码: 无边框拖拽缩放边缘热区像素--
        private const int ResizeGripSize = 6;

        // 通用 JSON 序列化选项
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
            PropertyNameCaseInsensitive = true
        };

        /// <summary>
        /// 构造函数: 初始化无边框窗体与 WebView2 容器
        /// </summary>
        public CrossSheetFindForm()
        {
            // 实例化 WebView2 控件
            _webView = new WebView2();
            // 配置窗体外观与尺寸
            InitializeFormProperties();
            // 挂载 WebView2 并绑定生命周期事件
            InitializeWebViewControl();
        }

        /// <summary>
        /// 配置现代无边框窗体属性 (1140x700 像素，支持缩放与最大化)
        /// </summary>
        private void InitializeFormProperties()
        {
            // 设置窗体名称
            this.Text = "跨表查找";
            // 设置默认初始窗口尺寸 --硬编码: 跨表查找窗口标准宽高--
            this.ClientSize = new Size(1140, 700);
            // 设置最小可用尺寸 --硬编码: 跨表查找窗口最小限制尺寸--
            this.MinimumSize = new Size(900, 560);
            // 居中弹出
            this.StartPosition = FormStartPosition.CenterScreen;
            // 无边框现代样式
            this.FormBorderStyle = FormBorderStyle.None;
            // 允许缩放及最大化还原
            this.MaximizeBox = true;
            this.MinimizeBox = true;
            // 默认不强制置顶，避免遮挡 Excel，可在界面右上角按需切换置顶
            this.TopMost = false;
            // 设置底色防止白屏闪烁
            this.BackColor = Color.White;
            // 窗口关闭前安全终止正在进行的查找任务
            this.FormClosing += OnFormClosingHandler;
        }

        /// <summary>
        /// 挂载并配置 WebView2 控件
        /// </summary>
        private void InitializeWebViewControl()
        {
            // 填充整个客户区
            _webView.Dock = DockStyle.Fill;
            _webView.DefaultBackgroundColor = Color.White;
            // 添加至控件集合
            this.Controls.Add(_webView);
            // 订阅 Load 事件进行异步加载
            this.Load += OnFormLoadAsync;
        }

        /// <summary>
        /// 处理无边框窗口四边及四角缩放命中测试
        /// </summary>
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCHITTEST && this.WindowState == FormWindowState.Normal)
            {
                base.WndProc(ref m);
                // 解析屏幕坐标并转换为窗体客户区坐标
                Point pos = this.PointToClient(new Point(m.LParam.ToInt32()));
                bool left = pos.X <= ResizeGripSize;
                bool right = pos.X >= this.ClientSize.Width - ResizeGripSize;
                bool top = pos.Y <= ResizeGripSize;
                bool bottom = pos.Y >= this.ClientSize.Height - ResizeGripSize;

                // 返回对应边缘或角区的缩放热区编码
                if (left && top) { m.Result = (IntPtr)HTTOPLEFT; return; }
                if (right && top) { m.Result = (IntPtr)HTTOPRIGHT; return; }
                if (left && bottom) { m.Result = (IntPtr)HTBOTTOMLEFT; return; }
                if (right && bottom) { m.Result = (IntPtr)HTBOTTOMRIGHT; return; }
                if (left) { m.Result = (IntPtr)HTLEFT; return; }
                if (right) { m.Result = (IntPtr)HTRIGHT; return; }
                if (top) { m.Result = (IntPtr)HTTOP; return; }
                if (bottom) { m.Result = (IntPtr)HTBOTTOM; return; }
                return;
            }
            base.WndProc(ref m);
        }

        /// <summary>
        /// 异步初始化 WebView2 内核并加载前端 Vue 3 页面
        /// </summary>
        private async void OnFormLoadAsync(object? sender, EventArgs e)
        {
            try
            {
                if (this.IsDisposed || this.Disposing) return;

                // 获取插件统一 WebView2 用户数据目录
                string userDataFolder = Tool.GetWebView2UserDataFolder();
                Directory.CreateDirectory(userDataFolder);

                // 创建核心环境并完成挂载
                var webViewEnv = await CoreWebView2Environment.CreateAsync(null, userDataFolder);
                if (this.IsDisposed || this.Disposing) return;

                await _webView.EnsureCoreWebView2Async(webViewEnv);
                if (_webView.CoreWebView2 != null)
                {
                    _webView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;
                }

                // 候选路径查找前端页面文件 --硬编码: 前端页面相对路径文件名--
                const string pageFileName = "cross_sheet_find.html";
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                string appDir = Tool.GetAppDirectory();
                string[] candidatePaths = new string[]
                {
                    Path.Combine(baseDir, "Resources", pageFileName),
                    Path.Combine(baseDir, "..", "Resources", pageFileName),
                    Path.Combine(baseDir, "publish", "Resources", pageFileName),
                    Path.Combine(appDir, "Resources", pageFileName),
                    Path.Combine(Directory.GetCurrentDirectory(), "Resources", pageFileName)
                };

                // 定位物理存在的前端 HTML 文件
                string htmlPath = string.Empty;
                foreach (string candidate in candidatePaths)
                {
                    if (File.Exists(candidate))
                    {
                        htmlPath = candidate;
                        break;
                    }
                }

                if (!string.IsNullOrEmpty(htmlPath))
                {
                    _webView.Source = new Uri(htmlPath);
                }
                else
                {
                    MessageBox.Show($"未找到跨表查找前端资源文件: {pageFileName}", "警告", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"初始化跨表查找界面异常: {ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                LogHelper.WriteLog($"[跨表查找] CrossSheetFindForm 加载异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 处理来自前端 Vue 3 的所有 WebMessage 指令
        /// </summary>
        private void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                string messageJson = e.TryGetWebMessageAsString();
                if (string.IsNullOrWhiteSpace(messageJson)) return;

                using var doc = JsonDocument.Parse(messageJson);
                var root = doc.RootElement;
                if (!root.TryGetProperty("action", out var actionProp)) return;

                string action = actionProp.GetString() ?? string.Empty;
                switch (action)
                {
                    case "pageReady":
                        // 页面挂载完成后拉取用户偏好与当前已打开工作簿
                        HandlePageReady();
                        break;

                    case "refreshOpenedWorkbooks":
                        // 刷新当前 Excel 已打开工作簿清单
                        bool incHiddenRefresh = root.TryGetProperty("includeHiddenSheets", out var ihProp) && ihProp.GetBoolean();
                        HandleRefreshOpenedWorkbooks(incHiddenRefresh);
                        break;

                    case "browseFiles":
                        // 在独立 STA 线程弹出多文件选择框
                        bool incHiddenFiles = root.TryGetProperty("includeHiddenSheets", out var ihfProp) && ihfProp.GetBoolean();
                        HandleBrowseFiles(incHiddenFiles);
                        break;

                    case "browseFolder":
                        // 在独立 STA 线程弹出文件夹选择框并批量扫描
                        bool incSub = root.TryGetProperty("includeSubfolders", out var subProp) && subProp.GetBoolean();
                        bool incHiddenDir = root.TryGetProperty("includeHiddenSheets", out var ihdProp) && ihdProp.GetBoolean();
                        HandleBrowseFolder(incSub, incHiddenDir);
                        break;

                    case "pickSelection":
                        // 从 Excel 拾取当前选中单元格区域地址
                        HandlePickSelection();
                        break;

                    case "startFind":
                        // 反序列化查找请求并调度执行
                        var findReq = JsonSerializer.Deserialize<CrossSheetFindRequest>(messageJson, JsonOptions);
                        if (findReq != null)
                        {
                            HandleStartFind(findReq);
                        }
                        break;

                    case "cancelFind":
                        // 取消当前正在进行的查找任务
                        CancelActiveFind();
                        break;

                    case "locateResult":
                        // 跳转查看目标单元格
                        var locReq = JsonSerializer.Deserialize<CrossSheetLocateRequest>(messageJson, JsonOptions);
                        if (locReq != null)
                        {
                            HandleLocateResult(locReq);
                        }
                        break;

                    case "exportResults":
                        // 导出当前筛选后的结果到工作表
                        var expReq = JsonSerializer.Deserialize<CrossSheetExportRequest>(messageJson, JsonOptions);
                        if (expReq != null)
                        {
                            HandleExportResults(expReq);
                        }
                        break;

                    case "savePrefs":
                        // 持久化保存用户列勾选与搜索偏好
                        var prefs = JsonSerializer.Deserialize<CrossSheetUserPrefs>(messageJson, JsonOptions);
                        if (prefs != null)
                        {
                            ExcelServices.SaveCrossSheetFindPrefs(prefs);
                        }
                        break;

                    case "toggleTopMost":
                        // 切换窗口置顶状态
                        bool topMost = root.TryGetProperty("topMost", out var tmProp) && tmProp.GetBoolean();
                        SafeInvoke(() => { this.TopMost = topMost; });
                        break;

                    case "minimizeWindow":
                        // 最小化窗口
                        SafeInvoke(() => { this.WindowState = FormWindowState.Minimized; });
                        break;

                    case "toggleMaximize":
                        // 切换最大化与正常窗口状态
                        SafeInvoke(() =>
                        {
                            this.WindowState = this.WindowState == FormWindowState.Maximized
                                ? FormWindowState.Normal
                                : FormWindowState.Maximized;
                            PostMessageSafe("windowStateChanged", new { maximized = this.WindowState == FormWindowState.Maximized });
                        });
                        break;

                    case "dragWindow":
                        // 无边框标题栏拖拽移动
                        SafeInvoke(() =>
                        {
                            if (this.WindowState == FormWindowState.Normal)
                            {
                                ReleaseCapture();
                                SendMessage(this.Handle, WM_NCLBUTTONDOWN, (IntPtr)HTCAPTION, IntPtr.Zero);
                            }
                        });
                        break;

                    case "closeDialog":
                        // 关闭窗口
                        SafeInvoke(this.Close);
                        break;
                }
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[跨表查找] WebMessage 处理异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 初始化前端偏好与已打开工作簿列表
        /// </summary>
        private void HandlePageReady()
        {
            var prefs = ExcelServices.LoadCrossSheetFindPrefs();
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                // 在 Excel 主线程获取已打开工作簿树
                var opened = ExcelServices.GetOpenedWorkbooksForFind(prefs.IncludeHiddenSheets);
                UpdateOpenedPathCache(opened);
                SafeInvoke(() =>
                {
                    PostMessageSafe("initData", new
                    {
                        prefs = prefs,
                        workbooks = opened,
                        topMost = this.TopMost
                    });
                });
            });
        }

        /// <summary>
        /// 刷新当前 Excel 已打开工作簿清单
        /// </summary>
        private void HandleRefreshOpenedWorkbooks(bool includeHiddenSheets)
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                var opened = ExcelServices.GetOpenedWorkbooksForFind(includeHiddenSheets);
                UpdateOpenedPathCache(opened);
                SafeInvoke(() =>
                {
                    PostMessageSafe("openedWorkbooksUpdated", new { workbooks = opened });
                });
            });
        }

        /// <summary>
        /// 在独立 STA 后台线程打开多文件选择框，防止阻塞 WebView2 IPC
        /// </summary>
        private void HandleBrowseFiles(bool includeHiddenSheets)
        {
            var thread = new Thread(() =>
            {
                try
                {
                    using var dlg = new OpenFileDialog
                    {
                        Title = "选择要参与跨表查找的 Excel 文件（可多选）",
                        Filter = "Excel 工作簿 (*.xlsx;*.xlsm;*.xls)|*.xlsx;*.xlsm;*.xls|所有文件 (*.*)|*.*",
                        Multiselect = true
                    };
                    if (!string.IsNullOrWhiteSpace(_lastBrowseDir) && Directory.Exists(_lastBrowseDir))
                    {
                        dlg.InitialDirectory = _lastBrowseDir;
                    }

                    if (dlg.ShowDialog() == DialogResult.OK && dlg.FileNames.Length > 0)
                    {
                        string? dir = Path.GetDirectoryName(dlg.FileNames[0]);
                        if (!string.IsNullOrWhiteSpace(dir)) _lastBrowseDir = dir;

                        // 探测工作表结构并过滤已在 Excel 中打开的文件
                        var added = ExcelServices.InspectLocalExcelFilesForFind(
                            dlg.FileNames,
                            includeHiddenSheets,
                            "file",
                            _cachedOpenedPaths
                        );

                        SafeInvoke(() =>
                        {
                            PostMessageSafe("localWorkbooksAdded", new
                            {
                                workbooks = added,
                                message = $"已扫描 {dlg.FileNames.Length} 个文件，新增 {added.Count} 个外部工作簿。"
                            });
                        });
                    }
                }
                catch (Exception ex)
                {
                    SafeInvoke(() =>
                    {
                        PostMessageSafe("localWorkbooksAdded", new
                        {
                            workbooks = new List<CrossSheetWorkbookDto>(),
                            error = $"选择文件失败: {ex.Message}"
                        });
                    });
                }
            });

            // 必须指定 STA 单线程单元模式以运行系统文件对话框
            thread.SetApartmentState(ApartmentState.STA);
            thread.IsBackground = true;
            thread.Start();
        }

        /// <summary>
        /// 在独立 STA 后台线程打开文件夹选择框并扫描内部 Excel 文件
        /// </summary>
        private void HandleBrowseFolder(bool includeSubfolders, bool includeHiddenSheets)
        {
            var thread = new Thread(() =>
            {
                try
                {
                    using var dlg = new FolderBrowserDialog
                    {
                        Description = "请选择包含 Excel 文件的文件夹",
                        ShowNewFolderButton = false
                    };
                    if (!string.IsNullOrWhiteSpace(_lastBrowseDir) && Directory.Exists(_lastBrowseDir))
                    {
                        dlg.SelectedPath = _lastBrowseDir;
                    }

                    if (dlg.ShowDialog() == DialogResult.OK && !string.IsNullOrWhiteSpace(dlg.SelectedPath))
                    {
                        _lastBrowseDir = dlg.SelectedPath;
                        var (added, error) = ExcelServices.ScanFolderExcelFilesForFind(
                            dlg.SelectedPath,
                            includeSubfolders,
                            includeHiddenSheets,
                            _cachedOpenedPaths
                        );

                        SafeInvoke(() =>
                        {
                            PostMessageSafe("localWorkbooksAdded", new
                            {
                                workbooks = added,
                                error = error,
                                message = string.IsNullOrEmpty(error)
                                    ? $"从文件夹【{Path.GetFileName(dlg.SelectedPath)}】导入 {added.Count} 个未打开工作簿。"
                                    : string.Empty
                            });
                        });
                    }
                }
                catch (Exception ex)
                {
                    SafeInvoke(() =>
                    {
                        PostMessageSafe("localWorkbooksAdded", new
                        {
                            workbooks = new List<CrossSheetWorkbookDto>(),
                            error = $"选择文件夹失败: {ex.Message}"
                        });
                    });
                }
            });

            thread.SetApartmentState(ApartmentState.STA);
            thread.IsBackground = true;
            thread.Start();
        }

        /// <summary>
        /// 通过 Excel 主线程拾取当前选区地址
        /// </summary>
        private void HandlePickSelection()
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                var (success, address, message) = ExcelServices.PickCurrentExcelSelectionAddress();
                SafeInvoke(() =>
                {
                    PostMessageSafe("selectionPicked", new
                    {
                        success = success,
                        address = address,
                        message = message
                    });
                });
            });
        }

        /// <summary>
        /// 启动跨表查找流水线: 先主线程截断 COM 快照，再后台线程并发扫描与匹配
        /// </summary>
        private void HandleStartFind(CrossSheetFindRequest req)
        {
            // 先终止上一次未完成任务
            CancelActiveFind();
            var cts = new CancellationTokenSource();
            _findCts = cts;

            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                if (cts.IsCancellationRequested) return;

                // 阶段 1: 在 Excel 主线程一次性截取已打开工作簿及 .xls 文件的二维数组快照
                List<ExcelServices.CrossSheetMemorySheet> snapshots;
                List<string> preWarnings;
                try
                {
                    snapshots = ExcelServices.CaptureComWorkbookSnapshots(req, out preWarnings);
                }
                catch (Exception ex)
                {
                    SafeInvoke(() =>
                    {
                        PostMessageSafe("findCompleted", new CrossSheetFindResponse
                        {
                            Success = false,
                            Message = $"读取已打开工作簿失败: {ex.Message}"
                        });
                    });
                    return;
                }

                // 阶段 2: 脱离 Excel 主线程执行高强度纯内存与 OpenXML 流式查找
                Task.Run(() =>
                {
                    var response = ExcelServices.ExecuteCrossSheetFind(
                        req,
                        snapshots,
                        preWarnings,
                        (wbName, done, total) =>
                        {
                            SafeInvoke(() =>
                            {
                                PostMessageSafe("findProgress", new
                                {
                                    currentWorkbook = wbName,
                                    done = done,
                                    total = total
                                });
                            });
                        },
                        cts.Token
                    );

                    SafeInvoke(() =>
                    {
                        PostMessageSafe("findCompleted", response);
                    });
                }, cts.Token);
            });
        }

        /// <summary>
        /// 调度 Excel 主线程执行穿透跳转查看
        /// </summary>
        private void HandleLocateResult(CrossSheetLocateRequest req)
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                var res = ExcelServices.LocateCrossSheetResult(req);
                SafeInvoke(() =>
                {
                    PostMessageSafe("locateCompleted", res);
                });
            });
        }

        /// <summary>
        /// 调度 Excel 主线程执行导出结果到工作表
        /// </summary>
        private void HandleExportResults(CrossSheetExportRequest req)
        {
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                var res = ExcelServices.ExportCrossSheetFindResults(req);
                SafeInvoke(() =>
                {
                    PostMessageSafe("exportCompleted", res);
                });
            });
        }

        /// <summary>
        /// 更新已打开工作簿路径缓存
        /// </summary>
        private void UpdateOpenedPathCache(List<CrossSheetWorkbookDto> opened)
        {
            var list = new List<string>();
            foreach (var wb in opened)
            {
                if (!string.IsNullOrWhiteSpace(wb.FullPath))
                {
                    list.Add(wb.FullPath);
                }
            }
            _cachedOpenedPaths = list;
        }

        /// <summary>
        /// 取消当前正在运行的查找任务并释放令牌源
        /// </summary>
        private void CancelActiveFind()
        {
            try
            {
                if (_findCts != null)
                {
                    _findCts.Cancel();
                    _findCts.Dispose();
                    _findCts = null;
                }
            }
            catch { }
        }

        /// <summary>
        /// 窗体关闭前释放取消令牌
        /// </summary>
        private void OnFormClosingHandler(object? sender, FormClosingEventArgs e)
        {
            CancelActiveFind();
        }

        /// <summary>
        /// 线程安全向前端 WebView2 发送消息
        /// </summary>
        private void PostMessageSafe(string actionName, object data)
        {
            if (this.IsDisposed || this.Disposing) return;
            if (_webView.CoreWebView2 == null) return;

            try
            {
                var payload = new
                {
                    action = actionName,
                    data = data
                };
                string json = JsonSerializer.Serialize(payload, JsonOptions);
                _webView.CoreWebView2.PostWebMessageAsString(json);
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[跨表查找] PostMessageSafe 异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 线程安全调度 UI 线程动作
        /// </summary>
        private void SafeInvoke(Action action)
        {
            if (this.IsDisposed || this.Disposing) return;
            if (this.InvokeRequired)
            {
                this.BeginInvoke(action);
            }
            else
            {
                action();
            }
        }
    }
}
