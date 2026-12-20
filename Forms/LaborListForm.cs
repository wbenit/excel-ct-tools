using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text.Json;
using System.Windows.Forms;
using ExcelAddInDemo.Controllers;
using Microsoft.Web.WebView2.WinForms;

namespace ExcelAddInDemo.Forms
{
    /// <summary>
    /// 基于 WebView2 + Vue 3 + Element Plus 的“人工清单分类选择”向导窗口
    /// 遵循主色调 #009688、弹性布局、无水平滚动条与安全拖拽解耦规范
    /// </summary>
    public class LaborListForm : Form
    {
        // 声明 WebView2 浏览器核心控件、宿主辅助器与人工清单业务控制器
        private readonly WebView2 _webView;
        private readonly WebViewHostHelper _hostHelper;
        private readonly LaborListController _controller;

        /// <summary>
        /// 构造函数: 初始化控制器、WebView2 控件及窗口外观
        /// </summary>
        public LaborListForm()
        {
            // 实例化人工清单控制器与 WebView2 控件
            _controller = new LaborListController(this);
            _webView = new WebView2 { Dock = DockStyle.Fill };
            // 绑定通用组合式 WebView2 宿主辅助器
            _hostHelper = new WebViewHostHelper(this, _webView, nameof(LaborListForm));

            // 配置 Form 窗体尺寸与无边框外观 (480x430)
            this.Text = "导出人工清单 - 选择分类表";
            this.ClientSize = new Size(480, 430);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.FormBorderStyle = FormBorderStyle.None;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.BackColor = Color.White;

            // 挂载 WebView2 并绑定异步初始化加载
            this.Controls.Add(_webView);
            this.Load += async (s, e) => await _hostHelper.InitializeAsync(
                "WebView2_LaborList",
                "labor_list.html",
                HandleWebMessage,
                missingFileTip: "未找到人工清单向导界面资源文件: labor_list.html");
        }

        /// <summary>
        /// 接收前端 Vue 3 postMessage 交互指令的核心路由器
        /// </summary>
        private void HandleWebMessage(string jsonString)
        {
            try
            {
                // 解析前端传递的 JSON 消息体并提取 action 标识
                using var jsonDoc = JsonDocument.Parse(jsonString);
                var root = jsonDoc.RootElement;
                if (!root.TryGetProperty("action", out var actionProp)) return;
                string action = actionProp.GetString() ?? string.Empty;

                // 优先交给宿主辅助器处理 dragWindow / closeWindow 等通用窗口指令
                if (_hostHelper.TryHandleCommonWindowAction(root, action)) return;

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
                            hasExistingLaborList = initData.HasExistingLaborList
                        }, Tool.JsonCamelCase));
                        break;

                    // 2. 前端提交勾选的分类列表并开始导出人工清单
                    case "exportLaborList":
                        var selectedCategories = new List<string>();
                        if (root.TryGetProperty("selectedCategories", out var catsProp) && catsProp.ValueKind == JsonValueKind.Array)
                        {
                            foreach (var item in catsProp.EnumerateArray())
                            {
                                string cName = item.GetString() ?? "";
                                if (!string.IsNullOrWhiteSpace(cName)) selectedCategories.Add(cName);
                            }
                        }

                        // 调用控制器执行静默导出并将结果以对象形式回传给前端
                        var result = _controller.ExportLaborList(selectedCategories);
                        PostWebMessageSafe(JsonSerializer.Serialize(new
                        {
                            action = "exportCompleted",
                            success = result.Success,
                            message = result.Message,
                            cabinetCount = result.CabinetCount,
                            totalAmount = result.TotalAmount
                        }, Tool.JsonCamelCase));
                        break;
                }
            }
            catch (Exception ex)
            {
                // 记录前端消息处理异常
                LogHelper.WriteLog($"LaborListForm 处理前端消息异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 跨线程安全向前端 WebView2 投递 JSON 对象消息（labor_list.html 直接消费 event.data 对象）
        /// </summary>
        public void PostWebMessageSafe(string json)
        {
            // 保持 PostWebMessageAsJson 行为以兼容前端 event.data.action 读取方式
            _hostHelper.PostJsonSafe(json, asString: false);
        }
    }
}
