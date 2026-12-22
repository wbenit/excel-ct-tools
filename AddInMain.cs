using System;
using System.IO;
using System.Reflection;
using ExcelDna.Integration;

namespace ExcelAddInDemo
{
    /// <summary>
    /// Excel 插件主入口类，实现 IExcelAddIn 接口响应加载与卸载事件
    /// </summary>
    public class AddInMain : IExcelAddIn
    {
        /// <summary>
        /// 当 Excel 加载本插件 XLL 时触发此方法
        /// </summary>
        public void AutoOpen()
        {
            // 注册全局程序集动态解析句柄，防止单文件加载项找不到依赖 DLL
            AppDomain.CurrentDomain.AssemblyResolve += OnAssemblyResolve;

            // 使用 QueueAsMacro 延迟注册事件，确保 Excel COM 消息循环完全就绪后挂载
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                // 统一注册 Excel 全局事件与右键菜单
                ExcelEventManager.RegisterEvents();

                // 初始化共享默认目录与模板首装播种（不覆盖用户已有文件）
                Tool.EnsureSharedDefaultsSeeded();

                // 静默恢复本地 DPAPI 加密授权租约并开启后台心跳（启动期不弹窗）
                Auth.PluginAuthService.Instance.InitializeSilent();

                // 从本地安全加密凭据中静默恢复登录会话及工作组 (DPAPI)
                ExcelServices.RestoreUserSession();

                // 若之前配置开启了聚光灯，自动恢复开启
                if (Models.SpotlightConfig.Current.IsEnabled)
                {
                    // 启动聚光灯服务 (内部已具备工作簿就绪判断，未就绪时自动静默)
                    ExcelServices.EnableSpotlight();
                }

                // 延迟异步静默检查三端插件版本（网络异常不打扰启动）
                ExcelServices.StartBackgroundVersionCheckAsync();
            });
        }

        /// <summary>
        /// 当 Excel 卸载本插件时触发此方法
        /// </summary>
        public void AutoClose()
        {
            // 注销全局程序集动态解析句柄
            AppDomain.CurrentDomain.AssemblyResolve -= OnAssemblyResolve;

            // 释放统一授权心跳定时器资源
            Auth.PluginAuthService.Instance.Dispose();

            // 强制释放所有隐藏保活的高频 WebView2 窗体，防止阻塞 Excel 进程退出
            ExcelServices.DisposeKeepAliveForms();

            // 统一注销 Excel 全局事件并清理注册的右键菜单控件，保障环境整洁
            ExcelEventManager.UnregisterEvents();

            // 安全清理与释放 AutoCAD 嵌入窗口，确保 CAD 归还至独立桌面状态，防止随 Excel 异常退出
            Services.CadEmbedManager.Cleanup();
        }

        /// <summary>
        /// 程序集缺失时的动态寻找与加载回调
        /// </summary>
        private static Assembly? OnAssemblyResolve(object? sender, ResolveEventArgs args)
        {
            try
            {
                // 获取缺少程序集的简单名称
                string assemblyName = new AssemblyName(args.Name).Name + ".dll";

                // 计算当前 BaseDirectory 绝对路径
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;

                // 拼接程序集目标路径
                string targetPath = Path.Combine(baseDir, assemblyName);

                // 判断目标路径下的 DLL 是否存在
                if (File.Exists(targetPath))
                {
                    // 动态从硬盘加载所需的程序集
                    return Assembly.LoadFrom(targetPath);
                }
            }
            catch
            {
                // 忽略解析过程中的捕获异常
            }
            return null;
        }
    }
}
