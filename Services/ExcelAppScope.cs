using System;

namespace ExcelAddInDemo.Services
{
    /// <summary>
    /// Excel 宿主应用状态隔离守卫（挂起重绘、事件、自动计算与弹窗提示，Dispose 时按安全顺序独立恢复）
    /// </summary>
    public sealed class ExcelAppScope : IDisposable
    {
        // Excel 原生手动计算常量 --硬编码: XlCalculation.xlCalculationManual--
        private const int XlCalculationManual = -4135;

        // 持有 Excel Application 动态对象引用
        private readonly dynamic? _app;
        // 标记是否挂起了对应状态，确保仅恢复本作用域修改过的开关
        private readonly bool _suspendScreenUpdating;
        private readonly bool _suspendEvents;
        private readonly bool _suspendCalculation;
        private readonly bool _suspendAlerts;

        // 记录进入作用域前的原始状态快照
        private readonly bool _oldScreenUpdating = true;
        private readonly bool _oldEnableEvents = true;
        private readonly int _oldCalculation = -4105; // xlCalculationAutomatic
        private readonly bool _oldDisplayAlerts = true;

        // 防止重复释放标记
        private bool _disposed;

        /// <summary>
        /// 构造并按需挂起 Excel 宿主全局开关，防止批量写入引发闪烁、事件风暴与级联重算
        /// </summary>
        public ExcelAppScope(
            dynamic? app,
            bool suspendScreenUpdating = true,
            bool suspendEvents = true,
            bool suspendCalculation = true,
            bool suspendAlerts = false)
        {
            // 保存宿主对象与各开关配置
            _app = app;
            _suspendScreenUpdating = suspendScreenUpdating;
            _suspendEvents = suspendEvents;
            _suspendCalculation = suspendCalculation;
            _suspendAlerts = suspendAlerts;

            // 空宿主安全跳过
            if (_app == null) return;

            // 按顺序记录并挂起屏幕重绘
            if (_suspendScreenUpdating)
            {
                try { _oldScreenUpdating = _app.ScreenUpdating; _app.ScreenUpdating = false; } catch { }
            }

            // 按顺序记录并挂起工作表事件通知
            if (_suspendEvents)
            {
                try { _oldEnableEvents = _app.EnableEvents; _app.EnableEvents = false; } catch { }
            }

            // 按顺序记录并挂起自动公式重算
            if (_suspendCalculation)
            {
                try { _oldCalculation = (int)_app.Calculation; _app.Calculation = XlCalculationManual; } catch { }
            }

            // 按顺序记录并挂起系统警告弹窗
            if (_suspendAlerts)
            {
                try { _oldDisplayAlerts = _app.DisplayAlerts; _app.DisplayAlerts = false; } catch { }
            }
        }

        /// <summary>
        /// 按 Calculation -> EnableEvents -> ScreenUpdating -> DisplayAlerts 顺序独立容错恢复原状态
        /// </summary>
        public void Dispose()
        {
            // 幂等保护：避免重复恢复
            if (_disposed || _app == null) return;
            _disposed = true;

            // 先恢复公式计算模式，确保后续重绘呈现最新结果
            if (_suspendCalculation)
            {
                try { _app.Calculation = _oldCalculation; } catch { }
            }

            // 再恢复工作表事件监听
            if (_suspendEvents)
            {
                try { _app.EnableEvents = _oldEnableEvents; } catch { }
            }

            // 接着恢复屏幕重绘刷新界面
            if (_suspendScreenUpdating)
            {
                try { _app.ScreenUpdating = _oldScreenUpdating; } catch { }
            }

            // 最后恢复系统警告提示开关
            if (_suspendAlerts)
            {
                try { _app.DisplayAlerts = _oldDisplayAlerts; } catch { }
            }
        }
    }
}
