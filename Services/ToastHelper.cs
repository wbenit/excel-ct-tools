using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;

namespace ExcelAddInDemo
{
    /// <summary>
    /// 轻量级无焦点悬浮 Toast 提示器（适配 Excel-DNA 插件，自动淡出且绝不抢占 Excel 单元格焦点）
    /// </summary>
    public static class ToastHelper
    {
        // 记录当前正在显示的悬浮提示窗口，连续操作时自动替换避免堆叠
        private static NonActivatingToastForm? _currentToast;

        /// <summary>
        /// 显示成功类型的无焦点悬浮提示，并可选同步写入 Excel 左下角状态栏
        /// </summary>
        /// <param name="message">提示正文</param>
        /// <param name="excelApp">可选 Excel Application COM 实例（传入则同步刷新 StatusBar）</param>
        /// <param name="durationMs">停留时长（毫秒，默认 2000ms）</param>
        public static void ShowSuccess(string message, dynamic? excelApp = null, int durationMs = 2000)
        {
            if (string.IsNullOrWhiteSpace(message)) return;

            // 同步写入 Excel 状态栏，保留可回看的操作痕迹
            if (excelApp != null)
            {
                try { excelApp.StatusBar = $"✓ {message}"; } catch { }
            }

            ShowInternal(
                message: message,
                iconText: "✓",
                backColor: Color.FromArgb(240, 249, 235),
                borderColor: Color.FromArgb(103, 194, 58),
                accentColor: Color.FromArgb(82, 155, 46),
                textColor: Color.FromArgb(44, 110, 46),
                durationMs: durationMs);
        }

        /// <summary>
        /// 显示普通信息类型的无焦点悬浮提示，并可选同步写入 Excel 状态栏
        /// </summary>
        public static void ShowInfo(string message, dynamic? excelApp = null, int durationMs = 2000)
        {
            if (string.IsNullOrWhiteSpace(message)) return;

            if (excelApp != null)
            {
                try { excelApp.StatusBar = message; } catch { }
            }

            ShowInternal(
                message: message,
                iconText: "ℹ",
                backColor: Color.FromArgb(236, 245, 255),
                borderColor: Color.FromArgb(64, 158, 255),
                accentColor: Color.FromArgb(64, 158, 255),
                textColor: Color.FromArgb(30, 80, 145),
                durationMs: durationMs);
        }

        private static void ShowInternal(
            string message,
            string iconText,
            Color backColor,
            Color borderColor,
            Color accentColor,
            Color textColor,
            int durationMs)
        {
            try
            {
                // 关闭上一个尚未消失的 Toast，避免高频连续点击时重叠
                if (_currentToast != null && !_currentToast.IsDisposed)
                {
                    try { _currentToast.Close(); } catch { }
                    try { _currentToast.Dispose(); } catch { }
                    _currentToast = null;
                }

                var toast = new NonActivatingToastForm(
                    message,
                    iconText,
                    backColor,
                    borderColor,
                    accentColor,
                    textColor,
                    durationMs);

                toast.FormClosed += (_, __) =>
                {
                    if (ReferenceEquals(_currentToast, toast))
                    {
                        _currentToast = null;
                    }
                };

                _currentToast = toast;
                toast.ShowNoActivate();
            }
            catch (Exception ex)
            {
                LogHelper.WriteLog($"[ToastHelper] 显示悬浮提示异常: {ex.Message}");
            }
        }

        /// <summary>
        /// 内部无焦点悬浮胶囊窗体：走标准 WinForms Show() 生命周期（避免 WS_EX_LAYERED alpha=0 隐身），
        /// 通过 ShowWithoutActivation + WS_EX_NOACTIVATE + WS_EX_TRANSPARENT 保证绝不抢焦点且鼠标穿透
        /// </summary>
        private sealed class NonActivatingToastForm : Form
        {
            private const int WS_EX_TOPMOST = 0x00000008;
            private const int WS_EX_TRANSPARENT = 0x00000020;
            private const int WS_EX_TOOLWINDOW = 0x00000080;
            private const int WS_EX_NOACTIVATE = 0x08000000;

            private static readonly IntPtr HWND_TOPMOST = new IntPtr(-1);
            private const uint SWP_NOACTIVATE = 0x0010;
            private const uint SWP_SHOWWINDOW = 0x0040;

            [StructLayout(LayoutKind.Sequential)]
            private struct RECT
            {
                public int Left;
                public int Top;
                public int Right;
                public int Bottom;
            }

            [DllImport("user32.dll")]
            private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

            [DllImport("user32.dll", SetLastError = true)]
            private static extern bool SetWindowPos(
                IntPtr hWnd,
                IntPtr hWndInsertAfter,
                int X,
                int Y,
                int cx,
                int cy,
                uint uFlags);

            private readonly string _message;
            private readonly string _iconText;
            private readonly Color _bgColor;
            private readonly Color _borderColor;
            private readonly Color _accentColor;
            private readonly Color _textColor;
            private readonly Font _textFont;
            private readonly Font _iconFont;
            private readonly System.Windows.Forms.Timer _holdTimer;
            private readonly System.Windows.Forms.Timer _fadeTimer;

            protected override bool ShowWithoutActivation => true;

            protected override CreateParams CreateParams
            {
                get
                {
                    CreateParams cp = base.CreateParams;
                    // 顶层无焦点、不进任务栏且鼠标穿透，绝不打断 Excel 操作
                    cp.ExStyle |= WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TOPMOST | WS_EX_TRANSPARENT;
                    return cp;
                }
            }

            public NonActivatingToastForm(
                string message,
                string iconText,
                Color bgColor,
                Color borderColor,
                Color accentColor,
                Color textColor,
                int durationMs)
            {
                _message = message;
                _iconText = iconText;
                _bgColor = bgColor;
                _borderColor = borderColor;
                _accentColor = accentColor;
                _textColor = textColor;
                _textFont = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Regular);
                _iconFont = new Font("Segoe UI Symbol", 10.5f, FontStyle.Bold);

                FormBorderStyle = FormBorderStyle.None;
                StartPosition = FormStartPosition.Manual;
                ShowInTaskbar = false;
                TopMost = true;
                DoubleBuffered = true;
                BackColor = bgColor;
                // 初始保持 Opacity = 1.0，避免提前激活 WS_EX_LAYERED 导致首帧透明不可见；淡出阶段再递减透明度
                Opacity = 1.0;

                // 根据文案宽度自适应计算胶囊尺寸
                Size textSize = TextRenderer.MeasureText(_message, _textFont);
                int width = Math.Max(220, Math.Min(640, textSize.Width + 60));
                int height = Math.Max(40, textSize.Height + 18);
                Size = new Size(width, height);
                Region = CreateRoundedRegion(width, height, 10);

                // 定位到 Excel 主窗口顶部居中（功能区下方，多屏安全钳制）
                Location = ComputeTargetLocation(width, height);

                // 停留定时器与平滑淡出定时器
                _holdTimer = new System.Windows.Forms.Timer { Interval = Math.Max(600, durationMs) };
                _fadeTimer = new System.Windows.Forms.Timer { Interval = 25 };

                _holdTimer.Tick += (_, __) =>
                {
                    _holdTimer.Stop();
                    _fadeTimer.Start();
                };

                _fadeTimer.Tick += (_, __) =>
                {
                    if (Opacity > 0.12)
                    {
                        Opacity -= 0.12;
                    }
                    else
                    {
                        _fadeTimer.Stop();
                        Close();
                    }
                };
            }

            /// <summary>
            /// 以标准 WinForms Show() 展示（遵循 ShowWithoutActivation=true），并用 SetWindowPos 置顶不抢焦点
            /// </summary>
            public void ShowNoActivate()
            {
                base.Show();
                SetWindowPos(Handle, HWND_TOPMOST, Left, Top, Width, Height, SWP_NOACTIVATE | SWP_SHOWWINDOW);
                Refresh();
                _holdTimer.Start();
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                base.OnPaint(e);
                e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                e.Graphics.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;

                Rectangle rect = new Rectangle(0, 0, Width - 1, Height - 1);
                using (GraphicsPath path = CreateRoundedPath(rect, 10))
                using (SolidBrush bgBrush = new SolidBrush(_bgColor))
                using (Pen borderPen = new Pen(_borderColor, 1.5f))
                {
                    e.Graphics.FillPath(bgBrush, path);
                    e.Graphics.DrawPath(borderPen, path);
                }

                // 绘制左侧状态图标与正文文案
                int iconX = 14;
                int iconY = (Height - _iconFont.Height) / 2;
                using (SolidBrush iconBrush = new SolidBrush(_accentColor))
                {
                    e.Graphics.DrawString(_iconText, _iconFont, iconBrush, iconX, iconY);
                }

                Rectangle textRect = new Rectangle(36, 0, Width - 48, Height);
                TextRenderer.DrawText(
                    e.Graphics,
                    _message,
                    _textFont,
                    textRect,
                    _textColor,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
            }

            protected override void Dispose(bool disposing)
            {
                if (disposing)
                {
                    try { _holdTimer.Stop(); _holdTimer.Dispose(); } catch { }
                    try { _fadeTimer.Stop(); _fadeTimer.Dispose(); } catch { }
                    try { _textFont.Dispose(); } catch { }
                    try { _iconFont.Dispose(); } catch { }
                }
                base.Dispose(disposing);
            }

            private static Point ComputeTargetLocation(int width, int height)
            {
                try
                {
                    IntPtr excelHwnd = ExcelDnaUtil.WindowHandle;
                    if (excelHwnd != IntPtr.Zero && GetWindowRect(excelHwnd, out RECT rect) && rect.Right > rect.Left)
                    {
                        Rectangle workArea = Screen.FromHandle(excelHwnd).WorkingArea;
                        int x = rect.Left + (rect.Right - rect.Left - width) / 2;
                        int y = Math.Max(rect.Top, workArea.Top) + 150;
                        x = Math.Max(workArea.Left + 12, Math.Min(x, workArea.Right - width - 12));
                        y = Math.Max(workArea.Top + 12, Math.Min(y, workArea.Bottom - height - 12));
                        return new Point(x, y);
                    }
                }
                catch { }

                Rectangle area = Screen.PrimaryScreen?.WorkingArea ?? new Rectangle(0, 0, 1280, 720);
                return new Point(area.Left + (area.Width - width) / 2, area.Top + 120);
            }

            private static Region CreateRoundedRegion(int width, int height, int radius)
            {
                using (GraphicsPath path = CreateRoundedPath(new Rectangle(0, 0, width, height), radius))
                {
                    return new Region(path);
                }
            }

            private static GraphicsPath CreateRoundedPath(Rectangle bounds, int radius)
            {
                int diameter = radius * 2;
                var path = new GraphicsPath();
                path.AddArc(bounds.X, bounds.Y, diameter, diameter, 180, 90);
                path.AddArc(bounds.Right - diameter, bounds.Y, diameter, diameter, 270, 90);
                path.AddArc(bounds.Right - diameter, bounds.Bottom - diameter, diameter, diameter, 0, 90);
                path.AddArc(bounds.X, bounds.Bottom - diameter, diameter, diameter, 90, 90);
                path.CloseFigure();
                return path;
            }
        }
    }
}
