using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OneFinder
{
    /// <summary>
    /// 自绘的标题栏：标志、名称和窗口按钮在同一行。
    /// 只负责画和判断鼠标在哪；拖动、双击最大化、贴边分屏、右键菜单由 Windows 按 HitTest 的结果处理（见 MainForm.WndProc）。
    /// </summary>
    internal sealed class TitleBar : Control
    {
        internal const int HTCAPTION = 2, HTMINBUTTON = 8, HTMAXBUTTON = 9, HTTOP = 12, HTTOPLEFT = 13, HTTOPRIGHT = 14, HTCLOSE = 20;
        private const int WM_NCHITTEST = 0x84, HTTRANSPARENT = -1;

        private const TextFormatFlags TextFlags =
            TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix;
        private static readonly int[] Buttons = { HTMINBUTTON, HTMAXBUTTON, HTCLOSE };

        private readonly Font _nameFont = new("Segoe UI Semibold", 13f);
        private readonly Font _glyphFont = new(Glyphs.FontName, 7.5f);
        private int _hot, _pressed, _contentLeft;
        private bool _active = true;

        // Finder 从黄色淡到白色的进度，0 是黄色，1 是白色
        private const float FadeMs = 200;
        private readonly System.Windows.Forms.Timer _fadeTimer = new() { Interval = 15 };
        private float _fade, _fadeFrom;
        private long _fadeStart;
        private bool _quiet;

        public TitleBar()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw, true);
            SetStyle(ControlStyles.Selectable, false);
            TabStop = false;
            Dock = DockStyle.Top;
            BackColor = MainForm.ModernColors.Primary;
            _fadeTimer.Tick += (s, e) =>
            {
                float t = Math.Min(1, (System.Environment.TickCount64 - _fadeStart) / FadeMs), target = _quiet ? 1 : 0;
                _fade = _fadeFrom + (target - _fadeFrom) * t;
                if (t >= 1) _fadeTimer.Stop();
                Invalidate(new Rectangle(0, 0, ButtonsLeft - ButtonWidth, Height));
            };
        }

        /// <summary>列表里有搜索结果时名称全白，黄色只留给匹配词</summary>
        public bool Quiet
        {
            get => _quiet;
            set
            {
                if (_quiet == value) return;
                _quiet = value;
                _fadeFrom = _fade;
                _fadeStart = System.Environment.TickCount64;
                _fadeTimer.Start();
            }
        }

        /// <summary>高度跟着系统缩放走，不参与窗体的字体缩放</summary>
        protected override void SetBoundsCore(int x, int y, int width, int height, BoundsSpecified specified) =>
            base.SetBoundsCore(x, y, width, LogicalToDeviceUnits(38), specified);

        public int ButtonWidth => LogicalToDeviceUnits(46);

        /// <summary>窗口按钮左边第一个空位的右边界，图钉放在这里</summary>
        public int ButtonsLeft => Width - ButtonWidth * Buttons.Length;

        /// <summary>鼠标所在的按钮（HT*），0 表示没有</summary>
        public int Hot { get => _hot; set { if (_hot != value) { _hot = value; Invalidate(); } } }
        public int Pressed { get => _pressed; set { if (_pressed != value) { _pressed = value; Invalidate(); } } }
        public bool Active { get => _active; set { if (_active != value) { _active = value; Invalidate(); } } }

        public int ContentLeft { set { if (_contentLeft != value) { _contentLeft = value; Invalidate(); } } }

        public static bool IsButton(int hit) => Array.IndexOf(Buttons, hit) >= 0;

        public int HitTest(Point p, bool maximized)
        {
            if (!maximized && p.Y < LogicalToDeviceUnits(5))
            {
                int corner = LogicalToDeviceUnits(12);
                return p.X < corner ? HTTOPLEFT : p.X >= Width - corner ? HTTOPRIGHT : HTTOP;
            }
            int index = p.X >= ButtonsLeft ? (p.X - ButtonsLeft) / ButtonWidth : -1;
            return index >= 0 && index < Buttons.Length ? Buttons[index] : HTCAPTION;
        }

        /// <summary>让鼠标消息落到窗体上，由窗体回答在哪个区域</summary>
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCHITTEST) { m.Result = (IntPtr)HTTRANSPARENT; return; }
            base.WndProc(ref m);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            int left = _contentLeft, mark = LogicalToDeviceUnits(20);
            LogoMark.Draw(g, new RectangleF(left, (Height - mark) / 2f, mark, mark), tile: false, ink: Ink);

            int x = left + mark + LogicalToDeviceUnits(9), y = (Height - _nameFont.Height) / 2 - 1;
            TextRenderer.DrawText(g, "One", _nameFont, new Point(x, y), Ink(Color.White), TextFlags);
            x += TextRenderer.MeasureText(g, "One", _nameFont, Size.Empty, TextFlags).Width;
            TextRenderer.DrawText(g, "Finder", _nameFont, new Point(x, y), Ink(Mix(LogoMark.Amber, Color.White, _fade)), TextFlags);

            for (int i = 0; i < Buttons.Length; i++)
            {
                int button = Buttons[i];
                var rect = new Rectangle(ButtonsLeft + i * ButtonWidth, 0, ButtonWidth, Height);
                bool hot = _hot == button, down = hot && _pressed == button;
                if (hot)
                {
                    var back = button == HTCLOSE
                        ? (down ? Color.FromArgb(178, 42, 30) : Color.FromArgb(196, 43, 28))
                        : Mix(BackColor, Color.White, down ? 0.26f : 0.15f);
                    using var brush = new SolidBrush(back);
                    g.FillRectangle(brush, rect);
                }
                string glyph = button switch
                {
                    HTMINBUTTON => Glyphs.Minimize,
                    HTCLOSE => Glyphs.CloseWindow,
                    _ => FindForm()?.WindowState == FormWindowState.Maximized ? Glyphs.Restore : Glyphs.Maximize,
                };
                TextRenderer.DrawText(g, glyph, _glyphFont, rect, hot ? Color.White : Ink(Color.White),
                    TextFlags | TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            }
        }

        /// <summary>窗口不在前台时，文字和按钮淡一些</summary>
        public Color Ink(Color color) => _active ? color : Mix(BackColor, color, 0.62f);

        public static Color Mix(Color a, Color b, float t) => Color.FromArgb(
            (int)(a.R + (b.R - a.R) * t), (int)(a.G + (b.G - a.G) * t), (int)(a.B + (b.B - a.B) * t));

        protected override void Dispose(bool disposing)
        {
            if (disposing) { _fadeTimer.Dispose(); _nameFont.Dispose(); _glyphFont.Dispose(); }
            base.Dispose(disposing);
        }
    }

    /// <summary>置顶开关：置顶时是实心图钉加一块浅紫圆角底，否则是空心图钉</summary>
    internal sealed class PinButton : Label
    {
        private bool _pinned;

        public bool Pinned
        {
            get => _pinned;
            set { _pinned = value; Text = value ? Glyphs.Pinned : Glyphs.Pin; Invalidate(); }
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            base.OnPaintBackground(e);
            if (!_pinned) return;

            float size = LogicalToDeviceUnits(26);
            var chip = new RectangleF((Width - size) / 2, (Height - size) / 2, size, size);
            var state = e.Graphics.Save();
            e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            using var path = RoundedGraphics.RoundedPath(chip, LogicalToDeviceUnits(5));
            var fill = TitleBar.Mix(MainForm.ModernColors.Primary, Color.White, 0.28f);
            using var brush = new SolidBrush((Parent as TitleBar)?.Ink(fill) ?? fill);
            e.Graphics.FillPath(brush, path);
            e.Graphics.Restore(state);
        }
    }

    /// <summary>去掉系统标题栏，把那块地方交给 TitleBar；四周的拉伸边框、阴影和圆角仍是系统的</summary>
    public partial class MainForm
    {
        private const int WM_NCCALCSIZE = 0x83, WM_NCHITTEST = 0x84, WM_NCMOUSEMOVE = 0xA0, WM_NCLBUTTONDOWN = 0xA1,
            WM_NCLBUTTONUP = 0xA2, WM_NCLBUTTONDBLCLK = 0xA3, WM_NCMOUSELEAVE = 0x2A2, WM_SYSCOMMAND = 0x112;
        private const int HTCLIENT = 1;

        private TitleBar _titleBar = null!;

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            const uint SWP_NOSIZE = 1, SWP_NOMOVE = 2, SWP_NOZORDER = 4, SWP_NOACTIVATE = 0x10, SWP_FRAMECHANGED = 0x20;
            SetWindowPos(Handle, IntPtr.Zero, 0, 0, 0, 0,
                SWP_NOSIZE | SWP_NOMOVE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
        }

        protected override void OnActivated(EventArgs e) { base.OnActivated(e); SetTitleBarActive(true); }
        protected override void OnDeactivate(EventArgs e) { base.OnDeactivate(e); SetTitleBarActive(false); }

        private void SetTitleBarActive(bool active)
        {
            _titleBar.Active = active;
            UpdatePinButtonState();
        }

        protected override void OnSizeChanged(EventArgs e)
        {
            base.OnSizeChanged(e);
            _titleBar?.Invalidate(); // 最大化和还原的图标不同
        }

        protected override void WndProc(ref Message m)
        {
            int hit = unchecked((int)m.WParam.ToInt64()); // 仅对下面的 WM_NC* 鼠标消息有意义
            switch (m.Msg)
            {
                case WM_NCCALCSIZE when m.WParam != IntPtr.Zero:
                    int top = Marshal.ReadInt32(m.LParam, 4);
                    base.WndProc(ref m);
                    // 最大化时窗口比屏幕大一圈，要让出上边框，否则标题栏顶部在屏幕外
                    if (IsZoomed(Handle)) top += FrameThickness() + AutoHideTaskbarGap();
                    Marshal.WriteInt32(m.LParam, 4, top);
                    return;

                case WM_NCHITTEST:
                    base.WndProc(ref m);
                    if ((int)m.Result != HTCLIENT || _titleBar == null) return;
                    long pos = m.LParam.ToInt64();
                    var point = _titleBar.PointToClient(new Point((short)(pos & 0xFFFF), (short)(pos >> 16 & 0xFFFF)));
                    if (_titleBar.ClientRectangle.Contains(point))
                        m.Result = (IntPtr)_titleBar.HitTest(point, IsZoomed(Handle));
                    return;

                case WM_NCMOUSEMOVE:
                    _titleBar.Hot = TitleBar.IsButton(hit) ? hit : 0;
                    if (_titleBar.Hot == 0) _titleBar.Pressed = 0;
                    else
                    {
                        var track = new TRACKMOUSEEVENT { cbSize = Marshal.SizeOf<TRACKMOUSEEVENT>(), dwFlags = 0x12, hwndTrack = Handle }; // LEAVE | NONCLIENT
                        TrackMouseEvent(ref track);
                    }
                    break;

                case WM_NCMOUSELEAVE:
                    _titleBar.Hot = _titleBar.Pressed = 0;
                    break;

                // 按钮自己处理：交给系统的话，会在标题栏上画出旧样式的按钮
                case WM_NCLBUTTONDOWN when TitleBar.IsButton(hit):
                case WM_NCLBUTTONDBLCLK when TitleBar.IsButton(hit):
                    _titleBar.Hot = _titleBar.Pressed = hit;
                    return;

                case WM_NCLBUTTONUP when TitleBar.IsButton(hit):
                    bool click = _titleBar.Pressed == hit;
                    _titleBar.Hot = _titleBar.Pressed = 0;
                    const int SC_MINIMIZE = 0xF020, SC_MAXIMIZE = 0xF030, SC_CLOSE = 0xF060, SC_RESTORE = 0xF120;
                    int command = hit switch
                    {
                        TitleBar.HTMINBUTTON => SC_MINIMIZE,
                        TitleBar.HTCLOSE => SC_CLOSE,
                        _ => IsZoomed(Handle) ? SC_RESTORE : SC_MAXIMIZE,
                    };
                    if (click) PostMessage(Handle, WM_SYSCOMMAND, (IntPtr)command, IntPtr.Zero);
                    return;
            }
            base.WndProc(ref m);
        }

        private int FrameThickness()
        {
            const int SM_CYSIZEFRAME = 33, SM_CXPADDEDBORDER = 92;
            return GetSystemMetricsForDpi(SM_CYSIZEFRAME, (uint)DeviceDpi) + GetSystemMetricsForDpi(SM_CXPADDEDBORDER, (uint)DeviceDpi);
        }

        /// <summary>任务栏设为自动隐藏且在屏幕上方时留出一点，否则最大化后鼠标移到边上叫不出任务栏</summary>
        private int AutoHideTaskbarGap()
        {
            const uint ABM_GETAUTOHIDEBAREX = 11, ABE_TOP = 1;
            var bounds = Screen.FromHandle(Handle).Bounds;
            var data = new APPBARDATA
            {
                cbSize = Marshal.SizeOf<APPBARDATA>(), uEdge = ABE_TOP,
                left = bounds.Left, top = bounds.Top, right = bounds.Right, bottom = bounds.Bottom,
            };
            return SHAppBarMessage(ABM_GETAUTOHIDEBAREX, ref data) != IntPtr.Zero ? 2 : 0;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct TRACKMOUSEEVENT { public int cbSize, dwFlags; public IntPtr hwndTrack; public int dwHoverTime; }

        [StructLayout(LayoutKind.Sequential)]
        private struct APPBARDATA
        {
            public int cbSize; public IntPtr hWnd; public uint uCallbackMessage, uEdge;
            public int left, top, right, bottom; public IntPtr lParam;
        }

        [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
        [DllImport("user32.dll")] private static extern bool IsZoomed(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] private static extern bool TrackMouseEvent(ref TRACKMOUSEEVENT e);
        [DllImport("user32.dll")] private static extern int GetSystemMetricsForDpi(int index, uint dpi);
        [DllImport("shell32.dll")] private static extern IntPtr SHAppBarMessage(uint message, ref APPBARDATA data);
    }
}
