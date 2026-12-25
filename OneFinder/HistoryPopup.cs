using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace OneFinder
{
    /// <summary>
    /// 搜索框下方的“最近搜索”浮层。不抢焦点：光标一直在搜索框里，键盘操作由搜索框转交过来。
    /// 鼠标和键盘共用一个选中项。
    /// </summary>
    internal sealed class HistoryPopup : Form, IMessageFilter
    {
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        private const int DWMWA_WINDOW_CORNER_PREFERENCE = 33;
        private const int DWMWA_BORDER_COLOR = 34;
        private const int DWMWCP_ROUND = 2;

        private const int MaxVisibleRows = 8;
        private const TextFormatFlags TextFlags = TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding
            | TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis;

        private readonly SearchHistory _history;
        private readonly float _scale;
        private readonly Font _textFont = new(Loc.GetFontPrimary(), 10f);
        private readonly Font _captionFont = new(Loc.GetFontPrimary(), 8.5f);
        private readonly Font _iconFont = new(Glyphs.FontName, 10f);
        private readonly Font _removeFont = new(Glyphs.FontName, 7.5f);

        private int _selected;
        private int _topRow;
        private int _wheelDelta;
        private bool _topMost;
        private bool _systemFrame;     // Windows 11：圆角、边框和阴影由系统画
        private Point _lastMouse;      // 浮层出现在鼠标下方时，鼠标没动就不改变选中项
        private bool _overClear, _overRemove;

        /// <summary>选了一条搜索</summary>
        public event Action<string>? Picked;

        public HistoryPopup(SearchHistory history, float scale)
        {
            _history = history;
            _scale = scale;
            FormBorderStyle = FormBorderStyle.None;
            AutoScaleMode = AutoScaleMode.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            BackColor = MainForm.ModernColors.CardBackground;
            DoubleBuffered = true;
        }

        protected override bool ShowWithoutActivation => true;

        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                cp.ExStyle |= 0x08000000 | 0x00000080; // WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW
                cp.ClassStyle |= 0x00020000;           // CS_DROPSHADOW
                if (_topMost) cp.ExStyle |= 0x00000008; // WS_EX_TOPMOST。不用 TopMost 属性：它会激活浮层，搜索框随之失去焦点
                return cp;
            }
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            int round = DWMWCP_ROUND;
            _systemFrame = DwmSetWindowAttribute(Handle, DWMWA_WINDOW_CORNER_PREFERENCE, ref round, sizeof(int)) == 0;
            int border = ColorTranslator.ToWin32(MainForm.ModernColors.Divider);
            DwmSetWindowAttribute(Handle, DWMWA_BORDER_COLOR, ref border, sizeof(int));
        }

        /// <summary>在 anchor 下方显示，与它同宽</summary>
        public void ShowBelow(Control anchor, Form owner)
        {
            _lastMouse = Cursor.Position;
            var origin = anchor.PointToScreen(new Point(0, anchor.Height + S(6)));
            Bounds = new Rectangle(origin, new Size(anchor.Width, PreferredHeight));
            _topMost = owner.TopMost;
            Application.AddMessageFilter(this);
            Show(owner);
        }

        // ---- 布局 ----

        private int S(float px) => (int)Math.Round(px * _scale);
        private int Inset => S(8);
        private int CaptionHeight => S(38);
        private int RowHeight => S(42);
        private int VisibleRows => Math.Min(MaxVisibleRows, _history.Items.Count);
        private bool CanScroll => _history.Items.Count > MaxVisibleRows;
        private int PreferredHeight => Inset + CaptionHeight + VisibleRows * RowHeight + Inset;

        private Rectangle RowBounds(int index) =>
            new(Inset, Inset + CaptionHeight + (index - _topRow) * RowHeight, ClientSize.Width - 2 * Inset - (CanScroll ? S(6) : 0), RowHeight);

        private Rectangle RemoveBounds(int index)
        {
            var row = RowBounds(index);
            return new Rectangle(row.Right - S(44), row.Top, S(36), row.Height);
        }

        private Rectangle ClearBounds()
        {
            int width = TextRenderer.MeasureText(Loc.Get("ClearHistory"), _captionFont,
                new Size(int.MaxValue, int.MaxValue), TextFormatFlags.NoPadding | TextFormatFlags.SingleLine).Width + S(24);
            return new Rectangle(ClientSize.Width - Inset - S(4) - width, Inset + S(3), width, CaptionHeight - S(8));
        }

        private int RowFromPoint(Point p)
        {
            int y = p.Y - Inset - CaptionHeight;
            if (y < 0 || p.X < 0 || p.X >= ClientSize.Width) return -1;
            int row = _topRow + y / RowHeight;
            return row < _topRow + VisibleRows ? row : -1;
        }

        // ---- 绘制 ----

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            var clear = ClearBounds();
            var caption = new Rectangle(Inset + S(12), clear.Top, clear.Left - Inset - S(12), clear.Height);
            TextRenderer.DrawText(g, Loc.Get("HistoryTitle"), _captionFont, caption, MainForm.ModernColors.TextHint, TextFlags);
            if (_overClear) g.FillRounded(MainForm.ModernColors.HoverBg, clear, S(6));
            TextRenderer.DrawText(g, Loc.Get("ClearHistory"), _captionFont, clear,
                _overClear ? MainForm.ModernColors.Primary : MainForm.ModernColors.TextSecondary,
                TextFlags | TextFormatFlags.HorizontalCenter);

            for (int i = _topRow; i < _topRow + VisibleRows; i++)
            {
                var row = RowBounds(i);
                bool selected = i == _selected;
                if (selected) g.FillRounded(MainForm.ModernColors.SelectionBg, row, S(6));

                TextRenderer.DrawText(g, Glyphs.History, _iconFont, new Rectangle(row.Left + S(12), row.Top, S(28), row.Height),
                    selected ? MainForm.ModernColors.Primary : MainForm.ModernColors.TextHint, TextFlags);

                int left = row.Left + S(48);
                TextRenderer.DrawText(g, _history.Items[i], _textFont,
                    new Rectangle(left, row.Top, row.Right - S(52) - left, row.Height),
                    MainForm.ModernColors.TextPrimary, TextFlags);

                if (selected)
                {
                    TextRenderer.DrawText(g, Glyphs.Close, _removeFont, RemoveBounds(i),
                        _overRemove ? MainForm.ModernColors.Primary : MainForm.ModernColors.TextHint,
                        TextFlags | TextFormatFlags.HorizontalCenter);
                }
            }

            if (CanScroll)
            {
                // 细滚动条：只提示位置，用滚轮或方向键滚动
                float track = VisibleRows * RowHeight, unit = track / _history.Items.Count;
                g.FillRounded(MainForm.ModernColors.Rail, new RectangleF(ClientSize.Width - S(9),
                    Inset + CaptionHeight + _topRow * unit, S(4), VisibleRows * unit), S(2));
            }

            if (!_systemFrame)
            {
                using var pen = new Pen(MainForm.ModernColors.Divider);
                g.DrawRectangle(pen, 0, 0, ClientSize.Width - 1, ClientSize.Height - 1);
            }
        }

        // ---- 键盘（由搜索框转交）----

        /// <summary>处理搜索框里按下的键；返回 false 表示不归浮层管</summary>
        public bool HandleKey(Keys key)
        {
            int count = _history.Items.Count;
            switch (key)
            {
                case Keys.Down: Select((_selected + 1) % count); return true;
                case Keys.Up: Select((_selected + count - 1) % count); return true;
                case Keys.PageDown: Select(Math.Min(count - 1, _selected + MaxVisibleRows)); return true;
                case Keys.PageUp: Select(Math.Max(0, _selected - MaxVisibleRows)); return true;
                case Keys.Enter: Pick(_selected); return true;
                case Keys.Delete: Remove(_selected); return true;
                default: return false;
            }
        }

        private void Select(int index)
        {
            _selected = index;
            _overRemove = false;
            _topRow = Math.Clamp(_topRow, Math.Max(0, index - VisibleRows + 1), index);
            Invalidate();
        }

        private void Pick(int index)
        {
            string query = _history.Items[index];
            Close();
            Picked?.Invoke(query);
        }

        private void Remove(int index)
        {
            _history.Remove(_history.Items[index]);
            if (_history.Items.Count == 0) { Close(); return; }
            _topRow = Math.Min(_topRow, _history.Items.Count - VisibleRows);
            Height = PreferredHeight;
            Select(Math.Min(index, _history.Items.Count - 1));
        }

        // ---- 鼠标 ----

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (Cursor.Position == _lastMouse) return;
            _lastMouse = Cursor.Position;
            TrackMouse(e.Location);
        }

        private void TrackMouse(Point p)
        {
            int row = RowFromPoint(p);
            if (row >= 0) _selected = row;
            _overClear = ClearBounds().Contains(p);
            _overRemove = row >= 0 && RemoveBounds(row).Contains(p);
            Cursor = row >= 0 || _overClear ? Cursors.Hand : Cursors.Default;
            Invalidate();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _overClear = _overRemove = false;
            Invalidate();
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            base.OnMouseClick(e);
            if (e.Button != MouseButtons.Left) return;
            int row = RowFromPoint(e.Location);
            if (ClearBounds().Contains(e.Location))
            {
                _history.Clear();
                Close();
            }
            else if (row >= 0 && RemoveBounds(row).Contains(e.Location)) Remove(row);
            else if (row >= 0) Pick(row);
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            _wheelDelta += e.Delta;
            int rows = _wheelDelta / 40; // 滚轮一格（120）三行；触控板的小位移累加
            if (rows == 0) return;
            _wheelDelta -= rows * 40;
            int top = Math.Clamp(_topRow - rows, 0, _history.Items.Count - VisibleRows);
            if (top == _topRow) return;
            _topRow = top;
            _selected = Math.Clamp(_selected, top, top + VisibleRows - 1);
            TrackMouse(PointToClient(Cursor.Position));
        }

        protected override void WndProc(ref Message m)
        {
            const int WM_MOUSEACTIVATE = 0x21, MA_NOACTIVATE = 3;
            if (m.Msg == WM_MOUSEACTIVATE) { m.Result = (IntPtr)MA_NOACTIVATE; return; }
            base.WndProc(ref m);
        }

        /// <summary>点在浮层以外的任何地方：收起，点击照常生效</summary>
        bool IMessageFilter.PreFilterMessage(ref Message m)
        {
            if (m.Msg is 0x201 or 0x204 or 0x207 or 0xA1 or 0xA4 && m.HWnd != Handle) Close();
            return false;
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            Application.RemoveMessageFilter(this);
            base.OnFormClosed(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                Application.RemoveMessageFilter(this);
                _textFont.Dispose();
                _captionFont.Dispose();
                _iconFont.Dispose();
                _removeFont.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
