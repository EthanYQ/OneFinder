using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace OneFinder
{
    public partial class MainForm : Form
    {
        // DWM API
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        private const int DWMWA_USE_IMMERSIVE_DARK_MODE = 20;
        private const int DWMWA_CAPTION_COLOR = 35;
        private const int DWMWA_BORDER_COLOR = 34;

        // Foreground activation helpers
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll")] private static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool fAttach);
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool BringWindowToTop(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
        private const int SW_RESTORE = 9;
        [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern bool GetWindowPlacement(IntPtr hWnd, ref WINDOWPLACEMENT lpwndpl);
        private const int SW_SHOWMAXIMIZED = 3;
        private const int SW_SHOWNOACTIVATE = 4;
        private const int WPF_RESTORETOMAXIMIZED = 2;

        [StructLayout(LayoutKind.Sequential)]
        private struct WINDOWPLACEMENT
        {
            public int length, flags, showCmd;
            public int minX, minY, maxX, maxY;
            public int normalLeft, normalTop, normalRight, normalBottom;
        }

        // Color Scheme
        public static class ModernColors
        {
            public static readonly Color Primary = Color.FromArgb(128, 57, 123);
            public static readonly Color PrimaryDark = Color.FromArgb(102, 45, 98);
            public static readonly Color Accent = Color.FromArgb(185, 85, 211);
            public static readonly Color Background = Color.FromArgb(246, 246, 246);
            public static readonly Color CardBackground = Color.White;
            public static readonly Color TextPrimary = Color.FromArgb(33, 33, 33);
            public static readonly Color TextSecondary = Color.FromArgb(97, 97, 97);
            public static readonly Color TextHint = Color.FromArgb(158, 158, 158);
            public static readonly Color Divider = Color.FromArgb(224, 224, 224);
            public static readonly Color Highlight = Color.FromArgb(0, 0, 0);
            public static readonly Color HighlightBg = Color.FromArgb(255, 242, 0);
            public static readonly Color SelectionBg = Color.FromArgb(240, 230, 250);
            public static readonly Color StatusBorder = Color.FromArgb(230, 230, 230);
        }

        private ModernTextBox   _searchBox    = null!;
        private ModernButton    _searchButton = null!;
        private Label           _pinButton    = null!;
        private CheckBox        _currentNotebookOnly = null!;
        private SmoothListView  _resultList   = null!;
        private Label           _statusLabel  = null!;
        private ProgressBar     _progress     = null!;

        private List<MatchResult> _currentResults = new();
        private CancellationTokenSource? _cts;
        private int _searchVersion;
        private readonly OneNoteScheduler _scheduler = new();
        private readonly CancellationTokenSource _shutdownCts = new();

        // 预览加载刷新限流
        private readonly System.Windows.Forms.Timer _previewRefreshTimer = new() { Interval = 1000 };
        private readonly HashSet<int> _previewDirtyRows = new();

        // 边输入边搜索：停止输入 300ms 后自动搜索
        private readonly System.Windows.Forms.Timer _typeTimer = new() { Interval = 300 };
        private string? _lastSearchKey;

        // 后台预热页面文本缓存（只启动一次）
        private int _warmupStarted;
        private readonly CancellationTokenSource _warmupCts = new();

        // 搜索结果实时追加：每 150ms 取出新结果追加到列表
        private readonly System.Windows.Forms.Timer _searchFlushTimer = new() { Interval = 150 };

        public MainForm()
        {
            InitializeComponent();
            BuildModernUI();

            // 恢复置顶状态和"仅当前笔记本"选项
            var saved = WindowSettingsStore.Load();
            if (saved != null)
            {
                this.TopMost = saved.TopMost;
                UpdatePinButtonState();
                _currentNotebookOnly.Checked = saved.CurrentNotebookOnly;
            }

            _currentNotebookOnly.CheckedChanged += (s, e) =>
            {
                SaveWindowSettings();
                _typeTimer.Stop();
                StartSearch();
            };

            _typeTimer.Tick += (s, e) =>
            {
                _typeTimer.Stop();
                if (CurrentSearchKey() != _lastSearchKey) StartSearch();
            };

            this.Paint += MainForm_Paint;

            this.HandleCreated += (s, e) =>
            {
                ApplyPurpleTitleBar();
                ListenForOneNoteShutdown();
            };

            this.Shown += (s, e) => { ForceActivate(); StartWhenOneNoteReady(); };

            // 预览加载刷新限流定时器
            _previewRefreshTimer.Tick += (s, e) =>
            {
                // 只重绘预览有变化的行，而不是整个列表
                foreach (int row in _previewDirtyRows)
                {
                    if (row < _resultList.ItemCount)
                        _resultList.Invalidate(_resultList.GetItemRectangle(row));
                }
                _previewDirtyRows.Clear();
            };
            _previewRefreshTimer.Start();

            _searchFlushTimer.Tick += SearchFlushTimer_Tick;
            _searchFlushTimer.Start();

            // 后台预加载磁盘上的页面文本缓存
            PageTextCache.Shared.StartLoad();

            // 关闭时释放 STA 线程和 COM 连接
            this.FormClosed += (s, e) =>
            {
                SaveWindowSettings();
                _cts?.Cancel();
                _shutdownCts.Cancel();
                _scheduler.Dispose();
                PageTextCache.Shared.SaveIfDirty();
            };
        }

        /// <summary>
        /// 后台等待 OneNote 退出信号并关闭 OneFinder
        /// </summary>
        private void ListenForOneNoteShutdown()
        {
            // Signal 0: OneFinder-Activate      — 已运行时再次点击按钮，置顶窗口（AutoReset，可重复触发）
            // Signal 1: OneFinder-ReleaseCOM    — OneNote 即将退出，立即释放 COM 对象（仅处理一次）
            // Signal 2: OneFinder-OneNoteShutdown — OneNote 已开始关闭，关闭 OneFinder 窗口
            var activateEvent = new EventWaitHandle(
                initialState: false,
                mode: EventResetMode.AutoReset,
                name: "Local\\OneFinder-Activate");

            var releaseEvent = new EventWaitHandle(
                initialState: false,
                mode: EventResetMode.ManualReset,
                name: "Local\\OneFinder-ReleaseCOM");

            var shutdownEvent = new EventWaitHandle(
                initialState: false,
                mode: EventResetMode.ManualReset,
                name: "Local\\OneFinder-OneNoteShutdown");

            var token = _shutdownCts.Token;
            System.Threading.Thread listener = new(() =>
            {
                try
                {
                    OneNoteService.Log("[MainForm] Shutdown listener started");

                    WaitHandle[] phase1Handles = { activateEvent, releaseEvent, shutdownEvent, token.WaitHandle };

                    // Phase 1: handle Activate (repeatable) and wait for ReleaseCOM/Shutdown/Cancel
                    while (true)
                    {
                        int idx = WaitHandle.WaitAny(phase1Handles);
                        OneNoteService.Log($"[MainForm] Phase1 WaitAny idx={idx}");

                        if (token.IsCancellationRequested)
                        {
                            OneNoteService.Log("[MainForm] Cancelled in Phase1, listener exiting");
                            return;
                        }

                        if (idx == 0) // Activate: bring window to front
                        {
                            OneNoteService.Log("[MainForm] Activate signal received");
                            BeginInvoke((Action)ForceActivate);
                            continue; // AutoReset — safe to loop
                        }

                        if (idx == 1) // ReleaseCOM: release COM then move to Phase 2
                        {
                            OneNoteService.Log("[MainForm] ReleaseCOM signal received, releasing COM...");
                            // OneNote 即将退出：停掉后台预热和进行中的搜索/列表加载，
                            // 避免它们在释放后重新建立 COM 连接拖住 OneNote
                            _warmupCts.Cancel();
                            try { BeginInvoke(() => _cts?.Cancel()); } catch (InvalidOperationException) { }
                            _ = _scheduler.ReleaseCom().ContinueWith(t =>
                                OneNoteService.Log($"[MainForm] ReleaseCom task completed, faulted={t.IsFaulted}"));
                            break; // proceed to phase 2
                        }

                        if (idx == 2) // Shutdown arrived without ReleaseCOM
                        {
                            OneNoteService.Log("[MainForm] Shutdown signal received in Phase1, closing window");
                            BeginInvoke(Close);
                            return;
                        }
                    }

                    // Phase 2: ReleaseCOM handled — wait only for shutdown or cancel
                    OneNoteService.Log("[MainForm] Phase2: waiting for shutdown signal...");
                    int idx2 = WaitHandle.WaitAny(new WaitHandle[] { shutdownEvent, token.WaitHandle });
                    OneNoteService.Log($"[MainForm] Phase2 WaitAny idx={idx2}");

                    if (idx2 == 0 && !token.IsCancellationRequested)
                    {
                        OneNoteService.Log("[MainForm] Shutdown signal received in Phase2, closing window");
                        BeginInvoke(Close);
                    }
                    else
                    {
                        OneNoteService.Log("[MainForm] Cancelled in Phase2, listener exiting");
                    }
                }
                finally
                {
                    activateEvent.Dispose();
                    releaseEvent.Dispose();
                    shutdownEvent.Dispose();
                    OneNoteService.Log("[MainForm] Shutdown listener exited");
                }
            })
            {
                IsBackground = true,
                Name = "OneNote-Shutdown-Listener",
            };
            listener.Start();
        }

        private const int DWMWA_TEXT_COLOR = 36;

        private void ApplyPurpleTitleBar()
        {
            if (Environment.OSVersion.Version.Major >= 10)
            {
                int r = ModernColors.Primary.R;
                int g = ModernColors.Primary.G;
                int b = ModernColors.Primary.B;
                int bgrColor = b << 16 | g << 8 | r;

                DwmSetWindowAttribute(this.Handle, DWMWA_CAPTION_COLOR, ref bgrColor, sizeof(int));
                DwmSetWindowAttribute(this.Handle, DWMWA_BORDER_COLOR, ref bgrColor, sizeof(int));

                // Fix caption text always showing as translucent when window hasn't been
                // the foreground owner for long. Explicitly pin it to white so DWM
                // never falls back to its inactive-state grey regardless of focus.
                int white = 0x00FFFFFF;
                DwmSetWindowAttribute(this.Handle, DWMWA_TEXT_COLOR, ref white, sizeof(int));
            }
        }

        /// <summary>
        /// 强制将窗口置于前台。
        /// 通过 AttachThreadInput 将本线程的输入队列临时挂接到当前前台线程，
        /// 绕过 Windows 对 SetForegroundWindow 的限制。
        /// </summary>
        private void ForceActivate()
        {
            var hwnd = this.Handle;
            ShowWindow(hwnd, SW_RESTORE);

            IntPtr fgHwnd = GetForegroundWindow();
            uint fgTid = GetWindowThreadProcessId(fgHwnd, out _);
            uint myTid = GetCurrentThreadId();

            if (fgTid != myTid)
                AttachThreadInput(myTid, fgTid, true);

            SetForegroundWindow(hwnd);
            BringWindowToTop(hwnd);

            if (fgTid != myTid)
                AttachThreadInput(myTid, fgTid, false);
        }

        private void MainForm_Paint(object? sender, PaintEventArgs e)
        {
            if (FormBorderStyle == FormBorderStyle.Sizable)
            {
                using (var pen = new Pen(ModernColors.Primary, 1))
                {
                    e.Graphics.DrawRectangle(pen, 0, 0, Width - 1, Height - 1);
                }
            }
        }

        private void BuildModernUI()
        {
            Text = Loc.Get("WindowTitle");
            var saved = WindowSettingsStore.Load();
            Size = saved != null && saved.Width >= 700 && saved.Height >= 500
                ? new Size(saved.Width, saved.Height)
                : new Size(950, 990);
            MinimumSize = new Size(700, 500);
            StartPosition = FormStartPosition.CenterScreen;

            // 恢复上次的窗口位置（仅当仍在某个屏幕可见范围内）
            if (saved?.X is int x && saved.Y is int y)
            {
                var titleBar = new Rectangle(x, y, Size.Width, 40);
                if (Screen.AllScreens.Any(sc => sc.WorkingArea.IntersectsWith(titleBar)))
                {
                    StartPosition = FormStartPosition.Manual;
                    Location = new Point(x, y);
                }
            }
            BackColor = ModernColors.Background;
            Font = new Font(Loc.GetFontPrimary(), 9.5f);
            FormBorderStyle = FormBorderStyle.Sizable;

            var mainPanel = new Panel
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(20, 16, 20, 16),
                BackColor = Color.Transparent
            };

            // Title Bar
            var titlePanel = new Panel
            {
                Dock = DockStyle.Top,
                Height = 60,
                BackColor = Color.Transparent
            };

            var titleLabel = new Label
            {
                Text = Loc.Get("TitleLabel"),
                Font = new Font(Loc.GetFontPrimary(), 18f, FontStyle.Bold),
                ForeColor = ModernColors.Primary,
                AutoSize = true,
                Location = new Point(0, 1)
            };


            titlePanel.Controls.Add(titleLabel);

            // Pin / Always-on-Top button
            _pinButton = new Label
            {
                Text = Loc.Get("PinEmoji"),
                AutoSize = false,
                Size = new Size(48, 50),
                TextAlign = ContentAlignment.MiddleCenter,
                BackColor = Color.Transparent,
                ForeColor = ModernColors.TextSecondary,
                Font = new Font("Segoe UI Emoji", 12f),
                Cursor = Cursors.Hand,
                Margin = new Padding(0),
                Padding = new Padding(0),
            };
            _pinButton.Click += (s, e) =>
            {
                this.TopMost = !this.TopMost;
                UpdatePinButtonState();
                SaveWindowSettings();
            };
            _pinButton.MouseEnter += (s, e) =>
            {
                if (!this.TopMost)
                    _pinButton.ForeColor = ModernColors.Primary;
            };
            _pinButton.MouseLeave += (s, e) =>
            {
                if (!this.TopMost)
                    _pinButton.ForeColor = ModernColors.TextSecondary;
            };

            var pinToolTip = new ToolTip();
            pinToolTip.SetToolTip(_pinButton, Loc.Get("PinTooltip"));

            // 在 Layout 时正确定位按钮到 titlePanel 右侧
            titlePanel.Layout += (s, e) =>
            {
                _pinButton.Location = new Point(
                    titlePanel.Width - _pinButton.Width - 16,
                    (titlePanel.Height - _pinButton.Height) / 2);
            };

            titlePanel.Controls.Add(_pinButton);

            // Search Container
            var searchContainer = new SearchBoxContainer
            {
                Dock = DockStyle.Top,
                Height = 54,
                Margin = new Padding(0, 16, 0, 0),
            };

            _searchBox = new ModernTextBox
            {
                Dock = DockStyle.None,
                Font = new Font(Loc.GetFontPrimary(), 11f),
                PlaceholderText = Loc.Get("SearchPlaceholder"),
                BorderStyle = BorderStyle.None,
                BackColor = Color.White,
            };
            _searchBox.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true; // 避免系统提示音
                    _typeTimer.Stop();
                    _history.Add(_searchBox.Text);
                    StartSearch();
                }
                else if (e.KeyCode == Keys.Up && _searchBox.TextLength == 0)
                {
                    // 空搜索框按 ↑：最近的搜索
                    e.Handled = e.SuppressKeyPress = true;
                    ShowSearchHistory(searchContainer);
                }
                else if (e.KeyCode == Keys.Down && _resultList.ItemCount > 0)
                {
                    // ↓ 进入结果列表
                    e.Handled = e.SuppressKeyPress = true;
                    _resultList.Focus();
                    if (_resultList.SelectedIndex < 0) _resultList.SelectedIndex = 0;
                }
            };
            _searchBox.TextChanged += (s, e) =>
            {
                _typeTimer.Stop();
                _typeTimer.Start();
            };
            _searchBox.GotFocus += (s, e) => searchContainer.SetFocused(true);
            _searchBox.LostFocus += (s, e) => searchContainer.SetFocused(false);

            var separator = new Panel
            {
                Dock = DockStyle.Right,
                Width = 1,
                BackColor = ModernColors.Divider,
            };

            _searchButton = new ModernButton
            {
                Text = Loc.Get("SearchButton"),
                Dock = DockStyle.Right,
                Width = 110,
                CornerRadius = 3,
                RoundLeftCorners = false,
                RoundRightCorners = true,
                BackColor = ModernColors.Primary,
                ForeColor = Color.White,
                Font = new Font(Loc.GetFontPrimary(), 10.5f, FontStyle.Bold),
            };
            _searchButton.Click += (s, e) =>
            {
                _history.Add(_searchBox.Text);
                StartSearch();
            };

            searchContainer.Controls.Add(_searchBox);
            searchContainer.Controls.Add(separator);
            searchContainer.Controls.Add(_searchButton);
            searchContainer.SetSearchBox(_searchBox);

            // Options Panel
            var optionsPanel = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = 60,
                Padding = new Padding(4, 1, 0, 4),
                BackColor = Color.Transparent,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = false,
            };

            _currentNotebookOnly = new CheckBox
            {
                Text = Loc.Get("CurrentNotebookOnly"),
                AutoSize = true,
                Font = new Font(Loc.GetFontPrimary(), 9f),
                ForeColor = ModernColors.TextSecondary,
                Checked = false,
            };

            optionsPanel.Controls.Add(_currentNotebookOnly);

            // Results Card
            var resultsCard = new ModernCard
            {
                Dock = DockStyle.Fill,
                Padding = new Padding(0),
                Margin = new Padding(0, 16, 0, 0),
            };

            _resultList = new SmoothListView
            {
                Dock = DockStyle.Fill,
                ItemHeight = TitleHeight + LineHeight + PageGap,
                HeaderHeight = TitleHeight,
                Font = new Font(Loc.GetFontPrimary(), 9.5f),
                BackColor = ModernColors.CardBackground,
            };
            _resultList.HeightOf = i => LineHeight
                + (_currentResults[i].IsChild ? 0 : TitleHeight) + (IsLastRowOfPage(i) ? PageGap : 0);
            _resultList.GroupOf = i => (HeadOf(i), HeadOf(i) + (_currentResults[i].Page?.RowCount ?? 1) - 1);
            _resultList.DrawItem += ResultList_DrawItem;
            _resultList.DrawHeader += (s, e) => DrawPinnedTitle(e.Graphics, _currentResults[e.Index], e.Bounds);
            _resultList.MouseDown += ResultList_MouseDown;
            _resultList.MouseMove += (s, e) =>
            {
                int row = _resultList.IndexFromPoint(e.Location);
                _resultList.Cursor = IsMoreRow(row) || IsOnExpander(row, e.Location) ? Cursors.Hand : Cursors.Default;
            };
            _resultList.MouseDoubleClick += ResultList_MouseDoubleClick;
            _resultList.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    // Enter：跳转后焦点留在 OneFinder，可继续 ↓ 浏览；Ctrl+Enter：切到 OneNote
                    e.Handled = e.SuppressKeyPress = true;
                    if (IsMoreRow(_resultList.SelectedIndex)) ToggleExpand(_resultList.SelectedIndex);
                    else NavigateToSelected(keepFocus: !e.Control);
                }
                else if (e.KeyCode is Keys.Right or Keys.Left)
                {
                    e.Handled = true;
                    ExpandOrCollapseSelected(expand: e.KeyCode == Keys.Right);
                }
                else if (e.KeyCode == Keys.Up && _resultList.SelectedIndex <= 0)
                {
                    // 第一行再按 ↑ 回到搜索框
                    e.Handled = true;
                    FocusSearchBox(selectAll: true);
                }
                else if (e.Control && e.KeyCode is Keys.Up or Keys.Down)
                {
                    // Ctrl+↑↓：跳过同一页面的其余匹配，直接到上一页 / 下一页
                    e.Handled = true;
                    SelectAdjacentPage(next: e.KeyCode == Keys.Down);
                }
                else if (e.KeyCode == Keys.Back)
                {
                    e.Handled = e.SuppressKeyPress = true;
                    FocusSearchBox(selectAll: false);
                    if (_searchBox.TextLength > 0)
                    {
                        _searchBox.Text = _searchBox.Text[..^1];
                        _searchBox.SelectionStart = _searchBox.TextLength;
                    }
                }
            };
            _resultList.KeyPress += (s, e) =>
            {
                // 在列表里直接打字：回到搜索框接着输入
                if (!char.IsControl(e.KeyChar))
                {
                    e.Handled = true;
                    FocusSearchBox(selectAll: false);
                    _searchBox.SelectedText = e.KeyChar.ToString();
                }
            };

            resultsCard.Controls.Add(_resultList);

            // Status Bar
            var statusPanel = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = 55,
                BackColor = ModernColors.Background,
                Padding = new Padding(10, 20, 0, 1),
            };
            statusPanel.Paint += (s, e) =>
            {
                using (var pen = new Pen(ModernColors.Divider, 1))
                {
                    e.Graphics.DrawLine(pen, 0, 0, statusPanel.Width, 0);
                }
            };

            _progress = new ProgressBar
            {
                Dock = DockStyle.Right,
                Width = 150,
                Height = 20,
                Style = ProgressBarStyle.Marquee,
                Visible = false,
                MarqueeAnimationSpeed = 30,
                Margin = new Padding(10, 0, 0, 0),
            };

            _statusLabel = new Label
            {
                Dock = DockStyle.Fill,
                Text = Loc.Get("StatusReady"),
                AutoSize = false,
                AutoEllipsis = true, // 窗口太窄时截断，鼠标悬停显示全文
                TextAlign = ContentAlignment.MiddleLeft,
                ForeColor = ModernColors.TextSecondary,
                Font = new Font(Loc.GetFontPrimary(), 8.5f),
                UseCompatibleTextRendering = true,
            };

            statusPanel.Controls.Add(_progress);
            statusPanel.Controls.Add(_statusLabel);

            // Assemble UI
            mainPanel.Controls.Add(resultsCard);
            mainPanel.Controls.Add(statusPanel);
            mainPanel.Controls.Add(optionsPanel);
            mainPanel.Controls.Add(searchContainer);
            mainPanel.Controls.Add(titlePanel);

            Controls.Add(mainPanel);
        }

        // Search Logic

        /// <summary>
        /// 一次搜索的状态：STA 线程把命中结果放进队列，界面定时器批量取出追加到列表
        /// </summary>
        private sealed class SearchSession
        {
            public required int Version { get; init; }
            public required string Query { get; init; }
            public ConcurrentQueue<PageResult> Pending { get; } = new();
            public SearchStats Stats { get; } = new();
            public int Scanned;
            public int Total = -1;
            public int PagesShown;
            public int MatchesShown;
        }

        private SearchSession? _activeSearch;

        private readonly SearchHistory _history = new();
        private ContextMenuStrip? _historyMenu;

        /// <summary>在搜索框下方列出最近的搜索；↑↓ 选择，Enter 搜索，Esc 关闭</summary>
        private void ShowSearchHistory(Control anchor)
        {
            if (_history.Items.Count == 0) return;

            _historyMenu?.Dispose();
            _historyMenu = new ContextMenuStrip
            {
                ShowImageMargin = false,
                Font = _searchBox.Font,
                Renderer = new HistoryMenuRenderer(),
            };
            foreach (string query in _history.Items)
            {
                // 太长的截断，菜单不超出搜索框的宽度；文字里的 & 会被当成快捷键标记
                string text = FitMenuText(query, anchor.Width - (int)S(48));
                _historyMenu.Items.Add(text.Replace("&", "&&"), null, (s, e) =>
                {
                    _searchBox.Text = query;
                    FocusSearchBox(selectAll: false);
                    _typeTimer.Stop();
                    _history.Add(query);
                    StartSearch();
                });
            }
            _historyMenu.Items.Add(new ToolStripSeparator());
            _historyMenu.Items.Add(Loc.Get("ClearHistory"), null, (s, e) => _history.Clear());

            // 每一项都和搜索框同宽，选中条才整齐
            foreach (ToolStripItem item in _historyMenu.Items)
            {
                int height = item.GetPreferredSize(Size.Empty).Height;
                item.AutoSize = false;
                item.Size = new Size(anchor.Width - 2, height);
            }
            _historyMenu.MinimumSize = new Size(anchor.Width, 0);
            _historyMenu.MaximumSize = new Size(anchor.Width, 0);
            _historyMenu.Show(anchor, new Point(0, anchor.Height));
            _historyMenu.Items[0].Select();
        }

        private string FitMenuText(string text, int maxWidth)
        {
            bool Fits(string t) => TextRenderer.MeasureText(t, _searchBox.Font, Size.Empty, TextFormatFlags.NoPrefix).Width <= maxWidth;
            if (Fits(text)) return text;
            int low = 0, high = text.Length;
            while (low < high)
            {
                int mid = (low + high + 1) / 2;
                if (Fits(text[..mid] + "…")) low = mid;
                else high = mid - 1;
            }
            return text[..low] + "…";
        }

        /// <summary>历史菜单的外观：选中色与结果列表一致</summary>
        private sealed class HistoryMenuRenderer : ToolStripProfessionalRenderer
        {
            public HistoryMenuRenderer() : base(new Colors()) => RoundedEdges = false;

            protected override void OnRenderMenuItemBackground(ToolStripItemRenderEventArgs e)
            {
                if (!e.Item.Selected) return;
                using var brush = new SolidBrush(ModernColors.SelectionBg);
                e.Graphics.FillRectangle(brush, new Rectangle(Point.Empty, e.Item.Size));
            }

            private sealed class Colors : ProfessionalColorTable
            {
                public override Color MenuBorder => ModernColors.Divider;
                public override Color ToolStripDropDownBackground => ModernColors.CardBackground;
            }
        }

        private void StartSearch()
        {
            string query = _searchBox.Text.Trim();
            _lastSearchKey = CurrentSearchKey();
            if (string.IsNullOrEmpty(query))
            {
                LoadRecentPages();
                return;
            }

            _cts?.Cancel();
            _cts?.Dispose();
            _cts = new CancellationTokenSource();
            var token = _cts.Token;
            int searchVersion = Interlocked.Increment(ref _searchVersion);
            bool currentNotebookOnly = _currentNotebookOnly.Checked;

            var session = new SearchSession { Version = searchVersion, Query = query };
            _activeSearch = session;

            _resultList.Reset();
            _currentResults.Clear();
            _progress.Visible = true;
            SetStatus(Loc.Get("StatusSearching"));

            Task.Run(async () =>
            {
                try
                {
                    await _scheduler.Run(svc => svc.Search(query,
                        currentNotebookOnly: currentNotebookOnly,
                        onResult: r => session.Pending.Enqueue(r),
                        onProgress: (scanned, total) =>
                        {
                            Volatile.Write(ref session.Total, total);
                            Volatile.Write(ref session.Scanned, scanned);
                        },
                        yieldPoint: _scheduler.PumpUrgent,
                        stats: session.Stats,
                        onMessage: msg =>
                        {
                            if (!token.IsCancellationRequested)
                                BeginInvoke(() => SetStatus(msg));
                        },
                        cancellationToken: token));

                    if (token.IsCancellationRequested || searchVersion != _searchVersion) return;

                    BeginInvoke(() =>
                    {
                        if (token.IsCancellationRequested || searchVersion != _searchVersion) return;
                        FinishSearch(session);
                    });
                }
                catch (OperationCanceledException)
                {
                    if (searchVersion != _searchVersion) return;

                    BeginInvoke(() =>
                    {
                        if (searchVersion != _searchVersion) return;
                        FlushSearchResults(session);
                        _activeSearch = null;
                        SetStatus(Loc.Get("StatusSearchCancelled"));
                        _progress.Visible = false;
                    });
                }
                catch (Exception ex)
                {
                    if (!token.IsCancellationRequested && searchVersion == _searchVersion)
                        BeginInvoke(() =>
                        {
                            if (searchVersion != _searchVersion) return;
                            FlushSearchResults(session);
                            _activeSearch = null;
                            string msg = ex is System.Runtime.InteropServices.COMException || ex is InvalidOperationException
                                ? Loc.Get("ErrorCannotConnect")
                                : Loc.Fmt("ErrorFormat", ex.Message);
                            SetStatus(msg);
                            _progress.Visible = false;
                        });
                }
                finally
                {
                    // 本次搜索读到的新页面文本写入磁盘缓存（取消的搜索也保存已读部分）
                    _ = PageTextCache.Shared.SaveIfDirtyAsync();
                }
            }, token);
        }

        /// <summary>
        /// 定时器回调：把队列中的新结果追加到列表，并刷新扫描进度
        /// </summary>
        private void SearchFlushTimer_Tick(object? sender, EventArgs e)
        {
            var session = _activeSearch;
            if (session == null || session.Version != _searchVersion) return;

            FlushSearchResults(session);

            int total = Volatile.Read(ref session.Total);
            if (total >= 0)
            {
                SetStatus(Loc.Fmt("StatusSearchProgress",
                    Volatile.Read(ref session.Scanned), total,
                    session.PagesShown, session.MatchesShown));
            }
        }

        private void FlushSearchResults(SearchSession session)
        {
            if (session.Pending.IsEmpty) return;

            // 不用 BeginUpdate/EndUpdate：EndUpdate 会重绘整个列表。
            // 逐条追加时，可见区域外的新行只更新滚动条，已显示的行不重绘。
            while (session.Pending.TryDequeue(out var pageResult))
            {
                session.MatchesShown += AppendPageResult(pageResult);
                session.PagesShown++;
            }
        }

        private void FinishSearch(SearchSession session)
        {
            FlushSearchResults(session);
            _activeSearch = null;

            string status = session.PagesShown == 0
                ? Loc.Fmt("StatusNoResultsForQuery", session.Query)
                : Loc.Fmt("StatusResultsFound", session.PagesShown, session.MatchesShown);

            // 告诉用户哪些内容没有搜到
            if (session.Stats.LockedSections > 0)
                status += Loc.Fmt("StatusSkippedLocked", session.Stats.LockedSections);
            if (session.Stats.FailedPages > 0)
                status += Loc.Fmt("StatusSkippedFailed", session.Stats.FailedPages);

            SetStatus(status);

            _progress.Visible = false;
        }

        private void LoadRecentPages()
        {
            _cts?.Cancel();
            _cts?.Dispose();
            _cts = new CancellationTokenSource();
            var token = _cts.Token;
            int version = Interlocked.Increment(ref _searchVersion);
            bool currentNotebookOnly = _currentNotebookOnly.Checked;

            _resultList.Reset();
            _currentResults.Clear();
            _progress.Visible = true;
            SetStatus(Loc.Get("StatusLoadingRecent"));

            Task.Run(async () =>
            {
                try
                {
                    // 阶段 1：快速获取元数据（单次 COM 调用）
                    var results = await _scheduler.Run(svc => svc.GetRecentPages(
                        maxCount: 20,
                        currentNotebookOnly: currentNotebookOnly));

                    if (token.IsCancellationRequested || version != _searchVersion) return;

                    BeginInvoke(() =>
                    {
                        if (token.IsCancellationRequested || version != _searchVersion) return;
                        ShowRecentResults(results);
                        SetStatus(Loc.Fmt("StatusRecentLoading", results.Count));
                    });

                    // 阶段 2：逐页获取内容预览（渐进式）
                    for (int i = 0; i < results.Count; i++)
                    {
                        if (token.IsCancellationRequested || version != _searchVersion) return;

                        string pageId = results[i].PageId;
                        try
                        {
                            string? preview = await _scheduler.Run(svc =>
                                svc.ExtractPagePreview(pageId));

                            if (token.IsCancellationRequested || version != _searchVersion) return;

                            if (!string.IsNullOrEmpty(preview))
                            {
                                BeginInvoke(() =>
                                {
                                    if (token.IsCancellationRequested || version != _searchVersion) return;
                                    UpdatePagePreview(pageId, preview);
                                });
                            }
                        }
                        catch
                        {
                            // 单个页面预览获取失败则跳过
                        }
                    }

                    // 全部预览加载完成
                    if (!token.IsCancellationRequested && version == _searchVersion)
                    {
                        BeginInvoke(() =>
                        {
                            if (token.IsCancellationRequested || version != _searchVersion) return;
                            SetStatus(Loc.Fmt("StatusRecentDone", results.Count));
                        });
                    }
                }
                catch (OperationCanceledException)
                {
                    if (version != _searchVersion) return;

                    BeginInvoke(() =>
                    {
                        if (version != _searchVersion) return;
                        SetStatus(Loc.Get("StatusCancelled"));
                        _progress.Visible = false;
                    });
                }
                catch (Exception ex)
                {
                    if (!token.IsCancellationRequested && version == _searchVersion)
                        BeginInvoke(() =>
                        {
                            if (version != _searchVersion) return;
                            string msg = ex is System.Runtime.InteropServices.COMException || ex is InvalidOperationException
                                ? Loc.Get("ErrorCannotConnect")
                                : Loc.Fmt("ErrorFormat", ex.Message);
                            SetStatus(msg);
                            _progress.Visible = false;
                        });
                }
            }, token);
        }

        private void UpdatePagePreview(string pageId, string preview)
        {
            for (int i = 0; i < _currentResults.Count; i++)
            {
                if (_currentResults[i].PageId == pageId)
                {
                    _currentResults[i].Snippet = preview;
                    _previewDirtyRows.Add(i);
                    return;
                }
            }
        }

        private void ShowRecentResults(List<PageResult> results)
        {
            _currentResults.Clear();
            _resultList.Reset();

            foreach (var pageResult in results)
            {
                var matchResult = new MatchResult
                {
                    NotebookName     = pageResult.NotebookName,
                    SectionName      = pageResult.SectionName,
                    PageName         = pageResult.PageName,
                    PageId           = pageResult.PageId,
                    Snippet          = string.Empty,
                    PageOrdinal      = _currentResults.Count,
                    LastModifiedTime = pageResult.LastModifiedTime,
                };

                _currentResults.Add(matchResult);
            }

            _resultList.ItemCount = _currentResults.Count;

            SetStatus(results.Count == 0
                ? Loc.Get("StatusNoPagesFound")
                : Loc.Fmt("StatusRecentDone", results.Count));

            _progress.Visible = false;
        }

        /// <summary>
        /// 把一个命中页面追加到列表末尾：先显示前几处匹配，其余的收在“还有 N 处”里。返回该页面的匹配数
        /// </summary>
        private int AppendPageResult(PageResult page)
        {
            int ordinal = _currentResults.Count == 0 ? 0 : _currentResults[^1].PageOrdinal + 1;
            _currentResults.AddRange(CreateRows(page, ordinal, from: 0));
            _resultList.ItemCount = _currentResults.Count;
            return page.Hits.Count;
        }

        /// <summary>
        /// 页面从第 from 行起的各行。片段等到绘制时才按宽度截取，没滚动到的行不必计算。
        /// </summary>
        private static IEnumerable<MatchResult> CreateRows(PageResult page, int ordinal, int from)
        {
            for (int i = from; i < page.RowCount; i++)
            {
                bool isMore = page.CanExpand && i == page.RowCount - 1;
                yield return new MatchResult
                {
                    NotebookName = page.NotebookName,
                    SectionName = page.SectionName,
                    PageName = page.PageName,
                    PageId = page.PageId,
                    Text = isMore ? string.Empty : page.Hits[i].Text,
                    TitleHighlights = i == 0 ? page.Query!.FindRanges(page.PageName) : Array.Empty<TextRange>(),
                    ObjectId = isMore ? null : page.Hits[i].ObjectId,
                    Page = page,
                    PageOrdinal = ordinal,
                    RowInPage = i,
                    IsMore = isMore,
                };
            }
        }

        /// <summary>这一行所属页面的第一行</summary>
        private int HeadOf(int row) => row - _currentResults[row].RowInPage;

        private bool IsLastRowOfPage(int row) =>
            row + 1 >= _currentResults.Count || !_currentResults[row + 1].IsChild;

        private bool IsMoreRow(int row) => row >= 0 && row < _currentResults.Count && _currentResults[row].IsMore;

        /// <summary>展开或收起 row 所在的页面。展开时画面不动，新的匹配出现在原来的“还有 N 处”的位置</summary>
        private void ToggleExpand(int row)
        {
            if (row < 0 || row >= _currentResults.Count || _currentResults[row].Page is not { CanExpand: true } page) return;

            int head = HeadOf(row);
            int more = head + page.CollapsedMatches; // 收起时“还有 N 处”的位置，也是展开后第一处新显示的匹配
            int hidden = page.Hits.Count - page.CollapsedMatches;
            int selected = _resultList.SelectedIndex;

            // 选中项保持在原来的内容上；选中的行被收起时回到页面的第一行
            if (page.Expanded)
            {
                if (selected > more + hidden) selected -= hidden;
                else if (selected >= more) selected = head;
            }
            else if (selected > more)
            {
                selected += hidden;
            }

            int ordinal = _currentResults[head].PageOrdinal;
            _currentResults.RemoveRange(more, head + page.RowCount - more);
            page.Expanded = !page.Expanded;
            _currentResults.InsertRange(more, CreateRows(page, ordinal, from: page.CollapsedMatches));

            _resultList.Relayout(_currentResults.Count, selected);
            if (page.Expanded) _resultList.EnsureRangeVisible(Math.Clamp(selected, head, more), more);
            else _resultList.BringTopIntoView(head);
        }

        /// <summary>→ 展开，已展开时进入下一处；← 收起，并回到页面的第一行</summary>
        private void ExpandOrCollapseSelected(bool expand)
        {
            int row = _resultList.SelectedIndex;
            if (row < 0 || row >= _currentResults.Count) return;
            var match = _currentResults[row];

            if (expand)
            {
                if (match.Page is { CanExpand: true, Expanded: false }) ToggleExpand(row);
                else if (!match.IsChild && !IsLastRowOfPage(row)) _resultList.SelectedIndex = row + 1;
                return;
            }

            _resultList.SelectedIndex = HeadOf(row);
            if (match.Expanded) ToggleExpand(HeadOf(row));
        }

        /// <summary>选中下一页的第一行；向上时先回到本页的第一行，已在第一行则到上一页</summary>
        private void SelectAdjacentPage(bool next)
        {
            int row = _resultList.SelectedIndex;
            if (row < 0) row = 0;
            else if (next) row = HeadOf(row) + (_currentResults[row].Page?.RowCount ?? 1);
            else row = _currentResults[row].IsChild ? HeadOf(row) : HeadOf(row - 1);
            if (row < _currentResults.Count) _resultList.SelectedIndex = row;
        }

        /// <summary>鼠标是否在标题行行首的箭头上（包括固定在列表顶部的标题）</summary>
        private bool IsOnExpander(int row, Point p) =>
            row >= 0 && row < _currentResults.Count && _currentResults[row].CanExpand && p.X < S(56)
            && p.Y < Math.Max(0, _resultList.GetItemRectangle(row).Top) + TitleHeight;

        // 上一次单击展开 / 收起的页面；点在别处时为 null
        private PageResult? _toggledByClick;

        private void ResultList_MouseDown(object? sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left) return;
            int row = _resultList.IndexFromPoint(e.Location);
            bool onExpander = IsOnExpander(row, e.Location);

            if (e.Clicks > 1)
            {
                // 双击的第二下：列表已经变了，只有仍点在同一页面的箭头上才再切换
                if (onExpander && _currentResults[row].Page == _toggledByClick) ToggleExpand(row);
                return;
            }
            bool toggle = onExpander || IsMoreRow(row);
            _toggledByClick = toggle ? _currentResults[row].Page : null;
            if (toggle) ToggleExpand(row);
        }

        // Custom Drawing

        // 绘制用的字体和画刷只创建一次（原先每画一行新建 5 个 Font 且不释放）
        private static readonly Color AltRowBg = Color.FromArgb(252, 252, 252);
        private readonly Font _pageNameFont = new(Loc.GetFontPrimary(), 10.5f, FontStyle.Bold);
        private readonly Font _pathFont = new(Loc.GetFontPrimary(), 9f, FontStyle.Regular);
        private readonly Font _snippetFont = new(Loc.GetFontPrimary(), 9.5f, FontStyle.Regular);
        private readonly Font _ordinalFont = new(Loc.GetFontPrimary(), 8f, FontStyle.Regular);
        private readonly Font _moreFont = new(Loc.GetFontPrimary(), 9f, FontStyle.Regular);
        private readonly Font _matchInfoFont = new(Loc.GetFontPrimary(), 8.5f, FontStyle.Bold);
        private readonly Font _iconFont = new(Loc.Get("FontEmoji"), 12f);
        private readonly Font _placeholderFont = new(Loc.GetFontPrimary(), 9f, FontStyle.Italic);
        private readonly SolidBrush _selectionBgBrush = new(ModernColors.SelectionBg);
        private readonly SolidBrush _cardBgBrush = new(ModernColors.CardBackground);
        private readonly SolidBrush _altRowBgBrush = new(AltRowBg);
        private readonly SolidBrush _accentBrush = new(ModernColors.Primary);
        private readonly SolidBrush _hintBrush = new(ModernColors.TextHint);
        private readonly SolidBrush _highlightBgBrush = new(ModernColors.HighlightBg);
        private readonly Pen _separatorPen = new(ModernColors.Divider);

        /// <summary>
        /// 行高和间距的换算系数。界面的像素值是在 175% 缩放（168 DPI）下调好的，
        /// 所以以 168 DPI 为基准：175% 时为 1.0，其他缩放比例按比例换算。字体按磅值自动缩放。
        /// </summary>
        private const float DesignDpi = 168f;
        private float DpiScale => DeviceDpi / DesignDpi;
        private float S(float px) => px * DpiScale;

        // 一个页面 = 标题行 + 每处匹配一行（等高）+ 与下一页之间的留白
        private int TitleHeight => (int)Math.Round(S(46));
        private int LineHeight => (int)Math.Round(S(34));
        private int PageGap => (int)Math.Round(S(8));

        private void ResultList_DrawItem(object? sender, DrawItemEventArgs e)
        {
            if (e.Index < 0 || e.Index >= _currentResults.Count) return;

            var g = e.Graphics; // SmoothListView 已整体双缓冲

            var match = _currentResults[e.Index];
            bool isSelected = (e.State & DrawItemState.Selected) == DrawItemState.Selected;

            g.FillRectangle(match.PageOrdinal % 2 == 0 ? _cardBgBrush : _altRowBgBrush, e.Bounds);

            // 这一处匹配所在的一行；页面的第一行上方还有标题
            var line = new Rectangle(e.Bounds.Left, e.Bounds.Top + (match.IsChild ? 0 : TitleHeight),
                e.Bounds.Width, LineHeight);

            if (isSelected)
            {
                // 页面有多处匹配时只标出选中的那一处，否则标出整个页面
                var band = match.TotalMatches > 1 ? line : e.Bounds;
                g.FillRectangle(_selectionBgBrush, band);
                g.FillRectangle(_accentBrush, band.Left, band.Top, (int)Math.Round(S(5)), band.Height);
            }

            if (!match.IsChild) DrawTitle(g, match, e.Bounds);

            float contentX = line.Left + S(ContentLeft);
            float textY = line.Top + (line.Height - _snippetFont.GetHeight(g)) / 2;

            if (match.IsMore)
            {
                DrawChevron(g, line.Left + S(42), line.Top + line.Height / 2f, up: match.Expanded);
                string text = match.Expanded ? Loc.Get("ShowLess")
                    : Loc.Fmt("ShowMore", match.TotalMatches - match.Page!.CollapsedMatches);
                DrawHighlightedText(g, text, Array.Empty<TextRange>(), _moreFont, ModernColors.Primary,
                    contentX, line.Top + (line.Height - _moreFont.GetHeight(g)) / 2, line.Right - S(12) - contentX);
            }
            else
            {
                if (match.TotalMatches > 1)
                {
                    // 行首标出这是页面里的第几处
                    string number = (match.RowInPage + 1).ToString();
                    DrawText(g, number, _ordinalFont, isSelected ? ModernColors.Primary : ModernColors.TextHint,
                        contentX - S(8) - SegmentWidth(number, _ordinalFont),
                        textY + Ascent(g, _snippetFont) - Ascent(g, _ordinalFont));
                }

                if (match.Text.Length > 0) FitSnippet(g, match, (int)(line.Right - S(12) - contentX));
                if (match.Snippet.Length > 0)
                {
                    DrawHighlightedText(g, match.Snippet, match.Highlights, _snippetFont, ModernColors.TextSecondary,
                        contentX, textY, line.Right - S(12) - contentX);
                }
                else if (match.LastModifiedTime != DateTime.MinValue)
                {
                    // 最近页面预览尚未加载
                    g.DrawString(Loc.Get("LoadingPreview"), _placeholderFont, _hintBrush, new PointF(contentX, textY));
                }
            }

            // 分隔线只画在两个页面之间
            if (IsLastRowOfPage(e.Index) && !(isSelected && match.TotalMatches <= 1))
                g.DrawLine(_separatorPen, e.Bounds.Left + S(12), e.Bounds.Bottom - 1,
                    e.Bounds.Right - S(12), e.Bounds.Bottom - 1);
        }

        private const int ContentLeft = 56; // 标题和片段的左边界，左侧是图标和序号

        /// <summary>标题行：图标或箭头、标题、匹配数（或时间）、路径</summary>
        private void DrawTitle(Graphics g, MatchResult match, Rectangle bounds)
        {
            float contentX = bounds.Left + S(ContentLeft);
            float top = bounds.Top + S(11);

            if (match.CanExpand)
                DrawExpander(g, bounds.Left + S(30), top + S(16), down: match.Expanded);
            else
                g.DrawString(Loc.Get("PageIcon"), _iconFont, _hintBrush, new PointF(bounds.Left + S(12), top - S(1)));

            // 标题太长时截断标题，匹配数始终可见，路径最多让出四成宽度
            string info = match.GetSecondaryInfo();
            string path = $"{match.NotebookName} ▸ {match.SectionName}";
            float right = bounds.Right - S(12);
            float gap = S(8);
            float infoWidth = info.Length == 0 ? 0 : MeasureText(g, info, _matchInfoFont) + gap;
            float pathWidth = Math.Min(MeasureText(g, path, _pathFont), (right - contentX) * 0.4f);

            float x = contentX;
            x += gap + DrawHighlightedText(g, match.PageName, match.TitleHighlights, _pageNameFont, ModernColors.TextPrimary,
                x, top, right - contentX - gap - infoWidth - pathWidth);
            if (info.Length > 0)
                x += gap + DrawHighlightedText(g, info, Array.Empty<TextRange>(), _matchInfoFont, ModernColors.Primary,
                    x, top + S(2), right - x);
            DrawHighlightedText(g, path, Array.Empty<TextRange>(), _pathFont, ModernColors.TextHint,
                x, top + S(3), right - x);
        }

        /// <summary>匹配多的页面滚动到中间时，标题固定在列表顶部，始终知道这些匹配属于哪一页</summary>
        private void DrawPinnedTitle(Graphics g, MatchResult match, Rectangle bounds)
        {
            g.FillRectangle(_cardBgBrush, bounds);
            DrawTitle(g, match, bounds);
            g.DrawLine(_separatorPen, bounds.Left, bounds.Bottom - 1, bounds.Right, bounds.Bottom - 1);
        }

        private readonly Dictionary<char, float> _snippetCharWidths = new();

        /// <summary>按当前宽度截取片段；宽度没变时用上次的结果</summary>
        private void FitSnippet(Graphics g, MatchResult match, int width)
        {
            if (match.SnippetWidth == width) return;

            float CharWidth(char ch)
            {
                // 代理对（表情等）的宽度记在前一半上，约为一个半汉字
                if (char.IsLowSurrogate(ch)) return 0;
                if (!_snippetCharWidths.TryGetValue(ch, out float w))
                    _snippetCharWidths[ch] = w = char.IsHighSurrogate(ch)
                        ? 1.5f * CharWidth('中')
                        : SegmentWidth(char.IsControl(ch) ? " " : ch.ToString(), _snippetFont);
                return w;
            }

            var snippet = match.Page!.Query!.FitSnippet(match.Text,
                width - 2 * TextPadding(g, _snippetFont) - 1, CharWidth);
            match.Snippet = snippet.Text;
            match.Highlights = snippet.Highlights;
            match.SnippetWidth = width;
        }

        /// <summary>标题行的展开箭头：收起时朝右，展开时朝下</summary>
        private void DrawExpander(Graphics g, float cx, float cy, bool down)
        {
            float a = S(8), h = S(5);
            var points = down
                ? new[] { new PointF(cx - a, cy - h), new PointF(cx + a, cy - h), new PointF(cx, cy + h) }
                : new[] { new PointF(cx - h, cy - a), new PointF(cx - h, cy + a), new PointF(cx + h, cy) };
            var smoothing = g.SmoothingMode;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.FillPolygon(_accentBrush, points);
            g.SmoothingMode = smoothing;
        }

        /// <summary>“还有 N 处 / 收起”行首的折线箭头，朝向内容将要伸缩的方向</summary>
        private void DrawChevron(Graphics g, float cx, float cy, bool up)
        {
            float a = S(6), h = S(3) * (up ? -1 : 1);
            var smoothing = g.SmoothingMode;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var pen = new Pen(ModernColors.Primary, S(2)))
                g.DrawLines(pen, new[] { new PointF(cx - a, cy - h), new PointF(cx, cy + h), new PointF(cx + a, cy - h) });
            g.SmoothingMode = smoothing;
        }

        /// <summary>文字顶部到基线的距离，用来让不同字号的文字对齐基线</summary>
        private static float Ascent(Graphics g, Font font) =>
            font.GetHeight(g) * font.FontFamily.GetCellAscent(font.Style) / font.FontFamily.GetLineSpacing(font.Style);

        // 用 GDI 画文字：字宽是整数，量出来的和画出来的一致，逐段绘制时各段首尾相接。
        // GDI+ 的 DrawString 会压缩空格来凑宽度，高亮词前面的空格几乎看不见。
        private const TextFormatFlags TextFlags = TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix
            | TextFormatFlags.SingleLine | TextFormatFlags.NoClipping;

        private static float SegmentWidth(string text, Font font) =>
            text.Length == 0 ? 0 : TextRenderer.MeasureText(text, font, new Size(int.MaxValue, int.MaxValue), TextFlags).Width;

        private static void DrawText(Graphics g, string text, Font font, Color color, float x, float y) =>
            TextRenderer.DrawText(g, text, font, new Point((int)Math.Round(x), (int)Math.Round(y)), color, TextFlags);

        /// <summary>左右各留 1/6 字宽，和 DrawString 的默认边距一致，便于与其他文字对齐</summary>
        private static float TextPadding(Graphics g, Font font) => font.SizeInPoints * g.DpiY / 72f / 6f;

        private static float MeasureText(Graphics g, string text, Font font) =>
            SegmentWidth(text, font) + 2 * TextPadding(g, font);

        /// <summary>
        /// 画一行文字，超出宽度时截断加省略号，高亮部分为黄底黑字。返回占用的宽度。
        /// 逐段绘制，不用 MeasureCharacterRanges：等宽字体遇到中英混排时，它对英文部分返回空区域。
        /// </summary>
        private float DrawHighlightedText(Graphics g, string text, IReadOnlyList<TextRange> highlights,
            Font font, Color color, float x, float y, float maxWidth)
        {
            float padding = TextPadding(g, font);
            float available = maxWidth - 2 * padding;
            if (LayOutSegments(text, highlights, text.Length, font) > available)
            {
                int low = 0, high = text.Length;
                while (low < high)
                {
                    int mid = (low + high + 1) / 2;
                    if (SegmentWidth(text[..mid] + "...", font) <= available) low = mid;
                    else high = mid - 1;
                }
                LayOutSegments(text[..low] + "...", highlights, low, font);
            }

            float currentX = (float)Math.Round(x + padding);
            foreach (var (segment, width, highlighted) in _segments)
            {
                if (highlighted)
                    g.FillRectangle(_highlightBgBrush, currentX, (float)Math.Round(y), width, (float)Math.Round(font.GetHeight(g)));
                DrawText(g, segment, font, highlighted ? ModernColors.Highlight : color, currentX, y);
                currentX += width;
            }
            return currentX + padding - x;
        }

        // 正在画的这行文字：按是否高亮切开的各段（复用，避免每次绘制都分配）
        private readonly List<(string Text, float Width, bool Highlighted)> _segments = new();

        /// <summary>切成高亮和不高亮的各段，返回总宽度。kept 之后是省略号，不高亮。</summary>
        private float LayOutSegments(string text, IReadOnlyList<TextRange> highlights, int kept, Font font)
        {
            _segments.Clear();
            float total = 0;
            void Add(int start, int end, bool highlighted)
            {
                if (end <= start) return;
                string segment = text[start..end];
                float width = SegmentWidth(segment, font);
                _segments.Add((segment, width, highlighted));
                total += width;
            }

            int position = 0;
            foreach (var range in highlights)
            {
                if (range.Start >= kept) break;
                Add(position, range.Start, highlighted: false);
                position = Math.Min(range.End, kept);
                Add(range.Start, position, highlighted: true);
            }
            Add(position, text.Length, highlighted: false);
            return total;
        }

        // Navigation
        // 双击：OneNote 最小化时恢复它的窗口但不抢焦点；未最小化时行为不变
        private void ResultList_MouseDoubleClick(object? sender, MouseEventArgs e)
        {
            // 连续点击箭头或“还有 N 处”只是展开 / 收起；点在空白处不跳转
            int row = _resultList.IndexFromPoint(e.Location);
            if (e.Button != MouseButtons.Left || row < 0 || _toggledByClick != null) return;
            NavigateToSelected(keepFocus: false, restoreQuietly: true);
        }

        private void NavigateToSelected(bool keepFocus, bool restoreQuietly = false)
        {
            int idx = _resultList.SelectedIndex;
            if (idx < 0 || idx >= _currentResults.Count) return;

            var match = _currentResults[idx];
            if (match.IsMore) return;
            if (match.Page != null) _history.Add(_searchBox.Text);
            // OneNote 最小化时，NavigateTo 恢复窗口会同时激活 OneNote、抢走焦点：先自己恢复窗口但不激活
            bool quiet = keepFocus || restoreQuietly;
            bool restored = false;
            _ = _scheduler.RunUrgent(svc =>
                {
                    if (quiet) restored = RestoreOneNoteWithoutActivation();
                    svc.NavigateToPage(match.PageId, match.ObjectId);
                })
                .ContinueWith(t =>
                {
                    if (t.IsFaulted)
                    {
                        var ex = t.Exception!.InnerException ?? t.Exception;
                        string msg = ex is System.Runtime.InteropServices.COMException
                            ? Loc.Get("ErrorCannotConnect") + $"\n\n({ex.Message})"
                            : Loc.Fmt("ErrorCannotOpenPage", ex.Message);
                        BeginInvoke(() => MessageBox.Show(msg, "OneFinder",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning));
                    }
                    else if (keepFocus || restored)
                    {
                        // OneNote 仍可能在跳转后抢走焦点：盯一会儿前台窗口，被抢就拉回列表，便于继续浏览
                        _ = KeepFocusAfterNavigateAsync();
                    }
                }, TaskScheduler.Default);
        }

        /// <summary>OneNote 的主窗口；OneNote 未运行或没有主窗口时为 IntPtr.Zero</summary>
        private static IntPtr FindOneNoteMainWindow()
        {
            var processes = System.Diagnostics.Process.GetProcessesByName("ONENOTE");
            try
            {
                foreach (var p in processes)
                    if (p.MainWindowHandle != IntPtr.Zero) return p.MainWindowHandle;
                return IntPtr.Zero;
            }
            finally { foreach (var p in processes) p.Dispose(); }
        }

        /// <summary>
        /// OneNote 最小化时恢复它的窗口但不激活。返回 true 表示恢复了窗口。
        /// 最小化前是最大化的窗口没有"不激活地恢复成最大化"的参数，只能用 SW_SHOWMAXIMIZED，
        /// 被激活的焦点由 <see cref="KeepFocusAfterNavigateAsync"/> 拉回。
        /// </summary>
        private static bool RestoreOneNoteWithoutActivation()
        {
            IntPtr hwnd = FindOneNoteMainWindow();
            if (hwnd == IntPtr.Zero || !IsIconic(hwnd)) return false;

            var placement = new WINDOWPLACEMENT { length = Marshal.SizeOf<WINDOWPLACEMENT>() };
            bool toMaximized = GetWindowPlacement(hwnd, ref placement)
                && (placement.flags & WPF_RESTORETOMAXIMIZED) != 0;
            ShowWindow(hwnd, toMaximized ? SW_SHOWMAXIMIZED : SW_SHOWNOACTIVATE);
            return true;
        }

        private static bool IsOneNoteWindow(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return false;
            GetWindowThreadProcessId(hwnd, out uint pid);
            try
            {
                using var p = System.Diagnostics.Process.GetProcessById((int)pid);
                return string.Equals(p.ProcessName, "ONENOTE", StringComparison.OrdinalIgnoreCase);
            }
            catch { return false; }
        }

        /// <summary>跳转后约 1 秒内，OneNote 一旦抢到前台，就把 OneFinder 拉回前台并聚焦结果列表</summary>
        private async Task KeepFocusAfterNavigateAsync()
        {
            for (int i = 0; i < 20; i++)
            {
                await Task.Delay(50).ConfigureAwait(false);
                if (IsDisposed || !IsHandleCreated) return;
                if (!IsOneNoteWindow(GetForegroundWindow())) continue;

                BeginInvoke(() =>
                {
                    ForceActivate();
                    _resultList.Focus();
                });
            }
        }

        /// <summary>搜索条件（关键词 + 范围），用于判断边输入边搜索时条件是否变化</summary>
        private string CurrentSearchKey() =>
            $"{_searchBox.Text.Trim()}\u0001{_currentNotebookOnly.Checked}";

        private void FocusSearchBox(bool selectAll)
        {
            _searchBox.Focus();
            if (selectAll)
            {
                _searchBox.SelectAll();
            }
            else
            {
                _searchBox.SelectionStart = _searchBox.TextLength;
                _searchBox.SelectionLength = 0;
            }
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Escape)
            {
                HandleEscape();
                return true;
            }
            if (keyData == (Keys.Control | Keys.F))
            {
                FocusSearchBox(selectAll: true);
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        /// <summary>
        /// Esc：搜索中 → 取消搜索；搜索框有内容 → 清空；否则关闭窗口
        /// </summary>
        private void HandleEscape()
        {
            if (_activeSearch != null)
            {
                _typeTimer.Stop();
                _cts?.Cancel();
                return;
            }

            if (_searchBox.TextLength > 0)
            {
                _searchBox.Clear();
                _typeTimer.Stop();
                FocusSearchBox(selectAll: false);
                StartSearch(); // 空关键词：显示最近修改的页面
                return;
            }

            Close();
        }

        private void SaveWindowSettings()
        {
            var bounds = WindowState == FormWindowState.Normal ? Bounds : RestoreBounds;
            WindowSettingsStore.Save(new WindowSettings(
                bounds.Width, bounds.Height, TopMost, bounds.X, bounds.Y,
                _currentNotebookOnly.Checked));
        }

        /// <summary>
        /// 启动时：OneNote 未运行则以正常方式启动它并等待就绪，再加载列表和预热缓存。
        /// 不让 COM 在后台拉起无界面的 OneNote（那会导致用户之后无法正常打开 OneNote）。
        /// </summary>
        private async void StartWhenOneNoteReady()
        {
            if (!OneNoteLauncher.IsRunning())
            {
                SetStatus(Loc.Get("StatusStartingOneNote"));
                _progress.Visible = true;

                bool ready;
                try
                {
                    ready = await OneNoteLauncher.StartAndWaitAsync(_shutdownCts.Token);
                }
                catch (OperationCanceledException)
                {
                    return; // 窗口已关闭
                }

                _progress.Visible = false;
                if (!ready)
                {
                    SetStatus(Loc.Get("ErrorOneNoteStartFailed"));
                    return;
                }

                // 等待期间 OneFinder 可能被 OneNote 盖住，拉回前台
                ForceActivate();
            }

            // 等待期间用户可能已经输入了关键词：有关键词就搜索，否则显示最近修改的页面
            _typeTimer.Stop();
            StartSearch();
            StartCacheWarmup();
        }

        /// <summary>
        /// 后台把所有页面文本读进缓存，让之后的搜索（包括第一次）不必逐页读取。
        /// 分段执行（每段约 100ms），搜索和跳转可以插在段与段之间。
        /// </summary>
        private void StartCacheWarmup()
        {
            if (Interlocked.Exchange(ref _warmupStarted, 1) == 1) return;
            var token = CancellationTokenSource.CreateLinkedTokenSource(
                _shutdownCts.Token, _warmupCts.Token).Token;

            Task.Run(async () =>
            {
                try
                {
                    await Task.Delay(1500, token); // 先让"最近修改"列表加载
                    var pages = await _scheduler.Run(svc => svc.GetAllPages());
                    OneNoteService.Log($"[Warmup] start, {pages.Count} pages");

                    int next = 0;
                    while (next < pages.Count)
                    {
                        token.ThrowIfCancellationRequested();
                        int start = next;
                        next = await _scheduler.Run(svc =>
                            svc.WarmCache(pages, start, 100, _scheduler.PumpUrgent, token));
                        await Task.Delay(20, token);
                    }

                    await _scheduler.Run(svc => svc.PruneCache(pages));
                    await PageTextCache.Shared.SaveIfDirtyAsync();
                    OneNoteService.Log("[Warmup] done");
                }
                catch (Exception ex)
                {
                    OneNoteService.Log($"[Warmup] stopped: {ex.Message}");
                }
            });
        }

        private void SetStatus(string text)
        {
            if (_statusLabel.Text != text) _statusLabel.Text = text;
        }

        // 置顶按钮的两种字体只创建一次（原先每次切换都新建 Font 且不释放）
        private readonly Font _pinFontOn = new("Segoe UI Emoji", 13f, FontStyle.Bold);
        private readonly Font _pinFontOff = new("Segoe UI Emoji", 12f, FontStyle.Regular);

        private void UpdatePinButtonState()
        {
            if (_pinButton == null) return;

            if (this.TopMost)
            {
                _pinButton.ForeColor = ModernColors.Primary;
                _pinButton.Font = _pinFontOn;
            }
            else
            {
                _pinButton.ForeColor = ModernColors.TextSecondary;
                _pinButton.Font = _pinFontOff;
            }
        }
    }

    /// <summary>
    /// 结果列表：全部自绘、整体双缓冲、按像素平滑滚动。
    /// 行内容仍由 DrawItem 事件绘制；数据由调用方保存，本控件只记录条数、选中项和滚动位置。
    /// </summary>
    public class SmoothListView : Control
    {
        private const float WheelNotchRows = 1.5f;   // 滚轮一格滚动的行数
        private const double AnimationMs = 150;       // 滚轮缓动时长

        private readonly VScrollBar _scrollBar;
        private readonly System.Windows.Forms.Timer _animTimer = new() { Interval = 15 };
        private readonly System.Diagnostics.Stopwatch _animClock = new();

        // 每行的顶部位置，末尾多一项为总高度
        private readonly List<int> _tops = new() { 0 };
        private int _itemCount;
        private int _selectedIndex = -1;
        private int _itemHeight = 88;
        private float _offset;        // 当前滚动位置（像素）
        private float _animFrom;
        private float _targetOffset;  // 动画目标位置

        public event DrawItemEventHandler? DrawItem;

        /// <summary>一组的第一行滚出上边缘、组内还有行可见时，在列表顶部画这一组的标题</summary>
        public event DrawItemEventHandler? DrawHeader;

        public SmoothListView()
        {
            SetStyle(ControlStyles.UserPaint
                | ControlStyles.AllPaintingInWmPaint
                | ControlStyles.OptimizedDoubleBuffer
                | ControlStyles.ResizeRedraw
                | ControlStyles.Selectable
                | ControlStyles.StandardClick
                | ControlStyles.StandardDoubleClick, true);
            TabStop = true;

            _scrollBar = new VScrollBar { Dock = DockStyle.Right, Visible = false, Minimum = 0, Cursor = Cursors.Default };
            _scrollBar.Scroll += (s, e) =>
            {
                // 拖动滚动条：立即跟随
                StopAnimation();
                SetOffset(e.NewValue);
            };
            Controls.Add(_scrollBar);

            _animTimer.Tick += AnimTimer_Tick;
        }

        public int ItemHeight
        {
            get => _itemHeight;
            set { _itemHeight = Math.Max(1, value); UpdateScrollBar(); Invalidate(); }
        }

        /// <summary>每行的高度；不设置时都是 ItemHeight</summary>
        public Func<int, int>? HeightOf { get; set; }

        /// <summary>一行所在组的首行和末行；不设置时每行自成一组</summary>
        public Func<int, (int First, int Last)>? GroupOf { get; set; }

        /// <summary>组标题（首行顶部的一段）的高度</summary>
        public int HeaderHeight { get; set; }

        /// <summary>
        /// 当前固定在列表顶部的组标题。下一组滚上来时，把它向上顶出去。
        /// </summary>
        private bool TryGetPinnedHeader(out int first, out Rectangle bounds)
        {
            first = -1;
            bounds = Rectangle.Empty;
            int offset = (int)Math.Round(_offset);
            if (_itemCount == 0 || GroupOf == null) return false;

            var group = GroupOf(Math.Clamp(RowAt(offset), 0, _itemCount - 1));
            if (group.First == group.Last || _tops[group.First] >= offset) return false;

            first = group.First;
            bounds = new Rectangle(0, Math.Min(0, _tops[group.Last + 1] - offset - HeaderHeight), ContentWidth, HeaderHeight);
            return true;
        }

        /// <summary>选中这一行时，上方要给固定的组标题留出的高度</summary>
        private int PinnedHeightAbove(int index) =>
            GroupOf != null && GroupOf(index).First != index ? HeaderHeight : 0;

        private void ExtendTops(int count)
        {
            for (int i = _tops.Count - 1; i < count; i++)
                _tops.Add(_tops[i] + Math.Max(1, HeightOf?.Invoke(i) ?? _itemHeight));
        }

        /// <summary>中间插入或删除了行：重新计算各行位置，滚动位置不变，并设置新的选中项</summary>
        public void Relayout(int count, int selectedIndex)
        {
            StopAnimation();
            _tops.RemoveRange(1, _tops.Count - 1);
            ExtendTops(count);
            _itemCount = count;
            _selectedIndex = selectedIndex >= 0 && selectedIndex < count ? selectedIndex : -1;
            UpdateScrollBar();
            SetOffset(_offset);
            Invalidate();
        }

        /// <summary>尽量让 first..last 都可见；放不下时保证 first 可见</summary>
        public void EnsureRangeVisible(int first, int last)
        {
            if (first < 0 || last >= _itemCount || last < first) return;
            float target = Math.Min(_tops[first] - PinnedHeightAbove(first), Math.Max(_offset, _tops[last + 1] - ClientSize.Height));
            if (target != _offset) ScrollToAnimated(target);
        }

        /// <summary>这一行的顶部在视野上方时，让它停在列表顶部（不缓动：中间的内容已经不同）</summary>
        public void BringTopIntoView(int index)
        {
            if (_tops[index] < _offset) SetOffset(_tops[index]);
        }

        /// <summary>包含内容位置 y 的行</summary>
        private int RowAt(int y)
        {
            int i = _tops.BinarySearch(y);
            return i >= 0 ? i : ~i - 1;
        }

        /// <summary>条数。追加结果时直接设为新的条数，滚动位置和选中项保持不变。</summary>
        public int ItemCount
        {
            get => _itemCount;
            set
            {
                value = Math.Max(0, value);
                if (value == _itemCount) return;
                if (value < _itemCount) _tops.RemoveRange(value + 1, _tops.Count - value - 1);
                ExtendTops(value);
                _itemCount = value;
                if (_selectedIndex >= value) _selectedIndex = -1;
                UpdateScrollBar();
                _targetOffset = Clamp(_targetOffset);
                SetOffset(_offset);
                Invalidate();
            }
        }

        public int SelectedIndex
        {
            get => _selectedIndex;
            set
            {
                if (value < -1 || value >= _itemCount) value = -1;
                if (value == _selectedIndex) return;
                InvalidateRow(_selectedIndex);
                _selectedIndex = value;
                InvalidateRow(_selectedIndex);
                EnsureVisible(_selectedIndex);
            }
        }

        /// <summary>清空列表并回到顶部</summary>
        public void Reset()
        {
            StopAnimation();
            _tops.RemoveRange(1, _tops.Count - 1);
            _itemCount = 0;
            _selectedIndex = -1;
            _offset = _targetOffset = 0;
            UpdateScrollBar();
            Invalidate();
        }

        public Rectangle GetItemRectangle(int index) =>
            new(0, _tops[index] - (int)Math.Round(_offset), ContentWidth, _tops[index + 1] - _tops[index]);

        public int IndexFromPoint(Point p)
        {
            if (p.X >= ContentWidth) return -1;
            if (TryGetPinnedHeader(out int first, out var header) && header.Contains(p)) return first;
            int index = RowAt(p.Y + (int)Math.Round(_offset));
            return index >= 0 && index < _itemCount ? index : -1;
        }

        private int ContentWidth => ClientSize.Width - (_scrollBar.Visible ? _scrollBar.Width : 0);
        private float MaxOffset => Math.Max(0, (float)_tops[^1] - ClientSize.Height);
        private float Clamp(float offset) => Math.Clamp(offset, 0, MaxOffset);

        private void InvalidateRow(int index)
        {
            if (index >= 0 && index < _itemCount) Invalidate(GetItemRectangle(index));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            var g = e.Graphics;
            using (var bg = new SolidBrush(BackColor))
                g.FillRectangle(bg, ClientRectangle);

            if (_itemCount == 0 || DrawItem == null) return;

            int first = Math.Max(0, RowAt((int)Math.Round(_offset)));

            for (int i = first; i < _itemCount; i++)
            {
                var bounds = GetItemRectangle(i);
                if (bounds.Top >= ClientSize.Height) break;
                if (!bounds.IntersectsWith(e.ClipRectangle)) continue;

                var state = i == _selectedIndex
                    ? DrawItemState.Selected | (Focused ? DrawItemState.Focus : DrawItemState.None)
                    : DrawItemState.None;
                DrawItem(this, new DrawItemEventArgs(g, Font, bounds, i, state));
            }

            if (TryGetPinnedHeader(out int head, out var header) && header.IntersectsWith(e.ClipRectangle))
                DrawHeader?.Invoke(this, new DrawItemEventArgs(g, Font, header, head, DrawItemState.None));
        }

        // ---- 滚动 ----

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            if (e is HandledMouseEventArgs h) h.Handled = true;
            if (MaxOffset <= 0) return;

            float pixels = -e.Delta / 120f * _itemHeight * WheelNotchRows;

            if (e.Delta % 120 != 0)
            {
                // 触控板等高精度输入：按实际位移立即跟随
                StopAnimation();
                _targetOffset = Clamp(_offset + pixels);
                SetOffset(_targetOffset);
            }
            else
            {
                // 鼠标滚轮：在当前目标上累加，缓动到位
                ScrollToAnimated(_targetOffset + pixels);
            }

            base.OnMouseWheel(e);
        }

        private void ScrollToAnimated(float target)
        {
            _targetOffset = Clamp(target);
            _animFrom = _offset;
            _animClock.Restart();
            if (!_animTimer.Enabled) _animTimer.Start();
        }

        private void AnimTimer_Tick(object? sender, EventArgs e)
        {
            double t = Math.Min(1.0, _animClock.Elapsed.TotalMilliseconds / AnimationMs);
            double eased = 1 - Math.Pow(1 - t, 3); // ease-out cubic
            SetOffset((float)(_animFrom + (_targetOffset - _animFrom) * eased));
            if (t >= 1.0) StopAnimation();
        }

        private void StopAnimation()
        {
            _animTimer.Stop();
            _animClock.Reset();
            _targetOffset = Clamp(_offset);
        }

        private void SetOffset(float offset)
        {
            offset = Clamp(offset);
            bool moved = (int)Math.Round(offset) != (int)Math.Round(_offset);
            _offset = offset;
            if (!_animTimer.Enabled) _targetOffset = offset;

            if (_scrollBar.Visible)
            {
                int max = Math.Max(0, _scrollBar.Maximum - _scrollBar.LargeChange + 1);
                _scrollBar.Value = Math.Clamp((int)Math.Round(offset), 0, max);
            }

            if (moved) Invalidate();
        }

        private void UpdateScrollBar()
        {
            int total = _tops[^1];
            bool need = total > ClientSize.Height && ClientSize.Height > 0;

            if (need)
            {
                _scrollBar.Minimum = 0;
                _scrollBar.Maximum = total - 1;
                _scrollBar.LargeChange = Math.Max(1, ClientSize.Height);
                _scrollBar.SmallChange = Math.Max(1, _itemHeight / 2);
            }

            if (_scrollBar.Visible != need)
            {
                _scrollBar.Visible = need;
                Invalidate();
            }
        }

        private void EnsureVisible(int index)
        {
            if (index < 0) return;
            float top = _tops[index] - PinnedHeightAbove(index);
            float bottom = _tops[index + 1];
            float view = _animTimer.Enabled ? _targetOffset : _offset;

            if (top < view)
                ScrollToAnimated(top);
            else if (bottom > view + ClientSize.Height)
                ScrollToAnimated(bottom - ClientSize.Height);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            UpdateScrollBar();
            _targetOffset = Clamp(_targetOffset);
            SetOffset(_offset);
        }

        // ---- 鼠标与键盘 ----

        protected override void OnMouseDown(MouseEventArgs e)
        {
            Focus();
            int index = IndexFromPoint(e.Location);
            if (index >= 0) SelectedIndex = index;
            base.OnMouseDown(e);
        }

        protected override bool IsInputKey(Keys keyData)
        {
            switch (keyData & Keys.KeyCode)
            {
                case Keys.Up: case Keys.Down: case Keys.PageUp: case Keys.PageDown:
                case Keys.Home: case Keys.End: case Keys.Left: case Keys.Right:
                    return true;
            }
            return base.IsInputKey(keyData);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            // 先触发 KeyDown 事件，让外部看到移动前的选中项；外部已处理则不再移动
            base.OnKeyDown(e);
            if (e.Handled) return;

            if (_itemCount > 0)
            {
                int current = _selectedIndex;
                int top = _tops[Math.Max(0, current)];
                int page = ClientSize.Height - HeaderHeight;
                int next = e.KeyCode switch
                {
                    Keys.Up => current <= 0 ? 0 : current - 1,
                    Keys.Down => current < 0 ? 0 : Math.Min(_itemCount - 1, current + 1),
                    Keys.PageUp => Math.Min(Math.Max(0, current - 1), Math.Max(0, RowAt(top - page))),
                    Keys.PageDown => Math.Min(_itemCount - 1, Math.Max(current + 1, RowAt(top + page))),
                    Keys.Home => 0,
                    Keys.End => _itemCount - 1,
                    _ => current,
                };
                if (next != current)
                {
                    SelectedIndex = next;
                    e.Handled = true;
                }
            }
        }

        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); InvalidateRow(_selectedIndex); }
        protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); InvalidateRow(_selectedIndex); }

        protected override void Dispose(bool disposing)
        {
            if (disposing) _animTimer.Dispose();
            base.Dispose(disposing);
        }
    }

    // Custom Controls

    public class ModernCard : Panel
    {
        public ModernCard()
        {
            BackColor = Color.White;
            Padding = new Padding(16);
            DoubleBuffered = true;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);

            using (var shadowBrush = new SolidBrush(Color.FromArgb(12, 0, 0, 0)))
            {
                e.Graphics.FillRectangle(shadowBrush,
                    new Rectangle(2, 2, Width, Height));
            }

            using (var cardBrush = new SolidBrush(BackColor))
            {
                e.Graphics.FillRectangle(cardBrush,
                    new Rectangle(0, 0, Width - 2, Height - 2));
            }

            using (var borderPen = new Pen(Color.FromArgb(224, 224, 224), 1))
            {
                e.Graphics.DrawRectangle(borderPen,
                    new Rectangle(0, 0, Width - 3, Height - 3));
            }
        }
    }

    public class ModernTextBox : TextBox
    {
        public ModernTextBox()
        {
            BorderStyle = BorderStyle.None;
            Padding = new Padding(12, 0, 12, 0);
            Font = new Font(Loc.GetFontPrimary(), 11f);
        }
    }

    /// <summary>
    /// 搜索框容器
    /// </summary>
    public class SearchBoxContainer : Panel
    {
        private bool _isFocused = false;
        private TextBox? _searchBox;

        public SearchBoxContainer()
        {
            BackColor = Color.White;
            Padding = new Padding(12, 1, 1, 1);
            DoubleBuffered = true;
        }

        protected override void OnLayout(LayoutEventArgs levent)
        {
            base.OnLayout(levent);
            if (_searchBox != null)
            {
                int topOffset = (this.Height - _searchBox.Height) / 2;
                _searchBox.Top = topOffset;
            }
        }

        public void SetSearchBox(TextBox searchBox)
        {
            _searchBox = searchBox;
            _searchBox.Dock = DockStyle.None;
            _searchBox.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _searchBox.Left = this.Padding.Left;
            _searchBox.Width = this.Width - 110 - 1 - this.Padding.Left - this.Padding.Right;
            int topOffset = (this.Height - _searchBox.Height) / 2;
            _searchBox.Top = topOffset;

            this.Resize += (s, e) =>
            {
                _searchBox.Width = this.Width - 110 - 1 - this.Padding.Left - this.Padding.Right;
                _searchBox.Top = (this.Height - _searchBox.Height) / 2;
            };
        }

        public void SetFocused(bool focused)
        {
            _isFocused = focused;
            Invalidate();
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;

            var borderColor = _isFocused
                ? MainForm.ModernColors.Primary
                : MainForm.ModernColors.Divider;
            var borderWidth = _isFocused ? 2 : 1;

            using (var borderPen = new Pen(borderColor, borderWidth))
            {
                var rect = new Rectangle(
                    borderWidth / 2,
                    borderWidth / 2,
                    Width - borderWidth,
                    Height - borderWidth);

                int radius = 6;
                using (var path = GetRoundedRectPath(rect, radius))
                {
                    e.Graphics.DrawPath(borderPen, path);
                }
            }
        }

        private System.Drawing.Drawing2D.GraphicsPath GetRoundedRectPath(Rectangle rect, int radius)
        {
            var path = new System.Drawing.Drawing2D.GraphicsPath();
            int diameter = radius * 2;

            path.AddArc(rect.X, rect.Y, diameter, diameter, 180, 90);
            path.AddArc(rect.Right - diameter, rect.Y, diameter, diameter, 270, 90);
            path.AddArc(rect.Right - diameter, rect.Bottom - diameter, diameter, diameter, 0, 90);
            path.AddArc(rect.X, rect.Bottom - diameter, diameter, diameter, 90, 90);
            path.CloseFigure();

            return path;
        }
    }

    public class ModernButton : Button
    {
        private Color _hoverBackColor;
        private bool _isHovering = false;

        public int CornerRadius { get; set; }
        public bool RoundLeftCorners { get; set; } = true;
        public bool RoundRightCorners { get; set; } = true;

        public ModernButton()
        {
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            Cursor = Cursors.Hand;
            Font = new Font(Loc.GetFontPrimary(), 10f, FontStyle.Bold);
        }

        protected override void OnBackColorChanged(EventArgs e)
        {
            base.OnBackColorChanged(e);

            int r = Math.Min(255, (int)(BackColor.R * 1.15));
            int g = Math.Min(255, (int)(BackColor.G * 1.15));
            int b = Math.Min(255, (int)(BackColor.B * 1.15));
            _hoverBackColor = Color.FromArgb(BackColor.A, r, g, b);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;

            Color currentDrawColor = _isHovering ? _hoverBackColor : BackColor;

            using (var bgBrush = new SolidBrush(currentDrawColor))
            {
                var rect = new Rectangle(0, 0, Width, Height);
                if (CornerRadius > 0 && (RoundLeftCorners || RoundRightCorners))
                {
                    using var path = GetButtonPath(rect, CornerRadius, RoundLeftCorners, RoundRightCorners);
                    e.Graphics.FillPath(bgBrush, path);
                }
                else
                {
                    e.Graphics.FillRectangle(bgBrush, rect);
                }
            }

            var textSize = e.Graphics.MeasureString(Text, Font);
            var textX = (Width - textSize.Width) / 2;
            var textY = (Height - textSize.Height) / 2;

            using (var textBrush = new SolidBrush(ForeColor))
            {
                e.Graphics.DrawString(Text, Font, textBrush, new PointF(textX, textY));
            }
        }

        private GraphicsPath GetButtonPath(Rectangle rect, int radius, bool roundLeftCorners, bool roundRightCorners)
        {
            var path = new GraphicsPath();
            if (radius <= 0 || (!roundLeftCorners && !roundRightCorners))
            {
                path.AddRectangle(rect);
                return path;
            }

            int diameter = radius * 2;
            int leftInset = roundLeftCorners ? radius : 0;
            int rightInset = roundRightCorners ? radius : 0;

            path.StartFigure();
            path.AddLine(rect.Left + leftInset, rect.Top, rect.Right - rightInset, rect.Top);

            if (roundRightCorners)
                path.AddArc(rect.Right - diameter, rect.Top, diameter, diameter, 270, 90);

            path.AddLine(rect.Right, rect.Top + rightInset, rect.Right, rect.Bottom - rightInset);

            if (roundRightCorners)
                path.AddArc(rect.Right - diameter, rect.Bottom - diameter, diameter, diameter, 0, 90);

            path.AddLine(rect.Right - rightInset, rect.Bottom, rect.Left + leftInset, rect.Bottom);

            if (roundLeftCorners)
                path.AddArc(rect.Left, rect.Bottom - diameter, diameter, diameter, 90, 90);

            path.AddLine(rect.Left, rect.Bottom - leftInset, rect.Left, rect.Top + leftInset);

            if (roundLeftCorners)
                path.AddArc(rect.Left, rect.Top, diameter, diameter, 180, 90);

            path.CloseFigure();
            return path;
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            base.OnMouseEnter(e);
            _isHovering = true;
            Invalidate();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _isHovering = false;
            Invalidate();
        }
    }

    /// <summary>
    /// 窗口设置：尺寸、位置、置顶、"仅当前笔记本"
    /// </summary>
    internal sealed record WindowSettings(int Width, int Height, bool TopMost,
        int? X, int? Y, bool CurrentNotebookOnly);

    /// <summary>
    /// 窗口设置持久化 — 保存/恢复到 %LocalAppData%\OneFinder\window.json
    /// </summary>
    internal static class WindowSettingsStore
    {
        private static string FilePath =>
            Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OneFinder", "window.json");

        public static WindowSettings? Load()
        {
            try
            {
                if (File.Exists(FilePath))
                {
                    using var doc = JsonDocument.Parse(File.ReadAllText(FilePath));
                    var root = doc.RootElement;
                    return new WindowSettings(
                        root.GetProperty("Width").GetInt32(),
                        root.GetProperty("Height").GetInt32(),
                        root.TryGetProperty("TopMost", out var tm) && tm.GetBoolean(),
                        root.TryGetProperty("X", out var xe) && xe.ValueKind == JsonValueKind.Number ? xe.GetInt32() : null,
                        root.TryGetProperty("Y", out var ye) && ye.ValueKind == JsonValueKind.Number ? ye.GetInt32() : null,
                        root.TryGetProperty("CurrentNotebookOnly", out var cn) && cn.GetBoolean());
                }
            }
            catch { }
            return null;
        }

        public static void Save(WindowSettings settings)
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
                File.WriteAllText(FilePath, JsonSerializer.Serialize(settings));
            }
            catch { }
        }
    }
}
