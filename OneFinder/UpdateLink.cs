using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace OneFinder
{
    /// <summary>
    /// 有新版本时，状态栏右侧显示带下划线的“功能更新”，点击打开 GitHub 的最新版本；开始搜索后当天不再显示。
    /// 启动时只看上次记下的结果；联网要等缓存预热结束、用户也停下来，不占用启动和搜索的时间。
    /// </summary>
    public partial class MainForm
    {
        [StructLayout(LayoutKind.Sequential)]
        private struct LASTINPUTINFO { public uint cbSize, dwTime; }

        [DllImport("user32.dll")] private static extern bool GetLastInputInfo(ref LASTINPUTINFO info);

        private UpdateChecker? _updateChecker; // 窗口显示之后才创建（要读状态文件）
        private UpdateChecker Updates => _updateChecker ??= new UpdateChecker(Application.ProductVersion);
        private TimeSpan _updateIdleTime = TimeSpan.FromSeconds(10);
        private Action<string> _openUrl = url =>
            Process.Start(new ProcessStartInfo(url) { UseShellExecute = true })?.Dispose();

        private LinkLabel? _updateLink; // 需要显示时才创建
        private System.Windows.Forms.Timer? _updateTimer;
        private bool _checkingUpdate;

        /// <summary>缓存预热结束后调用。窗口可能连开几天，所以定时器一直运行，到时间才联网</summary>
        private void StartUpdateChecks()
        {
            if (_updateTimer != null || IsDisposed) return;
            _updateTimer = new System.Windows.Forms.Timer { Interval = 5000 };
            _updateTimer.Tick += UpdateTimer_Tick;
            _updateTimer.Start();
            FormClosed += (s, e) => _updateTimer.Dispose();
        }

        private async void UpdateTimer_Tick(object? sender, EventArgs e)
        {
            if (!_checkingUpdate && Updates.IsCheckDue && IsIdle())
            {
                _checkingUpdate = true;
                // 第一次联网要初始化代理等，放到后台线程
                var updates = Updates;
                await Task.Run(() => updates.CheckAsync(_shutdownCts.Token));
                _checkingUpdate = false;
                if (IsDisposed) return;
            }
            RefreshUpdateLink(); // 过了零点也会重新显示
        }

        /// <summary>没有在搜索或加载，也有一会儿没碰键盘鼠标</summary>
        private bool IsIdle()
        {
            if (_activeSearch != null || _typeTimer.Enabled || _progress.Visible) return false;

            var info = new LASTINPUTINFO { cbSize = (uint)Marshal.SizeOf<LASTINPUTINFO>() };
            return GetLastInputInfo(ref info)
                && unchecked((uint)System.Environment.TickCount - info.dwTime) >= _updateIdleTime.TotalMilliseconds;
        }

        private void HideUpdateLinkToday()
        {
            Updates.HideToday();
            RefreshUpdateLink();
        }

        private void RefreshUpdateLink()
        {
            bool show = Updates.ShouldShow;
            if (_updateLink == null)
            {
                if (!show) return;
                _updateLink = CreateUpdateLink();
            }
            _updateLink.Visible = show;
        }

        private LinkLabel CreateUpdateLink()
        {
            var link = new LinkLabel
            {
                Dock = DockStyle.Right,
                AutoSize = true,
                Text = Loc.Get("UpdateLink"),
                TextAlign = ContentAlignment.MiddleRight,
                Font = _statusLabel.Font,
                UseCompatibleTextRendering = true, // 与状态文字一致
                LinkBehavior = LinkBehavior.AlwaysUnderline,
                LinkColor = ModernColors.Primary,
                ActiveLinkColor = ModernColors.PrimaryDark,
            };
            link.LinkClicked += (s, e) =>
            {
                try { _openUrl(UpdateChecker.DownloadPage); }
                catch (Exception ex)
                {
                    OneNoteService.Log($"[Update] open page failed: {ex.Message}");
                    SetStatus(Loc.Fmt("UpdateOpenFailed", UpdateChecker.DownloadPage));
                }
            };
            _statusLabel.Parent!.Controls.Add(link); // 加在最后：先停靠到最右边，状态文字让出位置
            return link;
        }
    }
}
