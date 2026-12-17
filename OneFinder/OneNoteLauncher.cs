using System;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;

namespace OneFinder
{
    /// <summary>
    /// OneNote 未运行时抛出：不通过 COM 拉起 OneNote。
    /// COM 拉起的 OneNote 是无界面的自动化进程，之后用户再打开 OneNote 会被交给这个进程而无法正常显示。
    /// </summary>
    public sealed class OneNoteNotRunningException : InvalidOperationException
    {
        public OneNoteNotRunningException() : base("OneNote is not running") { }
    }

    /// <summary>
    /// 检测并以正常方式（带界面，等同于用户双击图标）启动 OneNote
    /// </summary>
    internal static class OneNoteLauncher
    {
        private static void Log(string msg) => OneNoteService.Log($"[Launcher] {msg}");

        public static bool IsRunning()
        {
            var processes = Process.GetProcessesByName("ONENOTE");
            try { return processes.Length > 0; }
            finally { foreach (var p in processes) p.Dispose(); }
        }

        private static bool HasMainWindow()
        {
            var processes = Process.GetProcessesByName("ONENOTE");
            try
            {
                foreach (var p in processes)
                {
                    p.Refresh();
                    if (p.MainWindowHandle != IntPtr.Zero) return true;
                }
                return false;
            }
            finally { foreach (var p in processes) p.Dispose(); }
        }

        /// <summary>
        /// 启动 OneNote 并等待主窗口出现。返回 false 表示启动失败或超时。
        /// </summary>
        public static async Task<bool> StartAndWaitAsync(CancellationToken cancellationToken, int timeoutSeconds = 60)
        {
            try
            {
                // 通过 Shell 启动：按 App Paths 找到 ONENOTE.EXE，和用户双击图标一样带界面启动
                Process.Start(new ProcessStartInfo("onenote.exe") { UseShellExecute = true })?.Dispose();
                Log("started onenote.exe");
            }
            catch (Exception ex)
            {
                Log($"start onenote.exe failed: {ex.Message}, trying onenote: protocol");
                try
                {
                    Process.Start(new ProcessStartInfo("onenote:") { UseShellExecute = true })?.Dispose();
                }
                catch (Exception ex2)
                {
                    Log($"start onenote: failed: {ex2.Message}");
                    return false;
                }
            }

            var clock = Stopwatch.StartNew();
            while (clock.Elapsed.TotalSeconds < timeoutSeconds)
            {
                await Task.Delay(500, cancellationToken);
                if (HasMainWindow())
                {
                    // 主窗口出现后再稍等，让 OneNote 完成笔记本加载
                    await Task.Delay(1500, cancellationToken);
                    Log($"main window ready after {clock.ElapsedMilliseconds} ms");
                    return true;
                }
            }

            Log("timed out waiting for OneNote main window");
            return false;
        }
    }
}
