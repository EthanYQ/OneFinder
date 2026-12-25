using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Management;

namespace OneFinder.SetupHelper
{
    /// <summary>
    /// 安装、升级、卸载前关闭 OneFinder 和它的 OneNote 加载项进程，让程序文件可以直接替换。
    /// 不关闭的话，Windows Installer 会弹出“使用中的文件”，而且它关不掉加载项所在的 dllhost.exe，
    /// 最后还会要求重启电脑。
    ///
    /// 参数：程序名（不带 .exe）、加载项的 AppID（不带花括号）。
    /// 失败时不影响安装：安装程序会照常处理被占用的文件。
    /// </summary>
    internal static class Program
    {
        private const int CloseTimeoutMs = 3000;

        private static int Main(string[] args)
        {
            if (args.Length != 2 || !Guid.TryParse(args[1], out var appId)) return 2;

            foreach (var process in Process.GetProcessesByName(args[0]))
                Stop(process, closeWindowFirst: true);

            foreach (var process in FindAddinHosts(appId))
                Stop(process, closeWindowFirst: false);

            return 0;
        }

        /// <summary>
        /// 加载项运行在 DllHost.exe /Processid:{AppID} 中。电脑上有很多 dllhost.exe，
        /// 只有命令行带本加载项 AppID 的才是 OneFinder 的。
        /// </summary>
        private static List<Process> FindAddinHosts(Guid appId)
        {
            var hosts = new List<Process>();
            try
            {
                using var searcher = new ManagementObjectSearcher(
                    "SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name = 'dllhost.exe'");
                using var results = searcher.Get();
                foreach (ManagementBaseObject item in results)
                {
                    using (item)
                    {
                        var commandLine = item["CommandLine"] as string;
                        if (commandLine == null ||
                            commandLine.IndexOf(appId.ToString("B"), StringComparison.OrdinalIgnoreCase) < 0) continue;
                        try { hosts.Add(Process.GetProcessById(Convert.ToInt32(item["ProcessId"]))); }
                        catch (ArgumentException) { /* 刚刚自己退出了 */ }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine($"FindAddinHosts: {ex.Message}");
            }
            return hosts;
        }

        private static void Stop(Process process, bool closeWindowFirst)
        {
            using (process)
            {
                try
                {
                    if (closeWindowFirst && process.CloseMainWindow() && process.WaitForExit(CloseTimeoutMs)) return;
                    process.Kill();
                    process.WaitForExit(CloseTimeoutMs);
                }
                catch (Exception ex)
                {
                    // 已经退出，或属于其他用户
                    Debug.WriteLine($"Stop: {ex.Message}");
                }
            }
        }
    }
}
