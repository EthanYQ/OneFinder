using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Management;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Win32;

namespace OneFinder.SetupHelper
{
    /// <summary>
    /// 让用户开着 OneNote 也能安装、升级、卸载：
    ///   prepare —— 安装前：关闭 OneFinder，看 OneNote 里的加载项是什么状态，决定装好后做什么；
    ///   finish  —— 装好（或取消、出错）后：按 prepare 的决定处理；
    ///   remove  —— 卸载前：关闭 OneFinder，让 OneNote 断开加载项，按钮随之消失。
    ///
    /// 加载项进程（dllhost.exe）在 OneNote 的一次运行期间不能换：换过以后，按钮即使显示出来，点了也没有反应，
    /// 重新连接也没有用（2026-12-25 实测）。所以升级时不动加载项进程：旧的加载项启动的就是新装好的 OneFinder，
    /// 新的加载项在下次打开 OneNote 时生效。只有进程已经不在了，才需要重启 OneNote。
    ///
    /// 加载项的 DLL 一直被这个进程占用，要先改名让开：只要有文件被占用，Windows Installer 就会在“正在验证安装”
    /// 扫描全系统的文件占用，卡住两分钟左右（ETH-93）。DLL 被占用时可以改名，不能删除。
    ///
    /// 参数：动作、程序名（不带 .exe）、加载项的 AppID（不带花括号）、加载项的 ProgID。
    /// 失败时不影响安装，经过记在 %TEMP%\{程序名}.Setup.log。
    /// </summary>
    internal static class Program
    {
        private const int CloseTimeoutMs = 3000;
        private const int HostExitTimeoutMs = 8000;
        private const int OneNoteTimeoutMs = 20000;
        private const int OneNoteExitTimeoutMs = 40000;

        /// <summary>装好后要对 OneNote 做的事</summary>
        private enum Next { Nothing, Connect, RestartOneNote }

        private static string _log = "";
        private static string _state = "";

        private static int Main(string[] args)
        {
            if (args.Length < 4 || !Guid.TryParse(args[2], out var appId)) return 2;
            string progId = args[3];
            string temp = Path.GetTempPath();
            _log = Path.Combine(temp, args[1] + ".Setup.log");
            _state = Path.Combine(temp, args[1] + ".Setup.state");
            // 从管理员终端安装时，本程序也有管理员权限，连不上普通权限的 OneNote（会一直等到超时）
            if (args.Length == 4 && DesktopUser.IsElevated() && OneNoteProcesses().Count > 0)
            {
                try { return DesktopUser.RunSelf(string.Join(" ", args) + " as-desktop-user", OneNoteExitTimeoutMs * 2); }
                catch (Exception ex) { Log($"DesktopUser: {ex.Message}"); }
            }

            switch (args[0])
            {
                case "prepare":
                    Log("---- prepare");
                    CloseProgram(args[1]);
                    DeleteOldAddinFiles(args[1]);
                    var next = Next.Nothing;
                    WithOneNote(addins => next = Inspect(addins, progId, appId));
                    if (AddinHosts(appId).Count > 0 && !MoveAddinFileAside(args[1]))
                    {
                        StopAddinHosts(appId, 0);
                        next = Next.RestartOneNote;
                    }
                    SaveNext(next);
                    return 0;

                case "finish":
                    next = TakeNext();
                    if (!IsRegistered(progId)) return 0; // 已卸载，或首次安装中途取消。不写日志：卸载后不留文件
                    Log($"---- finish: {next}");
                    RestoreAddinFile(args[1]);
                    if (next == Next.Connect) WithOneNote(addins => Connect(addins, progId));
                    if (next == Next.RestartOneNote) RestartOneNote();
                    return 0;

                case "remove":
                    Log("---- remove");
                    CloseProgram(args[1]);
                    next = Next.Nothing;
                    WithOneNote(addins => { if (Disconnect(addins, progId)) next = Next.RestartOneNote; });
                    StopAddinHosts(appId, HostExitTimeoutMs);
                    DeleteOldAddinFiles(args[1]);
                    SaveNext(next); // 卸载没有完成时用到
                    return 0;

                default:
                    return 2;
            }
        }

        private static void CloseProgram(string name)
        {
            foreach (var process in Process.GetProcessesByName(name)) Stop(process, closeWindowFirst: true);
        }

        private static void SaveNext(Next next)
        {
            Log($"after setup: {next}");
            try { File.WriteAllText(_state, next.ToString()); }
            catch (Exception ex) { Log($"SaveNext: {ex.Message}"); }
        }

        private static Next TakeNext()
        {
            try
            {
                if (!File.Exists(_state)) return Next.Nothing;
                Enum.TryParse(File.ReadAllText(_state), out Next next);
                File.Delete(_state);
                return next;
            }
            catch (Exception ex)
            {
                Log($"TakeNext: {ex.Message}");
                return Next.Nothing;
            }
        }

        // ---- OneNote ----

        /// <summary>
        /// 对正在运行的 OneNote 的加载项列表执行操作。OneNote 没有运行时什么也不做：
        /// 创建 COM 对象会拉起一个没有界面的 OneNote。OneNote 忙（如开着对话框）时重试，超时放弃。
        /// </summary>
        private static void WithOneNote(Action<IEnumerable> action)
        {
            if (!IsOneNoteRunning()) { Log("OneNote is not running"); return; }

            var worker = new Thread(() =>
            {
                var clock = Stopwatch.StartNew();
                while (true)
                {
                    object? app = null;
                    try
                    {
                        app = Activator.CreateInstance(Type.GetTypeFromProgID("OneNote.Application", throwOnError: true));
                        object addins = ((IOneNoteApplication)app).COMAddIns;
                        action((IEnumerable)addins);
                        return;
                    }
                    catch (Exception ex)
                    {
                        Log($"OneNote: {ex.GetType().Name} {ex.Message}");
                        if (clock.ElapsedMilliseconds > OneNoteTimeoutMs / 2 || !IsOneNoteRunning()) return;
                        Thread.Sleep(500);
                    }
                    finally
                    {
                        if (app != null) Marshal.ReleaseComObject(app);
                    }
                }
            }) { IsBackground = true };
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();
            if (!worker.Join(OneNoteTimeoutMs)) Log("OneNote: timed out");
        }

        /// <summary>
        /// OneNote 类型库中的 IApplication，只声明用到的 COMAddIns（虚表第 33 项）。
        /// 不能用 dynamic 调用 Application：OneNote 的类型库可能没有完整注册，会报 E_FAIL。
        /// </summary>
        [ComImport, Guid("452AC71A-B655-4967-A208-A4CC39DD7949"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
        private interface IOneNoteApplication
        {
            void _VtblGap1_26(); // 第 7～32 项
            object COMAddIns { [return: MarshalAs(UnmanagedType.IDispatch)] get; }
        }

        /// <summary>只看本会话中的 OneNote：连不到其他会话里的，反而会在本会话另起一个</summary>
        private static bool IsOneNoteRunning()
        {
            var processes = OneNoteProcesses();
            foreach (var process in processes) process.Dispose();
            return processes.Count > 0;
        }

        private static List<Process> OneNoteProcesses()
        {
            using var self = Process.GetCurrentProcess();
            var found = new List<Process>();
            foreach (var process in Process.GetProcessesByName("ONENOTE"))
                if (process.SessionId == self.SessionId) found.Add(process);
                else process.Dispose();
            return found;
        }

        private static Next Inspect(IEnumerable addins, string progId, Guid appId)
        {
            dynamic? addin = Find(addins, progId);
            if (addin is null) return Next.Connect; // 首次安装
            bool connected = (bool)addin!.Connect;
            bool hostAlive = AddinHosts(appId).Count > 0;
            Log($"add-in connected={connected}, host alive={hostAlive}");
            return connected && hostAlive ? Next.Nothing : Next.RestartOneNote;
        }

        private static void Connect(IEnumerable addins, string progId)
        {
            dynamic list = addins;
            list.Update(); // 让 OneNote 重新读取注册表里的加载项
            dynamic? addin = Find(addins, progId);
            if (addin is null) { Log("add-in not listed"); return; }
            // 刚注册的加载项，Connect 读出来已经是 true，其实还没有加载，所以总要设一次
            addin!.Connect = true;
            Log($"connected={(bool)addin.Connect}");
        }

        private static bool Disconnect(IEnumerable addins, string progId)
        {
            dynamic? addin = Find(addins, progId);
            if (addin is null || !(bool)addin!.Connect) { Log("add-in is not connected"); return false; }
            addin.Connect = false;
            // 断开时 OneNote 会把加载项记为“不自动加载”。马上改回来：卸载没有完成时，下次打开 OneNote 按钮仍在
            using (var key = OpenAddinKey(progId, writable: true)) key?.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
            Log("disconnected");
            return true;
        }

        /// <summary>
        /// 像用户点关闭按钮那样关闭 OneNote，等它自己退出后再打开。不强行结束：可能有还没保存的内容。
        /// 用 explorer.exe 打开，这样安装程序有管理员权限时，OneNote 仍以普通权限运行。
        /// </summary>
        private static void RestartOneNote()
        {
            var processes = OneNoteProcesses();
            if (processes.Count == 0) return;
            try
            {
                string exe = processes[0].MainModule.FileName;
                foreach (var process in processes) process.CloseMainWindow();
                var clock = Stopwatch.StartNew();
                bool exited = true;
                foreach (var process in processes)
                    exited &= process.WaitForExit(Math.Max(0, OneNoteExitTimeoutMs - (int)clock.ElapsedMilliseconds));
                Log($"OneNote exited={exited}, {clock.ElapsedMilliseconds} ms");
                // 旧进程还没退出时不能打开：新的 OneNote 会卡在“OneNote is having trouble starting”
                if (exited) using (Process.Start("explorer.exe", $"\"{exe}\"")) { }
            }
            catch (Exception ex)
            {
                Log($"RestartOneNote: {ex.Message}");
            }
        }

        private static object? Find(IEnumerable addins, string progId)
        {
            foreach (dynamic addin in addins)
                if (string.Equals((string)addin.ProgId, progId, StringComparison.OrdinalIgnoreCase)) return addin;
            return null;
        }

        private static RegistryKey? OpenAddinKey(string progId, bool writable) =>
            Registry.CurrentUser.OpenSubKey($@"SOFTWARE\Microsoft\Office\OneNote\AddIns\{progId}", writable);

        /// <summary>加载项已注册且应当自动加载。首次安装中途取消时没有注册，不必连接</summary>
        private static bool IsRegistered(string progId)
        {
            using var key = OpenAddinKey(progId, writable: false);
            return key?.GetValue("LoadBehavior") is 3;
        }

        // ---- 加载项的 DLL ----

        private const string AddinFile = "OneFinder.AddIn.dll";
        private const string OldAddinFiles = "OneFinder.AddIn.*.old";

        private static string? InstallDir(string program)
        {
            using var key = Registry.CurrentUser.OpenSubKey($@"Software\{program}");
            return key?.GetValue("InstallDir") is string dir && Directory.Exists(dir) ? dir : null;
        }

        private static bool MoveAddinFileAside(string program)
        {
            try
            {
                string? dir = InstallDir(program);
                if (dir == null) return false;
                string file = Path.Combine(dir, AddinFile);
                // 不存在：已经让开了
                if (File.Exists(file)) File.Move(file, Path.Combine(dir, $"OneFinder.AddIn.{DateTime.Now:yyyyMMddHHmmss}.old"));
                Log("add-in file moved aside");
                return true;
            }
            catch (Exception ex)
            {
                Log($"MoveAddinFileAside: {ex.Message}");
                return false;
            }
        }

        /// <summary>安装取消或失败时没有放好新的 DLL，把让开的改回来</summary>
        private static void RestoreAddinFile(string program)
        {
            try
            {
                string? dir = InstallDir(program);
                if (dir == null || File.Exists(Path.Combine(dir, AddinFile))) return;
                string[] old = Directory.GetFiles(dir, OldAddinFiles);
                if (old.Length == 0) return;
                Array.Sort(old, StringComparer.Ordinal);
                File.Move(old[old.Length - 1], Path.Combine(dir, AddinFile));
                Log("add-in file restored");
            }
            catch (Exception ex)
            {
                Log($"RestoreAddinFile: {ex.Message}");
            }
        }

        /// <summary>删除以前让开的 DLL；OneNote 还在用的删不掉，留到下次</summary>
        private static void DeleteOldAddinFiles(string program)
        {
            string? dir = InstallDir(program);
            if (dir == null || !File.Exists(Path.Combine(dir, AddinFile))) return;
            foreach (string file in Directory.GetFiles(dir, OldAddinFiles))
            {
                try { File.Delete(file); }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException) { }
            }
        }

        // ---- 进程 ----

        /// <summary>OneNote 断开后，加载项进程约 5 秒后自己退出；只有一直不退出时才结束它</summary>
        private static void StopAddinHosts(Guid appId, int waitMs)
        {
            foreach (var process in AddinHosts(appId))
            {
                try { process.WaitForExit(waitMs); }
                catch (Exception ex) { Log($"StopAddinHosts: {ex.Message}"); }
                Stop(process, closeWindowFirst: false);
            }
        }

        /// <summary>
        /// 加载项运行在 DllHost.exe /Processid:{AppID} 中。电脑上有很多 dllhost.exe，
        /// 只有命令行带本加载项 AppID 的才是 OneFinder 的。
        /// </summary>
        private static List<Process> AddinHosts(Guid appId)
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
                Log($"AddinHosts: {ex.Message}");
            }
            return hosts;
        }

        private static void Stop(Process process, bool closeWindowFirst)
        {
            using (process)
            {
                try
                {
                    if (process.HasExited) return;
                    if (closeWindowFirst && process.CloseMainWindow() && process.WaitForExit(CloseTimeoutMs)) return;
                    process.Kill();
                    process.WaitForExit(CloseTimeoutMs);
                    Log($"killed {process.Id}");
                }
                catch (Exception ex)
                {
                    // 已经退出，或属于其他用户
                    Log($"Stop: {ex.Message}");
                }
            }
        }

        private static void Log(string message)
        {
            try
            {
                File.AppendAllText(_log, $"[{DateTime.Now:MM-dd HH:mm:ss.fff}] {message}{Environment.NewLine}");
            }
            catch { /* 日志写不了不影响安装 */ }
        }
    }
}
