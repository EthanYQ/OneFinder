using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text;

namespace OneFinder.SetupHelper
{
    /// <summary>有管理员权限时，借用桌面（explorer.exe）的普通权限重新运行自己</summary>
    internal static class DesktopUser
    {
        internal static bool IsElevated()
        {
            using var identity = WindowsIdentity.GetCurrent();
            return new WindowsPrincipal(identity).IsInRole(WindowsBuiltInRole.Administrator);
        }

        internal static int RunSelf(string arguments, int timeoutMs)
        {
            IntPtr window = GetShellWindow();
            if (window == IntPtr.Zero) throw new InvalidOperationException("no desktop");
            GetWindowThreadProcessId(window, out int shellId);

            IntPtr shellToken = IntPtr.Zero, token = IntPtr.Zero;
            try
            {
                using (var shell = Process.GetProcessById(shellId))
                    Check(OpenProcessToken(shell.Handle, TokenDuplicate, out shellToken));
                Check(DuplicateTokenEx(shellToken, TokenForNewProcess, IntPtr.Zero, SecurityImpersonation, TokenPrimary, out token));

                string exe = Assembly.GetExecutingAssembly().Location;
                var startup = new StartupInfo { cb = Marshal.SizeOf(typeof(StartupInfo)) };
                Check(CreateProcessWithTokenW(token, 0, exe, new StringBuilder($"\"{exe}\" {arguments}"),
                    0, IntPtr.Zero, null, ref startup, out var info));
                try
                {
                    if (WaitForSingleObject(info.hProcess, timeoutMs) != 0) throw new TimeoutException();
                    Check(GetExitCodeProcess(info.hProcess, out int code));
                    return code;
                }
                finally
                {
                    CloseHandle(info.hThread);
                    CloseHandle(info.hProcess);
                }
            }
            finally
            {
                if (token != IntPtr.Zero) CloseHandle(token);
                if (shellToken != IntPtr.Zero) CloseHandle(shellToken);
            }
        }

        private static void Check(bool ok)
        {
            if (!ok) throw new Win32Exception();
        }

        private const int TokenDuplicate = 0x0002;
        private const int TokenForNewProcess = 0x018B; // ASSIGN_PRIMARY | DUPLICATE | QUERY | ADJUST_DEFAULT | ADJUST_SESSIONID
        private const int SecurityImpersonation = 2;
        private const int TokenPrimary = 1;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct StartupInfo
        {
            public int cb;
            public string? lpReserved, lpDesktop, lpTitle;
            public int dwX, dwY, dwXSize, dwYSize, dwXCountChars, dwYCountChars, dwFillAttribute, dwFlags;
            public short wShowWindow, cbReserved2;
            public IntPtr lpReserved2, hStdInput, hStdOutput, hStdError;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct ProcessInformation
        {
            public IntPtr hProcess, hThread;
            public int dwProcessId, dwThreadId;
        }

        [DllImport("user32.dll")] private static extern IntPtr GetShellWindow();
        [DllImport("user32.dll")] private static extern int GetWindowThreadProcessId(IntPtr window, out int processId);
        [DllImport("advapi32.dll", SetLastError = true)] private static extern bool OpenProcessToken(IntPtr process, int access, out IntPtr token);
        [DllImport("advapi32.dll", SetLastError = true)] private static extern bool DuplicateTokenEx(IntPtr token, int access, IntPtr attributes, int level, int type, out IntPtr newToken);
        [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        private static extern bool CreateProcessWithTokenW(IntPtr token, int logonFlags, string application, StringBuilder commandLine,
            int creationFlags, IntPtr environment, string? directory, ref StartupInfo startup, out ProcessInformation info);
        [DllImport("kernel32.dll", SetLastError = true)] private static extern int WaitForSingleObject(IntPtr handle, int timeoutMs);
        [DllImport("kernel32.dll", SetLastError = true)] private static extern bool GetExitCodeProcess(IntPtr process, out int code);
        [DllImport("kernel32.dll")] private static extern bool CloseHandle(IntPtr handle);
    }
}
