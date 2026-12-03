using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace ExcelCrosshair
{
    // Exercise process creation from the ordinary desktop token, rather than
    // from the elevated development terminal. Only temporary fixtures are relabeled.
    internal static class StartupTests
    {
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct StartupInfo
        {
            public int Size;
            public string Reserved, Desktop, Title;
            public int X, Y, Width, Height, XCount, YCount, Fill, Flags;
            public short Show, ReservedLength;
            public IntPtr ReservedData, Input, Output, Error;
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct ProcessInfo { public IntPtr Process, Thread; public int Id, ThreadId; }
        [DllImport("user32.dll")]
        private static extern IntPtr GetShellWindow();
        [DllImport("advapi32.dll", SetLastError = true)]
        private static extern bool OpenProcessToken(IntPtr process, uint access, out IntPtr token);
        [DllImport("advapi32.dll", SetLastError = true)]
        private static extern bool DuplicateTokenEx(IntPtr token, uint access, IntPtr attributes, int impersonation, int type, out IntPtr copy);
        [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool CreateProcessWithTokenW(IntPtr token, uint logonFlags, string application, StringBuilder command,
            uint flags, IntPtr environment, string directory, ref StartupInfo startup, out ProcessInfo process);
        [DllImport("kernel32.dll")]
        private static extern uint WaitForSingleObject(IntPtr handle, uint milliseconds);
        [DllImport("kernel32.dll")]
        private static extern bool GetExitCodeProcess(IntPtr process, out uint code);
        [DllImport("kernel32.dll")]
        private static extern bool TerminateProcess(IntPtr process, uint code);

        private static string Quote(string value) { return "\"" + value.Replace("\"", "\\\"") + "\""; }
        private static void Check(bool condition, string description)
        {
            if (!condition) throw new Exception("FAIL: " + description);
            Console.WriteLine("PASS: " + description);
        }
        private static void SetIntegrity(string path, string level)
        {
            ProcessStartInfo info = new ProcessStartInfo("icacls.exe", Quote(path) + " /setintegritylevel " + Quote(level));
            info.UseShellExecute = false; info.CreateNoWindow = true;
            info.RedirectStandardOutput = true; info.RedirectStandardError = true;
            using (Process process = Process.Start(info))
            {
                string output = process.StandardOutput.ReadToEnd() + process.StandardError.ReadToEnd();
                process.WaitForExit();
                if (process.ExitCode != 0) throw new Exception("Fixture integrity failed: " + output);
            }
        }

        private static void RunDesktopLauncher(string target, string report, bool gui, bool scroll = false, bool minimize = false, bool large = false, bool workbook = false, bool load = false)
        {
            uint pid; Native.GetWindowThreadProcessId(GetShellWindow(), out pid);
            IntPtr shell = Native.OpenProcess(0x1000, false, pid), token = IntPtr.Zero, copy = IntPtr.Zero;
            ProcessInfo child = new ProcessInfo();
            try
            {
                if (shell == IntPtr.Zero || ProcessIntegrity.Read(shell) != 0x2000)
                    throw new Exception("Acceptance needs an ordinary medium-integrity desktop shell.");
                if (!OpenProcessToken(shell, 0xA, out token)
                    || !DuplicateTokenEx(token, 0x02000000, IntPtr.Zero, 2, 1, out copy))
                    throw new Win32Exception(Marshal.GetLastWin32Error());
                string helper = Assembly.GetExecutingAssembly().Location;
                StringBuilder command = new StringBuilder(Quote(helper) + " --startup-shell " + Quote(target) + " " + Quote(report)
                    + (gui ? " gui" : load ? " load" : workbook ? " workbook" : large ? " large" : minimize ? " minimize" : scroll ? " scroll" : " probe"));
                StartupInfo startup = new StartupInfo { Size = Marshal.SizeOf(typeof(StartupInfo)), Desktop = @"winsta0\default", Flags = 1, Show = 0 };
                if (!CreateProcessWithTokenW(copy, 0, helper, command, 0x08000000, IntPtr.Zero,
                    Path.GetDirectoryName(helper), ref startup, out child)) throw new Win32Exception(Marshal.GetLastWin32Error());
                Stopwatch launcherWait = Stopwatch.StartNew(); bool exited;
                do { exited = WaitForSingleObject(child.Process, 1000) == 0; }
                while (!exited && launcherWait.ElapsedMilliseconds < (load ? 120000 : workbook ? 180000 : scroll ? 45000 : 20000));
                if (!exited)
                {
                    Console.WriteLine("[Launcher timeout] pid=" + child.Id
                        + "; launcher=" + (File.Exists(report + ".launcher") ? File.ReadAllText(report + ".launcher") : "not entered")
                        + "; report=" + (File.Exists(report) ? File.ReadAllText(report) : "not entered"));
                    TerminateProcess(child.Process, 1); WaitForSingleObject(child.Process, 3000);
                    throw new TimeoutException("Desktop launcher acceptance timed out.");
                }
                uint code; GetExitCodeProcess(child.Process, out code);
                if (code != 0) throw new Exception("Desktop launcher failed: " + File.ReadAllText(report + ".launcher"));
            }
            finally
            {
                if (child.Thread != IntPtr.Zero) Native.CloseHandle(child.Thread);
                if (child.Process != IntPtr.Zero) Native.CloseHandle(child.Process);
                if (copy != IntPtr.Zero) Native.CloseHandle(copy);
                if (token != IntPtr.Zero) Native.CloseHandle(token);
                if (shell != IntPtr.Zero) Native.CloseHandle(shell);
            }
        }

        internal static int Shell(string target, string report, string mode)
        {
            bool gui = mode == "gui";
            string launcher = report + ".launcher";
            File.WriteAllText(launcher, "launcherIntegrity=" + ProcessIntegrity.Current + Environment.NewLine);
            try
            {
                if (ProcessIntegrity.Current != 0x2000) throw new Exception("Launcher did not start at ordinary desktop integrity.");
                ProcessStartInfo info = new ProcessStartInfo(target, gui ? "" : (mode == "load" ? "--interaction-load-child " : mode == "workbook" ? "--gui-workbook-child " : mode == "large" ? "--gui-large-child " : mode == "scroll" ? "--gui-scroll-child "
                    : mode == "minimize" ? "--gui-minimize-child " : "--startup-child ") + Quote(report));
                info.UseShellExecute = gui; info.CreateNoWindow = !gui;
                info.WindowStyle = gui ? ProcessWindowStyle.Normal : ProcessWindowStyle.Hidden;
                File.AppendAllText(launcher, "Desktop launch target=" + target + Environment.NewLine);
                using (Process child = Process.Start(info))
                {
                    if (child == null) throw new Exception("ShellExecute did not return a process.");
                    File.AppendAllText(launcher, "pid=" + child.Id + Environment.NewLine);
                    if (!gui)
                    {
                        try
                        {
                            Stopwatch childWait = Stopwatch.StartNew(); bool exited;
                            do { exited = child.WaitForExit(1000); }
                            while (!exited && childWait.ElapsedMilliseconds < (mode == "load" ? 110000 : mode == "workbook" ? 170000 : mode == "scroll" || mode == "large" ? 40000 : 11000));
                            if (!exited) throw new TimeoutException("Startup child timed out.");
                            return child.ExitCode;
                        }
                        finally { if (!child.HasExited) { child.Kill(); child.WaitForExit(3000); } }
                    }
                }
                return 0;
            }
            catch (Exception error) { File.AppendAllText(launcher, error.ToString()); return 1; }
        }

        internal static int Child(string report)
        {
            StringBuilder result = new StringBuilder();
            result.AppendLine("integrity=" + ProcessIntegrity.Current);
            File.WriteAllText(report, result.ToString(), Encoding.UTF8);
            object window = null;
            try
            {
                IntPtr root = Native.FindVisibleExcel(), grid = Native.FindGrid(root);
                if (grid == IntPtr.Zero) throw new Exception("No actual Excel grid for startup acceptance.");
                Guid iid = new Guid("00020400-0000-0000-C000-000000000046");
                int hr = Native.AccessibleObjectFromWindow(grid, 0xFFFFFFF0, ref iid, out window);
                result.AppendLine("nativeHr=" + hr.ToString("X8"));
                string marker = "[StartupAcceptance] " + Path.GetFileName(report);
                Log.Record(marker);
                result.AppendLine("log=" + Log.FilePath);
                result.AppendLine("logWritable=" + (Log.FilePath != null && File.ReadAllText(Log.FilePath).Contains(marker)));
                Stopwatch clock = Stopwatch.StartNew();
                using (CrosshairContext context = new CrosshairContext(false))
                using (System.Windows.Forms.Timer stop = new System.Windows.Forms.Timer { Interval = 100 })
                {
                    bool visible = false;
                    stop.Tick += delegate
                    {
                        visible |= context.OverlayVisible;
                        if ((ProcessIntegrity.Current < 0x2000 && clock.ElapsedMilliseconds >= 400)
                            || visible || clock.ElapsedMilliseconds >= 5000) { stop.Stop(); context.ExitThread(); }
                    };
                    stop.Start(); Application.Run(context);
                    result.AppendLine("visible=" + visible);
                    result.AppendLine("batches=" + context.ComBatchCount);
                    result.AppendLine("status=" + context.StatusText);
                }
                File.WriteAllText(report, result.ToString(), Encoding.UTF8);
                return 0;
            }
            catch (Exception error) { result.AppendLine("error=" + error); File.WriteAllText(report, result.ToString(), Encoding.UTF8); return 1; }
            finally { Native.Release(window); }
        }

        internal static int Run()
        {
            string temporary = Path.GetFullPath(Path.GetTempPath());
            string folder = Path.Combine(temporary, "crosshair-startup-" + Guid.NewGuid().ToString("N"));
            string normalLog = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ExcelCrosshair", "crosshair-" + BuildInfo.Version + ".log");
            string lowLog = Path.Combine(ProcessIntegrity.LowLogFolder, "crosshair-" + BuildInfo.Version + ".log");
            bool hadNormalLog = File.Exists(normalLog), hadLowLog = File.Exists(lowLog);
            try
            {
                Directory.CreateDirectory(folder); SetIntegrity(folder, "(OI)(CI)L");
                string low = Path.Combine(folder, "crosshair-low.exe"), ordinary = Path.Combine(folder, "crosshair-medium.exe");
                File.Copy(Assembly.GetExecutingAssembly().Location, low);
                File.Copy(low, ordinary); SetIntegrity(ordinary, "M");
                string lowReport = Path.Combine(folder, "low.txt"), normalReport = Path.Combine(folder, "normal.txt");
                RunDesktopLauncher(low, lowReport, false);
                string lowResult = File.ReadAllText(lowReport); Console.WriteLine("[Low startup]\n" + lowResult);
                Check(lowResult.Contains("integrity=4096"), "ordinary desktop launch reproduces low integrity from an inherited executable label");
                Check(lowResult.Contains("nativeHr=80004005"), "low-integrity launch reproduces the real Excel native-object E_FAIL");
                Check(lowResult.Contains("logWritable=True") && lowResult.Contains(lowLog), "restricted launch records diagnostics in LocalLow instead of silently losing logs");
                Check(lowResult.Contains("batches=0") && lowResult.Contains("低权限隔离"), "restricted launch explains the cause and makes zero futile COM retry batches");
                RunDesktopLauncher(ordinary, normalReport, false);
                string normalResult = File.ReadAllText(normalReport); Console.WriteLine("[Ordinary startup]\n" + normalResult);
                Check(normalResult.Contains("integrity=8192") && normalResult.Contains("nativeHr=00000000"), "medium-labeled executable connects to the same Excel from an ordinary desktop token");
                Check(normalResult.Contains("logWritable=True") && normalResult.Contains(normalLog), "ordinary launch writes the regular user log");
                Check(normalResult.Contains("visible=True"), "ordinary desktop launch displays a real Excel selection overlay");
                return 0;
            }
            catch (Exception error) { Console.Error.WriteLine(error); return 1; }
            finally
            {
                string resolved = Path.GetFullPath(folder);
                if (resolved.StartsWith(temporary, StringComparison.OrdinalIgnoreCase)
                    && Path.GetFileName(resolved).StartsWith("crosshair-startup-", StringComparison.Ordinal)
                    && Directory.Exists(resolved)) Directory.Delete(resolved, true);
                if (!hadNormalLog && File.Exists(normalLog)) File.Delete(normalLog);
                if (!hadLowLog && File.Exists(lowLog)) File.Delete(lowLog);
            }
        }

        internal static int LaunchGui()
        {
            string directory = Environment.CurrentDirectory;
            if (!File.Exists(Path.Combine(directory, "CrosshairDriver.cs"))) directory = Path.Combine(directory, "excel-crosshair");
            string target = Path.Combine(directory, "excel-crosshair-" + BuildInfo.Version + ".exe");
            string report = Path.Combine(Path.GetTempPath(), "crosshair-gui-" + Guid.NewGuid().ToString("N"));
            try
            {
                RunDesktopLauncher(target, report, true);
                Console.WriteLine(File.ReadAllText(report + ".launcher"));
                bool currentRunning = false;
                foreach (Process process in Process.GetProcessesByName("excel-crosshair-" + BuildInfo.Version))
                    using (process)
                        if (!process.HasExited && String.Equals(process.MainModule.FileName, target, StringComparison.OrdinalIgnoreCase)) currentRunning = true;
                if (!currentRunning) throw new Exception("The requested GUI version is not running; an older single-instance process may have received the launch.");
                return 0;
            }
            catch (Exception error) { Console.Error.WriteLine(error); return 1; }
            finally { if (File.Exists(report + ".launcher")) File.Delete(report + ".launcher"); }
        }
        internal static int CheckGuiScroll(bool minimize = false, bool large = false, string workbookPath = null)
        {
            string report = Path.Combine(Path.GetTempPath(), "crosshair-scroll-" + Guid.NewGuid().ToString("N") + ".txt");
            try
            {
                if (Environment.GetEnvironmentVariable("CROSSHAIR_TEST_COLD_SCROLL") == "1")
                    File.WriteAllText(report + ".cold", "1");
                if (workbookPath != null)
                {
                    File.WriteAllText(report + ".workbook", workbookPath, Encoding.UTF8);
                    string directory = Environment.CurrentDirectory;
                    if (!File.Exists(Path.Combine(directory, "CrosshairDriver.cs"))) directory = Path.Combine(directory, "excel-crosshair");
                    File.WriteAllText(report + ".gui", Path.Combine(directory, "excel-crosshair-" + BuildInfo.Version + ".exe"), Encoding.UTF8);
                }
                RunDesktopLauncher(Assembly.GetExecutingAssembly().Location, report, false, true, minimize, large, workbookPath != null);
                Console.WriteLine(File.ReadAllText(report));
                return 0;
            }
            catch (Exception error)
            {
                if (File.Exists(report)) Console.Error.WriteLine(File.ReadAllText(report));
                Console.Error.WriteLine(error); return 1;
            }
            finally
            {
                if (File.Exists(report)) File.Delete(report);
                if (File.Exists(report + ".launcher")) File.Delete(report + ".launcher");
                if (File.Exists(report + ".workbook")) File.Delete(report + ".workbook");
                if (File.Exists(report + ".gui")) File.Delete(report + ".gui");
                if (File.Exists(report + ".cold")) File.Delete(report + ".cold");
            }
        }
        internal static int CheckInteractionLoad()
        {
            string report = Path.Combine(Path.GetTempPath(), "crosshair-interaction-load-" + Guid.NewGuid().ToString("N") + ".txt");
            try
            {
                File.WriteAllText(report + ".baseline", Path.GetFullPath("excel-crosshair-0.3.0-dev.11.exe"));
                if (Environment.GetEnvironmentVariable("CROSSHAIR_TEST_SCROLL_CONTROLS") == "1")
                    File.WriteAllText(report + ".controls", Environment.GetEnvironmentVariable("CROSSHAIR_TEST_SCROLL_WORKBOOK") ?? "");
                if (Environment.GetEnvironmentVariable("CROSSHAIR_TEST_PIXEL_INTERACTIVE") == "1") File.WriteAllText(report + ".pixels", "1");
                RunDesktopLauncher(Assembly.GetExecutingAssembly().Location, report, false, load: true);
                Console.WriteLine(File.ReadAllText(report)); return 0;
            }
            catch (Exception error)
            {
                if (File.Exists(report)) Console.Error.WriteLine(File.ReadAllText(report));
                Console.Error.WriteLine(error); return 1;
            }
            finally
            {
                foreach (string path in new[] { report, report + ".baseline", report + ".launcher", report + ".engine", report + ".controls", report + ".pixels", report + ".pixel-ready" })
                    if (File.Exists(path)) File.Delete(path);
            }
        }
    }
}
