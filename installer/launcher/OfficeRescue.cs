// OfficeRescue launcher.
//
// Opens the OfficeRescue window. It shows a short loading screen, starts
// OfficeRescue.ps1 with Windows PowerShell and, if PowerShell stops before a
// window appears, explains what happened in plain words instead of failing
// silently. It is written for C# 5 so that the compiler that ships with
// Windows (csc.exe in the .NET Framework folder) can build it.

using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace OfficeRescue.Launcher
{
    internal static class ExitCodes
    {
        public const int Failed = 1;
        public const int ScriptMissing = 4;
        public const int PowerShellMissing = 5;
        public const int ArtMissing = 6;

        // The same results OfficeRescue.ps1 itself reports as "fine": done, cancelled, restart needed.
        public static bool IsFine(int code)
        {
            return code == 0 || code == 3 || code == 10;
        }
    }

    internal static class AppPaths
    {
        public static string AppDirectory()
        {
            return Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
        }

        public static string ScriptPath()
        {
            return Path.Combine(AppDirectory(), "OfficeRescue.ps1");
        }

        public static string PowerShellPath()
        {
#if TESTBENCH
            string forTests = Environment.GetEnvironmentVariable("OFFICERESCUE_TEST_POWERSHELL");
            if (!string.IsNullOrEmpty(forTests)) return forTests;
#endif
            return Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe");
        }

        public static string LogPath()
        {
            return Path.Combine(Path.GetTempPath(), "OfficeRescue-launch.log");
        }
    }

    internal static class Ui
    {
        public const string Caption = "OfficeRescue";

        public static void Error(string text)
        {
            Show(text, MessageBoxIcon.Error);
        }

        public static void Warn(string text)
        {
            Show(text, MessageBoxIcon.Warning);
        }

        public static void Info(string text)
        {
            Show(text, MessageBoxIcon.Information);
        }

        // The box gets an invisible owner that stays on top, so it cannot hide behind the loading screen of another copy.
        private static void Show(string text, MessageBoxIcon icon)
        {
            Form owner = null;
            try
            {
                owner = new Form();
                owner.FormBorderStyle = FormBorderStyle.None;
                owner.StartPosition = FormStartPosition.CenterScreen;
                owner.Size = new Size(1, 1);
                owner.ShowInTaskbar = false;
                owner.TopMost = true;
                owner.Opacity = 0;
                owner.Show();
            }
            catch (Exception)
            {
                if (owner != null) owner.Dispose();
                owner = null;
            }
            try
            {
                MessageBox.Show(owner, text, Caption, MessageBoxButtons.OK, icon);
            }
            catch (InvalidOperationException)
            {
                // Windows refuses dialogs when nobody can see the desktop (a service, an automated test). Nothing to show.
            }
            finally
            {
                if (owner != null) owner.Dispose();
            }
        }
    }

    // Every sentence a person can see when something goes wrong.
    internal static class Messages
    {
        private const string HomePage = "https://github.com/pyzain/OfficeRescue";

        public static string ScriptMissing(string path)
        {
            return "OfficeRescue cannot start because one of its files is missing:" + Environment.NewLine
                + path + Environment.NewLine + Environment.NewLine
                + "Security software sometimes removes files like this by mistake." + Environment.NewLine
                + "Please run the OfficeRescue installer again. If the file disappears again, allow the folder "
                + AppPaths.AppDirectory() + " in your security program." + Environment.NewLine + Environment.NewLine
                + "More help: " + HomePage;
        }

        public static string PowerShellMissing(string path)
        {
            return "OfficeRescue needs Windows PowerShell, but it was not found here:" + Environment.NewLine
                + path + Environment.NewLine + Environment.NewLine
                + "Windows PowerShell is part of Windows 10 and 11. It may have been turned off or removed on this computer."
                + Environment.NewLine + Environment.NewLine + "More help: " + HomePage;
        }

        public static string CouldNotStart(string reason, string logPath)
        {
            string text = "Windows would not start OfficeRescue's engine (Windows PowerShell)." + Environment.NewLine
                + Environment.NewLine + reason + Environment.NewLine + Environment.NewLine
                + "Security software is the most common reason. Try again after restarting the computer, "
                + "or allow the folder " + AppPaths.AppDirectory() + " in your security program."
                + Environment.NewLine + Environment.NewLine + "More help: " + HomePage;
            if (!string.IsNullOrEmpty(logPath))
            {
                text += Environment.NewLine + Environment.NewLine + "Details were saved here:" + Environment.NewLine + logPath;
            }
            return text;
        }

        public static string Stopped(int code, string output, string logPath)
        {
            StringBuilder text = new StringBuilder();
            text.Append("OfficeRescue stopped before its window could open (code ").Append(code).Append(").");
            text.AppendLine().AppendLine();

            string lower = (output ?? string.Empty).ToLowerInvariant();
            if (lower.Contains("malicious content") || lower.Contains("antivirus") || lower.Contains("virus"))
            {
                text.AppendLine("Security software on this computer blocked OfficeRescue. OfficeRescue never touches your Office licence, and its code is public at " + HomePage + ".");
                text.AppendLine("If you trust it, allow the folder " + AppPaths.AppDirectory() + " in your security program, then open OfficeRescue again.");
            }
            else if (lower.Contains("running scripts is disabled") || lower.Contains("execution polic") || lower.Contains("group policy"))
            {
                text.AppendLine("Windows is set to block scripts on this computer, and that setting is managed by a policy (often a company or school).");
                text.AppendLine("OfficeRescue cannot run here until the person who manages this computer allows it.");
            }
            else if (code == 2 || lower.Contains("constrainedlanguage") || lower.Contains("constrained language"))
            {
                text.AppendLine("Code 2 usually means Windows PowerShell is locked down on this computer (often by a company or school policy).");
                text.AppendLine("OfficeRescue cannot run here until the person who manages this computer allows it.");
            }
            else
            {
                text.AppendLine("Things to try:");
                text.AppendLine("1. Restart the computer, then open OfficeRescue again.");
                text.AppendLine("2. Run the OfficeRescue installer again. It repairs the program files.");
                text.AppendLine("3. If it still fails, send the file named below to the person helping you.");
            }

            if (!string.IsNullOrEmpty(logPath))
            {
                text.AppendLine().Append("Details were saved here:").AppendLine().Append(logPath);
            }
            return text.ToString();
        }

        public static string TakingLong()
        {
            return "OfficeRescue is taking longer than usual to open." + Environment.NewLine + Environment.NewLine
                + "Please wait a little longer. The window may still appear. If it does not show up within a couple of minutes, "
                + "restart the computer and open OfficeRescue again.";
        }

        public static string AlreadyRunning()
        {
            return "OfficeRescue is already starting or open." + Environment.NewLine + Environment.NewLine
                + "Please wait a moment, then look for its window in the taskbar at the bottom of the screen.";
        }

        public static string Unexpected(string reason)
        {
            return "OfficeRescue hit an unexpected problem while starting." + Environment.NewLine + Environment.NewLine
                + reason + Environment.NewLine + Environment.NewLine
                + "Please restart the computer and try again. More help: " + HomePage;
        }
    }

    internal static class LaunchLog
    {
        // Returns the path of the log, or an empty string when it could not be written.
        public static string Write(int code, string arguments, string output)
        {
            try
            {
                string path = AppPaths.LogPath();
                StringBuilder text = new StringBuilder();
                text.AppendLine("OfficeRescue launcher " + Application.ProductVersion);
                text.AppendLine("Time:      " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                text.AppendLine("Windows:   " + Environment.OSVersion.VersionString);
                text.AppendLine("Exit code: " + code);
                text.AppendLine("Started:   " + arguments);
                text.AppendLine();
                text.AppendLine("Text PowerShell printed:");
                text.AppendLine(string.IsNullOrEmpty(output) ? "(nothing)" : output);
                File.WriteAllText(path, text.ToString(), Encoding.UTF8);
                return path;
            }
            catch (Exception)
            {
                return string.Empty;
            }
        }
    }

    internal static class NativeMethods
    {
        public delegate bool EnumWindowsProc(IntPtr window, IntPtr state);

        public const int SW_RESTORE = 9;

        [DllImport("user32.dll")]
        public static extern bool EnumWindows(EnumWindowsProc callback, IntPtr state);

        [DllImport("user32.dll")]
        public static extern bool IsWindowVisible(IntPtr window);

        [DllImport("user32.dll")]
        public static extern bool IsIconic(IntPtr window);

        [DllImport("user32.dll")]
        public static extern bool ShowWindow(IntPtr window, int command);

        [DllImport("user32.dll")]
        public static extern bool SetForegroundWindow(IntPtr window);

        [DllImport("user32.dll")]
        public static extern int GetWindowTextLength(IntPtr window);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern int GetWindowText(IntPtr window, StringBuilder text, int maxCount);

        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
    }

    // Finds the OfficeRescue window that another copy of the launcher has started.
    internal static class WindowFinder
    {
        public static IntPtr FindOfficeRescueWindow()
        {
            IntPtr found = IntPtr.Zero;
            try
            {
                NativeMethods.EnumWindows(delegate(IntPtr window, IntPtr state)
                {
                    if (!NativeMethods.IsWindowVisible(window)) return true;
                    string title = TitleOf(window);
                    if (!title.StartsWith("OfficeRescue", StringComparison.Ordinal)) return true;
                    if (title == SplashForm.WindowTitle) return true;
                    if (!BelongsToPowerShell(window)) return true;
                    found = window;
                    return false;
                }, IntPtr.Zero);
            }
            catch (DllNotFoundException)
            {
            }
            catch (EntryPointNotFoundException)
            {
            }
            return found;
        }

        public static void BringToFront(IntPtr window)
        {
            if (window == IntPtr.Zero) return;
            try
            {
                if (NativeMethods.IsIconic(window)) NativeMethods.ShowWindow(window, NativeMethods.SW_RESTORE);
                NativeMethods.SetForegroundWindow(window);
            }
            catch (DllNotFoundException)
            {
            }
            catch (EntryPointNotFoundException)
            {
            }
        }

        private static string TitleOf(IntPtr window)
        {
            int length = NativeMethods.GetWindowTextLength(window);
            if (length <= 0) return string.Empty;
            StringBuilder text = new StringBuilder(length + 1);
            NativeMethods.GetWindowText(window, text, text.Capacity);
            return text.ToString();
        }

        // A folder called "OfficeRescue" open in Explorer has the same title, so the owner is checked too.
        private static bool BelongsToPowerShell(IntPtr window)
        {
            try
            {
                uint processId;
                NativeMethods.GetWindowThreadProcessId(window, out processId);
                string name = Process.GetProcessById((int)processId).ProcessName;
                return name.Equals("powershell", StringComparison.OrdinalIgnoreCase)
                    || name.Equals("pwsh", StringComparison.OrdinalIgnoreCase);
            }
            catch (Exception)
            {
                return false;
            }
        }
    }

    // Only one OfficeRescue may run at a time. Setup and Uninstall look for the same name
    // (AppMutex in the installer script), so they ask the person to close the window first.
    internal sealed class InstanceGuard : IDisposable
    {
        private Mutex mutex;
        private bool owned;
#if TESTBENCH
        private string testLockFile;
#endif

        public bool IsFirst
        {
            get { return owned; }
        }

        public static InstanceGuard TryAcquire()
        {
            InstanceGuard guard = new InstanceGuard();
#if TESTBENCH
            // Mono keeps named mutexes inside one process, so the tests use a lock file instead.
            string lockFile = Environment.GetEnvironmentVariable("OFFICERESCUE_TEST_LOCKFILE");
            if (!string.IsNullOrEmpty(lockFile))
            {
                try
                {
                    File.Open(lockFile, FileMode.CreateNew).Close();
                    guard.testLockFile = lockFile;
                    guard.owned = true;
                }
                catch (IOException)
                {
                }
                return guard;
            }
#endif
            string[] names = new string[] { @"Global\OfficeRescue.Launcher", @"Local\OfficeRescue.Launcher" };
            foreach (string name in names)
            {
                try
                {
                    bool created;
                    Mutex candidate = new Mutex(true, name, out created);
                    if (created)
                    {
                        guard.mutex = candidate;
                        guard.owned = true;
                    }
                    else
                    {
                        candidate.Close();
                    }
                    return guard;
                }
                catch (UnauthorizedAccessException)
                {
                    // The name exists and belongs to another account, so OfficeRescue is already running.
                    return guard;
                }
                catch (IOException)
                {
                }
                catch (WaitHandleCannotBeOpenedException)
                {
                }
            }
            // No name could be used. Carry on without the one-copy rule rather than refuse to start.
            guard.owned = true;
            return guard;
        }

        public void Dispose()
        {
#if TESTBENCH
            if (testLockFile != null)
            {
                File.Delete(testLockFile);
                testLockFile = null;
            }
#endif
            if (mutex == null) return;
            try
            {
                if (owned) mutex.ReleaseMutex();
            }
            catch (ApplicationException)
            {
            }
            mutex.Close();
            mutex = null;
        }
    }

    internal static class SplashArt
    {
        public const string ResourceName = "OfficeRescue.splash.png";

        // Null when the picture is missing or cannot be read; the loading screen then draws a plain background.
        public static Image Load()
        {
            try
            {
                using (Stream stream = Assembly.GetExecutingAssembly().GetManifestResourceStream(ResourceName))
                {
                    if (stream == null) return null;
                    using (Image raw = Image.FromStream(stream))
                    {
                        return new Bitmap(raw);
                    }
                }
            }
            catch (Exception)
            {
                return null;
            }
        }
    }

    // The loading screen: borderless, drawn in code so the status line and the moving bar need no extra files.
    internal sealed class SplashForm : Form
    {
        public const string WindowTitle = "OfficeRescue is starting";

        private const int LogicalWidth = 520;
        private const int LogicalHeight = 300;

        private readonly Image art;
        private readonly float scale;
        private readonly Stopwatch clock = Stopwatch.StartNew();
        private readonly Font statusFont;
        private readonly Font versionFont;
        private readonly Font titleFont;
        private readonly string version;
        private string status = string.Empty;
        private bool allowClose;

        private SplashForm(Image art, float scale)
        {
            this.art = art;
            this.scale = scale;
            this.version = VersionText();
            this.statusFont = new Font("Segoe UI", 10f, FontStyle.Regular, GraphicsUnit.Point);
            this.versionFont = new Font("Segoe UI", 8.5f, FontStyle.Regular, GraphicsUnit.Point);
            this.titleFont = new Font("Segoe UI", 26f, FontStyle.Bold, GraphicsUnit.Point);

            Text = WindowTitle;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.CenterScreen;
            ShowInTaskbar = false;
            TopMost = true;
            Cursor = Cursors.AppStarting;
            BackColor = Color.FromArgb(10, 26, 48);
            ClientSize = new Size((int)Math.Round(LogicalWidth * scale), (int)Math.Round(LogicalHeight * scale));
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer, true);
        }

        // Returns null if the screen cannot be built; starting OfficeRescue never depends on it.
        public static SplashForm TryCreate()
        {
            try
            {
                return new SplashForm(SplashArt.Load(), DeviceScale());
            }
            catch (Exception)
            {
                return null;
            }
        }

        public void SetStatus(string text)
        {
            if (text == status) return;
            status = text;
            Invalidate();
        }

        public void Advance()
        {
            Invalidate();
        }

        public void CloseNow()
        {
            allowClose = true;
            Close();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (!allowClose && e.CloseReason == CloseReason.UserClosing) e.Cancel = true;
            base.OnFormClosing(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (art != null) art.Dispose();
                statusFont.Dispose();
                versionFont.Dispose();
                titleFont.Dispose();
            }
            base.Dispose(disposing);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            Rectangle bounds = ClientRectangle;

            if (art != null)
            {
                g.DrawImage(art, bounds);
            }
            else
            {
                using (LinearGradientBrush back = new LinearGradientBrush(bounds, Color.FromArgb(10, 26, 48), Color.FromArgb(14, 90, 110), 35f))
                {
                    g.FillRectangle(back, bounds);
                }
                using (SolidBrush white = new SolidBrush(Color.White))
                {
                    g.DrawString("OfficeRescue", titleFont, white, 36f * scale, 80f * scale);
                }
            }

            float margin = 36f * scale;
            float width = bounds.Width - 2f * margin;
            using (StringFormat line = new StringFormat(StringFormatFlags.NoWrap))
            {
                line.Trimming = StringTrimming.EllipsisCharacter;
                using (SolidBrush text = new SolidBrush(Color.FromArgb(226, 236, 246)))
                {
                    g.DrawString(status, statusFont, text, new RectangleF(margin, 230f * scale, width, 24f * scale), line);
                }
                line.Alignment = StringAlignment.Far;
                using (SolidBrush faint = new SolidBrush(Color.FromArgb(140, 190, 210, 225)))
                {
                    g.DrawString(version, versionFont, faint, new RectangleF(margin, 274f * scale, width, 18f * scale), line);
                }
            }

            DrawBar(g, new RectangleF(margin, 262f * scale, width, 4f * scale));

            using (Pen edge = new Pen(Color.FromArgb(70, 61, 245, 210)))
            {
                g.DrawRectangle(edge, 0, 0, bounds.Width - 1, bounds.Height - 1);
            }
        }

        // A short bar that keeps sweeping across: "working", without pretending to know how long it takes.
        private void DrawBar(Graphics g, RectangleF track)
        {
            using (GraphicsPath trackPath = RoundedRectangle(track, track.Height / 2f))
            using (SolidBrush trackBrush = new SolidBrush(Color.FromArgb(48, 255, 255, 255)))
            {
                g.FillPath(trackBrush, trackPath);
                GraphicsState saved = g.Save();
                g.SetClip(trackPath);
                double period = 1500.0;
                double phase = (clock.ElapsedMilliseconds % (long)period) / period;
                float length = track.Width * 0.28f;
                float left = track.Left - length + (float)(phase * (track.Width + length));
                using (GraphicsPath segment = RoundedRectangle(new RectangleF(left, track.Top, length, track.Height), track.Height / 2f))
                using (SolidBrush mint = new SolidBrush(Color.FromArgb(61, 245, 210)))
                {
                    g.FillPath(mint, segment);
                }
                g.Restore(saved);
            }
        }

        private static GraphicsPath RoundedRectangle(RectangleF r, float radius)
        {
            float d = radius * 2f;
            GraphicsPath path = new GraphicsPath();
            path.AddArc(r.Left, r.Top, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Top, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.Left, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private static float DeviceScale()
        {
            try
            {
                using (Graphics g = Graphics.FromHwnd(IntPtr.Zero))
                {
                    float dpi = g.DpiX;
                    return dpi >= 96f ? dpi / 96f : 1f;
                }
            }
            catch (Exception)
            {
                return 1f;
            }
        }

        private static string VersionText()
        {
            string version = Application.ProductVersion;
            string[] parts = version.Split('.');
            if (parts.Length >= 3) version = parts[0] + "." + parts[1] + "." + parts[2];
            return "Version " + version;
        }

        // What the loading screen says, depending on how long the wait has been. Never a promise about the time.
        public static string StatusFor(long elapsedMilliseconds)
        {
            if (elapsedMilliseconds < 6000) return "Starting OfficeRescue...";
            if (elapsedMilliseconds < 20000) return "Getting everything ready. This can take a moment.";
            return "Still starting. This computer is a little slow, please keep waiting.";
        }
    }

    // The engine: Windows PowerShell running OfficeRescue.ps1 without a console window.
    internal sealed class PowerShellChild
    {
        private const int TailLimit = 8000;

        private readonly Process process;
        private readonly StringBuilder tail = new StringBuilder();
        private readonly object tailLock = new object();
        private IntPtr windowHandle = IntPtr.Zero;
        private bool seenWindow;

        public string Arguments { get; private set; }

        private PowerShellChild(Process process, string arguments)
        {
            this.process = process;
            this.Arguments = arguments;
        }

        public static PowerShellChild Start(string powerShellPath, string scriptPath)
        {
            string arguments = "-NoProfile -ExecutionPolicy Bypass -STA -File \"" + scriptPath + "\" -Mode Gui -HideConsole";

            ProcessStartInfo info = new ProcessStartInfo();
            info.FileName = powerShellPath;
            info.Arguments = arguments;
            info.WorkingDirectory = Path.GetDirectoryName(scriptPath);
            info.UseShellExecute = false;
            info.CreateNoWindow = true;
            // All three streams are redirected so PowerShell never inherits a handle that does not exist.
            info.RedirectStandardInput = true;
            info.RedirectStandardOutput = true;
            info.RedirectStandardError = true;

            Process process = new Process();
            process.StartInfo = info;
            PowerShellChild child = new PowerShellChild(process, "\"" + powerShellPath + "\" " + arguments);
            process.OutputDataReceived += child.OnText;
            process.ErrorDataReceived += child.OnText;
            process.Start();
            process.StandardInput.Close();
            process.BeginOutputReadLine();
            process.BeginErrorReadLine();
            return child;
        }

        private void OnText(object sender, DataReceivedEventArgs e)
        {
            if (e.Data == null) return;
            lock (tailLock)
            {
                tail.AppendLine(e.Data);
                if (tail.Length > TailLimit) tail.Remove(0, tail.Length - TailLimit);
            }
        }

        public bool HasExited
        {
            get
            {
                try
                {
                    return process.HasExited;
                }
                catch (InvalidOperationException)
                {
                    return true;
                }
            }
        }

        public int ExitCode
        {
            get
            {
                try
                {
                    return process.ExitCode;
                }
                catch (InvalidOperationException)
                {
                    return ExitCodes.Failed;
                }
            }
        }

        public bool SawWindow
        {
            get { return seenWindow; }
        }

        public IntPtr WindowHandle
        {
            get { return windowHandle; }
        }

        // True once PowerShell has put a visible window on the screen.
        public bool HasWindow()
        {
#if TESTBENCH
            string marker = Environment.GetEnvironmentVariable("OFFICERESCUE_TEST_READYFILE");
            if (!string.IsNullOrEmpty(marker))
            {
                if (File.Exists(marker)) seenWindow = true;
                return seenWindow;
            }
#endif
            try
            {
                process.Refresh();
                IntPtr handle = process.MainWindowHandle;
                if (handle != IntPtr.Zero)
                {
                    windowHandle = handle;
                    seenWindow = true;
                    return true;
                }
            }
            catch (InvalidOperationException)
            {
            }
            return false;
        }

        public string Output()
        {
            // Give the readers a moment to finish after the process ended.
            try
            {
                process.WaitForExit(500);
            }
            catch (InvalidOperationException)
            {
            }
            lock (tailLock)
            {
                return tail.ToString().Trim();
            }
        }

        // Waits for the process itself. The standard-output pipes are not waited for, because a program PowerShell
        // started could hold them open long after PowerShell has finished.
        public void WaitUntilExited()
        {
            while (!HasExited)
            {
                HasWindow();
                Thread.Sleep(250);
            }
        }
    }

    internal enum StartupResult
    {
        WindowShown,
        ChildExited,
        TimedOut
    }

    // Runs while the loading screen is up: keeps it moving, watches the engine and decides when to hand over.
    internal sealed class StartupContext : ApplicationContext
    {
        private const int MinimumShowMilliseconds = 1200;
        private const int HandOverMilliseconds = 350;
        private const int TimeoutMilliseconds = 90000;

        private readonly PowerShellChild child;
        private readonly SplashForm splash;
        private readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer();
        private readonly Stopwatch clock = Stopwatch.StartNew();
        private int ticks;
        private long windowSeenAt = -1;

        public StartupResult Result { get; private set; }

        public StartupContext(PowerShellChild child, SplashForm splash)
        {
            this.child = child;
            this.splash = splash;
            Result = StartupResult.ChildExited;
            timer.Interval = 40;
            timer.Tick += OnTick;
            timer.Start();
        }

        private void OnTick(object sender, EventArgs e)
        {
            try
            {
                ticks++;
                long elapsed = clock.ElapsedMilliseconds;
                if (splash != null)
                {
                    splash.SetStatus(SplashForm.StatusFor(elapsed));
                    splash.Advance();
                }
                if (ticks % 3 != 0) return;

                if (child.HasExited)
                {
                    Finish(StartupResult.ChildExited);
                    return;
                }
                if (windowSeenAt < 0 && elapsed >= MinimumShowMilliseconds && child.HasWindow())
                {
                    windowSeenAt = elapsed;
                    WindowFinder.BringToFront(child.WindowHandle);
                }
                if (windowSeenAt >= 0 && elapsed - windowSeenAt >= HandOverMilliseconds)
                {
                    Finish(StartupResult.WindowShown);
                    return;
                }
                if (elapsed >= TimeoutMilliseconds)
                {
                    Finish(StartupResult.TimedOut);
                }
            }
            catch (Exception)
            {
                // A hiccup in the loading screen must not stop OfficeRescue from starting.
                Finish(StartupResult.ChildExited);
            }
        }

        private void Finish(StartupResult result)
        {
            timer.Stop();
            Result = result;
            if (splash != null) splash.CloseNow();
            ExitThread();
        }
    }

    internal static class SelfCheck
    {
        // For the build and for support: 0 when everything OfficeRescue.exe needs is in place.
        public static int Run()
        {
            if (!File.Exists(AppPaths.ScriptPath())) return ExitCodes.ScriptMissing;
            if (!File.Exists(AppPaths.PowerShellPath())) return ExitCodes.PowerShellMissing;
            using (Image art = SplashArt.Load())
            {
                if (art == null || art.Width < 100 || art.Height < 100) return ExitCodes.ArtMissing;
            }
            return 0;
        }
    }

    internal sealed class LauncherApp
    {
        public int Run()
        {
            string script = AppPaths.ScriptPath();
            if (!File.Exists(script))
            {
                Ui.Error(Messages.ScriptMissing(script));
                return ExitCodes.ScriptMissing;
            }
            string powerShell = AppPaths.PowerShellPath();
            if (!File.Exists(powerShell))
            {
                Ui.Error(Messages.PowerShellMissing(powerShell));
                return ExitCodes.PowerShellMissing;
            }

            SplashForm splash = SplashForm.TryCreate();
            if (splash != null)
            {
                splash.SetStatus(SplashForm.StatusFor(0));
                splash.Show();
                splash.Update();
            }

            PowerShellChild child;
            try
            {
                child = PowerShellChild.Start(powerShell, script);
            }
            catch (Exception ex)
            {
                if (splash != null) splash.CloseNow();
                string saved = LaunchLog.Write(ExitCodes.Failed, powerShell, ex.ToString());
                Ui.Error(Messages.CouldNotStart(ex.Message, saved));
                return ExitCodes.Failed;
            }

            StartupContext context = new StartupContext(child, splash);
            Application.Run(context);

            if (context.Result == StartupResult.TimedOut) Ui.Warn(Messages.TakingLong());

            child.WaitUntilExited();
            int code = child.ExitCode;
            if (!ExitCodes.IsFine(code))
            {
                string output = child.Output();
                string logPath = LaunchLog.Write(code, child.Arguments, output);
                // Once the window has been up, OfficeRescue reports problems itself; the log is only kept.
                if (!child.SawWindow) Ui.Error(Messages.Stopped(code, output, logPath));
            }
            return code;
        }
    }

    internal static class SecondCopy
    {
        // Another OfficeRescue is already running: bring its window forward instead of starting a second one.
        public static int Handle()
        {
            DateTime until = DateTime.UtcNow.AddSeconds(4);
            while (true)
            {
                IntPtr window = WindowFinder.FindOfficeRescueWindow();
                if (window != IntPtr.Zero)
                {
                    WindowFinder.BringToFront(window);
                    return 0;
                }
                if (DateTime.UtcNow >= until) break;
                Thread.Sleep(200);
            }
            Ui.Info(Messages.AlreadyRunning());
            return 0;
        }
    }

    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            try
            {
                if (args.Length > 0 && string.Equals(args[0], "--check", StringComparison.OrdinalIgnoreCase))
                {
                    return SelfCheck.Run();
                }

                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);

                using (InstanceGuard guard = InstanceGuard.TryAcquire())
                {
                    if (!guard.IsFirst) return SecondCopy.Handle();
                    return new LauncherApp().Run();
                }
            }
            catch (Exception ex)
            {
                try
                {
                    LaunchLog.Write(ExitCodes.Failed, "launcher", ex.ToString());
                    Ui.Error(Messages.Unexpected(ex.Message));
                }
                catch (Exception)
                {
                }
                return ExitCodes.Failed;
            }
        }
    }
}
