using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

internal static class ConsoleCloseTests
{
    private enum Signal { CtrlC, CtrlBreak, Close, InstalledStop }
    private const string Prefix = "MoreTabs.ConsoleCloseTest.";

    internal static void Run()
    {
#if MORETABS_DEVELOPMENT
        foreach (bool vertical in new[] { false, true })
            foreach (bool bottom in new[] { false, true }) CheckShutdown(vertical, bottom, Signal.Close);
        CheckShutdown(true, false, Signal.CtrlC);
        CheckShutdown(false, true, Signal.CtrlBreak);
        Console.WriteLine("PASS closing the console, Ctrl+C and Ctrl+Break restore native pane geometry and original window regions.");
#endif
        foreach (bool vertical in new[] { false, true })
            foreach (bool bottom in new[] { false, true }) CheckShutdown(vertical, bottom, Signal.InstalledStop);
        Console.WriteLine("PASS installed shutdown restores native regions and geometry in both dock positions and orientations.");
    }

    private static void CheckShutdown(bool vertical, bool bottom, Signal signal)
    {
        // This process must keep the native windows alive after the worker exits.
        using (var host = new NativeSectionTabTests.Editor { Vertical = vertical, PagesOnLeft = vertical })
        {
            host.Arrange();
            var id = Guid.NewGuid();
            host.Frame.Text = Prefix + id;
            var frame = host.Frame.Handle;
            var document = host.Layout.Document;
            var windows = new[] { document, host.Layout.Ribbon, host.Row, host.Books, host.Workspace, host.Pages };
            var before = windows.Select(h => NativeLayout.Bounds(h, frame)).ToArray();
            var sources = vertical ? new[] { host.Row, host.Books } : new[] { host.Row };
            Set(frame, "Document", document);
            Set(frame, "Ribbon", host.Layout.Ribbon);
            bool installed = signal == Signal.InstalledStop;
            if (installed) Set(frame, "Installed", new IntPtr(1));
            if (bottom) Set(frame, "Bottom", new IntPtr(1));
            var expected = CreateRectRgn(1, 1, host.Frame.Width, host.Frame.Height);
            var observed = CreateRectRgn(0, 0, 0, 0);
            try
            {
                foreach (var h in sources)
                {
                    var region = CreateRectRgn(1, 1, host.Frame.Width, host.Frame.Height);
                    if (SetWindowRgn(h, region, false) != 0) continue; // USER now owns the region.
                    DeleteObject(region);
                    throw new InvalidOperationException("Could not install the fixture's original navigation region.");
                }
                using (var stop = installed ? new EventWaitHandle(false, EventResetMode.ManualReset, Prefix + id) : null)
                using (var worker = StartWorker(id))
                {
                    try
                    {
                        PumpUntil(() => Get(frame, "Ready") != IntPtr.Zero || worker.HasExited);
                        var console = Get(frame, "Console");
                        Check(!worker.HasExited, "The synthetic MoreTabs worker exited before attaching.");
                        if (!installed) Check(console != IntPtr.Zero && console != GetConsoleWindow() && !IsWindowVisible(console),
                            "The console worker did not attach with a private hidden console.");
                        Check(GetWindowRgn(document, observed) > 1 && sources.All(h => GetWindowRgn(h, observed) == 1) &&
                            NativeLayout.Bounds(document, frame) != before[0], "The worker did not install the native projection.");
                        if (installed) stop.Set();
                        else if (signal == Signal.Close) Check(PostMessage(console, 0x0010, IntPtr.Zero, IntPtr.Zero), "Console WM_CLOSE failed.");
                        else Set(frame, "Signal", new IntPtr(1 + (int)signal));
                        PumpUntil(() => worker.HasExited);
                        Check(Get(frame, "Released") != IntPtr.Zero && (signal == Signal.Close || worker.ExitCode == 0) &&
                            GetWindowRgn(document, observed) == 0 && sources.All(h => GetWindowRgn(h, observed) > 1 && EqualRgn(expected, observed)) &&
                            windows.Select(h => NativeLayout.Bounds(h, frame)).SequenceEqual(before),
                            signal + " left native geometry or window regions behind (vertical=" + vertical + ", bottom=" + bottom + ").");
                    }
                    finally
                    {
                        if (!worker.HasExited) { worker.Kill(); PumpUntil(() => worker.HasExited); }
                    }
                }
            }
            finally { DeleteObject(observed); DeleteObject(expected); }
        }
    }

    internal static void RunWorker(Guid id)
    {
        var frame = FindWindow(null, Prefix + id);
        var document = Get(frame, "Document");
        var ribbon = Get(frame, "Ribbon");
        // The token identifies the parent's fixture. Real OneNote windows lack
        // the synthetic app rail and the fixture's panel handles.
        Check(frame != IntPtr.Zero && document != IntPtr.Zero && ribbon != IntPtr.Zero &&
            NativeLayout.GetParent(document) == frame && NativeLayout.GetParent(ribbon) == frame &&
            FindWindowEx(document, IntPtr.Zero, "MoreTabsFixtureAppRail", null) != IntPtr.Zero, "Synthetic editor required.");
        uint owner;
        GetWindowThreadProcessId(frame, out owner);
        using (var fixture = Process.GetProcessById((int)owner))
            Check(String.Equals(fixture.MainModule.FileName, Application.ExecutablePath, StringComparison.OrdinalIgnoreCase),
                "The console fixture must run in another instance of this test executable.");
        var console = GetConsoleWindow();
        bool installed = Get(frame, "Installed") != IntPtr.Zero;
        if (!installed) Check(console != IntPtr.Zero && !IsWindowVisible(console) && HasPrivateConsole(), "Private hidden test console required.");
        using (Program.InstalledStop = installed ? EventWaitHandle.OpenExisting(Prefix + id) : null)
        using (var close = new ConsoleCloseRequest())
        {
            using (var layout = new NativeLayout(frame, document, ribbon))
            {
                var pages = new PrototypeTests.TestPages();
                pages.Navigate("a/1");
                var store = new SessionStore(null);
                store.Change(s => s.ShowNativeSectionTabs = false);
                using (var strip = new PageStrip(frame, pages, Application.ExitThread, error => { throw error; }, store))
                {
                    strip.Attach(layout.Reserve(atBottom: Get(frame, "Bottom") != IntPtr.Zero), layout);
                    strip.RestoreOrSeed();
                    Check(layout.ProjectionActive, "The synthetic editor was not projected.");
                    bool signalled = false;
                    Program.RunInteractive(layout, strip, delegate {
                        if (!installed) Set(frame, "Console", console);
                        Set(frame, "Ready", new IntPtr(1));
                        int command = Get(frame, "Signal").ToInt32();
                        if (!signalled && (command == 1 || command == 2))
                        {
                            signalled = true;
                            Check(HasPrivateConsole() && GenerateConsoleCtrlEvent((uint)(command - 1), 0), "Test console signal failed.");
                        }
                    }, close);
                }
            }
            Set(frame, "Released", new IntPtr(1));
        }
    }

    private static bool HasPrivateConsole()
    {
        var processes = new uint[1];
        using (var current = Process.GetCurrentProcess())
            return GetConsoleProcessList(processes, 1) == 1 && processes[0] == current.Id;
    }

    private static void Check(bool success, string message) { if (!success) throw new InvalidOperationException(message); }
    private static IntPtr Get(IntPtr frame, string property) { return GetProp(frame, Prefix + property); }
    private static void Set(IntPtr frame, string property, IntPtr value) { Check(SetProp(frame, Prefix + property, value), "Cannot set fixture " + property); }
    private static void PumpUntil(Func<bool> ready)
    {
        var watch = Stopwatch.StartNew();
        while (!ready() && watch.ElapsedMilliseconds < 12000) { Application.DoEvents(); Thread.Sleep(2); }
        Check(ready(), "Timed out waiting for the console close test worker.");
    }

    private static Process StartWorker(Guid id)
    {
        // STARTF_USESHOWWINDOW/SW_HIDE and CREATE_NEW_CONSOLE give WM_CLOSE
        // a real console host without showing a window or sharing the caller's.
        string exe = Application.ExecutablePath;
        var start = new Startup { Size = Marshal.SizeOf(typeof(Startup)), Flags = 1, ShowWindow = 0 };
        ProcessInfo info;
        if (!CreateProcess(exe, new StringBuilder("\"" + exe + "\" consoletest " + id), IntPtr.Zero, IntPtr.Zero,
            false, 0x10, IntPtr.Zero, null, ref start, out info)) throw new Win32Exception();
        try
        {
            var worker = Process.GetProcessById((int)info.Id);
            worker.EnableRaisingEvents = true; // Retain a process handle for ExitCode after the worker terminates.
            return worker;
        }
        finally { CloseHandle(info.Thread); CloseHandle(info.Process); }
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct Startup
    {
        public int Size;
        public string Reserved, Desktop, Title;
        public int X, Y, Width, Height, CharsX, CharsY, Attributes, Flags;
        public short ShowWindow, ReservedSize;
        public IntPtr ReservedData, Input, Output, Error;
    }
    [StructLayout(LayoutKind.Sequential)]
    private struct ProcessInfo { public IntPtr Process, Thread; public uint Id, ThreadId; }
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool CreateProcess(string exe, StringBuilder args, IntPtr processAttributes, IntPtr threadAttributes,
        bool inherit, uint flags, IntPtr environment, string cwd, ref Startup startup, out ProcessInfo process);
    [DllImport("kernel32.dll")] private static extern bool CloseHandle(IntPtr handle);
    [DllImport("kernel32.dll")] private static extern IntPtr GetConsoleWindow();
    [DllImport("kernel32.dll")] private static extern uint GetConsoleProcessList(uint[] ids, int count);
    [DllImport("kernel32.dll")] private static extern bool GenerateConsoleCtrlEvent(uint signal, uint processGroup);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern IntPtr FindWindow(string name, string title);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string name, string title);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern bool SetProp(IntPtr window, string name, IntPtr value);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern IntPtr GetProp(IntPtr window, string name);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
    [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr window, uint message, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] private static extern int SetWindowRgn(IntPtr window, IntPtr region, bool redraw);
    [DllImport("user32.dll")] private static extern int GetWindowRgn(IntPtr window, IntPtr region);
    [DllImport("gdi32.dll")] private static extern IntPtr CreateRectRgn(int left, int top, int right, int bottom);
    [DllImport("gdi32.dll")] private static extern bool EqualRgn(IntPtr a, IntPtr b);
    [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr handle);
}
