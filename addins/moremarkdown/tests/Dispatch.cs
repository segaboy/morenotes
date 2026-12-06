using System;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using MoreMarkdown;

internal static class DispatchTests
{
    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr CreateDesktop(string name, IntPtr device, IntPtr mode, uint flags, uint access, IntPtr security);
    [DllImport("user32.dll", SetLastError = true)] private static extern bool SetThreadDesktop(IntPtr desktop);
    [StructLayout(LayoutKind.Sequential)]
    private struct ObjectFlags { internal int Inherit, Reserved; internal uint Flags; }
    [DllImport("user32.dll")] private static extern IntPtr GetProcessWindowStation();
    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool GetUserObjectInformation(IntPtr station, int index, ref ObjectFlags flags, int size, out uint required);
    [DllImport("user32.dll")] private static extern bool IsWindowEnabled(IntPtr window);
    [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr window, uint relationship);

    private sealed class TestEditor : Form
    {
        internal bool WasDisabled;
        protected override void WndProc(ref Message message)
        {
            if (message.Msg == 10 && message.WParam == IntPtr.Zero) WasDisabled = true; // WM_ENABLE
            base.WndProc(ref message);
        }
    }

    private static void Check(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }

    // This simulated caller deliberately does not service posted messages.
    private static void Wait(Func<bool> ready, string failure, int timeout = 5000)
    {
        var elapsed = Stopwatch.StartNew();
        while (!ready())
        {
            if (elapsed.ElapsedMilliseconds > timeout) throw new TimeoutException(failure);
            Thread.Sleep(5);
        }
    }

    private static void TestCommands()
    {
        int workerThread = 0, noticeThread = 0, busyCount = 0, failures = 0, duplicates = 0, retried = 0;
        bool sta = false;
        Func<bool> busyDismissed = null, errorDismissed = null;
        int caller = Thread.CurrentThread.ManagedThreadId;
        var frame = new IntPtr(42);
        using (var entered = new ManualResetEvent(false))
        using (var release = new ManualResetEvent(false))
        using (var busy = new ManualResetEvent(false))
        using (var failed = new ManualResetEvent(false))
        using (var dispatcher = new CommandDispatcher(delegate(IntPtr owner, string message, Func<bool> dismissed)
        {
            noticeThread = Thread.CurrentThread.ManagedThreadId;
            if (Thread.CurrentThread.GetApartmentState() != ApartmentState.STA || owner != frame) return;
            if (message.Contains("still processing"))
            {
                busyDismissed = dismissed;
                Interlocked.Increment(ref busyCount);
                busy.Set();
            }
            else if (message == "Selection changed")
            {
                errorDismissed = dismissed;
                Interlocked.Increment(ref failures);
                failed.Set();
            }
        }))
        {
            Check(dispatcher.Queue(frame, delegate
            {
                sta = Thread.CurrentThread.GetApartmentState() == ApartmentState.STA;
                workerThread = Thread.CurrentThread.ManagedThreadId;
                entered.Set();
                if (!release.WaitOne(16000)) throw new TimeoutException("Test did not release work.");
                throw new InvalidOperationException("Selection changed");
            }), "First command was rejected.");
            Wait(() => entered.WaitOne(0), "Worker required the ribbon thread to pump.");
            Check(sta && workerThread != caller, "Office work must run on a separate STA.");

            // A stalled first request gets feedback even without a repeat click.
            Wait(() => busy.WaitOne(0), "A stalled command gave no status.", 12000);
            for (int i = 0; i < 8; i++)
                Check(!dispatcher.Queue(frame, () => Interlocked.Increment(ref duplicates)), "A repeat click was queued.");
            release.Set();
            Wait(() => failed.WaitOne(0), "The failure required the ribbon thread to pump.");
            Check(noticeThread != caller && noticeThread != workerThread, "The worker or callback owns notification delivery.");
            Check(busyCount == 1 && failures == 1 && busyDismissed(), "The pending notice was repeated or never dismissed.");
            Check(dispatcher.Queue(frame, () => Interlocked.Increment(ref retried)), "Failure left the dispatcher stuck.");
            Wait(() => Interlocked.CompareExchange(ref retried, 0, 0) == 1, "Retry did not run.");
            Check(duplicates == 0 && errorDismissed(), "A duplicate ran or the previous error was not dismissed.");
        }
    }

    private static void TestDisconnect()
    {
        int writes = 0, notices = 0;
        using (var entered = new ManualResetEvent(false))
        using (var resume = new ManualResetEvent(false))
        using (var finished = new ManualResetEvent(false))
        using (var busy = new ManualResetEvent(false))
        using (var dispatcher = new CommandDispatcher(delegate(IntPtr owner, string message, Func<bool> dismissed)
        {
            Interlocked.Increment(ref notices);
            busy.Set();
        }))
        {
            Check(dispatcher.Queue(IntPtr.Zero, delegate
            {
                entered.Set();
                try
                {
                    if (!resume.WaitOne(5000)) throw new TimeoutException();
                    dispatcher.VerifyConnected();
                    Interlocked.Increment(ref writes);
                }
                finally { finished.Set(); }
            }), "Disconnect test command was rejected.");
            Wait(() => entered.WaitOne(0), "Disconnect test worker did not start.");
            Check(!dispatcher.Queue(IntPtr.Zero, () => Interlocked.Increment(ref writes)), "Second command should be declined.");
            Wait(() => busy.WaitOne(0), "Busy feedback required a second pump.");
            dispatcher.Dispose();
            Check(!dispatcher.Queue(IntPtr.Zero, () => Interlocked.Increment(ref writes)), "Disconnected dispatcher accepted work.");
            resume.Set();
            Wait(() => finished.WaitOne(0), "Disconnect blocked the worker.");
            Check(writes == 0 && notices == 1, "Disconnected worker wrote or produced an extra notice.");
        }
    }

    private static void TestNoticeWindow()
    {
        // A new STA starts on its process desktop. Move the notification STA
        // itself to a private desktop before creating any controls. Never switch
        // the interactive desktop or show an error to the actual user.
        IntPtr desktop = CreateDesktop("MoreMarkdownTest" + Guid.NewGuid().ToString("N"),
            IntPtr.Zero, IntPtr.Zero, 0, 0x00C7, IntPtr.Zero);
        var flags = new ObjectFlags();
        uint required;
        bool noninteractive = GetUserObjectInformation(GetProcessWindowStation(), 1, ref flags,
            Marshal.SizeOf(typeof(ObjectFlags)), out required) && (flags.Flags & 1) == 0; // WSF_VISIBLE
        if (desktop == IntPtr.Zero && !noninteractive) { Console.WriteLine("SKIP modeless window: could not isolate the test."); return; }
        string result = null;
        int caller = Thread.CurrentThread.ManagedThreadId;
        using (var done = new ManualResetEvent(false))
        using (var dispatcher = new CommandDispatcher(delegate(IntPtr ignored, string message, Func<bool> dismissed)
        {
            try
            {
                if ((desktop == IntPtr.Zero || !SetThreadDesktop(desktop)) && !noninteractive)
                { result = "SKIP modeless window: private desktop could not be selected."; return; }
                using (var editor = new TestEditor())
                using (var probe = new System.Windows.Forms.Timer { Interval = 50 })
                {
                    editor.Show();
                    var elapsed = Stopwatch.StartNew();
                    probe.Tick += delegate
                    {
                        var form = Application.OpenForms.Cast<Form>().FirstOrDefault(f => f.Text == "MoreMarkdown" && f.Visible);
                        if (form == null) return;
                        bool valid = Thread.CurrentThread.ManagedThreadId != caller && !form.Modal && !editor.WasDisabled &&
                            IsWindowEnabled(editor.Handle) && GetWindow(form.Handle, 4) == editor.Handle;
                        result = valid ? "PASS modeless notice on its own pumping STA; editor remains enabled." : "FAIL wrong notice owner, apartment or modality.";
                    };
                    probe.Start();
                    CommandDispatcher.ShowNotice(editor.Handle, message, () => dismissed() || result != null || elapsed.ElapsedMilliseconds > 3500);
                }
            }
            catch (Exception e) { result = "FAIL modeless notice: " + e.Message; }
            finally { done.Set(); }
        }))
        {
            dispatcher.Queue(IntPtr.Zero, delegate { throw new InvalidOperationException("Selection changed"); });
            Wait(() => done.WaitOne(0), "Notice thread did not complete.");
            Check(result != null && !result.StartsWith("FAIL"), result ?? "Notice did not become visible.");
            Console.WriteLine(result);
        }
    }

    [STAThread]
    private static int Main()
    {
        try
        {
            TestCommands();
            TestDisconnect();
            Console.WriteLine("PASS independent STA dispatch, stalled-work status, busy deduplication, failure, retry, and disconnect without pumping the caller.");
            TestNoticeWindow();
            return 0;
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
    }
}
