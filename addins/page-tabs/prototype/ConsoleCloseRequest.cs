using System;
using System.Runtime.InteropServices;
using System.Threading;

// Closing the console gives its processes a few seconds to clean up. WinForms
// and OneNote layout restoration must run on the thread that owns the strip.
internal sealed class ConsoleCloseRequest : IDisposable
{
    private const uint ConsoleClose = 2;
    private readonly object gate = new object();
    private readonly Handler handler;
    private readonly bool registered;
    private volatile bool requested;
    private bool released;

    internal ConsoleCloseRequest()
    {
        handler = OnControl;
        registered = SetConsoleCtrlHandler(handler, true);
    }

    internal bool Requested { get { return requested || (Program.InstalledStop != null && Program.InstalledStop.WaitOne(0)); } }

    private bool OnControl(uint signal)
    {
        // Returning true for Ctrl+C and Ctrl+Break leaves the process running
        // long enough for the same UI-thread exit used by the toolbar.
        if (signal == 0 || signal == 1) { requested = true; return true; }
        if (signal != ConsoleClose) return false;
        lock (gate)
        {
            requested = true;
            // The system terminates the process when this callback returns.
            // Wait for the UI thread to finish releasing the native geometry.
            if (!released) Monitor.Wait(gate, 3000);
        }
        return true;
    }

    public void Dispose()
    {
        lock (gate)
        {
            released = true;
            Monitor.PulseAll(gate);
        }
        if (registered) SetConsoleCtrlHandler(handler, false);
    }

    private delegate bool Handler(uint signal);
    [DllImport("kernel32.dll")] private static extern bool SetConsoleCtrlHandler(Handler handler, bool add);
}
