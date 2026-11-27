using System;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Threading;
using Microsoft.Win32;
using Microsoft.Office.Core;
using One = Microsoft.Office.Interop.OneNote;

internal sealed class PageMenuConnection : IDisposable
{
    private readonly One.Application app;
    private readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer { Interval = 1000 };
    private const string Registration = @"HKEY_CURRENT_USER\Software\Microsoft\Office\OneNote\AddIns\" + PageMenuCommand.ProgId;
    private int checks;
    private bool requested;

    internal PageMenuConnection(One.Application app)
    {
        this.app = app;
        timer.Tick += delegate { Check(false); };
        // Let the strip paint and OneNote finish initializing its COM add-ins after startup.
        timer.Start();
    }

    internal static bool? RibbonReady(string signal)
    {
        if (String.IsNullOrEmpty(signal)) return null;
        try
        {
            using (var ready = EventWaitHandle.OpenExisting(signal, EventWaitHandleRights.Synchronize))
                return ready.WaitOne(0);
        }
        catch (WaitHandleCannotBeOpenedException) { return false; }
        catch (UnauthorizedAccessException) { return null; }
    }

    internal static bool NeedsConnection(bool connected, bool? ready, object startup, int check, bool requested)
    {
        if (requested) return false;
        // onLoad can arrive after Office reports Connect=true. Give it time before replacing a stale connection.
        if (connected) return ready == false && check >= 3;
        return Object.Equals(startup, 2) || Object.Equals(startup, 3);
    }

    internal string Reconnect()
    {
        checks = 0;
        requested = false;
        return Check(true);
    }

    private string Check(bool force)
    {
        timer.Stop(); // COM calls can pump this thread's Windows messages.
        checks++;
        bool retry;
        string status = Connect(force, out retry);
        if (retry && checks < 8) timer.Start();
        else Console.WriteLine(status);
        return status;
    }

    private string Connect(bool force, out bool retry)
    {
        retry = true;
        string step = "refresh the registered add-ins";
        try
        {
            var entries = app.COMAddIns as COMAddIns;
            if (entries == null) return "OneNote did not expose its COM add-ins collection.";
            entries.Update();
            step = "find the registered MoreTabs page menu";
            object id = PageMenuCommand.ProgId;
            var entry = entries.Item(ref id);
            if (entry == null) return "OneNote could not find the registered MoreTabs page menu.";

            bool connected = entry.Connect;
            string signal = Registry.GetValue(Registration, "MoreTabsRibbonSignal", null) as string;
            bool? ready = RibbonReady(signal);
            object startup = connected || force ? null : Registry.GetValue(Registration, "LoadBehavior", null);
            if (!force && !NeedsConnection(connected, ready, startup, checks, requested))
            {
                if (!connected)
                {
                    retry = requested;
                    return requested ? "OneNote left the MoreTabs page menu disconnected. Check File > Options > Add-ins for disabled items." :
                        "Automatic page menu loading is off. To enable it, choose the gear > Connect OneNote page menu.";
                }
                retry = ready == false;
                if (ready == true) return "OneNote initialized this build's MoreTabs page menu.";
                return retry ? "OneNote reports the page menu connected, but this build's ribbon has not initialized." :
                    "OneNote reports the page menu connected. Its ribbon version could not be verified.";
            }

            step = "connect the MoreTabs page menu";
            if (connected) entry.Connect = false;
            entry.Connect = true;
            requested = true;
            if (entry.Connect && RibbonReady(signal) == true)
            {
                retry = false;
                return "OneNote initialized this build's MoreTabs page menu.";
            }
            return "Asked OneNote to load the MoreTabs page menu. Waiting for this build's ribbon to initialize.";
        }
        catch (Exception error)
        {
            if (!(error is COMException || error is InvalidCastException || error is ArgumentException || error is IndexOutOfRangeException ||
                error is UnauthorizedAccessException || error is System.Security.SecurityException)) throw;
            // During startup OneNote can reject COM calls or omit the add-in from the collection temporarily.
            retry = Program.EditorBusy(error) || step == "find the registered MoreTabs page menu";
            return String.Format("Could not {0} (0x{1:X8}). {2}", step, error.HResult, error.Message);
        }
    }

    public void Dispose() { timer.Dispose(); }
}
