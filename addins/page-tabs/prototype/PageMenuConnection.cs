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
    private readonly Func<bool> editorAvailable;
    private readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer { Interval = 1000 };
    private const string Registration = @"HKEY_CURRENT_USER\Software\Microsoft\Office\OneNote\AddIns\" + PageMenuCommand.ProgId;
    private const int MonitorInterval = 30000;
    private string loadedSignal, awaitingSignal;
    private bool refreshRegistration, disposed;
    private bool requested;

    internal PageMenuConnection(One.Application app, Func<bool> editorAvailable)
    {
        this.app = app;
        this.editorAvailable = editorAvailable;
        timer.Tick += delegate { Check(); };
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

    private static bool StartupEnabled(object startup)
    {
        return Object.Equals(startup, 2) || Object.Equals(startup, 3);
    }

    internal static bool NeedsConnection(bool connected, object startup, bool requested)
    {
        return !connected && !requested && StartupEnabled(startup);
    }

    private void Check()
    {
        // A modal dialog or a minimized editor can outlast Office startup.
        // Wait without contacting OneNote or using up connection attempts.
        if (disposed || !editorAvailable()) return;
        if (loadedSignal != null && RibbonReady(loadedSignal) != false) return;
        loadedSignal = null;
        timer.Stop(); // COM calls can pump this thread's Windows messages.
        int delay = Connect();
        if (disposed || delay == 0) return;
        timer.Interval = delay;
        timer.Start();
    }

    private int Loaded(string signal)
    {
        loadedSignal = signal;
        awaitingSignal = null;
        requested = false;
        refreshRegistration = false;
        Console.WriteLine("OneNote initialized this build's MoreTabs page menu.");
        return MonitorInterval;
    }

    private int Connect()
    {
        string step = "refresh the registered add-ins";
        COMAddIns entries = null;
        COMAddIn entry = null;
        try
        {
            string signal = Registry.GetValue(Registration, "MoreTabsRibbonSignal", null) as string;
            if (RibbonReady(signal) == true) return Loaded(signal);
            object startup = Registry.GetValue(Registration, "LoadBehavior", null);
            if (!StartupEnabled(startup))
            {
                requested = false;
                awaitingSignal = null;
                return MonitorInterval; // Honor disabled or missing registration.
            }
            // Office can report connected before the ribbon's onLoad callback.
            // Watch for that callback without repeatedly querying the COM collection.
            if (awaitingSignal != null && awaitingSignal == signal) return MonitorInterval;
            entries = app.COMAddIns as COMAddIns;
            if (entries == null) return MonitorInterval;
            // An already running OneNote may not have seen a first-time install.
            if (refreshRegistration) entries.Update();
            step = "find the registered MoreTabs page menu";
            object id = PageMenuCommand.ProgId;
            entry = entries.Item(ref id);
            if (entry == null) return RetryDiscovery();
            refreshRegistration = false;
            step = "check the MoreTabs page menu";
            bool connected = entry.Connect;
            if (!NeedsConnection(connected, startup, requested))
            {
                // A previous build may still own the ribbon after a tray update.
                // Never disconnect it or repeat a load request that Office declined.
                Console.WriteLine(connected ? "OneNote's connected page menu will stay loaded until OneNote exits." :
                    "OneNote left the MoreTabs page menu disconnected. Check File > Options > Add-ins.");
                awaitingSignal = signal;
                return signal == null ? 0 : MonitorInterval;
            }
            step = "connect the MoreTabs page menu";
            if (disposed || !editorAvailable()) return 1000;
            entry.Connect = true;
            requested = true;
            return RibbonReady(signal) == true ? Loaded(signal) : 1000;
        }
        catch (Exception error)
        {
            if (!(error is COMException || error is InvalidCastException || error is ArgumentException || error is IndexOutOfRangeException ||
                error is UnauthorizedAccessException || error is System.Security.SecurityException)) throw;
            if (Program.EditorBusy(error)) return Math.Min(timer.Interval * 2, MonitorInterval);
            if (step == "find the registered MoreTabs page menu" &&
                !(error is UnauthorizedAccessException || error is System.Security.SecurityException)) return RetryDiscovery();
            Console.WriteLine("Could not {0} (0x{1:X8}). {2}", step, error.HResult, error.Message);
            return 0;
        }
        finally
        {
            OfficeReference.Release(entry);
            OfficeReference.Release(entries);
        }
    }

    private int RetryDiscovery()
    {
        int delay = refreshRegistration ? MonitorInterval : 1000;
        refreshRegistration = true;
        return delay;
    }

    public void Dispose() { disposed = true; timer.Dispose(); }
}
