using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.Threading;
using System.Windows.Forms;

// Keep the installed lifetime independent of an editor's HWNDs, STA and COM finalizers.
// A replacement OneNote process gets a fresh attachment, even if the old STA stopped pumping.
internal static class InstalledEditor
{
    internal const string StopPrefix = @"Local\MoreNotes.MoreTabs.EditorStop.";

    internal static int Run(EventWaitHandle stop)
    {
        using (var self = Process.GetCurrentProcess())
        {
            return Supervise(stop, () => FindHost(self.SessionId), (host, key) =>
                Process.Start(new ProcessStartInfo(Application.ExecutablePath,
                    String.Format(CultureInfo.InvariantCulture, "--editor-session {0} {1} {2}", self.Id, host.Id, key))
                    { UseShellExecute = false }));
        }
    }

    internal static int Supervise(EventWaitHandle stop, Func<Process> findHost, Func<Process, Guid, Process> startWorker)
    {
        while (!stop.WaitOne(0))
        {
            using (var host = findHost())
            {
                if (host != null)
                {
                    var key = Guid.NewGuid();
                    using (var workerStop = new EventWaitHandle(false, EventResetMode.ManualReset, StopPrefix + key))
                    using (var worker = startWorker(host, key))
                    {
                        Watch(host, worker, workerStop, stop);
                    }
                }
            }
            if (stop.WaitOne(750)) break;
        }
        return 0;
    }

    private static Process FindHost(int session)
    {
        Process selected = null;
        foreach (var candidate in Process.GetProcessesByName("ONENOTE"))
        {
            try
            {
                if (selected == null && candidate.SessionId == session && NativeLayout.HasEditorFrame(candidate.Id))
                {
                    // Retain a handle to this process lifetime, including across PID reuse.
                    candidate.EnableRaisingEvents = true;
                    if (!candidate.HasExited) selected = candidate;
                }
            }
            catch (InvalidOperationException) { } // Office exited during enumeration.
            catch (Win32Exception) { } // Another Windows session or a departing process.
            finally { if (candidate != selected) candidate.Dispose(); }
        }
        return selected;
    }

    private static void Watch(Process host, Process worker, EventWaitHandle workerStop, WaitHandle stop)
    {
        while (!worker.HasExited && !host.HasExited && !stop.WaitOne(200)) { }
        workerStop.Set();
        // While Office is alive the worker must restore its native layout on normal Exit/Reload.
        while (!worker.WaitForExit(250))
        {
            if (!host.HasExited) continue;
            if (!worker.WaitForExit(1500))
            {
                try { worker.Kill(); }
                catch (InvalidOperationException) { } // It finished cleanup in the meantime.
                worker.WaitForExit();
            }
            break;
        }
    }

    internal static int RunWorker(string[] args)
    {
        int parentId, hostId;
        Guid key;
        if (args.Length != 4 || !Int32.TryParse(args[1], out parentId) || !Int32.TryParse(args[2], out hostId) ||
            hostId <= 0 || !Guid.TryParse(args[3], out key)) return 1;
        using (var signal = EventWaitHandle.OpenExisting(StopPrefix + key))
        using (var parent = Process.GetProcessById(parentId))
        {
            Program.InstalledStop = signal;
            // A supervisor normally outlives its worker. Release an orphan if the supervisor itself is terminated.
            parent.Exited += delegate {
                try { signal.Set(); } catch (ObjectDisposedException) { } // The worker already stopped.
            };
            parent.EnableRaisingEvents = true;
            return Program.RunLoop(new[] { "run" }, hostId);
        }
    }
}
