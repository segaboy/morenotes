using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.Threading;
using System.Windows.Forms;

// Office can host several independent editors in one process. Each frame gets its
// own STA, raw input registration, DPI context and automation binding. The owner
// keeps polling even when one of those editors is blocked in an Office call.
internal static class InstalledEditor
{
    internal const string StopPrefix = @"Local\MoreNotes.MoreTabs.EditorStop.";
    internal const int ExitAll = 11; // Close prototype, distinct from losing a frame.
    private const int ScanMilliseconds = 100;

    internal static int Run(EventWaitHandle stop, ConsoleCloseRequest console = null)
    {
        using (var self = Process.GetCurrentProcess())
        {
            return Supervise(stop, NativeLayout.FindEditorFrames, (host, frame, key) => {
                if (host.SessionId != self.SessionId || !String.Equals(host.ProcessName, "ONENOTE", StringComparison.OrdinalIgnoreCase))
                    return null;
                return Process.Start(new ProcessStartInfo(Application.ExecutablePath,
                    String.Format(CultureInfo.InvariantCulture, "--editor-session {0} {1} {2} {3}", self.Id, host.Id, frame.ToInt64(), key))
                    { UseShellExecute = false, CreateNoWindow = true });
            }, console);
        }
    }

    private sealed class Session : IDisposable
    {
        internal Process Host, Worker;
        internal EventWaitHandle Stop;
        internal long LostHostAt = -1;
        internal long Started;

        internal void Retire(long now)
        {
            Stop.Set();
            // Never kill a worker while its host is alive. It must restore that
            // editor's native layout before exit, including on a tray reload.
            if (!Host.HasExited) return;
            if (LostHostAt < 0) LostHostAt = now;
            if (now - LostHostAt < 1500) return;
            try { Worker.Kill(); }
            catch (InvalidOperationException) { } // It finished cleanup in the meantime.
        }

        public void Dispose()
        {
            if (Worker != null) Worker.Dispose();
            if (Stop != null) Stop.Dispose();
            if (Host != null) Host.Dispose();
        }
    }

    private static Session Start(int pid, IntPtr frame, Func<Process, IntPtr, Guid, Process> startWorker, long now)
    {
        var session = new Session { Started = now };
        try
        {
            session.Host = Process.GetProcessById(pid);
            // Retain a handle to this Office lifetime, even across PID reuse.
            session.Host.EnableRaisingEvents = true;
            if (session.Host.HasExited) return null;
            var key = Guid.NewGuid();
            session.Stop = new EventWaitHandle(false, EventResetMode.ManualReset, StopPrefix + key);
            session.Worker = startWorker(session.Host, frame, key);
            return session.Worker == null ? null : session;
        }
        catch (ArgumentException) { return null; } // Exited before GetProcessById.
        catch (InvalidOperationException) { return null; }
        catch (Win32Exception) { return null; }
        finally { if (session.Worker == null) session.Dispose(); }
    }

    internal static int Supervise(EventWaitHandle stop, Func<ICollection<IntPtr>, Dictionary<IntPtr, int>> findFrames,
        Func<Process, IntPtr, Guid, Process> startWorker, ConsoleCloseRequest console = null)
    {
        var running = new Dictionary<IntPtr, Session>();
        var retry = new Dictionary<IntPtr, long>();
        var clock = Stopwatch.StartNew();
        try
        {
            while (!stop.WaitOne(0) && (console == null || !console.Requested))
            {
                long now = clock.ElapsedMilliseconds;
                var frames = findFrames(running.Keys);
                foreach (var frame in new List<IntPtr>(running.Keys))
                {
                    var s = running[frame];
                    int pid;
                    if (s.Worker.HasExited)
                    {
                        if (s.Worker.ExitCode == ExitAll) return 0;
                        if (s.Worker.ExitCode != 0 && !s.Host.HasExited)
                            retry[frame] = Math.Max(now, s.Started + 1500);
                        running.Remove(frame);
                        s.Dispose();
                    }
                    else if (s.Host.HasExited || !frames.TryGetValue(frame, out pid) || s.Host.Id != pid)
                        s.Retire(now);
                }
                foreach (var key in new List<IntPtr>(retry.Keys))
                    if (retry[key] <= now || !frames.ContainsKey(key)) retry.Remove(key);
                foreach (var pair in frames)
                {
                    if (stop.WaitOne(0)) break;
                    if (running.ContainsKey(pair.Key) || retry.ContainsKey(pair.Key)) continue;
                    var session = Start(pair.Value, pair.Key, startWorker, now);
                    if (session != null) running.Add(pair.Key, session);
                    else retry[pair.Key] = now + 1500;
                }
                if (stop.WaitOne(ScanMilliseconds)) break;
            }
        }
        finally
        {
            // Signal everyone before waiting for any one editor to release its row.
            foreach (var s in running.Values) s.Stop.Set();
            foreach (var s in running.Values)
            {
                using (s)
                    while (!s.Worker.WaitForExit(100)) s.Retire(clock.ElapsedMilliseconds);
            }
        }
        return 0;
    }

    internal static int RunWorker(string[] args)
    {
        int parentId, hostId;
        long frame;
        Guid key;
        if (args.Length != 5 || !Int32.TryParse(args[1], out parentId) || !Int32.TryParse(args[2], out hostId) ||
            hostId <= 0 || !Int64.TryParse(args[3], out frame) || frame == 0 || !Guid.TryParse(args[4], out key)) return 1;
        using (var signal = EventWaitHandle.OpenExisting(StopPrefix + key))
        using (var parent = Process.GetProcessById(parentId))
        {
            Program.InstalledStop = signal;
            parent.Exited += delegate {
                try { signal.Set(); } catch (ObjectDisposedException) { }
            };
            parent.EnableRaisingEvents = true;
            return Program.RunLoop(new[] { "run", args[3] }, hostId);
        }
    }
}
