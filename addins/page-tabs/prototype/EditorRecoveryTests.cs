using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using System.Windows.Forms;

internal static class EditorRecoveryTests
{
    private static Process Start(Guid key)
    {
        return Process.Start(new ProcessStartInfo(Application.ExecutablePath, "recoverytest " + key)
            { UseShellExecute = false, CreateNoWindow = true });
    }

    internal static int Wait(Guid key)
    {
        using (var stop = EventWaitHandle.OpenExisting(InstalledEditor.StopPrefix + key))
            return stop.WaitOne(30000) ? 0 : 1;
    }

    internal static void Run()
    {
        var fixture = Guid.NewGuid();
        using (var lifetime = new EventWaitHandle(false, EventResetMode.ManualReset, InstalledEditor.StopPrefix + fixture))
        using (var stop = new EventWaitHandle(false, EventResetMode.ManualReset))
        using (var first = Start(fixture))
        using (var replacement = Start(fixture))
        {
            var a = new IntPtr(11);
            var b = new IntPtr(12);
            var c = new IntPtr(21);
            var d = new IntPtr(22);
            var workers = new Dictionary<IntPtr, Process>();
            var frames = new Dictionary<IntPtr, int> { { a, first.Id } };
            var timer = Stopwatch.StartNew();
            try
            {
                InstalledEditor.Supervise(stop, delegate {
                    if (timer.ElapsedMilliseconds > 15000) throw new TimeoutException("Window recovery did not finish.");
                    if (workers.Count == 1)
                    {
                        frames[b] = first.Id; // New window in the same Office process.
                        frames[c] = replacement.Id; // A second Office process is also running.
                    }
                    else if (workers.Count == 3)
                    {
                        if (workers[c].HasExited) throw new InvalidOperationException("Another process lost its window.");
                        frames.Remove(b);
                        if (workers[b].HasExited)
                        {
                            if (workers[b].ExitCode != 0 || workers[a].HasExited)
                                throw new InvalidOperationException("Closing one window affected a sibling.");
                            first.Kill();
                            first.WaitForExit();
                            frames.Remove(a);
                            frames[d] = replacement.Id;
                        }
                    }
                    else if (workers.Count == 4 && workers[a].HasExited)
                    {
                        if (workers[c].HasExited || workers[d].HasExited)
                            throw new InvalidOperationException("Host recovery retired the wrong workers.");
                        stop.Set();
                    }
                    return frames;
                }, delegate(Process host, IntPtr frame, Guid key) {
                    if (workers.ContainsKey(frame) || frames[frame] != host.Id)
                        throw new InvalidOperationException("Wrong editor or duplicate attachment.");
                    // One worker stuck in Office ignores its private stop event.
                    var worker = Start(frame == a ? fixture : key);
                    var tracked = Process.GetProcessById(worker.Id);
                    tracked.EnableRaisingEvents = true;
                    workers.Add(frame, tracked);
                    return worker;
                });
                if (workers.Count != 4 || !workers[c].HasExited || workers[c].ExitCode != 0 ||
                    !workers[d].HasExited || workers[d].ExitCode != 0 || replacement.HasExited)
                    throw new InvalidOperationException("Tray stop did not release every surviving editor.");
            }
            finally
            {
                lifetime.Set();
                first.WaitForExit(5000);
                replacement.WaitForExit(5000);
                foreach (var worker in workers.Values) worker.Dispose();
            }
        }
        Console.WriteLine("PASS concurrent windows in one and multiple processes, individual close, stalled worker recovery and tray stop.");
    }
}
