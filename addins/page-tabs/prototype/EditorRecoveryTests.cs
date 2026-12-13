using System;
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
            Process stale = null, recovered = null;
            int launched = 0;
            try
            {
                InstalledEditor.Supervise(stop, () => Process.GetProcessById(launched == 0 ? first.Id : replacement.Id),
                    delegate(Process host, Guid key) {
                        launched++;
                        if (launched == 1)
                        {
                            // A worker stuck in Office COM ignores its private stop event.
                            var worker = Start(fixture);
                            stale = Process.GetProcessById(worker.Id);
                            stale.EnableRaisingEvents = true;
                            first.Kill();
                            return worker;
                        }
                        if (launched != 2 || host.Id != replacement.Id || !stale.HasExited)
                            throw new InvalidOperationException("The new editor must receive a fresh worker after the old one retires.");
                        var attached = Start(key);
                        recovered = Process.GetProcessById(attached.Id);
                        recovered.EnableRaisingEvents = true;
                        stop.Set(); // The real tray's stop request must end this session without respawning.
                        return attached;
                    });
                if (launched != 2 || !recovered.HasExited || recovered.ExitCode != 0 || replacement.HasExited)
                    throw new InvalidOperationException("The replacement session did not stop cleanly with its host still running.");
            }
            finally
            {
                lifetime.Set();
                first.WaitForExit(5000);
                replacement.WaitForExit(5000);
                if (stale != null) stale.Dispose();
                if (recovered != null) recovered.Dispose();
            }
        }
        Console.WriteLine("PASS installed supervisor replaces a stranded worker after host termination and honors tray stop on its successor.");
    }
}
