using System;
using System.Diagnostics;
using System.IO;
using System.Security.AccessControl;
using System.Threading;

internal enum ModuleCommand { Start, Reload, Exit }

internal static class ModuleControl
{
    private static readonly TimeSpan Timeout = TimeSpan.FromSeconds(10);

    internal static bool IsRunning(string module)
    {
        Mutex owner;
        if (!Mutex.TryOpenExisting(@"Local\MoreNotes." + module + ".Running", MutexRights.Synchronize, out owner))
            return false;
        owner.Dispose();
        return true;
    }

    internal static bool Stop(string module)
    {
        var elapsed = Stopwatch.StartNew();
        bool signaled = false;
        while (IsRunning(module))
        {
            // The worker creates its owner marker just before its shutdown event.
            EventWaitHandle stop;
            if (!signaled && EventWaitHandle.TryOpenExisting(@"Local\MoreNotes." + module + ".Stop",
                EventWaitHandleRights.Modify, out stop))
            {
                using (stop) signaled = stop.Set();
            }
            if (elapsed.Elapsed >= Timeout) return false;
            Thread.Sleep(100);
        }
        return true;
    }

    internal static void Apply(string module, ModuleCommand command, ProcessStartInfo launch)
    {
        if (command != ModuleCommand.Exit && (launch == null || !File.Exists(launch.FileName)))
            throw new FileNotFoundException("The installed " + module + " executable is missing. Run MoreNotes Setup to repair it.");
        if (command != ModuleCommand.Start && !Stop(module))
            throw new TimeoutException(module + " is still closing. Try again after it finishes.");
        if (command == ModuleCommand.Exit || IsRunning(module)) return;

        using (var process = Process.Start(launch))
        {
            var elapsed = Stopwatch.StartNew();
            while (!IsRunning(module))
            {
                if (process.HasExited)
                    throw new InvalidOperationException(module + " exited during startup (code " + process.ExitCode + ").");
                if (elapsed.Elapsed >= Timeout) throw new TimeoutException(module + " has not finished starting.");
                Thread.Sleep(100);
            }
        }
    }
}
