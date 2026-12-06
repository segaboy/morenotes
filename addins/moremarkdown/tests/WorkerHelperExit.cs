using System;
using System.Diagnostics;
using System.IO;
using System.Threading;

internal static class ConnectorFixture
{
    private static int Main(string[] args)
    {
        var dir = AppDomain.CurrentDomain.BaseDirectory;
        if (args.Length == 0)
        {
            bool first;
            using (var owner = new Mutex(false, @"Local\MoreNotes.MoreMarkdown.Test." + new DirectoryInfo(dir).Name + ".Running", out first))
            {
                if (!first) return 1;
                File.WriteAllText(Path.Combine(dir, "worker.pid"), Process.GetCurrentProcess().Id.ToString());
                var timer = Stopwatch.StartNew();
                while (!File.Exists(Path.Combine(dir, "release")) && timer.Elapsed < TimeSpan.FromSeconds(30)) Thread.Sleep(50);
            }
            return 0;
        }
        if (args.Length != 1 || args[0] != "--apply-worker") return 64;
        string module = "MoreMarkdown.Test." + new DirectoryInfo(dir).Name;
        var info = Connect.WorkerLaunch(dir);
        if (File.Exists(Path.Combine(dir, "legacy-launch")))
        {
            info.UseShellExecute = false;
            info.CreateNoWindow = true;
        }
        ModuleControl.Apply(module, ModuleCommand.Start, info);
        Console.WriteLine("worker-confirmed");
        File.WriteAllText(Path.Combine(dir, "connector.pid"), Process.GetCurrentProcess().Id.ToString());
        return 17; // Deliberately non-zero to exercise the exact return-code contract.
    }
}
