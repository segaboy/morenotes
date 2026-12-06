using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;

internal static class TrayControlTests
{
    // Exercise the control code inside the extracted tray EXE. Unique IPC names keep
    // the fixture independent of the signed-in user's OneNote and MoreTabs processes.
    private static int Main(string[] args)
    {
        if (args[0] == "worker") return Worker(args[1], args[2]);
        var tray = Assembly.LoadFrom(args[0]);
        var control = tray.GetType("ModuleControl", true).GetMethod("Apply", BindingFlags.Static | BindingFlags.NonPublic);
        var commandType = tray.GetType("ModuleCommand", true);
        string module = "TrayTest." + Guid.NewGuid().ToString("N");
        string log = Path.Combine(args[1], module + ".log");
        var launch = new ProcessStartInfo(Assembly.GetExecutingAssembly().Location, "worker " + module + " \"" + log + "\"") {
            UseShellExecute = false, CreateNoWindow = true
        };
        Action<string, ProcessStartInfo> apply = (verb, app) => {
            try { control.Invoke(null, new object[] { module, Enum.Parse(commandType, verb), app }); }
            catch (TargetInvocationException e) { throw e.InnerException; }
        };
        try
        {
            apply("Start", launch);
            apply("Start", launch);
            try { apply("Reload", null); throw new Exception("Reload stopped a worker without a replacement executable."); }
            catch (FileNotFoundException) { }
            apply("Reload", launch);
            apply("Exit", null);
            apply("Exit", null);
            apply("Start", launch);
            File.WriteAllText(log + ".hold", "");
            try { apply("Reload", launch); throw new Exception("Reload started a second worker while shutdown was pending."); }
            catch (TimeoutException) { }
            File.Delete(log + ".hold");
            apply("Exit", null);
            var rows = File.ReadAllLines(log);
            if (rows.Length != 6 || rows[0] != rows[1].Replace("exit ", "start ") ||
                rows[2] != rows[3].Replace("exit ", "start ") || rows[4] != rows[5].Replace("exit ", "start ") ||
                rows.Where((row, i) => i % 2 == 0).Distinct().Count() != 3)
                throw new Exception("Unexpected MoreTabs worker transitions: " + String.Join(", ", rows));
            Console.WriteLine("PASS packaged tray starts, gracefully reloads, exits and starts again; duplicate start, missing executable and stalled shutdown are handled.");
            return 0;
        }
        finally { File.Delete(log + ".hold"); apply("Exit", null); }
    }

    private static int Worker(string module, string log)
    {
        bool first;
        string prefix = @"Local\MoreNotes." + module;
        using (var owner = new Mutex(false, prefix + ".Running", out first))
        {
            if (!first) return 1;
            string pid = Process.GetCurrentProcess().Id.ToString();
            File.AppendAllText(log, "start " + pid + Environment.NewLine);
            // Widen the normal startup interval between the owner marker and stop event.
            Thread.Sleep(200);
            using (var stop = new EventWaitHandle(false, EventResetMode.ManualReset, prefix + ".Stop"))
            {
                if (!stop.WaitOne(TimeSpan.FromSeconds(30))) return 2;
                var timer = Stopwatch.StartNew();
                while (File.Exists(log + ".hold") && timer.Elapsed.TotalSeconds < 20) Thread.Sleep(50);
                Thread.Sleep(150);
            }
            File.AppendAllText(log, "exit " + pid + Environment.NewLine);
        }
        return 0;
    }
}
