using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Threading;
using Microsoft.Office.Core;
using One = Microsoft.Office.Interop.OneNote;

internal static class Connect
{
    private const string Target = "MoreNotes.MoreMarkdown.Bridge";
    private const string TargetClass = "A94B2DB8-A833-4050-9EFB-FF336A6FE8BC";
    private const string Module = "MoreMarkdown";
    private const string Retired2 = "MoreNotes.MoreMarkdown.2";
    private const string Retired2Class = "6BD4AE32-0883-4DE4-9D73-A74656A05179";
    private const string Retired1 = "MoreNotes.MoreMarkdown";
    private const string Retired1Class = "07D17A25-40F7-40B8-AF63-22C5F1AEB7BD";

    [DllImport("user32.dll")] private static extern bool IsWindowEnabled(IntPtr handle);
    [DllImport("user32.dll")] private static extern IntPtr GetLastActivePopup(IntPtr handle);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr handle);

    // Never start OneNote merely to discover its add-ins. An open Options dialog
    // can also hold an automation call until the dialog closes.
    private static int CheckEditor()
    {
        int session;
        using (var self = Process.GetCurrentProcess()) session = self.SessionId;
        bool found = false, modal = false;
        var editors = Process.GetProcessesByName("ONENOTE");
        try
        {
            foreach (var editor in editors)
            {
                if (editor.SessionId != session) continue;
                found = true;
                var frame = editor.MainWindowHandle;
                if (frame == IntPtr.Zero || IsWindowEnabled(frame)) continue;
                var popup = GetLastActivePopup(frame);
                if (popup != frame && IsWindowVisible(popup)) modal = true;
            }
        }
        finally { foreach (var editor in editors) editor.Dispose(); }
        if (!found)
        {
            Console.WriteLine("stage=host status=not-running. Start desktop OneNote in this Windows session.");
            return 2;
        }
        if (modal)
        {
            Console.WriteLine("stage=host status=modal. Close the open OneNote dialog and retry.");
            return 5;
        }
        return 0;
    }

    private static COMAddIn Find(COMAddIns entries, string progId)
    {
        object key = progId;
        try { return entries.Item(ref key); }
        catch (ArgumentException) { return null; } // Unknown ProgID yields E_INVALIDARG on some builds.
        catch (IndexOutOfRangeException) { return null; }
        catch (COMException e)
        {
            uint hr = unchecked((uint)e.HResult);
            if (hr == 0x8002000B || hr == 0x800A0009 || hr == 0x80070057) return null;
            throw;
        }
    }

    private static void Release(object value)
    {
        if (value != null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);
    }

    internal static bool OwnsClass(string progId, string classId, string expectedProg, string expectedClass)
    {
        Guid guid;
        return String.Equals(progId, expectedProg, StringComparison.OrdinalIgnoreCase) &&
            Guid.TryParse(classId, out guid) && guid == new Guid(expectedClass);
    }

    private static int DisconnectRetired(COMAddIns entries, string progId, string classId)
    {
        COMAddIn old = null;
        try
        {
            old = Find(entries, progId);
            if (old == null || !OwnsClass(old.ProgId, old.Guid, progId, classId) || !old.Connect) return 0;
            old.Connect = false;
            bool connected = old.Connect;
            Console.WriteLine("stage=retire target={0} status={1}", progId, connected ? "still-connected" : "disconnected");
            return connected ? 4 : 0;
        }
        finally { Release(old); }
    }

    internal static int VerifyThenRetire(string[] owned, Func<int> verify, Func<string, string, int> retire)
    {
        int result = verify();
        if (result == 0 && Array.IndexOf(owned, Retired2) >= 0) result = retire(Retired2, Retired2Class);
        if (result == 0 && Array.IndexOf(owned, Retired1) >= 0) result = retire(Retired1, Retired1Class);
        return result;
    }

    internal static string ObserveRibbon(string name, int timeout)
    {
        var elapsed = Stopwatch.StartNew();
        do
        {
            try
            {
                using (var signal = EventWaitHandle.OpenExisting(name, EventWaitHandleRights.Synchronize))
                    return signal.WaitOne(Math.Max(0, timeout - (int)elapsed.ElapsedMilliseconds)) ? "confirmed" : "unobserved";
            }
            catch (WaitHandleCannotBeOpenedException) { }
            catch (UnauthorizedAccessException) { return "access-denied"; }
            if (elapsed.ElapsedMilliseconds < timeout) Thread.Sleep(75);
        } while (elapsed.ElapsedMilliseconds < timeout);
        return "unobserved";
    }

    // Read exact package bytes without locking the install path or unifying two
    // builds by display name. Only inspect metadata; do not instantiate attributes.
    private static Guid ReadBuild(string path)
    {
        return Assembly.Load(File.ReadAllBytes(path)).ManifestModule.ModuleVersionId;
    }

    internal static int ReportRibbon(string assemblyPath, bool wait)
    {
        try
        {
            var assembly = Assembly.Load(File.ReadAllBytes(assemblyPath));
            var build = assembly.ManifestModule.ModuleVersionId;
            string protocol = null;
            foreach (var attr in CustomAttributeData.GetCustomAttributes(assembly))
            {
                if (attr.AttributeType.FullName != "System.Reflection.AssemblyInformationalVersionAttribute") continue;
                string value = attr.ConstructorArguments[0].Value as string;
                Guid digest;
                if (value != null && value.StartsWith("1.", StringComparison.Ordinal) &&
                    Guid.TryParseExact(value.Substring(2), "N", out digest)) protocol = value;
            }
            int timeout = wait ? 6000 : 0;
            var elapsed = Stopwatch.StartNew();
            string exact, compatible;
            do
            {
                exact = ObserveRibbon(@"Local\MoreNotes.MoreMarkdown.Bridge.Ribbon." + build.ToString("N"), 0);
                if (exact == "confirmed")
                {
                    Console.WriteLine("stage=ribbon status=confirmed build={0:N}", build);
                    return 0;
                }
                compatible = protocol == null ? "unobserved" :
                    ObserveRibbon(@"Local\MoreNotes.MoreMarkdown.Bridge.Protocol." + protocol, 0);
                if (compatible == "confirmed")
                {
                    Console.WriteLine("stage=ribbon status=compatible-protocol expected-build={0:N} protocol={1}", build, protocol);
                    return 0;
                }
                if (elapsed.ElapsedMilliseconds < timeout) Thread.Sleep(75);
            } while (elapsed.ElapsedMilliseconds < timeout);
            string state = exact == "access-denied" || compatible == "access-denied" ? "access-denied" : "unobserved";
            Console.WriteLine("stage=ribbon status={0} build={1:N}", state, build);
            return 8;
        }
        catch (Exception e)
        {
            Console.Error.WriteLine("stage=ribbon status=unavailable HRESULT=0x{0:X8} {1}", e.HResult, e.Message);
            return 8;
        }
    }

    internal static int ReportPaste(string assemblyPath)
    {
        return ReportReceipt(assemblyPath, "paste", @"Local\MoreNotes.MoreMarkdown.Paste.", 0, 9);
    }

    private static int ReportReceipt(string path, string phase, string prefix, int timeout, int missing)
    {
        try
        {
            Guid build = ReadBuild(path);
            string state = ObserveRibbon(prefix + build.ToString("N"), timeout);
            Console.WriteLine("stage={0} status={1} build={2:N}", phase, state, build);
            if (phase == "paste" && state == "confirmed")
                Console.WriteLine(MoreMarkdown.PasteProgress.Read(build) ?? "phase=unavailable");
            return state == "confirmed" ? 0 : missing;
        }
        catch (Exception e)
        {
            Console.Error.WriteLine("stage={0} status=unavailable HRESULT=0x{1:X8} {2}", phase, e.HResult, e.Message);
            return missing;
        }
    }

    internal static int ManageWorker(string mode, Func<bool> running, Func<int, string> receipt, Action<ModuleCommand> apply)
    {
        if (mode == "--stop-worker")
        {
            apply(ModuleCommand.Exit);
            bool stopped = !running();
            Console.WriteLine("stage=worker status={0}", stopped ? "stopped" : "still-running");
            return stopped ? 0 : 10;
        }

        bool active = running();
        string state = active ? receipt(mode == "--apply-worker" ? 1000 : 0) : "not-running";
        if (mode == "--worker-status" || (mode == "--apply-worker" && state == "confirmed"))
        {
            Console.WriteLine("stage=worker status={0}", state);
            return state == "confirmed" ? 0 : 10;
        }
        if (state == "access-denied")
        {
            Console.Error.WriteLine("stage=worker status=access-denied");
            return 10;
        }
        apply(active ? ModuleCommand.Reload : ModuleCommand.Start);
        state = receipt(6000);
        if (state == "confirmed" && !running()) state = "not-running";
        Console.WriteLine("stage=worker status={0}", state);
        return state == "confirmed" ? 0 : 10;
    }

    internal static ProcessStartInfo WorkerLaunch(string directory)
    {
        // The worker outlives this console helper. Shell activation keeps it from
        // inheriting the installer's output pipes and holding their readers open.
        return new ProcessStartInfo(Path.Combine(directory, "MoreMarkdown.Worker.exe"))
        { UseShellExecute = true, WindowStyle = ProcessWindowStyle.Hidden, WorkingDirectory = directory };
    }

    private static int WorkerCommand(string mode, string directory, string enginePath)
    {
        try
        {
            Guid build = mode == "--stop-worker" ? Guid.Empty : ReadBuild(enginePath);
            if (build != Guid.Empty) Console.WriteLine("stage=worker expected-build={0:N}", build);
            string name = @"Local\MoreNotes.MoreMarkdown.Worker." + build.ToString("N");
            Func<bool> running = () => ModuleControl.IsRunning(Module);
            Func<int, string> receipt = wait => ObserveRibbon(name, wait);
            Action<ModuleCommand> apply = command => ModuleControl.Apply(Module, command, command == ModuleCommand.Exit
                ? null : WorkerLaunch(directory));
            if (mode == "--worker-status") return ManageWorker(mode, running, receipt, apply);
            // Concurrent setup/reload invocations may select the same new worker.
            // Recheck under the gate so the second operation sees the first one's result.
            using (var gate = new Mutex(false, @"Local\MoreNotes.MoreMarkdown.WorkerControl"))
            {
                bool held;
                try { held = gate.WaitOne(30000); } catch (AbandonedMutexException) { held = true; }
                if (!held) throw new TimeoutException("Another MoreMarkdown worker operation is still running.");
                try { return ManageWorker(mode, running, receipt, apply); }
                finally { gate.ReleaseMutex(); }
            }
        }
        catch (Exception e)
        {
            Console.Error.WriteLine("stage=worker status=failed HRESULT=0x{0:X8} {1}", e.HResult, e.Message);
            return 10;
        }
    }

    // The installer checks full registry ownership, including the codebase, for
    // each candidate. COM can independently confirm its runtime ProgID/CLSID.
    internal static string[] RetirementTargets(string[] args)
    {
        if (args.Length == 0 || args[0] != "--connect-and-retire") return new string[0];
        if (args.Length < 3 || args.Length > 4) return null;
        string[] owned = new string[args.Length - 2];
        for (int i = 2; i < args.Length; i++)
        {
            string id = args[i];
            if ((id != Retired2 && id != Retired1) || Array.IndexOf(owned, id) >= 0) return null;
            owned[i - 2] = id;
        }
        return owned;
    }

    [STAThread]
    internal static int Main(string[] args)
    {
        string directory = AppDomain.CurrentDomain.BaseDirectory;
        string enginePath = Path.Combine(directory, "MoreMarkdown.dll");
        string bridgePath = Path.Combine(directory, "MoreMarkdown.Bridge.dll");
        string mode = args.Length == 0 ? "--connect" : args[0];
        if (args.Length == 1)
        {
            if (mode == "--last-paste") return ReportPaste(enginePath);
            if (mode == "--apply-worker" || mode == "--reload-worker" || mode == "--stop-worker" || mode == "--worker-status")
                return WorkerCommand(mode, directory, enginePath);
        }
        string[] owned = RetirementTargets(args);
        bool request = mode == "--connect" || mode == "--connect-and-retire";
        if (owned == null || args.Length > 2 + owned.Length || (!request && mode != "--status"))
        {
            Console.Error.WriteLine("Usage: MoreMarkdown.Connect.exe --status|--connect [registered-bridge-dll], --connect-and-retire registered-bridge-dll owned-legacy-prog-id [owned-legacy-prog-id], or --last-paste|--worker-status|--apply-worker|--reload-worker|--stop-worker");
            return 64;
        }
        if (args.Length >= 2)
        {
            if (!Path.IsPathRooted(args[1]) ||
                !String.Equals(Path.GetFileName(args[1]), "MoreMarkdown.Bridge.dll", StringComparison.OrdinalIgnoreCase))
            {
                Console.Error.WriteLine("Expected the absolute path of the registered MoreMarkdown.Bridge.dll.");
                return 64;
            }
            bridgePath = args[1];
        }
        return ConnectWhenNeeded(request, owned, () => ReportRibbon(bridgePath, false),
            targets => ConnectOffice(request, bridgePath, targets));
    }

    internal static int ConnectWhenNeeded(bool request, string[] owned, Func<int> ready, Func<string[], int> contactOffice)
    {
        // A worker-only update cannot change a healthy ribbon. Only explicit
        // migration needs Office to retire the previous COM registrations.
        if (request && owned.Length == 0 && ready() == 0) return 0;
        return contactOffice(owned);
    }

    private static int ConnectOffice(bool request, string bridgePath, string[] owned)
    {
        One.Application app = null;
        COMAddIns entries = null;
        COMAddIn target = null;
        string stage = "host";
        try
        {
            int host = CheckEditor();
            if (host != 0) return host;
            stage = "activate-onenote";
            app = new One.Application();
            stage = "get-add-ins";
            entries = (COMAddIns)app.COMAddIns;
            stage = "discover";
            target = Find(entries, Target);
            if (target == null && request)
            {
                stage = "refresh";
                entries.Update();
                stage = "discover";
                target = Find(entries, Target);
            }
            if (target == null)
            {
                Console.WriteLine("stage=discover status=absent target={0}", Target);
                return 3;
            }
            if (!OwnsClass(target.ProgId, target.Guid, Target, TargetClass))
            {
                Console.Error.WriteLine("stage=discover status=unexpected-identity target={0}", Target);
                return 6;
            }
            stage = "read-connection";
            if (!target.Connect)
            {
                if (!request) { Console.WriteLine("stage=connect status=disconnected"); return 7; }
                stage = "connect";
                target.Connect = true;
                if (!target.Connect) { Console.WriteLine("stage=connect status=declined"); return 4; }
            }
            Console.WriteLine("stage=connect status=connected target={0}", Target);
            stage = "verify-ribbon";
            return VerifyThenRetire(owned, () => ReportRibbon(bridgePath, request),
                (id, clsid) => { stage = "retire"; return DisconnectRetired(entries, id, clsid); });
        }
        catch (Exception e)
        {
            int code = FailureCode(stage, e.HResult);
            string outcome = code == 5 ? "busy-or-modal" : code == 4 ? "declined" : "activation-or-automation-failed";
            Console.Error.WriteLine("stage={0} status={1} HRESULT=0x{2:X8} {3}", stage, outcome, e.HResult, e.Message);
            return code;
        }
        finally { Release(target); Release(entries); Release(app); }
    }

    internal static int FailureCode(string stage, int hresult)
    {
        switch (unchecked((uint)hresult))
        {
            case 0x80010001: // RPC_E_CALL_REJECTED
            case 0x8001010A: // RPC_E_SERVERCALL_RETRYLATER
                return 5;
            case 0x80040154: // REGDB_E_CLASSNOTREG
            case 0x80040111: // CLASS_E_CLASSNOTAVAILABLE
            case 0x80080005: // CO_E_SERVER_EXEC_FAILURE
            case 0x80010108: // RPC_E_DISCONNECTED
            case 0x800706BA: // RPC_S_SERVER_UNAVAILABLE
                return 6;
            default: return stage == "connect" ? 4 : 6;
        }
    }
}
