using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using System.Threading;
using Extensibility;
using MoreMarkdown;
using MoreMarkdown.Bridge;

internal static class WorkerUpdate
{
    private static void Check(bool pass, string failure)
    {
        if (!pass) throw new InvalidOperationException(failure);
    }

    private static string Hash(string path)
    {
        using (var stream = File.OpenRead(path))
        using (var sha = SHA256.Create()) return BitConverter.ToString(sha.ComputeHash(stream));
    }

    private static ProcessStartInfo Launch(string path, string id)
    {
        return new ProcessStartInfo(path, "--test " + id)
        {
            WorkingDirectory = Path.GetDirectoryName(path),
            UseShellExecute = false, CreateNoWindow = true, WindowStyle = ProcessWindowStyle.Hidden
        };
    }

    // Capture only synthetic editor state, then send the invocation through the real
    // stable bridge's callback thread, wire format, IPC channel, and worker listener.
    private sealed class Editor : IDisposable
    {
        private readonly ManualResetEvent finished = new ManualResetEvent(false);
        private readonly NativeBridge bridge;
        private readonly string module;
        private IntPtr frame;
        private uint sequence;
        private WorkerReceipt result;
        private string failure;

        internal Editor(string module)
        {
            this.module = module;
            bridge = new NativeBridge(Capture, delegate(IntPtr owner, string message, Func<bool> closed)
            {
                failure = message;
                finished.Set();
            });
        }

        private Action Capture(string action, bool tab, out IntPtr owner)
        {
            owner = frame;
            var snapshot = new Invocation(frame, sequence);
            return delegate
            {
                result = CommandChannel.Exchange(module, action, tab, snapshot);
                finished.Set();
            };
        }

        internal WorkerReceipt Paste(int hwnd, uint clipboard)
        {
            frame = new IntPtr(hwnd);
            sequence = clipboard;
            result = null;
            failure = null;
            finished.Reset();
            bridge.PasteMarkdown(null);
            Check(finished.WaitOne(5000), "Timed out waiting for the ribbon callback.");
            Check(failure == null, "The bridge reported: " + failure);
            Check(result != null && result.Frame == hwnd && result.ClipboardSequence == clipboard &&
                result.ActionCode == 1 && !result.PageTab, "The worker received the wrong invocation.");
            return result;
        }

        public void Dispose()
        {
            Array args = null;
            bridge.OnDisconnection(ext_DisconnectMode.ext_dm_UserClosed, ref args);
            finished.Dispose();
        }
    }

    private static int Main(string[] args)
    {
        try
        {
            if (args.Length != 4) throw new ArgumentException("Expected A and B worker paths and matching engine MVIDs.");
            Run(args[0], args[1], new Guid(args[2]), new Guid(args[3]));
            return 0;
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
    }

    private static void Run(string workerA, string workerB, Guid expectedA, Guid expectedB)
    {
        Check(expectedA != expectedB, "A and B must be independent engine builds.");
        string id = Guid.NewGuid().ToString("N"), otherId = Guid.NewGuid().ToString("N");
        string module = CommandChannel.TestModule(id), other = CommandChannel.TestModule(otherId);
        ProcessStartInfo a = Launch(workerA, id), b = Launch(workerB, id);
        var assembly = typeof(NativeBridge).Assembly;
        Guid bridgeId = assembly.ManifestModule.ModuleVersionId;
        string bridgeHash = Hash(assembly.Location);
        using (var editor = new Editor(module))
        {
            try
            {
                ModuleControl.Apply(other, ModuleCommand.Start, Launch(workerA, otherId));
                var neighbor = CommandChannel.Exchange(other, "Probe", false, new Invocation(IntPtr.Zero, 0));
                ModuleControl.Apply(module, ModuleCommand.Start, a);
                var first = editor.Paste(0x5a10, 1003);
                Check(first.Engine == expectedA, "The first paste reached a different engine build.");

                // A repeated Start can be issued by a tray and installer at the same time.
                ModuleControl.Apply(module, ModuleCommand.Start, b);
                var stillA = CommandChannel.Exchange(module, "Probe", false, new Invocation(IntPtr.Zero, 0));
                Check(stillA.ProcessId == first.ProcessId && stillA.Engine == expectedA, "Duplicate Start replaced worker A.");

                // If staging failed to produce an executable, the still-usable current worker must survive.
                bool refused = false;
                string missing = Path.Combine(Path.GetDirectoryName(workerB), "missing-worker.exe");
                try { ModuleControl.Apply(module, ModuleCommand.Reload, Launch(missing, id)); }
                catch (FileNotFoundException) { refused = true; }
                Check(refused, "Reload accepted an incomplete stage.");
                var retained = CommandChannel.Exchange(module, "Probe", false, new Invocation(IntPtr.Zero, 0));
                Check(retained.ProcessId == first.ProcessId && retained.Engine == expectedA, "Incomplete stage stopped A.");

                ModuleControl.Apply(module, ModuleCommand.Reload, b);
                var replacement = editor.Paste(0x6b20, 2279);
                Check(replacement.Engine == expectedB && replacement.ProcessId != first.ProcessId,
                    "Reload did not replace worker A with worker B.");
                Check(bridgeId == typeof(NativeBridge).Assembly.ManifestModule.ModuleVersionId &&
                    Hash(assembly.Location) == bridgeHash, "The loaded bridge changed during the update.");
                foreach (var loaded in AppDomain.CurrentDomain.GetAssemblies())
                    Check(loaded.GetName().Name != "MoreMarkdown", "The engine leaked into the bridge host.");
                ModuleControl.Apply(module, ModuleCommand.Exit, null);
                Check(!ModuleControl.IsRunning(module), "The tested worker is still running.");
                var stillOther = CommandChannel.Exchange(other, "Probe", false, new Invocation(IntPtr.Zero, 0));
                Check(stillOther.ProcessId == neighbor.ProcessId && stillOther.Engine == expectedA,
                    "Stopping the test worker interrupted a different module.");
                Console.WriteLine("PASS one loaded bridge {0} SHA256 {1}", bridgeId, bridgeHash.Replace("-", ""));
                Console.WriteLine("PASS A PID {0} engine {1} -> B PID {2} engine {3}", first.ProcessId, first.Engine,
                    replacement.ProcessId, replacement.Engine);
                Console.WriteLine("PASS both actual callback receipts contained the expected action, editor HWND and clipboard sequence.");
                Console.WriteLine("PASS duplicate Start and incomplete stage retained A; a separate private worker survived Reload and Exit.");
            }
            finally
            {
                try { Check(ModuleControl.Stop(module), "Private test worker did not stop."); }
                finally { Check(ModuleControl.Stop(other), "Private neighbor worker did not stop."); }
            }
        }
    }
}
