using System;
using System.Diagnostics;
using System.IO;

using System.Threading;
using System.Windows.Forms;

namespace MoreMarkdown
{
    internal sealed class Worker
    {
        private readonly string module;
        private readonly EventWaitHandle stop;
        private readonly CommandHost engine;
        private readonly Guid build = typeof(CommandHost).Assembly.ManifestModule.ModuleVersionId;
        private readonly int pid;
        private readonly object gate = new object();
        private bool closing;
        private int fault;

        private Worker(string module, EventWaitHandle stop)
        {
            this.module = module;
            this.stop = stop;
            using (var process = Process.GetCurrentProcess()) pid = process.Id;
            // A private instance exercises the real IPC, pump and lifecycle while accepting
            // synthetic editor handles. Only the production endpoint can invoke OneNote.
            if (module == CommandChannel.Production) engine = new CommandHost();
        }

        private bool Accept(string action, bool pageTab, Invocation click)
        {
            lock (gate)
            {
                if (closing || stop.WaitOne(0)) return false;
                if (action != "Probe" && engine != null) engine.DispatchRequest(action, pageTab, click);
                return true;
            }
        }

        private void Serve(CommandChannel.Endpoint endpoint)
        {
            try
            {
                while (endpoint.WaitRequest(stop)) endpoint.Receive(build, pid, Accept);
            }
            catch (Exception)
            {
                Interlocked.Exchange(ref fault, 1);
                stop.Set();
            }
        }
        private int Run()
        {
            string readyName = @"Local\MoreNotes." + module + ".Worker." + build.ToString("N");
            using (var ready = new EventWaitHandle(false, EventResetMode.ManualReset, readyName))
            using (var timer = new System.Windows.Forms.Timer { Interval = 100 })
            using (var context = new ApplicationContext())
            {
                var first = new CommandChannel.Endpoint(module, true);
                var listener = new Thread((ThreadStart)delegate { Serve(first); }) { IsBackground = true };
                try
                {
                    listener.Start();
                    ready.Set();
                    timer.Tick += delegate
                    {
                        if (!stop.WaitOne(0)) return;
                        lock (gate)
                        {
                            if (!closing)
                            {
                                closing = true;
                                ready.Reset();
                                if (engine != null) engine.BeginWorkerShutdown();
                            }
                            if (engine == null || engine.WorkerIdle) context.ExitThread();
                        }
                    };
                    timer.Start();
                    Application.Run(context);
                }
                finally
                {
                    ready.Reset();
                    stop.Set();
                    // Keep the Running marker until the command and listener have drained.
                    if (listener.IsAlive) listener.Join();
                    first.Dispose();
                    if (engine != null) engine.Dispose();
                }
            }
            return fault;
        }

        [STAThread]
        private static int Main(string[] args)
        {
            try
            {
                string module = CommandChannel.Production;
                bool probe = args.Length == 1 && args[0] == "--probe";
                if (args.Length == 2 && (args[0] == "--test" || args[0] == "--probe-test"))
                {
                    module = CommandChannel.TestModule(args[1]);
                    probe = args[0] == "--probe-test";
                }
                else if (!(args.Length == 0 || (args.Length == 1 && (args[0] == "--installed" || probe)))) return 64;
                if (probe)
                {
                    var receipt = CommandChannel.Exchange(module, "Probe", false, new Invocation(IntPtr.Zero, 0));
                    Console.WriteLine("pid={0} engine={1:N}", receipt.ProcessId, receipt.Engine);
                    return 0;
                }
                string prefix = @"Local\MoreNotes." + module;
                bool first;
                using (var running = new Mutex(false, prefix + ".Running", out first))
                {
                    if (!first) return 0;
                    using (var stop = new EventWaitHandle(false, EventResetMode.ManualReset, prefix + ".Stop"))
                    {
                        return new Worker(module, stop).Run();
                    }
                }
            }
            catch (Exception e)
            {
                // Keep diagnostics free of page titles, selected text and local paths.
                Console.Error.WriteLine("MoreMarkdown worker could not start or respond (0x{0:X8}).", e.HResult);
                return 1;
            }
        }
    }
}
