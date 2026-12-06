using System;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Threading;
using One = Microsoft.Office.Interop.OneNote;

[assembly: AssemblyTitle("MoreMarkdown")]
[assembly: AssemblyVersion("0.3.0.0")]
[assembly: ComVisible(false)]
[assembly: InternalsVisibleTo("MoreMarkdown.Worker")]
[assembly: InternalsVisibleTo("MoreMarkdown.RoundTrip")]
[assembly: InternalsVisibleTo("MoreMarkdown.DispatchTests")]

namespace MoreMarkdown
{
    // Owned by one worker process; all OneNote automation happens on the dispatcher's STA.
    internal sealed class CommandHost : IDisposable
    {
        private static readonly Guid Build = typeof(CommandHost).Assembly.ManifestModule.ModuleVersionId;
        private readonly PasteProgress progress = new PasteProgress(Build);
        private readonly CommandDispatcher dispatcher = new CommandDispatcher();
        private EventWaitHandle pasteReceived;

        internal void DispatchRequest(string action, bool pageTab, Invocation click)
        {
            bool paste = action == "Paste";
            long ticket = paste ? progress.Begin() : 0;
            Action<string> stage = delegate(string phase) { if (paste) progress.Step(ticket, phase); };
            try
            {
                if (paste) RecordPaste();
                Action verify = delegate { dispatcher.VerifyConnected(); click.Verify(); };
                stage("queued");
                bool accepted = dispatcher.Queue(click.Frame, delegate
                {
                    One.Application app = null;
                    try
                    {
                        stage("worker-started");
                        stage("checking-foreground");
                        verify();
                        stage("activating-onenote");
                        app = new One.Application();
                        Commands.Run(action, app, click.Frame, pageTab, click.ClipboardSequence, verify, stage,
                            dispatcher.VerifyConnected, dispatcher.NotifyOnCompletion);
                    }
                    catch (Exception error)
                    {
                        if (paste) progress.Fail(ticket, error);
                        throw;
                    }
                    finally { if (app != null && Marshal.IsComObject(app)) Marshal.ReleaseComObject(app); }
                }, paste || action == "Copy");
                if (!accepted) stage("busy");
            }
            catch (Exception error)
            {
                if (paste) progress.Fail(ticket, error);
                dispatcher.ReportFailure(click.Frame, error.Message);
            }
        }

        private void RecordPaste()
        {
            try
            {
                if (pasteReceived == null)
                    pasteReceived = new EventWaitHandle(false, EventResetMode.ManualReset,
                        @"Local\MoreNotes.MoreMarkdown.Paste." + Build.ToString("N"));
                pasteReceived.Set();
            }
            catch (UnauthorizedAccessException) { }
            catch (WaitHandleCannotBeOpenedException) { }
        }

        internal bool WorkerIdle { get { return dispatcher.IsIdle; } }
        internal void BeginWorkerShutdown() { dispatcher.Dispose(); }

        public void Dispose()
        {
            BeginWorkerShutdown();
            if (pasteReceived != null) pasteReceived.Dispose();
            progress.Dispose();
        }
    }
}
