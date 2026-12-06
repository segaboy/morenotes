using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace MoreMarkdown
{
    // The worker accepts requests on its listener; Office automation and notices
    // have their own STA so the next lifecycle or status request can be serviced.
    internal sealed class CommandDispatcher : IDisposable
    {
        private const int SlowNoticeDelay = 8000;
        private readonly object gate = new object();
        private readonly Action<IntPtr, string, Func<bool>> present;
        private volatile bool closing;
        private Request pending;
        private NoticeState notice;

        private sealed class Request
        {
            internal readonly IntPtr Owner;
            internal System.Threading.Timer Timer;
            internal bool ReportedBusy;
            internal string CompletionNotice;
            internal Request(IntPtr owner) { Owner = owner; }
        }

        private sealed class NoticeState { internal volatile bool Dismissed; }

        internal CommandDispatcher() : this(ShowNotice) { }

        internal CommandDispatcher(Action<IntPtr, string, Func<bool>> presenter)
        {
            present = presenter;
        }

        internal bool IsIdle { get { lock (gate) return pending == null; } }

        internal void VerifyConnected()
        {
            if (closing) throw new OperationCanceledException("MoreMarkdown disconnected before the command finished.");
        }

        internal bool Queue(IntPtr frame, Action action, bool reportSlow = true)
        {
            if (action == null) throw new ArgumentNullException("action");
            lock (gate)
            {
                if (closing) return false;
                if (pending != null)
                {
                    Busy(pending);
                    return false; // A repeat click must not act on a later selection.
                }

                DismissNotice();
                var request = new Request(frame);
                pending = request;
                try
                {
                    request.Timer = new System.Threading.Timer(delegate
                    {
                        lock (gate) Busy(request);
                    }, null, reportSlow ? SlowNoticeDelay : Timeout.Infinite, Timeout.Infinite);
                    StartSta(delegate { Execute(request, action); });
                }
                catch
                {
                    if (request.Timer != null) request.Timer.Dispose();
                    pending = null;
                    throw;
                }
                return true;
            }
        }

        private void Execute(Request request, Action action)
        {
            Exception failure = null;
            try
            {
                VerifyConnected();
                action();
            }
            catch (Exception ex) { failure = ex; }
            finally
            {
                lock (gate)
                {
                    request.Timer.Dispose();
                    pending = null;
                    DismissNotice();
                    string message = failure == null ? request.CompletionNotice : failure.Message;
                    if (!closing && message != null) SendNotice(request.Owner, message);
                }
            }
        }

        // Called under gate. A late timer from an older request must not display
        // a busy notice for an already completed operation or its successor.
        private void Busy(Request request)
        {
            if (closing || pending != request || request.ReportedBusy) return;
            request.ReportedBusy = true;
            SendNotice(request.Owner, "MoreMarkdown is still processing the current command.");
        }

        private void DismissNotice()
        {
            if (notice != null) notice.Dismissed = true;
            notice = null;
        }

        private void SendNotice(IntPtr owner, string message)
        {
            DismissNotice();
            var state = new NoticeState();
            notice = state;
            StartSta(delegate
            {
                try
                {
                    if (!state.Dismissed) present(owner, message, delegate { return state.Dismissed; });
                }
                catch (Exception ex) { Trace.TraceError("MoreMarkdown could not display its notice: " + ex.Message); }
            });
        }

        internal void ReportFailure(IntPtr owner, string message)
        {
            lock (gate) { if (!closing) SendNotice(owner, message); }
        }

        internal void NotifyOnCompletion(string message)
        {
            lock (gate) { if (!closing && pending != null) pending.CompletionNotice = message; }
        }

        private static void StartSta(ThreadStart work)
        {
            var thread = new Thread(work);
            thread.SetApartmentState(ApartmentState.STA);
            thread.IsBackground = true;
            thread.Start();
        }

        [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr hwnd);

        internal static void ShowNotice(IntPtr owner, string message, Func<bool> dismissed)
        {
            if (dismissed()) return;
            using (var form = new CommandNotice(message))
            using (var timer = new System.Windows.Forms.Timer { Interval = 125 })
            {
                // Disconnect and command completion never synchronously invoke a
                // window on another thread; this form services its own message loop.
                timer.Tick += delegate { if (dismissed()) form.Close(); };
                timer.Start();
                if (dismissed()) return;
                if (owner != IntPtr.Zero && IsWindow(owner)) form.Show(new WindowOwner(owner));
                else { form.ShowInTaskbar = true; form.Show(); }
                Application.Run(new ApplicationContext(form));
            }
        }

        internal static void ReportQueueError(IntPtr owner, string message)
        {
            var reporter = new CommandDispatcher();
            reporter.ReportFailure(owner, message);
        }

        public void Dispose()
        {
            lock (gate)
            {
                closing = true;
                if (pending != null) pending.Timer.Dispose();
                DismissNotice();
            }
        }

        private sealed class WindowOwner : IWin32Window
        {
            public IntPtr Handle { get; private set; }
            internal WindowOwner(IntPtr handle) { Handle = handle; }
        }

        private sealed class CommandNotice : Form
        {
            protected override bool ShowWithoutActivation { get { return true; } }
            internal CommandNotice(string message)
            {
                Text = "MoreMarkdown";
                AutoScaleMode = AutoScaleMode.Dpi;
                ShowInTaskbar = false;
                FormBorderStyle = FormBorderStyle.FixedToolWindow;
                StartPosition = FormStartPosition.Manual;
                ClientSize = new Size(420, 114);
                var area = Screen.FromPoint(Cursor.Position).WorkingArea;
                Location = new Point(Math.Max(area.Left, Math.Min(Cursor.Position.X + 12, area.Right - Width)),
                    Math.Max(area.Top, Math.Min(Cursor.Position.Y + 12, area.Bottom - Height)));
                var text = new TextBox { Multiline = true, ReadOnly = true, BorderStyle = BorderStyle.None,
                    BackColor = SystemColors.Control, ScrollBars = ScrollBars.Vertical, TabStop = false,
                    Text = message, Bounds = new Rectangle(12, 12, 396, 56) };
                var dismiss = new Button { Text = "Close", Bounds = new Rectangle(330, 77, 78, 26) };
                dismiss.Click += delegate { Close(); };
                Controls.Add(text);
                Controls.Add(dismiss);
                CancelButton = dismiss;
            }
        }
    }
}
