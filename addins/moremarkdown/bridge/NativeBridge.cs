using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Extensibility;
using Microsoft.Office.Core;

[assembly: AssemblyTitle("MoreMarkdown Office bridge")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.0.0.0")]
[assembly: ComVisible(false)]
[assembly: InternalsVisibleTo("MoreMarkdown.Bridge.Tests")]
[assembly: InternalsVisibleTo("MoreMarkdown.WorkerUpdateTests")]

namespace MoreMarkdown.Bridge
{
    [ComVisible(true), Guid("2AE77213-8C43-4FC4-8BAF-4383B117590D")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonActions
    {
        [DispId(1)] void RibbonLoaded(IRibbonUI ribbon);
        [DispId(2)] void PasteMarkdown([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(3)] void CopyMarkdown([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(4)] void ExportCurrent([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(5)] void ExportPageTab([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(6)] void EditDiagram([MarshalAs(UnmanagedType.IDispatch)] object control);
    }

    internal delegate Action CaptureCommand(string action, bool pageTab, out IntPtr owner);

    [ComVisible(true), Guid("A94B2DB8-A833-4050-9EFB-FF336A6FE8BC")]
    [ProgId("MoreNotes.MoreMarkdown.Bridge"), ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IRibbonActions))]
    public sealed class NativeBridge : IDTExtensibility2, IRibbonExtensibility, IRibbonActions
    {
        private readonly object gate = new object();
        private readonly CaptureCommand capture;
        private readonly Action<IntPtr, string, Func<bool>> present;
        private EventWaitHandle ready, protocolReady;
        private Transfer pending;
        private Notice notice;
        private bool closing;

        private sealed class Transfer { internal IntPtr Owner; internal bool ReportedBusy; }
        private sealed class Notice { internal volatile bool Closed; }

        public NativeBridge() : this(Capture, ShowNotice) { }

        internal NativeBridge(CaptureCommand capture, Action<IntPtr, string, Func<bool>> present)
        {
            this.capture = capture;
            this.present = present;
        }

        internal static string RibbonSignal
        {
            get { return @"Local\MoreNotes.MoreMarkdown.Bridge.Ribbon." + typeof(NativeBridge).Assembly.ManifestModule.ModuleVersionId.ToString("N"); }
        }

        internal static string ProtocolSignal
        {
            get
            {
                var version = (AssemblyInformationalVersionAttribute)Attribute.GetCustomAttribute(
                    typeof(NativeBridge).Assembly, typeof(AssemblyInformationalVersionAttribute));
                return version == null ? null : @"Local\MoreNotes.MoreMarkdown.Bridge.Protocol." + version.InformationalVersion;
            }
        }

        public string GetCustomUI(string ribbonId)
        {
            return @"<customUI xmlns='http://schemas.microsoft.com/office/2009/07/customui' onLoad='RibbonLoaded'>
  <ribbon><tabs><tab id='MoreMarkdownBridgeTab' label='MoreMarkdown'>
    <group id='MoreMarkdownBridgeClipboard' label='Clipboard'>
      <button id='MoreMarkdownBridgePaste' label='Paste Markdown' imageMso='Paste' onAction='PasteMarkdown'/>
      <button id='MoreMarkdownBridgeCopy' label='Copy as Markdown' imageMso='Copy' onAction='CopyMarkdown'/>
    </group>
    <group id='MoreMarkdownBridgePage' label='Page'>
      <button id='MoreMarkdownBridgeExport' label='Export current page as Markdown' imageMso='FileSaveAs' onAction='ExportCurrent'/>
      <button id='MoreMarkdownBridgeEdit' label='Edit Mermaid source' onAction='EditDiagram'/>
    </group>
  </tab></tabs></ribbon>
  <contextMenus>
    <contextMenu idMso='ContextMenuPage'>
      <button id='MoreMarkdownBridgeExportTab' label='Export page as Markdown' onAction='ExportPageTab'/>
    </contextMenu>
    <contextMenu idMso='ContextMenuText'>
      <button id='MoreMarkdownBridgePasteText' label='Paste Markdown' onAction='PasteMarkdown'/>
      <button id='MoreMarkdownBridgeCopyText' label='Copy as Markdown' onAction='CopyMarkdown'/>
    </contextMenu>
    <contextMenu idMso='ContextMenuPicture'>
      <button id='MoreMarkdownBridgeCopyPicture' label='Copy as Markdown' onAction='CopyMarkdown'/>
      <button id='MoreMarkdownBridgeEditPicture' label='Edit Mermaid source' onAction='EditDiagram'/>
    </contextMenu>
  </contextMenus>
</customUI>";
        }

        public void RibbonLoaded(IRibbonUI ribbon)
        {
            Release(ribbon);
            lock (gate)
            {
                if (closing) return;
                Signal(ref ready, RibbonSignal);
                Signal(ref protocolReady, ProtocolSignal);
            }
        }

        private static void Signal(ref EventWaitHandle handle, string name)
        {
            if (name == null) return;
            try
            {
                if (handle == null) handle = new EventWaitHandle(false, EventResetMode.ManualReset, name);
                handle.Set();
            }
            catch (UnauthorizedAccessException) { }
            catch (WaitHandleCannotBeOpenedException) { }
        }

        public void PasteMarkdown(object control) { Submit(control, "Paste", false); }
        public void CopyMarkdown(object control) { Submit(control, "Copy", false); }
        public void ExportCurrent(object control) { Submit(control, "Export", false); }
        public void ExportPageTab(object control) { Submit(control, "Export", true); }
        public void EditDiagram(object control) { Submit(control, "EditMermaid", false); }

        private static Action Capture(string action, bool pageTab, out IntPtr owner)
        {
            var click = new Invocation();
            owner = click.Frame;
            return delegate { CommandChannel.Send(action, pageTab, click); };
        }

        private void Submit(object control, string action, bool pageTab)
        {
            Transfer request = null;
            try
            {
                lock (gate)
                {
                    if (closing) return;
                    if (pending != null)
                    {
                        if (!pending.ReportedBusy)
                        {
                            pending.ReportedBusy = true;
                            Notify(pending.Owner, "MoreMarkdown is still sending the previous command. This click was skipped.");
                        }
                        return;
                    }
                    Dismiss();
                    pending = request = new Transfer();
                }

                // Capture the editor and selection indicators on the actual click.
                // Only these values cross the process boundary. No Office proxy
                // or clipboard content is retained or passed to a pool thread.
                IntPtr owner;
                Action send = capture(action, pageTab, out owner);
                lock (gate)
                {
                    if (closing || pending != request) return;
                    request.Owner = owner;
                }
                if (!ThreadPool.QueueUserWorkItem(delegate
                {
                    try
                    {
                        lock (gate) { if (closing || pending != request) return; }
                        send(); // The worker owns an acknowledged command. Never resend on missing ACK.
                        Finish(request, null);
                    }
                    catch (Exception error) { Finish(request, error.Message); }
                })) throw new InvalidOperationException("Windows could not queue the request.");
            }
            catch (Exception error) { if (request != null) Finish(request, error.Message); }
            finally { Release(control); }
        }

        private void Finish(Transfer request, string failure)
        {
            lock (gate)
            {
                if (closing || pending != request) return;
                pending = null;
                if (failure != null) Notify(request.Owner, "MoreMarkdown could not confirm that its worker received the command. " + failure);
            }
        }

        private void Dismiss()
        {
            if (notice != null) notice.Closed = true;
            notice = null;
        }

        private void Notify(IntPtr owner, string message)
        {
            Dismiss();
            var state = new Notice();
            notice = state;
            var thread = new Thread(delegate()
            {
                try { if (!state.Closed) present(owner, message, delegate { return state.Closed; }); }
                catch (Exception error) { Trace.TraceError("MoreMarkdown notice: " + error.Message); }
            });
            thread.SetApartmentState(ApartmentState.STA);
            thread.IsBackground = true;
            thread.Start();
        }

        private sealed class NoticeForm : Form
        {
            protected override bool ShowWithoutActivation { get { return true; } }
        }

        private sealed class WindowOwner : IWin32Window
        {
            public IntPtr Handle { get; private set; }
            internal WindowOwner(IntPtr handle) { Handle = handle; }
        }

        [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr hwnd);
        private static void ShowNotice(IntPtr owner, string message, Func<bool> dismissed)
        {
            if (dismissed()) return;
            using (var form = new NoticeForm { Text = "MoreMarkdown", AutoScaleMode = AutoScaleMode.Dpi,
                FormBorderStyle = FormBorderStyle.FixedToolWindow, StartPosition = FormStartPosition.Manual,
                ClientSize = new Size(420, 116), ShowInTaskbar = false })
            using (var timer = new System.Windows.Forms.Timer { Interval = 125 })
            {
                var area = Screen.FromPoint(Cursor.Position).WorkingArea;
                form.Location = new Point(Math.Max(area.Left, Math.Min(Cursor.Position.X + 12, area.Right - form.Width)),
                    Math.Max(area.Top, Math.Min(Cursor.Position.Y + 12, area.Bottom - form.Height)));
                form.Controls.Add(new TextBox { ReadOnly = true, Multiline = true, Text = message,
                    BorderStyle = BorderStyle.None, BackColor = SystemColors.Control, ScrollBars = ScrollBars.Vertical,
                    Bounds = new Rectangle(12, 12, 396, 60) });
                var close = new Button { Text = "Close", Bounds = new Rectangle(330, 80, 78, 26) };
                close.Click += delegate { form.Close(); };
                form.Controls.Add(close);
                form.CancelButton = close;
                timer.Tick += delegate { if (dismissed()) form.Close(); };
                timer.Start();
                if (dismissed()) return;
                if (owner != IntPtr.Zero && IsWindow(owner))
                {
                    try { form.Show(new WindowOwner(owner)); }
                    catch (Win32Exception) { } // The invoking OneNote window may already have closed.
                }
                if (!form.Visible) { form.ShowInTaskbar = true; form.Show(); }
                Application.Run(new ApplicationContext(form));
            }
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);
        }

        public void OnConnection(object application, ext_ConnectMode mode, object addIn, ref Array custom)
        {
            Release(addIn);
            Release(application);
            lock (gate) { closing = false; }
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { Disconnect(); }
        public void OnDisconnection(ext_DisconnectMode mode, ref Array custom) { Disconnect(); }

        private void Disconnect()
        {
            lock (gate)
            {
                closing = true;
                pending = null;
                Dismiss();
                if (ready != null) { ready.Dispose(); ready = null; }
                if (protocolReady != null) { protocolReady.Dispose(); protocolReady = null; }
            }
        }
    }
}
