using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Remoting.Messaging;
using System.Runtime.Remoting.Proxies;
using System.Threading;
using System.Windows.Forms;
using System.Xml.Linq;
using Extensibility;
using Microsoft.Office.Core;
using MoreMarkdown.Bridge;
using One = Microsoft.Office.Interop.OneNote;

internal static class RibbonCoexistence
{
    [DllImport("user32.dll")]
    private static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int cx, int cy, uint flags);

    private sealed class Button : IRibbonControl
    {
        public string Id { get; set; }
        public string Tag { get { return ""; } }
        public object Context { get; set; }
    }

    private sealed class RibbonWindow : RealProxy
    {
        private readonly IntPtr window;
        internal RibbonWindow(IntPtr window) : base(typeof(One.Window)) { this.window = window; }
        public override IMessage Invoke(IMessage message)
        {
            var call = (IMethodCallMessage)message;
            if (call.MethodName != "get_WindowHandle") throw new InvalidOperationException(call.MethodName);
            var type = ((MethodInfo)call.MethodBase).ReturnType;
            return new ReturnMessage(Convert.ChangeType(window.ToInt64(), type), null, 0, call.LogicalCallContext, call);
        }
    }

    private sealed class TestWindow : NativeWindow, IDisposable
    {
        internal int Opens, Pins;
        internal TestWindow(string caption, IntPtr parent, bool popup, bool visible)
        {
            CreateHandle(new CreateParams {
                Caption = caption, Parent = parent, X = -24000, Y = -24000, Width = 1, Height = 1,
                ExStyle = 0x08000080, // WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW
                Style = (popup ? unchecked((int)0x80000000) : 0x40000000) | (visible ? 0x10000000 : 0)
            });
        }
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == PageMenuCommand.OpenFromMenu) Opens++;
            else if (m.Msg == PageMenuCommand.PinFromMenu) Pins++;
            else base.WndProc(ref m);
        }
        public void Dispose() { DestroyHandle(); }
    }

    private static void Check(bool result, string message)
    {
        if (!result) throw new InvalidOperationException(message);
    }

    private static string OnLoad(IRibbonExtensibility extension)
    {
        return (string)XElement.Parse(extension.GetCustomUI("")).Attribute("onLoad");
    }

    private static void Connect(IDTExtensibility2 extension)
    {
        Array args = new object[0];
        extension.OnConnection(null, ext_ConnectMode.ext_cm_AfterStartup, null, ref args);
        extension.GetType().GetMethod(OnLoad((IRibbonExtensibility)extension)).Invoke(extension, new object[] { null });
    }

    internal static void Run()
    {
        foreach (bool markdownFirst in new[] { true, false })
        using (var markdownAction = new ManualResetEvent(false))
        using (var frame = new TestWindow("Fixture editor", IntPtr.Zero, true, true))
        using (var popup = new TestWindow("Fixture owned popup", frame.Handle, true, false))
        using (var other = new TestWindow("Other editor", IntPtr.Zero, true, true))
        {
            IntPtr context = frame.Handle;
            int notices = 0, captures = 0;
            var tabs = new NativePageMenu(() => context, message => notices++);
            var markdown = new NativeBridge(delegate(string action, bool pageTab, out IntPtr owner) {
                owner = frame.Handle;
                Interlocked.Increment(ref captures);
                Check(action == "Paste" && !pageTab, "Unexpected Markdown route.");
                return delegate { markdownAction.Set(); };
            }, delegate { });
            Array args = new object[0];
            try
            {
                Check(OnLoad(tabs) != OnLoad(markdown), "Ribbon startup callback names collide.");
                Connect(markdownFirst ? (IDTExtensibility2)markdown : tabs);
                Connect(markdownFirst ? (IDTExtensibility2)tabs : markdown);
                var open = new Button { Id = "MoreTabsOpenPage" };
                var paste = new Button { Id = "MoreMarkdownBridgePaste" };
                tabs.OpenInNewTab(paste);
                tabs.OpenInNewTab(null);
                Check(notices == 0 && captures == 0, "Startup or a foreign control issued a page command.");
                tabs.OpenInNewTab(open);
                Check(notices == 1, "A real request before attachment should report one unavailable strip.");
                using (var host = new TestWindow(PageMenuCommand.HostName, frame.Handle, false, true))
                using (var receiver = new TestWindow(PageMenuCommand.ReceiverName, host.Handle, false, true))
                using (var otherHost = new TestWindow(PageMenuCommand.HostName, other.Handle, false, true))
                using (var otherReceiver = new TestWindow(PageMenuCommand.ReceiverName, otherHost.Handle, false, true))
                using (var incomplete = new TestWindow(PageMenuCommand.HostName, frame.Handle, false, true))
                {
                    // Force lookup to encounter the unfinished sibling first, regardless of creation order.
                    Check(SetWindowPos(incomplete.Handle, IntPtr.Zero, 0, 0, 0, 0, 0x13), "Could not order fixture windows.");
                    PageMenuCommand.AdvertisePin(receiver.Handle, true);
                    tabs.OpenInNewTab(open);
                    context = other.Handle;
                    tabs.PinTab(new Button { Id = "MoreTabsPinPage", Context = new RibbonWindow(popup.Handle).GetTransparentProxy() });
                    markdown.PasteMarkdown(paste);
                    Application.DoEvents();
                    Check(markdownAction.WaitOne(3000) && captures == 1, "Markdown paste failed with MoreTabs connected.");
                    Check(receiver.Opens == 1 && receiver.Pins == 1 && notices == 1,
                        "A newly attached strip missed an action from its frame or owned popup.");
                    Check(otherReceiver.Opens == 0 && otherReceiver.Pins == 0, "Action escaped to another editor.");
                }
            }
            finally
            {
                tabs.OnDisconnection(ext_DisconnectMode.ext_dm_UserClosed, ref args);
                markdown.OnDisconnection(ext_DisconnectMode.ext_dm_UserClosed, ref args);
            }
        }
        Console.WriteLine("PASS both ribbon load orders, pre-attachment click, owned popup, competing host, two editors, Open/Pin and Markdown Paste.");
    }
}
