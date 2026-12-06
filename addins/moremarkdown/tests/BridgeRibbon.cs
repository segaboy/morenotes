using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Xml.Linq;
using Extensibility;
using Microsoft.Office.Core;
using MoreMarkdown.Bridge;

internal static class BridgeRibbonTests
{
    private static void Check(bool ok, string description)
    {
        if (!ok) throw new InvalidOperationException(description);
    }

    private static void Wait(ManualResetEvent signal, string description)
    {
        var clock = Stopwatch.StartNew();
        while (!signal.WaitOne(0))
        {
            if (clock.ElapsedMilliseconds > 4000) throw new TimeoutException(description);
            Thread.Sleep(5); // The COM callback thread intentionally never runs a WinForms loop.
        }
    }

    private static bool Signaled(string name)
    {
        EventWaitHandle handle;
        if (!EventWaitHandle.TryOpenExisting(name, out handle)) return false;
        using (handle) return handle.WaitOne(0);
    }

    private static void Bindings(string version)
    {
        var bridge = new NativeBridge();
        var host = typeof(NativeBridge);
        string exact = @"Local\MoreNotes.MoreMarkdown.Bridge.Ribbon." + host.Assembly.ManifestModule.ModuleVersionId.ToString("N");
        string compatible = @"Local\MoreNotes.MoreMarkdown.Bridge.Protocol." + version;
        Check(host.GUID == new Guid("A94B2DB8-A833-4050-9EFB-FF336A6FE8BC") &&
            Marshal.GenerateProgIdForType(host) == "MoreNotes.MoreMarkdown.Bridge", "Unexpected COM identity.");
        var dispatch = (ComDefaultInterfaceAttribute)Attribute.GetCustomAttribute(host, typeof(ComDefaultInterfaceAttribute));
        Check(dispatch != null && dispatch.Value == typeof(IRibbonActions), "Missing default dispatch interface.");
        var xml = XElement.Parse(bridge.GetCustomUI("Microsoft.OneNote"));
        var ids = xml.Descendants().Attributes("id").Select(a => a.Value).ToList();
        Check(ids.All(id => id.StartsWith("MoreMarkdownBridge")) && ids.Distinct().Count() == ids.Count, "Conflicting control IDs.");
        var buttons = xml.Descendants(xml.Name.Namespace + "button").ToList();
        var paste = buttons.Where(b => (string)b.Attribute("label") == "Paste Markdown").ToArray();
        Check(paste.Length == 2 && paste.Any(b => b.Ancestors(xml.Name.Namespace + "ribbon").Any()) &&
            paste.Any(b => b.Ancestors(xml.Name.Namespace + "contextMenu").Any()), "Missing stable Paste label.");
        var expected = new Dictionary<string, string> { { "PasteMarkdown", "Paste" }, { "CopyMarkdown", "Copy" },
            { "ExportCurrent", "Export" }, { "ExportPageTab", "Export" }, { "EditDiagram", "EditMermaid" } };
        foreach (var button in buttons)
        {
            string method = (string)button.Attribute("onAction");
            MethodInfo callback = dispatch.Value.GetMethod(method, new[] { typeof(object) });
            Check(callback != null && Attribute.IsDefined(callback, typeof(DispIdAttribute)) && expected.ContainsKey(method),
                "Callback signature or route missing: " + method);
            using (var sent = new ManualResetEvent(false))
            {
                int caller = Thread.CurrentThread.ManagedThreadId;
                bool capturedAtClick = false, sentOffCaller = false;
                var instance = new NativeBridge(delegate(string action, bool pageTab, out IntPtr owner)
                {
                    owner = new IntPtr(42);
                    capturedAtClick = Thread.CurrentThread.ManagedThreadId == caller && action == expected[method] &&
                        pageTab == (method == "ExportPageTab");
                    return delegate { sentOffCaller = Thread.CurrentThread.ManagedThreadId != caller; sent.Set(); };
                }, delegate { });
                callback.Invoke(instance, new object[] { null });
                Wait(sent, "Callback did not reach the injected command channel.");
                Check(capturedAtClick && sentOffCaller, "Wrong command route or apartment: " + method);
                Array custom = new object[0];
                instance.OnDisconnection(ext_DisconnectMode.ext_dm_UserClosed, ref custom);
            }
        }
        Check(buttons.Select(b => (string)b.Attribute("onAction")).Distinct().Count() == expected.Count, "Missing ribbon actions.");
        Check((string)xml.Attribute("onLoad") == "RibbonLoaded", "Missing RibbonX onLoad.");
        Array parameters = new object[0];
        bridge.OnConnection(null, ext_ConnectMode.ext_cm_AfterStartup, null, ref parameters);
        Check(!Signaled(exact) && !Signaled(compatible), "Connection falsely reported ribbon readiness.");
        bridge.RibbonLoaded(null);
        bridge.RibbonLoaded(null);
        Check(Signaled(exact) && Signaled(compatible), "Missing exact or compatible ribbon receipt.");
        bridge.OnDisconnection(ext_DisconnectMode.ext_dm_UserClosed, ref parameters);
        Check(!Signaled(exact) && !Signaled(compatible), "Bridge retained a receipt after disconnect.");
    }

    private static void Delivery()
    {
        using (var entered = new ManualResetEvent(false))
        using (var permit = new ManualResetEvent(false))
        using (var busy = new ManualResetEvent(false))
        using (var failed = new ManualResetEvent(false))
        using (var retry = new ManualResetEvent(false))
        {
            int attempts = 0, busyCount = 0, failures = 0;
            int caller = Thread.CurrentThread.ManagedThreadId;
            var bridge = new NativeBridge(delegate(string action, bool pageTab, out IntPtr owner)
            {
                owner = new IntPtr(42);
                int n = Interlocked.Increment(ref attempts);
                return delegate
                {
                    if (n > 1) { retry.Set(); return; }
                    entered.Set();
                    if (!permit.WaitOne(5000)) throw new TimeoutException("Test did not release send.");
                    throw new IOException("Worker offline.");
                };
            }, delegate(IntPtr owner, string message, Func<bool> dismissed)
            {
                if (owner != new IntPtr(42) || caller == Thread.CurrentThread.ManagedThreadId ||
                    Thread.CurrentThread.GetApartmentState() != ApartmentState.STA) return;
                if (message.Contains("previous command")) { Interlocked.Increment(ref busyCount); busy.Set(); }
                if (message.Contains("Worker offline")) { Interlocked.Increment(ref failures); failed.Set(); }
            });
            bridge.PasteMarkdown(null);
            Wait(entered, "Pipe wait blocked callback or did not start.");
            for (int i = 0; i < 5; i++) bridge.PasteMarkdown(null);
            Wait(busy, "Repeats gave no independent busy notice.");
            permit.Set();
            Wait(failed, "Missing asynchronous unreachable-worker notice.");
            bridge.PasteMarkdown(null);
            Wait(retry, "An explicit retry after failure was blocked.");
            Array custom = new object[0];
            bridge.OnDisconnection(ext_DisconnectMode.ext_dm_UserClosed, ref custom);
            bridge.PasteMarkdown(null);
            Check(attempts == 2 && busyCount == 1 && failures == 1, "Command duplicated, retried automatically, or survived disconnect.");
        }
    }

    [STAThread]
    private static int Main(string[] args)
    {
        try
        {
            Bindings(args[0]);
            Delivery();
            RibbonCoexistence.Run();
            Console.WriteLine("PASS bridge COM identity, stable controls, target capture, asynchronous routes, busy/offline feedback, exact and compatible ribbon receipts, and disconnect.");
            return 0;
        }
        catch (Exception error) { Console.Error.WriteLine(error); return 1; }
    }
}
