using System;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Xml.Linq;

// Shared with the OneNote page-list menu. The receiving window belongs to one editor frame.
internal static class PageMenuCommand
{
    internal const string ProgId = "MoreNotes.MoreTabs.PageMenu";
    internal const string HostName = "MoreTabs page menu target";
    internal const string ReceiverName = "MoreTabs page menu receiver v2";
    internal const int CopyData = 0x004A;
    internal const int OpenFromMenu = 0x8000 + 0x04D5;
    internal const int PinFromMenu = 0x8000 + 0x04D6;
    private const string PinCapability = "MoreNotes.MoreTabs.PageMenu.Pin";
    private const int OpenPage = 0x4D540001;
    private const int MaxChars = 2048;

    internal static string SelectedPage(XElement section, string currentPage)
    {
        if (section.Name.LocalName != "Section") return null;
        var pages = section.Elements(section.Name.Namespace + "Page");
        var selected = pages.Where(p => (string)p.Attribute("selected") == "all").Take(2).ToArray();
        if (selected.Length == 0) selected = pages.Where(p => (string)p.Attribute("selected") == "partial").Take(2).ToArray();
        if (selected.Length != 0) return selected.Length == 1 ? (string)selected[0].Attribute("ID") : null;
        return pages.Any(p => (string)p.Attribute("ID") == currentPage &&
            (string)p.Attribute("isCurrentlyViewed") == "true") ? currentPage : null;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct Packet { internal IntPtr Command; internal int Bytes; internal IntPtr Data; }
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string cls, string name);
    [DllImport("user32.dll")]
    private static extern IntPtr GetAncestor(IntPtr window, uint flags);
    [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr window, uint command);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr window, int message, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] private static extern bool IsWindowEnabled(IntPtr window);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern bool SetProp(IntPtr window, string name, IntPtr value);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr GetProp(IntPtr window, string name);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr RemoveProp(IntPtr window, string name);

    // Keep the same receiver name so older helpers loaded in OneNote can still open tabs.
    internal static void AdvertisePin(IntPtr window, bool available)
    {
        if (available) SetProp(window, PinCapability, (IntPtr)2);
        else RemoveProp(window, PinCapability);
    }

    internal static IntPtr ForegroundEditor()
    {
        return EditorFrame(GetForegroundWindow());
    }

    private static IntPtr EditorFrame(IntPtr window)
    {
        // A ribbon context can identify a child or an owned popup. Stop at the first
        // editor even when its strip has not attached. Never route into another editor.
        for (var root = GetAncestor(window, 2); root != IntPtr.Zero; root = GetAncestor(GetWindow(root, 4), 2))
            if (FindWindowEx(root, IntPtr.Zero, "OneNote::MainWindow", null) != IntPtr.Zero ||
                FindWindowEx(root, IntPtr.Zero, null, HostName) != IntPtr.Zero) return root;
        return IntPtr.Zero;
    }

    internal static bool Request(IntPtr window, bool pageList, bool pin = false, bool background = false)
    {
        return TryRequest(window, pageList, pin, background) == null;
    }

    // On failure, tell the caller which part of the route was unavailable.
    internal static string TryRequest(IntPtr window, bool pageList, bool pin, bool background)
    {
        var frame = EditorFrame(window);
        if (frame == IntPtr.Zero) return "Open the MoreTabs page menu in the OneNote window containing the tab strip.";
        var host = IntPtr.Zero;
        string reason = "The MoreTabs strip has not attached to this OneNote window. Open the page menu again once the strip appears.";
        while ((host = FindWindowEx(frame, host, null, HostName)) != IntPtr.Zero)
        {
            if (!IsWindowVisible(host) || !IsWindowEnabled(host)) continue;
            var target = FindWindowEx(host, IntPtr.Zero, null, ReceiverName);
            if (target == IntPtr.Zero) continue;
            var capability = GetProp(target, PinCapability);
            if (pin && capability == IntPtr.Zero)
            {
                reason = "The strip in this window supports opening tabs. Update MoreTabs to use Pin tab.";
                continue;
            }
            int kind = pageList ? 1 : background && capability == (IntPtr)2 ? 2 : 0;
            if (PostMessage(target, pin ? PinFromMenu : OpenFromMenu, (IntPtr)kind, IntPtr.Zero)) return null;
            reason = "Windows could not deliver the command to the MoreTabs strip. Reopen the page menu and try again.";
        }
        return reason;
    }

    // Older helpers can stay loaded in OneNote until it restarts and still send an explicit page ID.
    internal static string Read(Message message)
    {
        if (message.Msg != CopyData || message.LParam == IntPtr.Zero) return null;
        var packet = (Packet)Marshal.PtrToStructure(message.LParam, typeof(Packet));
        if (packet.Command != new IntPtr(OpenPage) || packet.Data == IntPtr.Zero ||
            packet.Bytes <= 0 || packet.Bytes > MaxChars * 2 || packet.Bytes % 2 != 0) return null;
        var id = Marshal.PtrToStringUni(packet.Data, packet.Bytes / 2);
        return id.Any(Char.IsControl) ? null : id;
    }
}
