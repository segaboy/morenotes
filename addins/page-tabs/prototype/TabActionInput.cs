using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

internal sealed class OverflowTabMenu : ToolStripDropDownMenu
{
    private readonly PageStrip strip;
    internal OverflowTabMenu(PageStrip strip) { this.strip = strip; }
    protected override bool ProcessCmdKey(ref Message message, Keys keys)
    {
        if (strip.HandleTabShortcut(Items.OfType<PageTabButton>().FirstOrDefault(tab => tab.Selected), keys)) return true;
        return base.ProcessCmdKey(ref message, keys);
    }
}

// Intercept inline buttons before a tab can select its page or a list button can open its menu on mouse-down.
internal sealed class TabActionInput : NativeWindow, IDisposable
{
    private readonly ToolStrip host;
    private readonly Action<SavedTab> close;
    private readonly Action<SavedTab, bool> setPinned, setBookmarked;
    private readonly Action<PageTabButton, Point> showSection;
    private readonly Action<NotebookTabLabel, bool> setCollapsed;
    private ToolStripItem pressed;
    private TabAction pressedCommand;
    private SavedTab pressedTab;
    private bool requestedState;
    private bool tookCapture;

    internal TabActionInput(ToolStrip host, Action<SavedTab> close, Action<SavedTab, bool> setPinned,
        Action<SavedTab, bool> setBookmarked, Action<PageTabButton, Point> showSection, Action<NotebookTabLabel, bool> setCollapsed = null)
    {
        this.host = host;
        this.close = close;
        this.setPinned = setPinned;
        this.setBookmarked = setBookmarked;
        this.showSection = showSection;
        this.setCollapsed = setCollapsed;
        host.HandleCreated += Attach;
        host.HandleDestroyed += Detach;
        if (host.IsHandleCreated) AssignHandle(host.Handle);
    }
    private void Attach(object sender, EventArgs e) { AssignHandle(host.Handle); }
    private void Detach(object sender, EventArgs e)
    {
        pressed = null;
        pressedTab = null;
        tookCapture = false;
        ReleaseHandle();
    }
    public void Dispose()
    {
        host.HandleCreated -= Attach;
        host.HandleDestroyed -= Detach;
        EndPress();
        if (Handle != IntPtr.Zero) ReleaseHandle();
    }
    private void EndPress()
    {
        pressed = null;
        pressedTab = null;
        if (tookCapture && host.Capture) host.Capture = false;
        tookCapture = false;
    }
    private TabAction Hit(IntPtr coordinates, out ToolStripItem item)
    {
        var p = new Point(unchecked((int)coordinates.ToInt64()));
        item = host.GetItemAt(p);
        if (item == null || !item.Enabled) return TabAction.None;
        p.Offset(-item.Bounds.Left, -item.Bounds.Top);
        var tab = item as PageTabButton;
        if (tab != null) return tab.ActionAt(p);
        if (item is GroupCollapseButton && setCollapsed != null) return TabAction.Collapse;
        var list = item as GroupListButton;
        if (setCollapsed != null && list != null && list.ExpandBounds.Contains(p)) return TabAction.Expand;
        return TabAction.None;
    }
    protected override void WndProc(ref Message m)
    {
        const int leftDown = 0x0201, leftUp = 0x0202, leftDouble = 0x0203, cancel = 0x001F, captureChanged = 0x0215, contextMenu = 0x007B;
        const int rightUp = 0x0205;
        if (m.Msg == contextMenu || m.Msg == rightUp)
        {
            bool keyboard = m.Msg == contextMenu && m.LParam == new IntPtr(-1);
            var screen = new Point(unchecked((int)m.LParam.ToInt64()));
            if (m.Msg == rightUp) screen = host.PointToScreen(screen);
            var tab = keyboard ? host.Items.OfType<PageTabButton>().FirstOrDefault(t => t.Selected && t.Available) :
                host.GetItemAt(host.PointToClient(screen)) as PageTabButton;
            if (tab != null && tab.Enabled)
            {
                if (keyboard) screen = host.PointToScreen(new Point(tab.Bounds.Left, tab.Bounds.Bottom));
                // We handle the right-button release instead of WinForms. Give the
                // pointer back before opening the picker so it receives the next click.
                if (host.Capture) host.Capture = false;
                showSection(tab, screen);
                return;
            }
        }
        if (m.Msg == leftDown || m.Msg == leftDouble)
        {
            if (pressed != null) EndPress();
            ToolStripItem target;
            pressedCommand = Hit(m.LParam, out target);
            if (pressedCommand != TabAction.None)
            {
                pressed = target;
                var tab = target as PageTabButton;
                if (tab != null)
                {
                    pressedTab = (SavedTab)tab.Tag;
                    requestedState = pressedCommand == TabAction.Pin ? !tab.Pinned : !tab.Bookmarked;
                }
                tookCapture = !host.Capture;
                if (tookCapture) host.Capture = true;
                return;
            }
        }
        else if (m.Msg == leftUp && pressed != null)
        {
            ToolStripItem target;
            var command = Hit(m.LParam, out target);
            if (target != pressed || command != pressedCommand) command = TabAction.None;
            var tab = target as PageTabButton;
            var saved = pressedTab;
            if (saved != null && (tab == null || !saved.Page.Matches(((SavedTab)tab.Tag).Page))) command = TabAction.None;
            var group = command == TabAction.Collapse || command == TabAction.Expand ? (NotebookTabLabel)target.Tag : null;
            bool state = requestedState;
            EndPress();
            if (command == TabAction.Close || command == TabAction.Pin || command == TabAction.Bookmark)
            {
                var menu = host as ToolStripDropDown;
                if (menu != null) menu.Close(ToolStripDropDownCloseReason.ItemClicked);
                if (command == TabAction.Close) close(saved);
                else if (command == TabAction.Pin) setPinned(saved, state);
                else setBookmarked(saved, state);
            }
            else if (group != null) setCollapsed(group, command == TabAction.Collapse);
            return;
        }
        else if (m.Msg == cancel || m.Msg == captureChanged) EndPress();
        base.WndProc(ref m);
    }
}
