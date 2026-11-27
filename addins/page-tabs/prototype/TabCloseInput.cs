using System;
using System.Drawing;
using System.Windows.Forms;

// Intercept inline buttons before a tab can select its page or a list button can open its menu on mouse-down.
internal sealed class TabCloseInput : NativeWindow, IDisposable
{
    private enum Command { None, Close, Collapse, Expand }
    private readonly ToolStrip host;
    private readonly Action<SavedTab> close;
    private readonly Action<NotebookTabLabel, bool> setCollapsed;
    private ToolStripItem pressed;
    private Command pressedCommand;
    private bool tookCapture;

    internal TabCloseInput(ToolStrip host, Action<SavedTab> close, Action<NotebookTabLabel, bool> setCollapsed = null)
    {
        this.host = host;
        this.close = close;
        this.setCollapsed = setCollapsed;
        host.HandleCreated += Attach;
        host.HandleDestroyed += Detach;
        if (host.IsHandleCreated) AssignHandle(host.Handle);
    }
    private void Attach(object sender, EventArgs e) { AssignHandle(host.Handle); }
    private void Detach(object sender, EventArgs e)
    {
        pressed = null;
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
        if (tookCapture && host.Capture) host.Capture = false;
        tookCapture = false;
    }
    private Command Hit(IntPtr coordinates, out ToolStripItem item)
    {
        var p = new Point(unchecked((int)coordinates.ToInt64()));
        item = host.GetItemAt(p);
        if (item == null || !item.Enabled) return Command.None;
        p.Offset(-item.Bounds.Left, -item.Bounds.Top);
        var tab = item as PageTabButton;
        if (tab != null)
        {
            if (tab.CloseBounds.Contains(p)) return Command.Close;
            if (setCollapsed != null && tab.CollapseBounds.Contains(p)) return Command.Collapse;
        }
        var list = item as GroupListButton;
        if (setCollapsed != null && list != null && list.ExpandBounds.Contains(p)) return Command.Expand;
        return Command.None;
    }
    protected override void WndProc(ref Message m)
    {
        const int leftDown = 0x0201, leftUp = 0x0202, leftDouble = 0x0203, cancel = 0x001F, captureChanged = 0x0215;
        if (m.Msg == leftDown || m.Msg == leftDouble)
        {
            if (pressed != null) EndPress();
            ToolStripItem target;
            pressedCommand = Hit(m.LParam, out target);
            if (pressedCommand != Command.None)
            {
                pressed = target;
                tookCapture = !host.Capture;
                if (tookCapture) host.Capture = true;
                return;
            }
        }
        else if (m.Msg == leftUp && pressed != null)
        {
            ToolStripItem target;
            var command = Hit(m.LParam, out target);
            if (target != pressed || command != pressedCommand) command = Command.None;
            var tab = target as PageTabButton;
            var saved = command == Command.Close ? (SavedTab)tab.Tag : null;
            var group = command == Command.Collapse ? tab.Group : command == Command.Expand ? (NotebookTabLabel)target.Tag : null;
            EndPress();
            if (saved != null)
            {
                var menu = host as ToolStripDropDown;
                if (menu != null) menu.Close(ToolStripDropDownCloseReason.ItemClicked);
                close(saved);
            }
            else if (group != null) setCollapsed(group, command == Command.Collapse);
            return;
        }
        else if (m.Msg == cancel || m.Msg == captureChanged) EndPress();
        base.WndProc(ref m);
    }
}
