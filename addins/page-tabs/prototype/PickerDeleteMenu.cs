using System;
using System.Drawing;
using System.Windows.Forms;

// A regular child menu keeps the OneNote-hosted strip in its normal message loop.
internal sealed class PickerDeleteMenu : ContextMenuStrip
{
    private ToolStripMenuItem recycle, permanent;
    private Action<bool> commit;

    internal void ShowFor(PickerRow row, string location, string bin, Action<bool> confirmed)
    {
        var parent = row.Owner as BookmarkPickerMenu;
        if (parent == null || !parent.Visible) return;
        if (Visible) Close();
        if (row.HasDropDownItems && row.DropDown.Visible) row.HideDropDown();
        PageStrip.ClearMenu(Items);
        OwnerItem = row;
        Renderer = parent.Renderer;
        ShowImageMargin = false;
        AccessibleName = "Delete " + row.KindName + " " + location;
        var cancel = new ToolStripMenuItem("Cancel");
        Items.Add(cancel);
        permanent = new ToolStripMenuItem("Delete Permanently") { ToolTipText = "Permanently delete " + location };
        Items.Add(permanent);
        recycle = new ToolStripMenuItem("Move to " + (bin ?? "Recycle Bin")) { Enabled = bin != null,
            ToolTipText = bin == null ? "This location has no supported recycle bin." : location };
        Items.Add(recycle);
        commit = confirmed;
        var position = BookmarkPickerMenu.BesideRow(row, GetPreferredSize(Size.Empty));
        row.DeleteMenuLocation = position;
        Show(position);
        cancel.Select();
    }

    protected override void OnItemClicked(ToolStripItemClickedEventArgs e)
    {
        var row = OwnerItem as PickerRow;
        var parent = row == null ? null : row.Owner;
        var action = commit;
        bool permanently = e.ClickedItem == permanent;
        bool confirmed = permanently || (e.ClickedItem == recycle && recycle.Enabled);
        // Close just this menu. Finish mouse/keyboard dispatch before calling desktop OneNote.
        Close();
        if (confirmed && action != null && parent != null && !parent.IsDisposed)
            parent.BeginInvoke((Action)delegate { if (!row.IsDisposed && row.Owner == parent) action(permanently); });
    }

    protected override void OnClosed(ToolStripDropDownClosedEventArgs e)
    {
        var row = OwnerItem as PickerRow;
        if (row != null) row.DeleteMenuLocation = null;
        commit = null;
        base.OnClosed(e);
        OwnerItem = null;
    }
}
