using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Xml.Linq;

// The same hierarchy can begin with all notebooks, a particular notebook, a
// section group or one section. Only the bookmark picker adds editable stars.
internal sealed class BookmarkPicker
{
    internal const string CommandName = "Pick a page";
    private readonly IPages pages;
    private readonly Func<WorkingSet> readState;
    private readonly Action<Func<WorkingSet, bool>> change;
    private readonly HierarchyPicker hierarchy;
    internal readonly Action<BookmarkLocation> CreatePage;

    private readonly Action<string> showNotice;
    private readonly Action<Func<WorkingSet, bool>> afterDelete;
    private readonly HashSet<string> deleting = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

    internal BookmarkPicker(IPages pages, Func<WorkingSet> readState, Action<Func<WorkingSet, bool>> change, Action<SavedPage> openPage,
        Action<string> showNotice, Action<BookmarkLocation> createPage = null, Action<Func<WorkingSet, bool>> afterDelete = null)
    {
        this.pages = pages;
        this.readState = readState;
        this.change = change;
        this.showNotice = showNotice;
        this.afterDelete = afterDelete ?? change;
        CreatePage = createPage;
        hierarchy = new HierarchyPicker(pages, openPage, null, this);
    }

    internal void Attach(ToolStripDropDownItem opener, BookmarkNotebook notebook = null, BookmarkLocation section = null,
        params ToolStripItem[] footer)
    {
        opener.Enabled = pages != null;
        hierarchy.AttachRoot(opener, section == null ? notebook : section.Notebook, section, footer);
    }
    internal void Enable(PickerRow row, BookmarkNotebook notebook)
    {
        row.EnableBookmark(() => readState().IsBookmarked(notebook), keep => change(s => s.SetBookmarked(notebook, keep)));
        var sync = pages as INotebookSync;
        if (sync == null) return;
        bool closed = notebook.Id.StartsWith(NotebookDiscovery.PathId, StringComparison.Ordinal);
        var discovery = pages as INotebookDiscovery;
        if (closed && discovery == null) return;
        row.EnableSync(delegate {
            try
            {
                var target = closed ? discovery.OpenExistingNotebook(notebook.Path) : notebook;
                if (target == null || String.IsNullOrWhiteSpace(target.Id) || target.Id.StartsWith(NotebookDiscovery.PathId, StringComparison.Ordinal))
                    throw new InvalidOperationException("OneNote could not open this notebook.");
                sync.SyncNotebook(target.Id);
            }
            catch (Exception error)
            {
                if (!(error is COMException || error is UnauthorizedAccessException || error is InvalidOperationException || error is System.IO.IOException)) throw;
                showNotice("Could not sync " + notebook.Name + ". " + error.Message);
                return;
            }
            showNotice("Sync requested for " + notebook.Name + ".");
        }, closed);
    }
    internal bool IsBookmarked(BookmarkNotebook notebook) { return readState().IsBookmarked(notebook); }
    internal bool IsDeletingPage(string id) { return deleting.Contains(id); }
    internal void ShowNotebook(BookmarkPickerMenu menu, BookmarkNotebook notebook, Control source, bool above)
    {
        Rectangle anchor = source.RectangleToScreen(source.ClientRectangle);
        menu.SetAnchor(source, anchor, above);
        hierarchy.PopulateNotebook(menu, notebook);
        menu.ShowAt(source, anchor, above);
    }
    internal void ShowSection(BookmarkPickerMenu menu, BookmarkLocation section, Control source, Point anchor, bool above = false)
    {
        menu.SetAnchor(source, new Rectangle(anchor, Size.Empty), above);
        hierarchy.PopulateSection(menu, section);
        menu.ShowAt(source, new Rectangle(anchor, Size.Empty), above);
    }
    internal void EnableTrash(PickerRow row, string parentId, string location, XElement node, Func<WorkingSet, bool> forget)
    {
        var trash = pages as IPickerTrash;
        if (trash == null) return;
        row.EnableTrash(delegate {
            var owner = row.Owner as BookmarkPickerMenu;
            if (owner == null) return;
            string path = NotebookDiscovery.Location((string)node.Attribute("path"));
            string key = row.KindName == "notebook" && path.Length != 0 ? path : (string)node.Attribute("ID");
            if (deleting.Contains(key)) return;
            string bin;
            try { bin = row.KindName == "notebook" ? NotebookStorage.RecycleBin(path) : "OneNote Recycle Bin"; }
            catch (System.IO.IOException) { showNotice("The notebook location is unavailable."); return; }
            catch (UnauthorizedAccessException) { showNotice("MoreTabs cannot access the notebook location."); return; }
            owner.DeleteChoices.ShowFor(row, location, bin, permanently =>
                Delete(trash, key, parentId, node, permanently, row, owner, forget));
        });
    }

    private async void Delete(IPickerTrash trash, string key, string parentId, XElement node, bool permanently,
        PickerRow row, BookmarkPickerMenu owner, Func<WorkingSet, bool> forget)
    {
        if (!deleting.Add(key)) return;
        try
        {
            try { await trash.DeleteItem(parentId, node, permanently); }
            catch (OperationCanceledException) { return; }
            catch (Exception error)
            {
                if (!(error is COMException || error is UnauthorizedAccessException || error is InvalidOperationException ||
                    error is System.IO.IOException || error is System.Xml.XmlException || error is System.Security.SecurityException)) throw;
                showNotice("Could not delete this " + row.KindName + ". " + error.Message);
                return;
            }
            if (!owner.IsDisposed && owner.Visible && row.Owner == owner)
                BookmarkPickerMenu.CloseCascade(owner);
        }
        finally { deleting.Remove(key); }
        afterDelete(forget);
        if (!owner.IsDisposed && row.Owner == owner)
        {
            if (row.Deleted != null) row.Deleted();
            row.Dispose();
            if (owner.Items.Count == 0)
                owner.Items.Add(new ToolStripMenuItem(row.KindName == "page" ? "No pages" : "No sections") { Enabled = false });
        }
    }
    internal void Enable(PickerRow row, BookmarkLocation section)
    {
        row.EnableBookmark(() => readState().IsBookmarked(section), keep => change(s => s.SetBookmarked(section, keep)));
    }
    internal void Enable(PickerRow row, SavedPage identity, Func<SavedPage> fullPage)
    {
        row.EnableBookmark(() => readState().IsBookmarked(identity), keep => {
            // Obtain the durable link outside the state-file lock.
            var page = fullPage();
            change(s => s.SetBookmarked(page, keep));
        });
        row.EnablePin(() => readState().Tabs.Any(t => t.Pinned && identity.Matches(t.Page)), delegate {
            var page = fullPage();
            change(s => { string key; return s.PinPage(page, out key); });
        });
    }
    internal bool HasUnresolvedPages(BookmarkLocation section, IEnumerable<XElement> nodes)
    {
        // Usually the live IDs are sufficient. For a saved page whose ID no
        // longer appears among its siblings, compare the durable page links.
        var ids = new HashSet<string>(nodes.Select(n => (string)n.Attribute("ID")));
        var state = readState();
        return state.Bookmarks.Concat(state.Tabs.Where(t => t.Pinned).Select(t => t.Page)).Any(page => page.PageGuid != Guid.Empty && !ids.Contains(page.Id) &&
            (page.Location == null || (page.Location.SectionId == section.SectionId && !String.IsNullOrEmpty(section.SectionId)) ||
            (page.Notebook.Name == section.Notebook.Name && page.Location.SectionName == section.SectionName)));
    }
}

internal sealed class BookmarkPickerMenu : HierarchyPickerMenu
{
    private PickerRow pressedAction;
    private PickerAction pressedCommand;
    private bool requestedState, canceled;
    internal int AnchorIndex;
    private PickerDeleteMenu deleteChoices;
    internal PickerDeleteMenu DeleteChoices { get { return deleteChoices ?? (deleteChoices = new PickerDeleteMenu()); } }
    private int openedAt;
    protected override void OnOpened(EventArgs e)
    {
        openedAt = GetMessageTime();
        base.OnOpened(e);
    }
    [DllImport("user32.dll")] private static extern int GetMessageTime();

    internal void DismissOnOutsidePress(Point screenPoint, int time)
    {
        DismissOnOutsidePress(NativeEditorActivity.WindowFromPoint(screenPoint), time);
    }

    internal void DismissOnOutsidePress(IntPtr hit, int time)
    {
        if (!Visible || unchecked(time - openedAt) <= 0) return;
        var root = NativeLayout.RootOf(hit);
        if (ContainsPopup(root)) return;
        Close(ToolStripDropDownCloseReason.AppClicked);
    }

    private bool ContainsPopup(IntPtr window)
    {
        if (window == Handle || (deleteChoices != null && deleteChoices.Visible && window == deleteChoices.Handle)) return true;
        foreach (var row in Items.OfType<PickerRow>())
        {
            if (!row.HasDropDownItems) continue;
            var child = row.DropDown as BookmarkPickerMenu;
            if (child != null && child.Visible && child.ContainsPopup(window)) return true;
        }
        return false;
    }

    internal static void CloseCascade(ToolStripDropDown menu)
    {
        while (menu.OwnerItem != null && menu.OwnerItem.GetCurrentParent() is ToolStripDropDown)
            menu = (ToolStripDropDown)menu.OwnerItem.GetCurrentParent();
        menu.Close();
    }

    protected override void OnItemRemoved(ToolStripItemEventArgs e)
    {
        if (deleteChoices != null && deleteChoices.OwnerItem == e.Item && deleteChoices.Visible) deleteChoices.Close();
        base.OnItemRemoved(e);
    }

    protected override void OnClosed(ToolStripDropDownClosedEventArgs e)
    {
        pressedAction = null;
        canceled = true;
        if (deleteChoices != null && deleteChoices.Visible) deleteChoices.Close();
        base.OnClosed(e);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing && deleteChoices != null) { deleteChoices.Dispose(); deleteChoices = null; }
        base.Dispose(disposing);
    }

    protected override void OnItemClicked(ToolStripItemClickedEventArgs e)
    {
        // WinForms dismisses the entire cascade here, before it dispatches the command's Click.
        if (!(e.ClickedItem is PickerCreateCommand)) base.OnItemClicked(e);
    }

    // WinForms positions cascading menus on opening only. The bookmark popup
    // can now grow, shrink or move under the open hierarchy after each star.
    internal void AlignVisibleBranch(ToolStripItem anchor)
    {
        Location = BesideRow(anchor, Size);
        foreach (var child in Items.OfType<PickerRow>())
            if (child.HasDropDownItems && child.DropDown.Visible)
                ((BookmarkPickerMenu)child.DropDown).AlignVisibleBranch(child);
    }

    internal static Point BesideRow(ToolStripItem anchor, Size size)
    {
        // When a star moves a row between notebook headings, WinForms repositions
        // its open submenu before restoring the row's current display parent.
        var parent = anchor.GetCurrentParent() ?? anchor.Owner;
        var row = parent.RectangleToScreen(anchor.Bounds);
        var screen = Screen.FromRectangle(row).WorkingArea;
        int right = parent.Right - 1, left = parent.Left - size.Width + 1;
        bool preferLeft = parent.DefaultDropDownDirection == ToolStripDropDownDirection.Left;
        bool fitsLeft = left >= screen.Left, fitsRight = right + size.Width <= screen.Right;
        if (fitsLeft != fitsRight) preferLeft = fitsLeft;
        else if (!fitsLeft) preferLeft = parent.Left - screen.Left > screen.Right - parent.Right;
        int x = preferLeft ? left : right;
        return new Point(Math.Max(screen.Left, Math.Min(x, screen.Right - size.Width)),
            Math.Max(screen.Top, Math.Min(row.Top, screen.Bottom - size.Height)));
    }

    private PickerRow ActionAt(Point point, out PickerAction command)
    {
        command = PickerAction.None;
        if (IsInHeader(point)) return null;
        var row = GetItemAt(point) as PickerRow;
        if (row == null || !row.Enabled) return null;
        point.Offset(-row.Bounds.Left, -row.Bounds.Top);
        command = row.ActionAt(point);
        return command == PickerAction.None ? null : row;
    }
    protected override void OnMouseDown(MouseEventArgs e)
    {
        if (e.Button != MouseButtons.Left) return;
        canceled = false;
        pressedAction = ActionAt(e.Location, out pressedCommand);
        if (pressedAction != null)
        {
            requestedState = pressedCommand == PickerAction.Bookmark && !pressedAction.Bookmarked;
            return;
        }
        base.OnMouseDown(e);
    }
    protected override void OnMouseUp(MouseEventArgs e)
    {
        if (e.Button != MouseButtons.Left) return;
        var row = pressedAction;
        pressedAction = null;
        if (canceled) return;
        PickerAction command;
        var released = ActionAt(e.Location, out command);
        if (row != null || released != null)
        {
            if (row != null && row == released && pressedCommand == command)
            {
                if (command == PickerAction.Trash) row.RequestDeletion();
                else if (command == PickerAction.Sync) row.RequestSync();
                else if (command == PickerAction.Pin) { row.Pin(); row.RefreshBookmark(); }
                else SetStar(row, requestedState);
            }
            return;
        }
        base.OnMouseUp(e);
    }
    protected override void OnMouseCaptureChanged(EventArgs e)
    {
        if (!Capture && pressedAction != null) canceled = true;
        base.OnMouseCaptureChanged(e);
    }
    protected override bool ProcessCmdKey(ref Message message, Keys keys)
    {
        if (keys == Keys.F9)
        {
            var row = Items.OfType<PickerRow>().FirstOrDefault(r => r.Selected && r.Enabled && !r.SyncBounds.IsEmpty);
            if (row != null) { row.RequestSync(); return true; }
        }
        if (keys == (Keys.Control | Keys.P))
        {
            var row = Items.OfType<PickerRow>().FirstOrDefault(r => r.Selected && r.Enabled && !r.PinBounds.IsEmpty);
            if (row != null) { row.Pin(); row.RefreshBookmark(); return true; }
        }
        if (keys == Keys.Delete)
        {
            var item = Items.OfType<PickerRow>().FirstOrDefault(r => r.Selected && r.Enabled && !r.TrashBounds.IsEmpty);
            if (item != null) { item.RequestDeletion(); return true; }
        }
        if (keys == (Keys.Control | Keys.D) || keys == Keys.Space)
        {
            var row = Items.OfType<PickerRow>().FirstOrDefault(r => r.Selected && r.Enabled);
            if (row != null)
            {
                SetStar(row, !row.Bookmarked);
                return true;
            }
        }
        return base.ProcessCmdKey(ref message, keys);
    }
    private void SetStar(PickerRow row, bool keep)
    {
        row.SetBookmark(keep);
        row.RefreshBookmark();
    }

    internal void RefreshVisibleStars()
    {
        foreach (var row in Items.OfType<PickerRow>())
        {
            row.RefreshBookmark();
            if (row.HasDropDownItems && row.DropDown.Visible)
                ((BookmarkPickerMenu)row.DropDown).RefreshVisibleStars();
        }
    }
}
