using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using System.Xml.Linq;

// The same hierarchy can begin with all notebooks, a particular notebook, a
// section group or one section. Only the bookmark picker adds editable stars.
internal sealed class BookmarkPicker
{
    private readonly IPages pages;
    private readonly Func<WorkingSet> readState;
    private readonly Action<Func<WorkingSet, bool>> change;
    private readonly HierarchyPicker hierarchy;

    internal BookmarkPicker(IPages pages, Func<WorkingSet> readState, Action<Func<WorkingSet, bool>> change, Action<SavedPage> openPage)
    {
        this.pages = pages;
        this.readState = readState;
        this.change = change;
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
    }
    internal bool HasUnresolvedPages(BookmarkLocation section, IEnumerable<XElement> nodes)
    {
        // Usually the live IDs are sufficient. For a saved page whose ID no
        // longer appears among its siblings, compare the durable page links.
        var ids = new HashSet<string>(nodes.Select(n => (string)n.Attribute("ID")));
        return readState().Bookmarks.Any(page => page.PageGuid != Guid.Empty && !ids.Contains(page.Id) &&
            (page.Location == null || (page.Location.SectionId == section.SectionId && !String.IsNullOrEmpty(section.SectionId)) ||
            (page.Notebook.Name == section.Notebook.Name && page.Location.SectionName == section.SectionName)));
    }
}

internal sealed class BookmarkPickerMenu : ToolStripDropDownMenu
{
    private PickerRow pressedStar;
    private bool requestedState, canceled;
    internal int AnchorIndex;

    // WinForms positions cascading menus on opening only. The bookmark popup
    // can now grow, shrink or move under the open hierarchy after each star.
    internal void AlignVisibleBranch(ToolStripItem anchor)
    {
        var parent = anchor.Owner;
        var row = parent.RectangleToScreen(anchor.Bounds);
        var screen = Screen.FromRectangle(row).WorkingArea;
        int right = parent.Right - 1, left = parent.Left - Width + 1;
        bool preferLeft = parent.DefaultDropDownDirection == ToolStripDropDownDirection.Left;
        int x = preferLeft ? left : right;
        if (x < screen.Left || x + Width > screen.Right) x = preferLeft ? right : left;
        Location = new Point(Math.Max(screen.Left, Math.Min(x, screen.Right - Width)),
            Math.Max(screen.Top, Math.Min(row.Top, screen.Bottom - Height)));
        foreach (var child in Items.OfType<PickerRow>())
            if (child.HasDropDownItems && child.DropDown.Visible)
                ((BookmarkPickerMenu)child.DropDown).AlignVisibleBranch(child);
    }

    private PickerRow StarAt(Point point)
    {
        var row = GetItemAt(point) as PickerRow;
        if (row == null || !row.Enabled) return null;
        point.Offset(-row.Bounds.Left, -row.Bounds.Top);
        return row.BookmarkBounds.Contains(point) ? row : null;
    }
    protected override void OnMouseDown(MouseEventArgs e)
    {
        if (e.Button != MouseButtons.Left) return;
        canceled = false;
        pressedStar = StarAt(e.Location);
        if (pressedStar != null)
        {
            requestedState = !pressedStar.Bookmarked;
            return;
        }
        base.OnMouseDown(e);
    }
    protected override void OnMouseUp(MouseEventArgs e)
    {
        if (e.Button != MouseButtons.Left) return;
        var row = pressedStar;
        pressedStar = null;
        if (canceled) return;
        var released = StarAt(e.Location);
        if (row != null || released != null)
        {
            if (row != null && row == released) SetStar(row, requestedState);
            return;
        }
        base.OnMouseUp(e);
    }
    protected override void OnMouseCaptureChanged(EventArgs e)
    {
        if (!Capture && pressedStar != null) canceled = true;
        base.OnMouseCaptureChanged(e);
    }
    protected override bool ProcessCmdKey(ref Message message, Keys keys)
    {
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
