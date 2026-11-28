using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

internal sealed partial class PageStrip
{
    private ToolStripDropDownItem pendingBookmarkRefresh;

    private void ConfigureBookmarksMenu(ToolStripDropDownItem button)
    {
        var menu = (PageActionMenu)button.DropDown;
        menu.ShowImageMargin = menu.ShowCheckMargin = false;
        menu.ShowItemToolTips = true;
        var plus = new BookmarkNewTab();
        menu.Items.Add(plus);
        AttachBookmarkPicker(button, plus, null, null, new ToolStripSeparator(),
            new ToolStripMenuItem("New Quick Note", null, delegate { ClickNewQuickNote(); }),
            new ToolStripMenuItem("Keep current page in a tab", null, delegate { ClickKeepCurrent(); }));
        button.DropDownOpening += delegate { Perform(delegate { BuildBookmarksMenu(button); }); };
        button.DropDownClosed += delegate { if (pendingBookmarkRefresh == button) pendingBookmarkRefresh = null; };
    }

    private void AttachBookmarkPicker(ToolStripDropDownItem button, ToolStripMenuItem item, BookmarkNotebook book,
        BookmarkLocation section, params ToolStripItem[] footer)
    {
        bookmarkPicker.Attach(item, book, section, footer);
        item.DropDownClosed += delegate {
            // A starred item can create or remove the row that owns this submenu.
            // Wait until WinForms finishes dispatching its mouse/keyboard event.
            if (pendingBookmarkRefresh != button || !IsHandleCreated || Disposing) return;
            BeginInvoke((Action)delegate {
                if (!IsDisposed && button.DropDown.Visible && pendingBookmarkRefresh == button)
                    RefreshOpenBookmarksMenu(button);
            });
        };
    }

    private void BuildBookmarksMenu(ToolStripDropDownItem button)
    {
        ApplyState(store.Read());
        var provider = pages as IBookmarkCatalog;
        bool hasPages = state.Bookmarks.Count != 0;
        if (pages != null && (hasPages || state.BookmarkedNotebooks.Count != 0 || state.BookmarkedSections.Count != 0))
        {
            var owners = hasPages ? pages.PageLocations(state.Bookmarks.Select(p => p.Id), true) : new Dictionary<string, BookmarkLocation>();
            var catalog = provider == null ? null : provider.ReadBookmarkCatalog(!hasPages);
            // Older page bookmarks can have a notebook/section name but no section ID.
            // Only promote a name to an ID when the catalog resolves it unambiguously.
            if (catalog != null)
                foreach (var page in state.Bookmarks.Where(p => !owners.ContainsKey(p.Id)))
                {
                    var section = catalog.FindSection(page.Location);
                    if (section != null) owners[page.Id] = section;
                    else if (page.Notebook == null)
                    {
                        var book = catalog.FindNotebook(page.NotebookForMenu());
                        if (book != null) owners[page.Id] = new BookmarkLocation(book, null, Color.Empty);
                    }
                }
            Func<WorkingSet, bool> refresh = s => {
                bool changed = s.UpdateBookmarkOwners(owners);
                if (catalog != null) changed |= s.UpdateBookmarkBranches(catalog.Notebooks, catalog.Sections);
                return changed;
            };
            try { ApplyState(store.Change(refresh)); }
            catch (IOException) { refresh(state); }
            catch (UnauthorizedAccessException) { refresh(state); }
        }
        PopulateBookmarks(button);
    }

    private void RefreshOpenBookmarksMenu(ToolStripDropDownItem button)
    {
        var popup = button.DropDown;
        var open = popup.Items.OfType<ToolStripDropDownItem>().FirstOrDefault(i => i.HasDropDownItems && i.DropDown.Visible);
        if (open != null)
        {
            // Another editor can change a bookmark while this hierarchy is on screen.
            ((BookmarkPickerMenu)open.DropDown).RefreshVisibleStars();
            pendingBookmarkRefresh = button;
            return;
        }
        pendingBookmarkRefresh = null;
        var previous = popup.Items.Cast<ToolStripItem>().FirstOrDefault(item => item.Selected);
        int index = previous == null ? -1 : popup.Items.IndexOf(previous);
        var page = previous == null ? null : previous.Tag as SavedPage;
        var section = previous == null ? null : previous.Tag as BookmarkLocation;
        var heading = previous as BookmarkHeader;
        popup.SuspendLayout();
        try { PopulateBookmarks(button); }
        finally { popup.ResumeLayout(true); }
        if (button == bookmarks) bookmarks.AlignOpenMenu();
        if (index < 0) return;
        var selected = popup.Items.Cast<ToolStripItem>().FirstOrDefault(item =>
            (page != null && page.Matches(item.Tag as SavedPage)) ||
            (section != null && state.SameBookmarkSection(section, item.Tag as BookmarkLocation)) ||
            (heading != null && item is BookmarkHeader && state.SameBookmarkNotebook(heading.Notebook, ((BookmarkHeader)item).Notebook)));
        (selected ?? popup.Items[Math.Min(index, popup.Items.Count - 1)]).Select();
    }

    private void PopulateBookmarks(ToolStripDropDownItem button)
    {
        var menu = button.DropDownItems;
        ClearMenu(menu, 1); // The global + and its picker stay attached to both forms of the menu.
        button.DropDown.MinimumSize = Size.Empty;
        var pagesByBook = state.Bookmarks.ToLookup(page => page.NotebookForMenu().GroupKey);
        var books = state.BookmarkedNotebooks.Concat(state.BookmarkedSections.Select(s => s.Notebook))
            .Concat(state.Bookmarks.Select(page => page.NotebookForMenu()))
            .GroupBy(book => book.GroupKey).Select(g => g.First()).OrderBy(book => book.Name, StringComparer.CurrentCultureIgnoreCase);
        var active = state.Tabs.Find(tab => tab.Key == activeKey);
        foreach (var book in books)
        {
            var header = NotebookHeading(book);
            header.EnableBookmarkActions(() => Perform(delegate { ApplyState(store.Change(s => s.SetBookmarked(book, false))); }));
            menu.Add(header);
            AttachBookmarkPicker(button, header, book, null);
            var bookPages = pagesByBook[book.GroupKey];
            foreach (var page in bookPages) AddBookmarkRow(button, page, page.Location, book, active);
            foreach (var section in state.BookmarkedSections.Where(s => state.SameBookmarkNotebook(s.Notebook, book)))
                if (!bookPages.Any(page => state.SameBookmarkSection(page.Location, section)))
                    AddBookmarkRow(button, null, section, book, null);
        }
        SizePageMenu(button.DropDown);
    }

    private void AddBookmarkRow(ToolStripDropDownItem button, SavedPage page, BookmarkLocation section, BookmarkNotebook book, SavedTab active)
    {
        bool current = active != null && page != null && page.Matches(active.Page);
        Action remove = null, pin = null;
        if (page != null)
        {
            remove = () => Perform(delegate { RemoveBookmark(page); });
            pin = () => Perform(delegate { button.HideDropDown(); OpenSaved(page, pin: true); });
        }
        var row = new PageMenuRow(page, section, section == null ? Color.Empty : section.SectionColor,
            current, current ? selectedTabFont : tabFont, captionFont, appearance.Dpi, AtBottom, remove, pin) {
            Tag = (object)page ?? section, Bookmarked = page != null,
            Pinned = page != null && state.Tabs.Any(tab => tab.Pinned && page.Matches(tab.Page))
        };
        Action removeSection = null;
        // Old files can have two identically named sections and no IDs. Until
        // OneNote identifies the section, only the page's own X is unambiguous.
        if (section != null && section.SectionId.Length != 0)
            removeSection = () => Perform(delegate { ApplyState(store.Change(s => s.SetBookmarked(section, false))); });
        row.EnableSectionActions(removeSection);
        if (page != null) row.Click += delegate { Perform(delegate { button.HideDropDown(); OpenSaved(page); }); };
        button.DropDownItems.Add(row);
        // An unknown section is still a scoped picker. Do not broaden it to the whole notebook.
        AttachBookmarkPicker(button, row, book, section ?? new BookmarkLocation(book, null, Color.Empty));
    }
}

internal sealed class BookmarkNewTab : ToolStripMenuItem
{
    internal BookmarkNewTab() : base("New tab")
    {
        Name = "NewTab";
        AccessibleName = Text;
        ToolTipText = AccessibleDescription = "Browse all notebooks to open a tab or edit bookmarks.";
    }

    public override Size GetPreferredSize(Size constrainingSize)
    {
        var palette = Owner == null ? null : Owner.Renderer as TabRenderer;
        if (palette == null) return base.GetPreferredSize(constrainingSize);
        return new Size(TextRenderer.MeasureText(Text, Font).Width + HostChrome.Px(72, palette.Dpi),
            Math.Max(Font.Height + HostChrome.Px(10, palette.Dpi), HostChrome.Px(30, palette.Dpi)));
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var palette = (TabRenderer)Owner.Renderer;
        var face = PageMenuRow.FaceBounds(this, palette.Dpi);
        bool hot = Selected || Pressed;
        var ink = hot && palette.HighContrast ? SystemColors.HighlightText : palette.Ink;
        e.Graphics.Clear(hot ? palette.Hover : palette.Surface);
        var glyph = new Rectangle(face.Left, face.Top, HostChrome.Px(22, palette.Dpi), face.Height);
        palette.PaintToolIcon(e.Graphics, glyph, ToolIcon.NewTab, ink);
        var arrow = new Rectangle(face.Right - glyph.Width, face.Top, glyph.Width, face.Height);
        palette.DrawArrow(new ToolStripArrowRenderEventArgs(e.Graphics, this, arrow, ink, ArrowDirection.Right));
        var title = Rectangle.FromLTRB(glyph.Right, face.Top, Math.Max(glyph.Right, arrow.Left), face.Bottom);
        TextRenderer.DrawText(e.Graphics, Text, Font, title, ink, TextFormatFlags.NoPadding |
            TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis);
    }
}
