using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

internal sealed partial class PageStrip
{
    private void ConfigureBookmarksMenu(ToolStripDropDownItem button)
    {
        var menu = (PageActionMenu)button.DropDown;
        menu.ConfigureBookmarkStyles(book => state.BookmarkEffectFor(book), book => state.BookmarkPatternFor(book),
            book => state.BookmarkPatternAnimatedFor(book), (items, book) => {
            items.Add(PatternMenu(state.BookmarkPatternFor(book), (s, pattern) => s.SetBookmarkPattern(book, pattern),
                state.BookmarkPatternAnimatedFor(book), (s, loop) => s.SetBookmarkPatternAnimated(book, loop), true));
            items.Add(EffectMenu(state.BookmarkEffectFor(book), (s, effect) => s.SetBookmarkEffect(book, effect), true));
        }, () => allowAnimation && !highContrast);
        menu.ShowImageMargin = menu.ShowCheckMargin = false;
        menu.ShowItemToolTips = true;
        var plus = new BookmarkNewTab();
        menu.Items.Add(plus);
        AttachBookmarkPicker(button, plus, null, null, new ToolStripSeparator(),
            new ToolStripMenuItem("New Quick Note", null, delegate { ClickNewQuickNote(); }),
            new ToolStripMenuItem("Keep current page in a tab", null, delegate { ClickKeepCurrent(); }));
        button.DropDownOpening += delegate { Perform(delegate { BuildBookmarksMenu(button); }); };
    }

    private void AttachBookmarkPicker(ToolStripDropDownItem button, ToolStripMenuItem item, BookmarkNotebook book,
        BookmarkLocation section, params ToolStripItem[] footer)
    {
        bookmarkPicker.Attach(item, book, section, footer);
        var menu = (PageActionMenu)button.DropDown;
        item.DropDownOpened += delegate { menu.OpenBookmarkPicker = item; };
        item.DropDownClosed += delegate {
            if (menu.OpenBookmarkPicker == item) menu.OpenBookmarkPicker = null;
            if (item.Owner != null || item.IsDisposed || !IsHandleCreated || Disposing) return;
            // Native menu navigation still uses the closing picker's handle after
            // this event. Release the detached row once WinForms finishes the close.
            int index = ((BookmarkPickerMenu)item.DropDown).AnchorIndex;
            BeginInvoke((Action)delegate {
                if (!item.IsDisposed) item.Dispose();
                if (menu.IsDisposed || !menu.Visible || menu.OpenBookmarkPicker != null ||
                    menu.BookmarkContextMenu.Visible) return;
                var items = menu.Items;
                if (!items.Cast<ToolStripItem>().Any(i => i.Selected))
                    items[Math.Min(index, items.Count - 1)].Select();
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
                if (catalog != null) changed |= s.UpdateBookmarkBranches(catalog);
                return changed;
            };
            try { ApplyState(store.Change(refresh)); }
            catch (IOException) { refresh(state); }
            catch (UnauthorizedAccessException) { refresh(state); }
        }
        PopulateBookmarks(button, false);
    }

    private void RefreshOpenBookmarksMenu(ToolStripDropDownItem button)
    {
        var popup = (PageActionMenu)button.DropDown;
        var open = popup.OpenBookmarkPicker;
        var previous = popup.Items.Cast<ToolStripItem>().FirstOrDefault(item => item.Selected);
        int index = previous == null ? -1 : popup.Items.IndexOf(previous);
        if (open != null && open.Owner == popup) ((BookmarkPickerMenu)open.DropDown).AnchorIndex = popup.Items.IndexOf(open);
        popup.SuspendLayout();
        try { PopulateBookmarks(button, true); }
        finally { popup.ResumeLayout(true); }
        if (button == bookmarks) bookmarks.AlignOpenMenu();
        if (open != null && !open.IsDisposed && open.DropDown.Visible)
        {
            var picker = (BookmarkPickerMenu)open.DropDown;
            picker.RefreshVisibleStars();
            var anchor = open.Owner == popup ? open : NearestBookmarkAnchor(popup, open, picker.AnchorIndex);
            picker.AnchorIndex = popup.Items.IndexOf(anchor);
            picker.AlignVisibleBranch(anchor);
        }
        else if (index >= 0 && previous.Owner != popup)
            NearestBookmarkAnchor(popup, previous, index).Select();
    }

    private ToolStripItem NearestBookmarkAnchor(PageActionMenu menu, ToolStripItem previous, int index)
    {
        var page = previous.Tag as SavedPage;
        var section = page == null ? previous.Tag as BookmarkLocation : page.Location;
        var rows = menu.Items.OfType<PageMenuRow>();
        if (page != null)
        {
            var samePage = rows.FirstOrDefault(r => page.Matches(r.Tag as SavedPage));
            if (samePage != null) return samePage;
        }
        if (section != null)
        {
            var sameSection = rows.FirstOrDefault(r => state.SameBookmarkSection(section,
                r.Tag is SavedPage ? ((SavedPage)r.Tag).Location : r.Tag as BookmarkLocation));
            if (sameSection != null) return sameSection;
        }
        var header = previous as BookmarkHeader;
        var book = header != null ? header.Notebook : section != null ? section.Notebook : null;
        if (book != null)
        {
            var sameBook = menu.Items.OfType<BookmarkHeader>().FirstOrDefault(h => state.SameBookmarkNotebook(book, h.Notebook));
            if (sameBook != null) return sameBook;
        }
        return menu.Items[Math.Min(index, menu.Items.Count - 1)];
    }

    private void PopulateBookmarks(ToolStripDropDownItem button, bool reuse)
    {
        var menu = button.DropDownItems;
        var oldItems = reuse ? menu.Cast<ToolStripItem>().ToArray() : new ToolStripItem[0];
        var headers = oldItems.OfType<BookmarkHeader>().ToDictionary(h => h.Notebook.GroupKey);
        var pagesById = oldItems.OfType<PageMenuRow>().Where(r => r.Tag is SavedPage).ToDictionary(r => ((SavedPage)r.Tag).Id);
        var emptySections = oldItems.OfType<PageMenuRow>().Where(r => r.Tag is BookmarkLocation).ToArray();
        var desired = new List<ToolStripItem> { menu[0] };
        button.DropDown.MinimumSize = Size.Empty;
        var pagesByBook = state.Bookmarks.ToLookup(page => page.NotebookForMenu().GroupKey);
        var books = state.BookmarkedNotebooks.Concat(state.BookmarkedSections.Select(s => s.Notebook))
            .Concat(state.Bookmarks.Select(page => page.NotebookForMenu()))
            .GroupBy(book => book.GroupKey).Select(g => g.First()).OrderBy(book => book.Name, StringComparer.CurrentCultureIgnoreCase);
        var active = state.Tabs.Find(tab => tab.Key == activeKey);
        foreach (var book in books)
        {
            BookmarkHeader header;
            var fill = state.ThemesEnabled ? appearance.NotebookCover(book.Color, book.GroupKey) : Color.Empty;
            if (!headers.TryGetValue(book.GroupKey, out header) || !book.SameAs(header.Notebook) || header.CoverColor != fill)
            {
                header = NotebookHeading(book);
                header.EnableBookmarkActions(() => Perform(delegate { ApplyState(store.Change(s => s.SetBookmarked(book, false))); }));
                AttachBookmarkPicker(button, header, book, null);
            }
            desired.Add(header);
            var bookPages = pagesByBook[book.GroupKey];
            foreach (var page in bookPages)
            {
                PageMenuRow row;
                bool current = active != null && page.Matches(active.Page);
                if (!pagesById.TryGetValue(page.Id, out row) || !SameBookmarkRow(row, page, current))
                    row = CreateBookmarkRow(button, page, page.Location, book, current);
                row.Pinned = state.Tabs.Any(tab => tab.Pinned && page.Matches(tab.Page));
                row.BookmarkPattern = page.BookmarkPattern;
                row.BookmarkPatternAnimated = page.BookmarkPatternAnimated;
                desired.Add(row);
            }
            foreach (var section in state.BookmarkedSections.Where(s => state.SameBookmarkNotebook(s.Notebook, book)))
                if (!bookPages.Any(page => state.SameBookmarkSection(page.Location, section)))
                    desired.Add(emptySections.FirstOrDefault(r => section.SameAs((BookmarkLocation)r.Tag) &&
                        section.RetainedAfterPageRemoval == ((BookmarkLocation)r.Tag).RetainedAfterPageRemoval &&
                        r.Font == tabFont && r.AtBottom == AtBottom) ?? CreateBookmarkRow(button, null, section, book, false));
        }
        var keep = new HashSet<ToolStripItem>(desired);
        foreach (var item in menu.Cast<ToolStripMenuItem>().Where(i => !keep.Contains(i)).ToArray())
        {
            menu.Remove(item);
            if (!item.DropDown.Visible) item.Dispose();
            else
            {
                // The usual owner collection can no longer dispose this item if
                // OneNote closes before the picker finishes its dismissal.
                EventHandler release = delegate { item.Dispose(); };
                var popup = button.DropDown;
                popup.Disposed += release;
                item.Disposed += delegate { popup.Disposed -= release; };
            }
        }
        for (int i = 1; i < desired.Count; i++)
            if (i >= menu.Count || menu[i] != desired[i]) menu.Insert(i, desired[i]);
        SizePageMenu(button.DropDown);
        button.DropDown.Invalidate();
    }

    private bool SameBookmarkRow(PageMenuRow row, SavedPage page, bool current)
    {
        var before = (SavedPage)row.Tag;
        return before.Caption == page.Caption && before.Link == page.Link &&
            (page.Location == null ? before.Location == null : page.Location.SameAs(before.Location)) &&
            row.Checked == current && row.Font == (current ? selectedTabFont : tabFont) && row.AtBottom == AtBottom;
    }

    private PageMenuRow CreateBookmarkRow(ToolStripDropDownItem button, SavedPage page, BookmarkLocation section, BookmarkNotebook book, bool current)
    {
        Action remove = null, pin = null;
        if (page != null)
        {
            remove = () => Perform(delegate { RemoveBookmark(page); });
            pin = () => Perform(delegate { button.HideDropDown(); OpenSaved(page, pin: true); });
        }
        var row = new PageMenuRow(page, section, section == null ? Color.Empty : section.SectionColor,
            current, current ? selectedTabFont : tabFont, captionFont, appearance.Dpi, AtBottom, remove, pin) {
            Tag = (object)page ?? section, Bookmarked = page != null
        };
        Action removeSection = null;
        // Old files can have two identically named sections and no IDs. Until
        // OneNote identifies the section, only the page's own X is unambiguous.
        if (section != null && (section.SectionId.Length != 0 || page == null))
            removeSection = () => Perform(delegate { ApplyState(store.Change(s =>
                (section.SectionId.Length != 0 || !s.Bookmarks.Any(p => s.SameBookmarkSection(p.Location, section))) &&
                s.SetBookmarked(section, false))); });
        row.EnableSectionActions(removeSection);
        if (page != null)
        {
            row.CreatePatternMenu = () => PatternMenu(row.BookmarkPattern, (s, pattern) => s.SetBookmarkPattern(page, pattern),
                row.BookmarkPatternAnimated, (s, loop) => s.SetBookmarkPatternAnimated(page, loop), true);
            row.Click += delegate { Perform(delegate { button.HideDropDown(); OpenSaved(page); }); };
        }
        // An unknown section is still a scoped picker. Do not broaden it to the whole notebook.
        AttachBookmarkPicker(button, row, book, section ?? new BookmarkLocation(book, null, Color.Empty));
        return row;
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
