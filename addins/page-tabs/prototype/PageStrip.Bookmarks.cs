using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Windows.Forms;

internal sealed partial class PageStrip
{
    protected override void OnMouseMove(MouseEventArgs e)
    {
        // Crossing the strip on the way to the single-row menu selects a sibling
        // tool or tab in WinForms, which auto-hides the launcher's dropdown.
        // Leave clicks, keyboard navigation and the popup's own hover handling alone.
        if (e.Button == MouseButtons.None && bookmarks.DropDown.Visible) return;
        base.OnMouseMove(e);
    }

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
        var tools = new MenuToolsRow(id => RunMenuTool(menu, id),
            (items, id) => { if (id == "OneDrive") AddCloudCommands(items); else AddMoveToolCommand(items, id, false); });
        menu.Items.Add(tools);
        menu.LocationChanged += delegate { tools.AlignSettings(); };
        menu.SizeChanged += delegate { tools.AlignSettings(); };
        AttachBookmarkPicker(button, tools, null, null, GlobalPickerFooter());
        // The row also hosts Settings when the OneNote page provider is offline.
        tools.Enabled = true;
        button.DropDownOpening += delegate { Perform(delegate { BuildBookmarksMenu(button); }); };
    }

    private ToolStripItem[] GlobalPickerFooter()
    {
        return new ToolStripItem[] { new ToolStripSeparator(),
            new ToolStripMenuItem("New Quick Note", null, delegate { ClickNewQuickNote(); }),
            new ToolStripMenuItem("Keep current page in a tab", null, delegate { ClickKeepCurrent(); }) };
    }

    private void RunMenuTool(PageActionMenu menu, string id)
    {
        if (id == options.Name)
        {
            if (menu.OpenBookmarkPicker != null) menu.OpenBookmarkPicker.HideDropDown();
            RefreshSettings();
            ((MenuToolsRow)menu.Items[0]).ShowSettings(options.DropDown);
            return;
        }
        // Dismiss the overflow cascade too, so navigation returns to the editor.
        BookmarkPickerMenu.CloseCascade(menu);
        QueueTool(id);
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
        ((MenuToolsRow)button.DropDownItems[0]).ResetFocus();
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
        var tools = (MenuToolsRow)menu[0];
        tools.CloudStatus = pages is INotebookDiscovery ? CloudLabel() : null;
        tools.CloudConnected = CloudConnected;
        tools.Configure(toolGroup.Where(t => t != bookmarks && state.MenuTools.Contains(t.Name) && !state.HiddenTools.Contains(t.Name))
            .OrderBy(t => state.MenuTools.IndexOf(t.Name)), ToolsStripeColor, pages != null, state.ThemesEnabled, AtBottom);
        var desired = new List<ToolStripItem> { tools };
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

internal sealed class MenuToolsRow : BookmarkScopeItem
{
    private readonly Action<string> run;
    private ToolStripDropDown settingsPopup;
    private readonly Action<ToolStripItemCollection, string> moveBack;
    // The permanent page picker occupies the rightmost slot.
    internal string CloudStatus;
    internal void UpdateCloudLabel(string label) { names["OneDrive"] = CloudStatus = label; Invalidate(); }
    internal bool CloudConnected;
    private string[] commands = { WorkingSet.PagePickerToolId };
    private readonly Dictionary<string, string> names = new Dictionary<string, string> { { WorkingSet.PagePickerToolId, BookmarkPicker.CommandName } };
    private string focused = WorkingSet.PagePickerToolId, hovered;
    private readonly HashSet<string> disabled = new HashSet<string>();
    private bool keyboardFocus, themesEnabled, bottomDock;
    private Color band;
    private Bitmap backdrop;
    private ThemeSprites backdropArt;
    private Color backdropFill;
    private int backdropLogoEnd, backdropFade, backdropFallbackEnd;

    internal MenuToolsRow(Action<string> run, Action<ToolStripItemCollection, string> moveBack)
    {
        this.run = run;
        this.moveBack = moveBack;
        Name = WorkingSet.PagePickerToolId;
        AccessibleName = "MoreTabs tools";
        AccessibleDescription = "Use Left and Right to choose a tool, then Enter to open it.";
        HasScopedPicker = true;
    }

    // WinForms consults the owner row again while showing an owned popup. This row's
    // normal dropdown is the notebook picker, which can be much taller than Settings.
    protected override Point DropDownLocation
    {
        get
        {
            if (settingsPopup != null && Owner != null)
                return BookmarkPickerMenu.BesideRow(this, settingsPopup.Visible ? settingsPopup.Size : settingsPopup.GetPreferredSize(Size.Empty));
            return base.DropDownLocation;
        }
    }
    internal void ShowSettings(ToolStripDropDown popup)
    {
        Select();
        settingsPopup = popup;
        popup.OwnerItem = this;
        popup.Show(DropDownLocation);
        AlignSettings();
    }
    internal void AlignSettings()
    {
        if (settingsPopup != null && settingsPopup.Visible && Owner != null && Owner.Visible)
            settingsPopup.Location = DropDownLocation;
    }
    internal void ReleaseSettings() { settingsPopup = null; }
    internal void Configure(IEnumerable<ToolStripItem> items, Color fill, bool canBrowse, bool enableThemes, bool atBottom)
    {
        var placed = items.ToArray();
        disabled.Clear();
        if (!canBrowse) disabled.Add(Name);
        foreach (var item in placed)
        {
            names[item.Name] = item.Name == "Killswitch" ? item.ToolTipText : item.Text;
            if (!item.Enabled) disabled.Add(item.Name);
        }
        commands = new[] { Name }.Concat(placed.Select(i => i.Name)).ToArray();
        if (CloudStatus != null)
        {
            names["OneDrive"] = CloudStatus;
            commands = commands.Concat(new[] { "OneDrive" }).ToArray();
        }
        if (!commands.Contains(focused)) focused = Name;
        if (!commands.Contains(hovered)) hovered = null;
        band = fill;
        themesEnabled = enableThemes;
        bottomDock = atBottom;
        Invalidate();
    }
    private TabRenderer Palette { get { return Owner == null ? null : Owner.Renderer as TabRenderer; } }
    private int CellWidth { get { return HostChrome.Px(26, Palette.Dpi); } }
    internal Rectangle HeaderBounds { get { return PageMenuRow.FaceBounds(this, Palette.Dpi); } }
    internal Rectangle ToolsPillBounds
    {
        get
        {
            var row = HeaderBounds;
            return Rectangle.FromLTRB(Math.Max(row.Left, row.Right - commands.Length * CellWidth), row.Top, row.Right, row.Bottom);
        }
    }
    private int LogoHeight { get { return HostChrome.Px(18, Palette.Dpi); } }
    internal Rectangle LogoBounds
    {
        get
        {
            var header = HeaderBounds;
            int padding = TabRenderer.CornerRadius(Palette.Dpi);
            int width = ToolsPillBounds.Left - header.Left - 2 * padding;
            int height = Math.Min(LogoHeight, header.Height - 2 * HostChrome.Px(2, Palette.Dpi));
            if (width <= 0 || height <= 0) return Rectangle.Empty;
            if (MenuLogo.WidthForHeight(height) > width)
                height = height * width / MenuLogo.WidthForHeight(height);
            return height == 0 ? Rectangle.Empty : new Rectangle(header.Left + padding, header.Top + (header.Height - height) / 2,
                MenuLogo.WidthForHeight(height), height);
        }
    }
    private bool ShowScene { get { return themesEnabled && !Palette.HighContrast; } }
    internal Rectangle SceneBounds { get { return ShowScene ? HeaderBounds : Rectangle.Empty; } }

    private Bitmap HeaderBackdrop(Rectangle header, Color fill)
    {
        var art = Palette.Artwork;
        var source = art.Panorama;
        int fallbackEnd = source == null ? ToolsPillBounds.Left - header.Left : 0;
        int logoEnd = LogoBounds.Right - header.Left;
        int fade = HostChrome.Px(54, Palette.Dpi);
        if (backdrop != null && backdrop.Size == header.Size && backdropArt == art && backdropFallbackEnd == fallbackEnd &&
            backdropFill == fill && backdropLogoEnd == logoEnd && backdropFade == fade) return backdrop;
        var next = new Bitmap(header.Width, header.Height);
        using (var canvas = Graphics.FromImage(next))
        {
            canvas.Clear(fill);
            int width = header.Width - logoEnd;
            if (source != null && width > 0)
            {
                ThemeSprites.DrawPanorama(canvas, source, new Rectangle(logoEnd, 0, width, header.Height));
                var ramp = new Rectangle(logoEnd, 0, Math.Min(fade, width), header.Height);
                using (var veil = new LinearGradientBrush(ramp, fill, Color.FromArgb(0, fill), LinearGradientMode.Horizontal))
                    canvas.FillRectangle(veil, ramp);
            }
            else
            {
                // Keep the original compact art available if a panorama is missing.
                var sprite = art.Scenery;
                int available = fallbackEnd - logoEnd - 2 * HostChrome.Px(3, Palette.Dpi);
                double scale = Math.Min(available / (double)sprite.Width, (header.Height - HostChrome.Px(4, Palette.Dpi)) / (double)sprite.Height);
                if (scale > 0)
                {
                    int w = (int)Math.Round(sprite.Width * scale), h = (int)Math.Round(sprite.Height * scale);
                    ThemeSprites.Draw(canvas, sprite, new Rectangle(logoEnd + (fallbackEnd - logoEnd - w) / 2,
                        (header.Height - h) / 2, w, h));
                }
            }
        }
        if (backdrop != null) backdrop.Dispose();
        backdrop = next;
        backdropArt = art;
        backdropFallbackEnd = fallbackEnd;
        backdropFill = fill;
        backdropLogoEnd = logoEnd;
        backdropFade = fade;
        return backdrop;
    }
    protected override void Dispose(bool disposing)
    {
        if (disposing && backdrop != null) { backdrop.Dispose(); backdrop = null; }
        base.Dispose(disposing);
    }
    internal Rectangle ToolBounds(string id)
    {
        int index = Array.IndexOf(commands, id);
        if (index < 0) return Rectangle.Empty;
        var pill = ToolsPillBounds;
        return Rectangle.Intersect(pill, new Rectangle(pill.Right - (index + 1) * CellWidth, pill.Top, CellWidth, pill.Height));
    }
    internal string ToolAtMenuPoint(Point point)
    {
        point.Offset(-Bounds.X, -Bounds.Y);
        return ToolAt(point);
    }
    private string ToolAt(Point point)
    {
        var pill = ToolsPillBounds;
        return pill.Contains(point) ? commands[(pill.Right - 1 - point.X) / CellWidth] : null;
    }
    public override Size GetPreferredSize(Size constrainingSize)
    {
        return Palette == null || commands == null ? base.GetPreferredSize(constrainingSize) :
            new Size(commands.Length * CellWidth + MenuLogo.WidthForHeight(LogoHeight) +
                (ShowScene ? HostChrome.Px(144, Palette.Dpi) : 0) + 2 * TabRenderer.CornerRadius(Palette.Dpi) + 2 * HostChrome.Px(4, Palette.Dpi), RowHeight(Palette.Dpi));
    }
    protected override void OnMouseMove(MouseEventArgs e)
    {
        keyboardFocus = false;
        var id = ToolAt(e.Location);
        if (hovered == id) return;
        hovered = id;
        if (id != null) focused = id;
        ToolTipText = id == null ? "" : names[id];
        Invalidate();
    }
    protected override void OnMouseLeave(EventArgs e)
    {
        hovered = null;
        ToolTipText = "";
        Invalidate();
        base.OnMouseLeave(e);
    }
    internal void Activate(string id, bool keyboard)
    {
        focused = id;
        if (disabled.Contains(id)) return;
        if (id == Name)
        {
            if (settingsPopup != null) settingsPopup.Close();
            OpenPicker(keyboard);
            return;
        }
        var cell = ToolBounds(id);
        cell.Offset(Bounds.Location);
        if (id == "OneDrive") Context(id, new Point(cell.Left, cell.Bottom));
        else run(id);
    }
    internal void Context(string id, Point point)
    {
        if (id == Name) return;
        if (settingsPopup != null) settingsPopup.Close();
        focused = id;
        ((PageActionMenu)Owner).ShowBookmarkCommands(this, point, items => moveBack(items, id));
    }
    internal void ResetFocus()
    {
        focused = Name;
        hovered = null;
        keyboardFocus = false;
        ToolTipText = "";
    }
    protected override AccessibleObject CreateAccessibilityInstance()
    {
        return new ToolsAccessibleObject(this);
    }
    private sealed class ToolsAccessibleObject : ToolStripItemAccessibleObject
    {
        private readonly MenuToolsRow row;
        internal ToolsAccessibleObject(MenuToolsRow row) : base(row) { this.row = row; }
        public override AccessibleRole Role { get { return AccessibleRole.ToolBar; } }
        public override int GetChildCount() { return row.commands.Length; }
        public override AccessibleObject GetChild(int index)
        {
            if (index < 0 || index >= GetChildCount()) return null;
            return new CommandAccessibleObject(row, row.commands[GetChildCount() - index - 1]);
        }
        public override AccessibleObject HitTest(int x, int y)
        {
            if (row.Owner == null) return null;
            var id = row.ToolAtMenuPoint(row.Owner.PointToClient(new Point(x, y)));
            return id == null ? null : new CommandAccessibleObject(row, id);
        }
    }
    private sealed class CommandAccessibleObject : AccessibleObject
    {
        private readonly MenuToolsRow row;
        private readonly string id;
        internal CommandAccessibleObject(MenuToolsRow row, string id) { this.row = row; this.id = id; }
        public override string Name { get { return row.names[id]; } set { } }
        public override AccessibleObject Parent { get { return row.AccessibilityObject; } }
        public override AccessibleRole Role { get { return AccessibleRole.PushButton; } }
        public override string DefaultAction { get { return "Activate"; } }
        public override AccessibleStates State
        {
            get { return row.disabled.Contains(id) ? AccessibleStates.Unavailable : AccessibleStates.Focusable |
                (id == "Killswitch" && row.Palette.SuppressDecorations ? AccessibleStates.Checked : AccessibleStates.None) |
                (row.Selected && row.focused == id ? AccessibleStates.Focused : AccessibleStates.None); }
        }
        public override Rectangle Bounds
        {
            get
            {
                if (row.Owner == null || !row.Owner.Visible) return Rectangle.Empty;
                var cell = row.ToolBounds(id);
                cell.Offset(row.Bounds.Location);
                return row.Owner.RectangleToScreen(cell);
            }
        }
        public override void DoDefaultAction()
        {
            if (row.Owner != null && row.Owner.Visible && !row.ToolBounds(id).IsEmpty) row.Activate(id, true);
        }
    }
    internal bool HandleKey(Keys key)
    {
        keyboardFocus = true;
        int index = Array.IndexOf(commands, focused);
        if (key == Keys.Enter || key == Keys.Space || key == Keys.Right && index == 0)
        {
            Activate(focused, true);
            return true;
        }
        if (key == Keys.Left && index + 1 < commands.Length || key == Keys.Right && index > 0)
        {
            hovered = null;
            focused = commands[index + (key == Keys.Left ? 1 : -1)];
            Invalidate();
            return true;
        }
        if ((key == Keys.Apps || key == (Keys.Shift | Keys.F10)) && focused != Name)
        {
            var cell = ToolBounds(focused);
            Context(focused, new Point(Bounds.Left + cell.Left, Bounds.Top + cell.Bottom));
            return true;
        }
        return false;
    }
    private void PaintPill(Graphics g, Rectangle bounds, Color fill, Color border)
    {
        using (var outline = FaceOutline(bounds, Palette.Dpi))
        using (var edge = new SolidBrush(border))
            g.FillPath(edge, outline);
        using (var interior = FaceOutline(bounds, Palette.Dpi, HostChrome.Px(1, Palette.Dpi)))
        using (var body = new SolidBrush(fill))
            g.FillPath(body, interior);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var palette = Palette;
        var g = e.Graphics;
        g.Clear(palette.Surface);
        var header = HeaderBounds;
        var pill = ToolsPillBounds;
        if (header.Width < 2 || header.Height < 2 || pill.Width < 2) return;
        Color fill = palette.HighContrast ? SystemColors.Window : band.IsEmpty ? palette.ToolsBand : band;
        Color ink = palette.HighContrast ? SystemColors.WindowText : palette.NotebookInk(fill);
        var saved = g.Save();
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.PixelOffsetMode = PixelOffsetMode.Half;
        Color baseFill = palette.HighContrast ? SystemColors.Window : TabRenderer.Blend(palette.Surface, fill, 24);
        Color baseBorder = palette.HighContrast ? SystemColors.WindowText : TabRenderer.Blend(baseFill, palette.NotebookInk(baseFill), 20);
        PaintPill(g, header, baseFill, baseBorder);
        if (ShowScene)
        {
            using (var shape = FaceOutline(header, palette.Dpi, HostChrome.Px(1, palette.Dpi)))
            using (var texture = new TextureBrush(HeaderBackdrop(header, baseFill), WrapMode.Clamp))
            {
                texture.TranslateTransform(header.Left, header.Top);
                g.FillPath(texture, shape);
            }
        }
        MenuLogo.Draw(g, LogoBounds, baseFill, palette);
        bool glass = ShowScene && palette.Artwork.Panorama != null;
        Color tint = Color.Empty;
        if (glass)
        {
            // Even over solid black or white, these opacities leave at least 4.5:1 for the glyphs.
            bool light = TabRenderer.Luminance(baseFill) > .179;
            ink = light ? Color.Black : Color.White;
            tint = Color.FromArgb(light ? 134 : 150, light ? Color.White : Color.Black);
            using (var outline = FaceOutline(pill, palette.Dpi))
            using (var wash = new SolidBrush(tint))
            using (var edge = new Pen(Color.FromArgb(82, ink), HostChrome.Px(1, palette.Dpi)) { Alignment = PenAlignment.Inset })
            {
                g.FillPath(wash, outline);
                g.DrawPath(edge, outline);
            }
        }
        else PaintPill(g, pill, fill, palette.HighContrast ? ink : TabRenderer.Blend(fill, ink, 24));
        using (var interior = FaceOutline(pill, palette.Dpi, HostChrome.Px(1, palette.Dpi)))
        {
            g.SetClip(interior, CombineMode.Intersect);
            foreach (string id in commands)
            {
                var cell = ToolBounds(id);
                bool hot = (id == "Killswitch" && palette.SuppressDecorations) || id == hovered || (Selected && focused == id &&
                    (keyboardFocus || hovered == null && !Bounds.Contains(Owner.PointToClient(Cursor.Position))));
                Color glyph = disabled.Contains(id) ? (glass ? Color.FromArgb(220, ink) : SystemColors.GrayText) :
                    hot && palette.HighContrast ? SystemColors.HighlightText : ink;
                if (hot) using (var brush = new SolidBrush(palette.HighContrast ? SystemColors.Highlight :
                    glass ? Color.FromArgb(76, tint) : palette.GroupButtonFill(fill)))
                    g.FillRectangle(brush, cell);
                if (id == Name)
                {
                    Color surface = hot ? (palette.HighContrast ? SystemColors.Highlight : palette.GroupButtonFill(fill)) : fill;
                    if (glass)
                    {
                        var scene = backdrop.GetPixel(cell.Left - header.Left + cell.Width / 2, cell.Top - header.Top + cell.Height / 2);
                        surface = TabRenderer.Blend(scene, tint, tint.A * 100 / 255);
                        if (hot) surface = TabRenderer.Blend(surface, tint, 76 * 100 / 255);
                    }
                    palette.PaintPickerButton(g, cell, HostChrome.Px(16, palette.Dpi), surface, glyph, !disabled.Contains(id));
                }
                else if (id == "OneDrive") CloudGlyph.Paint(g, cell, HostChrome.Px(17, palette.Dpi), glyph, CloudConnected, palette.HighContrast);
                else palette.PaintToolIcon(g, cell, (ToolIcon)Enum.Parse(typeof(ToolIcon), id), glyph, false, bottomDock);
            }
        }
        g.Restore(saved);
    }
}
