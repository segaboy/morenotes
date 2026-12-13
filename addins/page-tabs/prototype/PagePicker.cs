using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Linq;

// Opening a branch reads just that level of the hierarchy.
internal class AnchoredPicker : StripMenuButton
{
    internal Rectangle ScreenAnchor()
    {
        var strip = Owner as PageStrip;
        if (strip == null || strip.Host == null) return GetCurrentParent().RectangleToScreen(Bounds);
        var host = strip.Host;
        return host.RectangleToScreen(new Rectangle(strip.Left + Bounds.Left, host.Padding.Top, Width,
            host.ClientSize.Height - host.Padding.Top));
    }

    protected override Point DropDownLocation
    {
        get
        {
            var strip = Owner as PageStrip;
            if (strip == null || strip.Host == null) return base.DropDownLocation;
            return MenuLocation(ScreenAnchor(), strip.AtBottom);
        }
    }
}

internal enum PickerRowKind { Notebook, SectionGroup, Section, Page }
internal enum PickerAction { None, Pin, Bookmark, Sync, Trash }

internal class PickerCommandItem : ToolStripMenuItem
{
    internal PickerCommandItem(ToolStripDropDown menu, string text, EventHandler create = null) : base(text, null, create)
    {
        AutoSize = false;
        Size = PickerRow.ItemSize(menu);
        uint dpi = ((TabRenderer)menu.Renderer).Dpi;
        // Keep the normal button height and make room around it in the header.
        Height += 2 * (HostChrome.TabGroupPadding(dpi) - HostChrome.Px(2, dpi));
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var menu = Owner as HierarchyPickerMenu;
        if (menu == null) { base.OnPaint(e); return; }
        PaintCommand(e.Graphics, menu);
    }

    protected override void SetBounds(Rectangle bounds)
    {
        var menu = Owner as HierarchyPickerMenu;
        if (menu != null && menu.Items.Count > 0 && menu.Items[0] == this)
            bounds.Y = menu.Padding.Top + Margin.Top;
        base.SetBounds(bounds);
    }

    internal void PaintCommand(Graphics graphics, HierarchyPickerMenu menu)
    {
        var palette = (TabRenderer)menu.Renderer;
        bool hot = Selected || Pressed;
        Color face = menu.Accent.IsEmpty || palette.HighContrast ? palette.Surface : menu.Accent;
        using (var fill = new SolidBrush(face)) graphics.FillRectangle(fill, 0, 0, Width, Height);
        Color button = palette.HighContrast ? (hot ? SystemColors.Highlight : SystemColors.Control) :
            TabRenderer.Blend(face, palette.NotebookInk(face), Pressed ? 35 : hot ? 26 : 13);
        Color ink = palette.HighContrast ? (hot ? SystemColors.HighlightText : SystemColors.ControlText) : palette.NotebookInk(button);
        int inset = HostChrome.Px(6, palette.Dpi), gap = HostChrome.Px(4, palette.Dpi), icon = HostChrome.Px(16, palette.Dpi);
        int verticalMargin = HostChrome.TabGroupPadding(palette.Dpi);
        int endMargin = verticalMargin + HostChrome.TabSideMargin(palette.Dpi);
        var flags = TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter;
        int textWidth = TextRenderer.MeasureText(graphics, Text, Font, Size.Empty, flags).Width;
        int right = Width - endMargin, left = Math.Max(endMargin, right - textWidth - icon - gap - 2 * inset);
        var box = Rectangle.FromLTRB(left, verticalMargin, right, Height - verticalMargin);
        if (box.Width <= 0 || box.Height <= 0) return;
        var saved = graphics.Save();
        graphics.SmoothingMode = SmoothingMode.AntiAlias;
        // Match the tab face's pixel grid so opposite edges have equal coverage.
        graphics.PixelOffsetMode = PixelOffsetMode.Half;
        using (var shape = BookmarkScopeItem.FaceOutline(box, TabRenderer.CornerRadius(palette.Dpi), true, true))
        using (var fill = new SolidBrush(button)) graphics.FillPath(fill, shape);
        graphics.Restore(saved);
        var glyph = new Rectangle(left + inset, 0, icon, Height);
        palette.PaintToolIcon(graphics, glyph, ToolIcon.NewNote, ink);
        var label = Rectangle.FromLTRB(glyph.Right + gap, 0, right - inset, Height);
        TextRenderer.DrawText(graphics, Text, Font, label, ink, flags | TextFormatFlags.EndEllipsis |
            TextFormatFlags.PreserveGraphicsTranslateTransform | TextFormatFlags.PreserveGraphicsClipping);
    }
}

// Keep the native menu item for submenu navigation, keyboard selection and accessibility.
internal sealed class PickerRow : ToolStripMenuItem
{
    private readonly PickerRowKind kind;
    private readonly Color storedColor;
    private Func<bool> isBookmarked;
    private Action<bool> setBookmark;
    private PickerAction hovered;
    private Func<bool> isPinned;
    private Action pinPage;
    private Action deleteItem;
    private Action syncNotebook;
    private string syncTip;
    private string rowTip;
    internal Point? DeleteMenuLocation;
    // WinForms asks the owner row for its popup location, even for a separate
    // context menu. A page has no ordinary submenu to supply that position.
    protected override Point DropDownLocation
    {
        get
        {
            if (DeleteMenuLocation.HasValue) return DeleteMenuLocation.Value;
            if (Owner is ToolStripDropDown && Owner.Visible && HasDropDownItems)
                return BookmarkPickerMenu.BesideRow(this, DropDown.Size);
            return base.DropDownLocation;
        }
    }
    internal Action BookmarkChanged;
    internal Action Deleted;
    internal string KindName { get { return kind == PickerRowKind.SectionGroup ? "section group" : kind.ToString().ToLowerInvariant(); } }
    internal int PageDepth { get; private set; }
    internal PickerRow(PickerRowKind kind, string name, string id, Color color, ToolStripDropDown menu, int depth = 0)
        : base(name.Replace("&", "&&"))
    {
        this.kind = kind;
        storedColor = color;
        PageDepth = depth;
        Tag = id;
        AccessibleName = ToolTipText = name;
        AutoSize = false;
        Size = ItemSize(menu);
    }
    internal static Size ItemSize(ToolStripDropDown menu)
    {
        uint dpi = ((TabRenderer)menu.Renderer).Dpi;
        return new Size(Math.Max(1, menu.Width - menu.Padding.Horizontal),
            Math.Max(HostChrome.Px(28, dpi), menu.Font.Height + HostChrome.Px(6, dpi)));
    }

    internal void EnableBookmark(Func<bool> read, Action<bool> write)
    {
        isBookmarked = read;
        setBookmark = write;
        rowTip = ToolTipText;
        AccessibleDescription = rowTip + ". Ctrl+D toggles the bookmark.";
    }
    internal bool Bookmarked { get { return isBookmarked != null && isBookmarked(); } }
    internal bool Pinned { get { return isPinned != null && isPinned(); } }
    internal void EnablePin(Func<bool> read, Action pin)
    {
        isPinned = read;
        pinPage = pin;
        AccessibleDescription += " Ctrl+P adds this page to pinned tabs.";
    }
    internal void Pin() { if (pinPage != null && !Pinned) pinPage(); }
    private Rectangle ActionCell(int index)
    {
        if (Owner == null) return Rectangle.Empty;
        uint dpi = ((TabRenderer)Owner.Renderer).Dpi;
        int width = HostChrome.Px(22, dpi);
        return new Rectangle(HostChrome.Px(3, dpi) + index * width, 0, width, Height);
    }
    internal Rectangle PinBounds { get { return pinPage == null ? Rectangle.Empty : ActionCell(0); } }
    internal Rectangle BookmarkBounds { get { return setBookmark == null ? Rectangle.Empty : ActionCell(pinPage == null ? 0 : 1); } }
    internal Rectangle SyncBounds { get { return syncNotebook == null ? Rectangle.Empty : ActionCell(1); } }
    internal Rectangle TrashBounds { get { return deleteItem == null ? Rectangle.Empty : ActionCell((pinPage == null ? 0 : 1) + (setBookmark == null ? 0 : 1) + (syncNotebook == null ? 0 : 1)); } }
    internal int PageWidth(uint dpi)
    {
        int text = TextRenderer.MeasureText(AccessibleName, Font, Size.Empty,
            TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding).Width;
        return text + PinBounds.Width + BookmarkBounds.Width + SyncBounds.Width + TrashBounds.Width + HostChrome.Px(21 + 16 * PageDepth, dpi);
    }
    internal void EnableTrash(Action action)
    {
        deleteItem = action;
        AccessibleDescription += " Press Delete for " + KindName + " deletion options.";
    }
    internal void RequestDeletion() { if (deleteItem != null) deleteItem(); }
    internal void EnableSync(Action sync, bool closed)
    {
        syncNotebook = sync;
        syncTip = closed ? "Open and sync this notebook" : "Sync this notebook";
        AccessibleDescription += " F9: " + syncTip + ".";
    }
    internal void RequestSync() { if (syncNotebook != null) syncNotebook(); }
    internal PickerAction ActionAt(Point p)
    {
        if (PinBounds.Contains(p)) return PickerAction.Pin;
        if (BookmarkBounds.Contains(p)) return PickerAction.Bookmark;
        if (SyncBounds.Contains(p)) return PickerAction.Sync;
        return TrashBounds.Contains(p) ? PickerAction.Trash : PickerAction.None;
    }
    internal void SetBookmark(bool keep)
    {
        if (setBookmark != null)
        {
            setBookmark(keep);
            if (BookmarkChanged != null) BookmarkChanged();
        }
    }
    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        ShowHover(ActionAt(e.Location));
    }
    protected override void OnMouseLeave(EventArgs e)
    {
        ShowHover(PickerAction.None);
        base.OnMouseLeave(e);
    }
    private void ShowHover(PickerAction action)
    {
        if (action == hovered) return;
        hovered = action;
        RefreshBookmark();
    }
    internal void RefreshBookmark()
    {
        if (setBookmark == null) return;
        ToolTipText = hovered == PickerAction.Trash ? "Delete " + KindName + "..." :
            hovered == PickerAction.Sync ? syncTip :
            hovered == PickerAction.Pin ? (Pinned ? "Already in pinned tabs" : "Add to pinned tabs") :
            hovered == PickerAction.Bookmark ? (Bookmarked ? "Remove bookmark" : "Add bookmark") : rowTip;
        Invalidate();
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var palette = (TabRenderer)Owner.Renderer;
        bool hot = Selected || Pressed;
        Color background = hot ? palette.Hover : palette.Surface;
        Color ink = hot && palette.HighContrast ? SystemColors.HighlightText : palette.Ink;
        var g = e.Graphics;
        g.Clear(background);

        int inset = HostChrome.Px(8, palette.Dpi);
        var pin = PinBounds;
        var star = BookmarkBounds;
        var trash = TrashBounds;
        Rectangle sync = SyncBounds;
        int actions = pin.Width + star.Width + sync.Width + trash.Width;
        Color toolsFace = background, toolsInk = ink;
        var menu = Owner as HierarchyPickerMenu;
        if (actions > 0 && menu != null && !menu.Accent.IsEmpty && !palette.HighContrast)
        {
            toolsFace = TabRenderer.Blend(menu.Accent, Color.White, 32);
            toolsInk = palette.NotebookInk(toolsFace);
            using (var brush = new SolidBrush(toolsFace))
                g.FillRectangle(brush, 0, 0, actions + 2 * HostChrome.Px(3, palette.Dpi), Height);
        }
        if (!pin.IsEmpty) palette.PaintPinGlyph(g, pin, toolsInk, toolsFace, Pinned, hovered == PickerAction.Pin);
        if (!star.IsEmpty) palette.PaintBookmarkGlyph(g, star, toolsInk, toolsFace, Bookmarked, hovered == PickerAction.Bookmark);
        if (!sync.IsEmpty) palette.PaintToolIcon(g, sync, ToolIcon.SyncNotebook, toolsInk, compact: hovered != PickerAction.Sync);
        if (!trash.IsEmpty) DrawTrash(g, trash, toolsInk, hovered == PickerAction.Trash, palette.Dpi);
        int left = inset + actions;
        int textLeft = actions + HostChrome.Px(kind == PickerRowKind.Page ? 12 + 16 * PageDepth : 36, palette.Dpi);
        if (kind != PickerRowKind.Page)
        {
            int height = HostChrome.Px(20, palette.Dpi);
            Color color = kind == PickerRowKind.Notebook ? palette.NotebookCover(storedColor, "id:" + (string)Tag) :
                palette.SectionFill(storedColor, AccessibleName);
            if (palette.HighContrast || (storedColor.IsEmpty && !palette.UsesCustomColors)) color = ink;
            DrawIcon(g, left, height, palette, color, ink, background);
        }
        int right = Math.Min(Width, Owner.ClientSize.Width - Bounds.Left) - inset;
        int arrow = HasDropDownItems ? HostChrome.Px(10, palette.Dpi) : 0;
        var title = new Rectangle(textLeft, 0, Math.Max(0, right - arrow - textLeft), Height);
        TextRenderer.DrawText(g, AccessibleName, Font, title, ink, TextFormatFlags.NoPrefix |
            TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        if (hot && arrow > 0)
            palette.DrawArrow(new ToolStripArrowRenderEventArgs(g, this,
                new Rectangle(right - arrow, 0, arrow, Height), ink, ArrowDirection.Right));
    }

    private static void DrawTrash(Graphics g, Rectangle box, Color ink, bool hovered, uint dpi)
    {
        int size = HostChrome.Px(14, dpi);
        var state = g.Save();
        try
        {
            g.TranslateTransform(box.Left + (box.Width - size) / 2, box.Top + (box.Height - size) / 2);
            g.ScaleTransform(size / 16f, size / 16f);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var pen = new Pen(ink, hovered ? 1.7f : 1.25f) { LineJoin = LineJoin.Round })
            {
                g.DrawLines(pen, new[] { new Point(3, 5), new Point(4, 14), new Point(12, 14), new Point(13, 5) });
                g.DrawLine(pen, 2, 4, 14, 4);
                g.DrawLines(pen, new[] { new Point(6, 4), new Point(6, 2), new Point(10, 2), new Point(10, 4) });
                g.DrawLine(pen, 6.5f, 6.5f, 7, 12);
                g.DrawLine(pen, 9.5f, 6.5f, 9, 12);
            }
        }
        finally { g.Restore(state); }
    }

    private void DrawIcon(Graphics g, int left, int height, TabRenderer palette, Color color, Color ink, Color background)
    {
        int top = (Height - height) / 2;
        if (kind == PickerRowKind.Notebook)
        {
            palette.PaintNotebook(g, left, top, height, color, ink, background);
            return;
        }
        var state = g.Save();
        try
        {
            g.TranslateTransform(left, top);
            g.ScaleTransform(height / 20f, height / 20f);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var path = new GraphicsPath())
            using (var brush = new SolidBrush(color))
            {
                if (kind == PickerRowKind.SectionGroup)
                {
                    // A neutral folder distinguishes containers from selectable sections.
                    using (var pen = new Pen(ink, 1.3f) { LineJoin = LineJoin.Round })
                        g.DrawPolygon(pen, new[] { new Point(1, 5), new Point(7, 5), new Point(9, 7),
                            new Point(17, 7), new Point(17, 16), new Point(1, 16) });
                    return;
                }
                // OneNote's navigation pane uses a vertical section marker with a V notch.
                path.AddArc(3, 2, 3, 3, 180, 90);
                path.AddArc(13, 2, 3, 3, 270, 90);
                path.AddLine(16, 18, 9.5f, 14);
                path.AddLine(9.5f, 14, 3, 18);
                path.CloseFigure();
                g.FillPath(brush, path);
                if (Math.Abs(color.GetBrightness() - background.GetBrightness()) < .15f)
                    using (var pen = new Pen(ink)) g.DrawPath(pen, path);
            }
        }
        finally { g.Restore(state); }
    }
}

// Shared by the new-tab button and both destination pickers in Settings.
internal sealed class HierarchyPicker
{
    private readonly IPages pages;
    private readonly Action<SavedPage> pickPage;
    private readonly Action<string, string> pickSection;
    private readonly BookmarkPicker bookmarks;

    internal HierarchyPicker(IPages pages, Action<SavedPage> pickPage, Action<string, string> pickSection, BookmarkPicker bookmarks = null)
    {
        this.pages = pages;
        this.pickPage = pickPage;
        this.pickSection = pickSection;
        this.bookmarks = bookmarks;
    }

    internal static void Attach(ToolStripDropDownItem root, IPages pages, Action<SavedPage> pickPage,
        Action<string, string> pickSection, params ToolStripItem[] footer)
    {
        root.Enabled = pages != null;
        var picker = new HierarchyPicker(pages, pickPage, pickSection);
        picker.AttachRoot(root, null, null, footer);
    }

    internal void AttachRoot(ToolStripDropDownItem root, BookmarkNotebook notebook, BookmarkLocation section, ToolStripItem[] footer)
    {
        string id = section != null ? section.SectionId : notebook != null ? notebook.Id : "";
        string path = section != null ? section.Notebook.Name + " / " + section.SectionName : notebook != null ? notebook.Name : "";
        AttachMenu(root, true, id, notebook, section, path, footer);
    }

    // A caption button opens its hierarchy directly, without a parent menu item.
    internal void PopulateRoot(HierarchyPickerMenu menu, int footer)
    {
        Configure(menu, null, null);
        Populate(menu, "", null, null, "", footer);
    }

    internal void PopulateSection(BookmarkPickerMenu menu, BookmarkLocation section)
    {
        Configure(menu, section == null ? null : section.Notebook, section);
        if (section != null && !section.IsSectionGroup && !String.IsNullOrEmpty(section.SectionId))
            Populate(menu, section.SectionId, section.Notebook, section, section.Notebook.Name + " / " + section.SectionName, 0);
        else
        {
            while (menu.Items.Count > 0) menu.Items[menu.Items.Count - 1].Dispose();
            menu.Items.Add(new ToolStripMenuItem("This tab's section is unavailable.") { Enabled = false });
        }
    }

    internal void PopulateNotebook(BookmarkPickerMenu menu, BookmarkNotebook notebook)
    {
        Configure(menu, notebook, null);
        Populate(menu, notebook.Id, notebook, null, notebook.Name, 0);
    }

    private void Configure(HierarchyPickerMenu menu, BookmarkNotebook notebook, BookmarkLocation section)
    {
        var palette = (TabRenderer)menu.Renderer;
        bool pageList = section != null && !section.IsSectionGroup;
        Color accent = pageList ? palette.SectionFill(section.SectionColor, section.SectionName) :
            notebook == null ? palette.StartBand : palette.NotebookFill(palette.NotebookCover(notebook.Color, notebook.GroupKey));
        menu.Configure(pageList ? 420 : bookmarks == null ? 220 : notebook == null && pages is INotebookSync ? 264 : 242, accent, pageList);
    }

    private void AttachMenu(ToolStripDropDownItem parent, bool root, string id, BookmarkNotebook notebook,
        BookmarkLocation section, string path, params ToolStripItem[] footer)
    {
        // Give the root its own palette. Child menus inherit it and stay owned by their menu item.
        var menu = bookmarks == null ? new HierarchyPickerMenu() : new BookmarkPickerMenu();
        parent.DropDown = menu;
        parent.Disposed += delegate { menu.Dispose(); };
        menu.ShowItemToolTips = true;
        menu.Items.AddRange(footer);
        if (footer.Length == 0) menu.Items.Add("Loading...");
        parent.DropDownOpening += delegate {
            var palette = (TabRenderer)parent.Owner.Renderer;
            menu.Renderer = root ? palette.NotebookMenu : palette;
            var owner = parent.GetCurrentParent();
            var strip = owner as PageStrip;
            var anchored = parent as AnchoredPicker;
            Rectangle anchor = anchored != null && strip != null ? anchored.ScreenAnchor() : owner.RectangleToScreen(parent.Bounds);
            menu.SetAnchor(owner, anchor, owner is ToolStripDropDown ? (bool?)null : strip != null && strip.AtBottom);
            Configure(menu, notebook, section);
            Populate(menu, id, notebook, section, path, footer.Length);
        };
    }

    private void Populate(HierarchyPickerMenu menu, string id, BookmarkNotebook notebook, BookmarkLocation section, string path, int footer)
    {
        menu.SuspendLayout();
        try
        {
            while (menu.Items.Count > footer)
            {
                int index = menu.Items.Count - footer - 1;
                var old = menu.Items[index];
                menu.Items.RemoveAt(index);
                old.Dispose();
            }
            int count = 0;
            // OneNote returns pages as ordered siblings. pageLevel supplies the parent relationship.
            var ancestors = new string[3];
            string empty = notebook == null ? "No open notebooks" : section == null || section.IsSectionGroup ? "No sections" : "No pages";
            try
            {
                if (notebook != null && String.IsNullOrEmpty(id))
                {
                    // Legacy/offline references may lack a stable ID. Never browse a broader
                    // root when the caller asked for one particular notebook or section.
                    empty = "This bookmark is unavailable in the open notebooks.";
                }
                else
                {
                    if (bookmarks != null && notebook == null && id.Length == 0)
                    {
                        var root = new NotebookPickerRoot(menu, footer, pages, bookmarks,
                            node => MakeItem(node, null, null, "", menu, ancestors, false));
                        root.Load();
                        return;
                    }
                    if (section == null && notebook != null && id.StartsWith(NotebookDiscovery.PathId, StringComparison.Ordinal))
                    {
                        var provider = pages as INotebookDiscovery;
                        var opened = provider == null ? null : provider.OpenExistingNotebook(notebook.Path);
                        if (opened == null) throw new COMException("Notebook unavailable.");
                        notebook = opened;
                        id = notebook.Id;
                    }
                    List<XElement> nodes;
                    try { nodes = pages.PickerChildren(id).ToList(); }
                    catch (COMException)
                    {
                        // A scoped bookmark can still carry the desktop ID it had before being closed.
                        var provider = pages as INotebookDiscovery;
                        if (provider == null || section != null || notebook == null || notebook.Path.Length == 0) throw;
                        var reopened = provider.OpenExistingNotebook(notebook.Path);
                        if (reopened == null) throw;
                        notebook = reopened;
                        id = reopened.Id;
                        nodes = pages.PickerChildren(reopened.Id).ToList();
                    }
                    var creation = pages as INotebookCreation;
                    if (bookmarks != null && section != null && !section.IsSectionGroup && bookmarks.CreatePage != null)
                        menu.Items.Insert(count++, new PickerCommandItem(menu, "New page", delegate { bookmarks.CreatePage(section); }));
                    else if (bookmarks != null && notebook != null && (section == null || section.IsSectionGroup) && creation != null)
                    {
                        var command = new PickerCreateCommand(menu, "New section...", path,
                            (name, folder) => System.Threading.Tasks.Task.FromResult(creation.CreateSection(id, name)),
                            node => {
                                var row = MakeItem(node, notebook, section, path, menu, ancestors, false);
                                if (row != null) { menu.Items.Insert(menu.Items.Count - footer, row); row.Select(); }
                            });
                        menu.Items.Insert(count++, command);
                    }
                    bool resolveLinks = bookmarks != null && section != null && !section.IsSectionGroup &&
                        bookmarks.HasUnresolvedPages(section, nodes);
                    foreach (var node in nodes)
                    {
                        if (section != null && !section.IsSectionGroup && node.Name.LocalName != "Page") continue;
                        var item = MakeItem(node, notebook, section, path, menu, ancestors, resolveLinks);
                        if (item != null) menu.Items.Insert(count++, item);
                    }
                }
            }
            catch (Exception error)
            {
                if (!(error is COMException || error is UnauthorizedAccessException || error is XmlException)) throw;
                empty = "Could not load this list. Reopen it to retry.";
                if (section == null && notebook != null && NotebookDiscovery.Cloud(notebook.Path))
                {
                    var client = new ToolStripMenuItem("Open notebook in OneNote...");
                    string link = "onenote:" + notebook.Path;
                    client.Click += delegate {
                        try { pages.NavigateLink(link); }
                        catch (COMException) { MessageBox.Show("OneNote could not open this notebook. Check the account signed in to desktop OneNote.", "MoreTabs"); }
                    };
                    menu.Items.Insert(count++, client);
                }
            }
            if (count == 0) menu.Items.Insert(0, new ToolStripMenuItem(empty) { Enabled = false });
        }
        finally { menu.ResumeLayout(true); }
    }

    private ToolStripMenuItem MakeItem(XElement node, BookmarkNotebook notebook, BookmarkLocation section, string path,
        ToolStripDropDown menu, string[] ancestors, bool resolveLinks)
    {
        string id = (string)node.Attribute("ID"), name = (string)node.Attribute("name");
        if (String.IsNullOrEmpty(id)) return null;
        PickerRowKind kind;
        Color color = Color.Empty;
        switch (node.Name.LocalName)
        {
            case "Notebook":
                notebook = BookmarkNotebook.FromXml(node);
                if (notebook == null) return null;
                name = notebook.Name;
                kind = PickerRowKind.Notebook;
                color = notebook.Color;
                break;
            case "SectionGroup":
                if ((bool?)node.Attribute("isRecycleBin") == true || notebook == null) return null;
                kind = PickerRowKind.SectionGroup;
                break;
            case "Section":
                if ((bool?)node.Attribute("isDeletedPages") == true || notebook == null) return null;
                kind = PickerRowKind.Section;
                color = NotebookPages.ReadSectionColor(node);
                break;
            case "Page":
                if (section == null || section.IsSectionGroup || pickPage == null) return null;
                if (String.IsNullOrWhiteSpace(name)) name = "Untitled";
                return MakePageRow(node, id, name, (string)node.Attribute("pageLevel"), section, path, menu, ancestors, resolveLinks);
            default: return null;
        }
        if (String.IsNullOrWhiteSpace(name)) return null;
        var item = new PickerRow(kind, name, id, color, menu);
        string location = path.Length == 0 ? name : path + " / " + name;
        if (kind == PickerRowKind.Notebook)
        {
            if (bookmarks != null)
            {
                if (id.StartsWith(NotebookDiscovery.PathId, StringComparison.Ordinal))
                    item.ToolTipText = "Open " + name + "\n" + notebook.Path;
                bookmarks.Enable(item, notebook);
                bookmarks.EnableTrash(item, "", name + (notebook.Path.Length == 0 ? "" : "\n" + notebook.Path),
                    node, s => s.ForgetDeleted(notebook));
            }
            if (bookmarks != null && id.StartsWith(NotebookDiscovery.PathId, StringComparison.Ordinal))
            {
                item.Click += delegate {
                    try
                    {
                        var opened = ((INotebookDiscovery)pages).OpenExistingNotebook(notebook.Path);
                        if (opened == null) throw new COMException();
                        pages.Navigate(opened.Id);
                    }
                    catch (COMException)
                    {
                        try { pages.NavigateLink("onenote:" + notebook.Path); }
                        catch (COMException) { MessageBox.Show("OneNote could not open this notebook. Check its location or your access.", "MoreTabs"); }
                    }
                };
                return item;
            }
        }
        else
        {
            string parentId = section == null ? notebook.Id : section.SectionId;
            string parentName = section == null ? notebook.Name : section.SectionName;
            var groups = section == null ? null : section.AncestorIds.Concat(new[] { section.SectionId }).ToArray();
            section = new BookmarkLocation(notebook, name, color, id, kind == PickerRowKind.SectionGroup, groups);
            if (bookmarks != null) bookmarks.Enable(item, section);
            if (bookmarks != null)
                bookmarks.EnableTrash(item, parentId, path.Length == 0 ? parentName + " / " + name : location,
                    node, s => s.ForgetDeleted(section));
        }
        if (pickSection != null && kind == PickerRowKind.Section)
            item.Click += delegate { pickSection(id, location); };
        else
            AttachMenu(item, false, id, notebook, section, location);
        return item;
    }

    private PickerRow MakePageRow(XElement node, string id, string name, string pageLevel, BookmarkLocation section, string sectionPath,
        ToolStripDropDown menu, string[] ancestors, bool resolveLinks)
    {
        int level;
        int depth = Int32.TryParse(pageLevel, out level) && level >= 1 && level <= ancestors.Length ? level - 1 : 0;
        while (depth > 0 && ancestors[depth - 1] == null) depth--;
        ancestors[depth] = name;
        Array.Clear(ancestors, depth + 1, ancestors.Length - depth - 1);
        var item = new PickerRow(PickerRowKind.Page, name, id, Color.Empty, menu, depth);
        if (depth > 0)
            item.AccessibleDescription = item.ToolTipText = String.Join(" / ", ancestors, 0, depth + 1);
        string caption = name + " / " + section.Notebook.Name;
        var fullPage = new Lazy<SavedPage>(() => new SavedPage(id, caption, pages.LinkFor(id), section));
        if (bookmarks != null)
        {
            var identity = resolveLinks ? fullPage.Value : new SavedPage(id, caption, "", section);
            bookmarks.Enable(item, identity, () => fullPage.Value);
            bookmarks.EnableTrash(item, section.SectionId, sectionPath + " / " +
                String.Join(" / ", ancestors, 0, depth + 1), node, s => s.ForgetDeleted(identity));
        }
        item.Click += delegate { pickPage(fullPage.Value); };
        return item;
    }
}
