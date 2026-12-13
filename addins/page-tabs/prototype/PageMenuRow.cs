using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;

internal enum PageMenuAction { None, Close, Pin, Bookmark, Detach, RemoveSection, Browse, OpenPage }

// A native submenu owned by the row keeps its keyboard path and screen-edge positioning.
// Only its right-hand button opens it. The rest of a bookmark row has independent actions.
internal abstract class BookmarkScopeItem : ToolStripMenuItem
{
    internal bool HasScopedPicker;
    internal BookmarkHeader GroupHeader { get; private set; }
    internal BookmarkScopeItem GroupLast { get { return GroupHeader == null ? null : GroupHeader.LastItem; } }

    internal static void ArrangeNotebookGroups(ToolStripItemCollection items)
    {
        BookmarkHeader header = null;
        foreach (ToolStripItem item in items)
        {
            var member = item as BookmarkScopeItem;
            if (member == null || member is BookmarkHeader) header = member as BookmarkHeader;
            if (member == null) continue;
            member.GroupHeader = header;
            if (header != null) header.LastItem = member;
        }
    }
    // The bookmark list shares one outline. Each notebook keeps its own group
    // for its actions, pattern and animation, including headings without pages.
    private bool RoundTop
    {
        get
        {
            var menu = Owner as PageActionMenu;
            if (menu != null && menu.IsBookmarksMenu) return this is MenuToolsRow || this == menu.FirstHeader;
            return this is BookmarkHeader;
        }
    }
    private bool RoundBottom
    {
        get
        {
            var menu = Owner as PageActionMenu;
            if (menu != null && menu.IsBookmarksMenu) return this is MenuToolsRow || this == menu.LastRow;
            return this == GroupLast;
        }
    }
    internal int TopInset(uint dpi) { return GroupHeader == null || RoundTop ? HostChrome.Px(2, dpi) : 0; }
    internal int BottomInset(uint dpi) { return GroupHeader == null || RoundBottom ? HostChrome.Px(2, dpi) : 0; }
    protected int RowHeight(uint dpi)
    {
        int gap = HostChrome.Px(2, dpi);
        return Math.Max(Font.Height + HostChrome.Px(12, dpi), HostChrome.Px(30, dpi)) -
            2 * gap + TopInset(dpi) + BottomInset(dpi);
    }
    // Insetting a heading's border at a join would leave a line across the middle of the group.
    protected GraphicsPath FaceOutline(Rectangle face, uint dpi, int inset = 0)
    {
        int left = face.Left + inset, right = face.Right - inset;
        int top = face.Top + (RoundTop ? inset : 0);
        int bottom = face.Bottom - (GroupHeader == null || RoundBottom ? inset : 0);
        return FaceOutline(Rectangle.FromLTRB(left, top, right, bottom), TabRenderer.CornerRadius(dpi) - inset, RoundTop, RoundBottom);
    }
    internal static GraphicsPath FaceOutline(Rectangle face, int radius, bool roundTop, bool roundBottom)
    {
        int left = face.Left, top = face.Top, right = face.Right, bottom = face.Bottom;
        int diameter = Math.Min(2 * radius, Math.Min(face.Width, face.Height));
        var path = new GraphicsPath();
        if (right <= left || bottom <= top) return path;
        if (diameter <= 0 || !roundTop && !roundBottom)
            path.AddRectangle(Rectangle.FromLTRB(left, top, right, bottom));
        else
        {
            if (roundTop)
            {
                path.AddArc(left, top, diameter, diameter, 180, 90);
                path.AddArc(right - diameter, top, diameter, diameter, 270, 90);
            }
            else path.AddLine(left, top, right, top);
            if (roundBottom)
            {
                path.AddArc(right - diameter, bottom - diameter, diameter, diameter, 0, 90);
                path.AddArc(left, bottom - diameter, diameter, diameter, 90, 90);
            }
            else path.AddLine(right, bottom, left, bottom);
            path.CloseFigure();
        }
        return path;
    }
    protected void PaintGroupDecorations(Graphics graphics, Rectangle area, uint dpi, Color fill)
    {
        var menu = Owner as PageActionMenu;
        if (menu != null) menu.PaintGroupDecorations(graphics, this, area, dpi, fill);
    }
    internal Rectangle PickerBounds
    {
        get
        {
            var palette = Owner == null ? null : Owner.Renderer as TabRenderer;
            if (!HasScopedPicker || palette == null) return Rectangle.Empty;
            var face = PageMenuRow.FaceBounds(this, palette.Dpi);
            int width = Math.Min(face.Width, HostChrome.Px(22, palette.Dpi));
            return new Rectangle(face.Right - width, face.Top, width, face.Height);
        }
    }
    internal void OpenPicker(bool keyboard)
    {
        if (!HasScopedPicker || !HasDropDownItems) return;
        Select();
        ShowDropDown();
        if (keyboard && DropDown.Visible)
        {
            var first = DropDownItems.Cast<ToolStripItem>().FirstOrDefault(item => item.Available && item.Enabled && item.CanSelect);
            if (first != null) first.Select();
        }
    }
    protected override void OnMouseEnter(EventArgs e)
    {
        // ToolStripMenuItem schedules automatic expansion on hover across the entire row.
        if (HasScopedPicker) Select();
        else base.OnMouseEnter(e);
    }
    protected override bool ProcessDialogKey(Keys keyData)
    {
        if (HasScopedPicker && keyData == Keys.Right) { OpenPicker(true); return true; }
        return base.ProcessDialogKey(keyData);
    }
}

// Handle inline buttons before a normal menu-item release can open a page and dismiss the list.
internal sealed partial class PageActionMenu : ToolStripDropDownMenu
{
    internal ToolStripMenuItem OpenBookmarkPicker { get; set; }
    private ToolStripItem pressedItem;
    private BookmarkScopeItem contextItemPressed;
    private PageMenuAction pressedAction;
    private bool canceledPress;
    private string pressedTool;
    private MenuToolsRow pressedToolRow;
    private MouseButtons toolPressButton;

    private static PageMenuAction ActionAt(ToolStripItem item, Point point)
    {
        if (item == null || !item.Enabled) return PageMenuAction.None;
        point.Offset(-item.Bounds.Left, -item.Bounds.Top);
        var row = item as PageMenuRow;
        if (row != null) return row.ActionAt(point);
        var header = item as BookmarkHeader;
        return header == null ? PageMenuAction.None : header.ActionAt(point);
    }
    private BookmarkScopeItem BookmarkContextAt(Point point)
    {
        var item = GetItemAt(point);
        var row = item as PageMenuRow;
        if (row == null) return item as BookmarkHeader;
        point.Offset(-row.Bounds.Left, -row.Bounds.Top);
        return row.CreatePatternMenu != null && row.PageFace.Contains(point) ? row : null;
    }
    private bool ShowBookmarkContext(BookmarkScopeItem item, Point point)
    {
        var header = item as BookmarkHeader;
        if (header != null) return ShowBookmarkHeadingCommands(header, point);
        var row = item as PageMenuRow;
        return row != null && row.CreatePatternMenu != null &&
            ShowBookmarkCommands(row, point, items => items.Add(row.CreatePatternMenu()));
    }
    protected override void OnMouseDown(MouseEventArgs e)
    {
        pressedToolRow = GetItemAt(e.Location) as MenuToolsRow;
        if (pressedToolRow != null)
        {
            pressedTool = pressedToolRow.ToolAtMenuPoint(e.Location);
            toolPressButton = e.Button;
            canceledPress = false;
            return;
        }
        if (e.Button == MouseButtons.Right) { contextItemPressed = BookmarkContextAt(e.Location); return; }
        if (e.Button != MouseButtons.Left) return;
        canceledPress = false;
        pressedItem = GetItemAt(e.Location);
        pressedAction = ActionAt(pressedItem, e.Location);
        if (pressedAction == PageMenuAction.None && UsesNativeClick(pressedItem)) base.OnMouseDown(e);
    }
    protected override void OnMouseUp(MouseEventArgs e)
    {
        var tools = GetItemAt(e.Location) as MenuToolsRow;
        var started = pressedToolRow;
        pressedToolRow = null;
        if (started != null || tools != null)
        {
            if (!canceledPress && tools != null && tools == started && toolPressButton == e.Button &&
                pressedTool != null && tools.ToolAtMenuPoint(e.Location) == pressedTool)
            {
                if (e.Button == MouseButtons.Left) tools.Activate(pressedTool, false);
                else if (e.Button == MouseButtons.Right) tools.Context(pressedTool, e.Location);
            }
            return;
        }
        if (e.Button == MouseButtons.Right)
        {
            var itemPressed = contextItemPressed;
            contextItemPressed = null;
            if (itemPressed != null && itemPressed == BookmarkContextAt(e.Location)) ShowBookmarkContext(itemPressed, e.Location);
            return;
        }
        if (e.Button != MouseButtons.Left) return;
        var item = GetItemAt(e.Location);
        var pressed = pressedItem;
        var action = pressedAction;
        pressedItem = null;
        pressedAction = PageMenuAction.None;
        if (canceledPress || (pressed != null && pressed != item)) return;
        var released = ActionAt(item, e.Location);
        if (action != PageMenuAction.None || released != PageMenuAction.None)
        {
            if (pressed == item && released == action)
            {
                var row = item as PageMenuRow;
                if (row != null) row.InvokeAction(released);
                else ((BookmarkHeader)item).InvokeAction(released);
            }
            return;
        }
        if (UsesNativeClick(item)) base.OnMouseUp(e);
    }
    private static bool UsesNativeClick(ToolStripItem item)
    {
        var row = item as BookmarkScopeItem;
        return !(item is BookmarkHeader) && (row == null || !row.HasScopedPicker);
    }
    protected override void OnMouseCaptureChanged(EventArgs e)
    {
        if (!Capture && (pressedItem != null || pressedToolRow != null)) canceledPress = true;
        base.OnMouseCaptureChanged(e);
    }
    protected override bool ProcessCmdKey(ref Message message, Keys keys)
    {
        var selected = Items.Cast<ToolStripItem>().FirstOrDefault(item => item.Selected && item.Enabled);
        var tools = selected as MenuToolsRow;
        if (tools != null && tools.HandleKey(keys)) return true;
        var header = selected as BookmarkHeader;
        var row = selected as PageMenuRow;
        if (selected != null && (keys == Keys.Apps || keys == (Keys.Shift | Keys.F10)) &&
            ShowBookmarkContext(selected as BookmarkScopeItem, new Point(selected.Bounds.Left, selected.Bounds.Bottom)))
            return true;
        if (keys == Keys.Right && selected is BookmarkScopeItem && ((BookmarkScopeItem)selected).HasScopedPicker)
        {
            ((BookmarkScopeItem)selected).OpenPicker(true);
            return true;
        }
        if (keys == Keys.Enter || keys == Keys.Space)
        {
            if (header != null)
            {
                if (header.HasScopedPicker) header.OpenPicker(true);
                else header.Detach();
                return true;
            }
            if (row != null && row.HasScopedPicker)
            {
                if (row.HasPage) row.InvokeAction(PageMenuAction.OpenPage);
                else row.OpenPicker(true);
                return true;
            }
        }
        if (header != null && header.HasScopedPicker && keys == Keys.Delete)
            return header.InvokeAction(PageMenuAction.Close);
        if (row != null && row.HasScopedPicker && (keys == (Keys.Shift | Keys.Delete) || !row.HasPage && keys == Keys.Delete))
            return row.InvokeAction(PageMenuAction.RemoveSection);
        if (keys == Keys.Delete || keys == (Keys.Control | Keys.P) || keys == (Keys.Control | Keys.D))
        {
            var action = keys == Keys.Delete ? PageMenuAction.Close :
                keys == (Keys.Control | Keys.P) ? PageMenuAction.Pin : PageMenuAction.Bookmark;
            if (row != null && row.InvokeAction(action)) return true;
        }
        return base.ProcessCmdKey(ref message, keys);
    }
}

// Both page menus use native menu items for keyboard navigation and accessibility.
internal sealed class PageMenuRow : BookmarkScopeItem
{
    internal readonly string SectionName;
    internal Color SectionColor { get; private set; }
    internal int SectionWidth;
    private readonly string title;
    private readonly Font sectionFont;
    private readonly uint dpi;
    private readonly bool bottom;
    internal bool AtBottom { get { return bottom; } }
    private readonly Action close, pin, bookmark;
    private Action removeSection;
    internal readonly bool HasPage;
    private readonly bool showShrug;
    internal bool Pinned, Bookmarked;
    internal ArtChoice<GroupPattern> BookmarkPattern;
    internal bool BookmarkPatternAnimated;
    internal Func<ToolStripMenuItem> CreatePatternMenu;
    internal Rectangle PageFace
    {
        get
        {
            var face = FaceBounds(this, dpi);
            return Rectangle.FromLTRB(face.Left, face.Top, Math.Max(face.Left, face.Right - SectionWidth), face.Bottom);
        }
    }
    private PageMenuAction hovered;
    private readonly string description;
    private const TextFormatFlags Measure = TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding;
    private const TextFormatFlags Draw = Measure | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.Left;

    internal PageMenuRow(SavedPage page, BookmarkLocation location, Color accent, bool current, Font font, Font sectionFont, uint dpi, bool bottom,
        Action close, Action pin, Action bookmark = null)
    {
        HasPage = page != null;
        showShrug = !HasPage && location != null && location.RetainedAfterPageRemoval;
        title = HasPage ? page.BookmarkTitle : "";
        Text = title.Replace("&", "&&");
        SectionName = location == null || location.SectionName == null ? "Unknown section" : location.SectionName;
        SectionColor = accent;
        this.sectionFont = sectionFont;
        this.dpi = dpi;
        this.bottom = bottom;
        this.close = close;
        this.pin = pin;
        this.bookmark = bookmark;
        Checked = current;
        Font = font;
        AccessibleName = HasPage ? title : SectionName;
        description = HasPage ? SectionName + " - " + page.Caption :
            showShrug ? SectionName + " has no bookmarked pages" : SectionName;
        AccessibleDescription = description + (bookmark == null ?
            ". Delete removes the bookmark. Ctrl+P opens it as a pinned tab." :
            (close == null ? ". Last open tab. " : ". Delete closes the tab. ") + "Ctrl+P toggles its pin. Ctrl+D toggles its bookmark.");
        ToolTipText = description;
    }

    private int Px(int value) { return HostChrome.Px(value, dpi); }
    internal void EnableSectionActions(Action remove)
    {
        HasScopedPicker = true;
        removeSection = remove;
        AutoToolTip = false;
        AccessibleDescription = HasPage ? description + ". Delete removes this page bookmark. Ctrl+P opens it as a pinned tab." :
            SectionName + ". Delete removes this section bookmark.";
        AccessibleDescription += remove == null ? " OneNote has not identified this section." :
            " Right browses this section. Shift+Delete removes the section and its bookmarks.";
    }

    internal int ActionsWidth { get { return !HasPage ? 0 : (bookmark == null ? 2 : 3) * Px(22); } }
    internal Rectangle CloseBounds { get { return close == null ? Rectangle.Empty : ButtonBounds(0); } }
    internal Rectangle PinBounds { get { return pin == null ? Rectangle.Empty : ButtonBounds(1); } }
    internal Rectangle BookmarkBounds { get { return bookmark == null ? Rectangle.Empty : ButtonBounds(2); } }
    internal Rectangle SectionCloseBounds
    {
        get
        {
            if (!HasScopedPicker || Owner == null) return Rectangle.Empty;
            var face = FaceBounds(this, dpi);
            int left = Math.Max(face.Left, face.Right - SectionWidth);
            return new Rectangle(left, face.Top, Math.Max(0, Math.Min(Px(22), PickerBounds.Left - left)), face.Height);
        }
    }
    private Rectangle ButtonBounds(int column)
    {
        if (Owner == null) return Rectangle.Empty;
        var face = FaceBounds(this, dpi);
        return Rectangle.Intersect(face, new Rectangle(face.Left + column * Px(22), face.Top, Px(22), face.Height));
    }
    internal PageMenuAction ActionAt(Point point)
    {
        if (CloseBounds.Contains(point)) return PageMenuAction.Close;
        if (PinBounds.Contains(point)) return PageMenuAction.Pin;
        if (BookmarkBounds.Contains(point)) return PageMenuAction.Bookmark;
        if (PickerBounds.Contains(point)) return PageMenuAction.Browse;
        if (SectionCloseBounds.Contains(point)) return PageMenuAction.RemoveSection;
        if (HasScopedPicker && HasPage && FaceBounds(this, dpi).Contains(point)) return PageMenuAction.OpenPage;
        return PageMenuAction.None;
    }
    internal bool InvokeAction(PageMenuAction action)
    {
        if (action == PageMenuAction.Browse) { OpenPicker(false); return true; }
        if (action == PageMenuAction.OpenPage && HasPage)
        {
            var parent = Owner as ToolStripDropDown;
            if (parent != null && parent.Visible) parent.Close(ToolStripDropDownCloseReason.ItemClicked);
            PerformClick();
            return true;
        }
        Action callback = action == PageMenuAction.Close ? close : action == PageMenuAction.Pin ? pin :
            action == PageMenuAction.Bookmark ? bookmark : action == PageMenuAction.RemoveSection ? removeSection : null;
        if (callback == null) return false;
        callback();
        return true;
    }
    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        SetHover(ActionAt(e.Location));
    }
    protected override void OnMouseLeave(EventArgs e)
    {
        SetHover(PageMenuAction.None);
        base.OnMouseLeave(e);
    }
    private void SetHover(PageMenuAction action)
    {
        if (hovered == action) return;
        hovered = action;
        switch (action)
        {
            case PageMenuAction.Close: ToolTipText = bookmark == null ? "Remove bookmark" : "Close tab"; break;
            case PageMenuAction.Pin: ToolTipText = bookmark == null ? "Open as pinned tab" : Pinned ? "Unpin tab" : "Pin tab"; break;
            case PageMenuAction.Bookmark: ToolTipText = Bookmarked ? "Remove bookmark" : "Bookmark tab"; break;
            case PageMenuAction.Browse: ToolTipText = "Browse " + SectionName; break;
            case PageMenuAction.RemoveSection: ToolTipText = removeSection == null ? "OneNote has not identified this section." :
                "Remove " + SectionName + " and its bookmarks"; break;
            default: ToolTipText = description; break;
        }
        Invalidate();
    }
    internal int MeasuredSectionWidth
    {
        get { return TextRenderer.MeasureText(SectionName, sectionFont, Size.Empty, Measure).Width + 2 * Px(7) +
            (HasScopedPicker ? 2 * Px(22) : 0); }
    }
    internal static Rectangle FaceBounds(ToolStripItem item, uint dpi)
    {
        int width = Math.Min(item.Width, item.Owner.DisplayRectangle.Right - item.Bounds.Left);
        var member = item as BookmarkScopeItem;
        int side = HostChrome.Px(4, dpi), pad = HostChrome.Px(2, dpi);
        return Rectangle.FromLTRB(side, member == null ? pad : member.TopInset(dpi), width - side,
            item.Height - (member == null ? pad : member.BottomInset(dpi)));
    }
    public override Size GetPreferredSize(Size constrainingSize)
    {
        if (dpi == 0) return base.GetPreferredSize(constrainingSize);
        int text = TextRenderer.MeasureText(title, Font, Size.Empty, Measure).Width;
        int width = Math.Max(Px(190), Math.Min(Px(380), text + Px(40)) + SectionWidth) + ActionsWidth;
        return new Size(width, RowHeight(dpi));
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var palette = (TabRenderer)Owner.Renderer;
        var g = e.Graphics;
        g.Clear(palette.Surface);
        var face = FaceBounds(this, dpi);
        if (face.Width < 2 || face.Height < 2) return;
        Color fill = palette.HighContrast ? (HasPage && (Checked || Selected) ? SystemColors.Highlight : SystemColors.Window) :
            palette.PageFill(SectionColor, SectionName, Checked, HasPage && Selected, HasPage && Pressed);
        Color ink = palette.HighContrast ? (HasPage && (Checked || Selected) ? SystemColors.HighlightText : SystemColors.WindowText) : palette.NotebookInk(fill);
        Color sectionFill = palette.SectionFill(SectionColor, SectionName);
        var pageFace = PageFace;
        int cellLeft = pageFace.Right;
        var sectionFace = Rectangle.FromLTRB(cellLeft, face.Top, face.Right, face.Bottom);
        var saved = g.Save();
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.PixelOffsetMode = PixelOffsetMode.Half;
        using (var shape = FaceOutline(face, dpi))
        using (var body = new SolidBrush(fill))
        using (var cell = new SolidBrush(sectionFill))
        {
            var layer = g.Save();
            g.SetClip(sectionFace, CombineMode.Intersect);
            g.FillPath(cell, shape);
            g.Restore(layer);
            layer = g.Save();
            g.SetClip(pageFace, CombineMode.Intersect);
            g.FillPath(body, shape);
            if (BookmarkPattern != GroupPattern.None && !palette.HighContrast && !palette.SuppressDecorations)
            {
                g.SetClip(shape, CombineMode.Intersect);
                var menu = Owner as PageActionMenu;
                int frame = menu == null ? 0 : menu.PatternFrame(BookmarkPatternAnimated);
                GroupPatternArt.Paint(g, pageFace, pageFace.Location, dpi, BookmarkPattern, fill, frame);
            }
            g.Restore(layer);
            g.SetClip(shape, CombineMode.Intersect);
            PaintGroupDecorations(g, sectionFace, dpi, sectionFill);
            int stripe = Px(3);
            if (HasPage)
                using (var line = new SolidBrush(palette.HighContrast ? ink : sectionFill))
                    g.FillRectangle(line, face.Left, bottom ? face.Bottom - stripe : face.Top, cellLeft - face.Left, stripe);
            if (Checked)
            {
                int x = face.Left + ActionsWidth, cy = face.Top + face.Height / 2;
                using (var check = new Pen(ink, Px(2)) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round })
                    g.DrawLines(check, new[] { new Point(x + Px(7), cy), new Point(x + Px(10), cy + Px(3)), new Point(x + Px(16), cy - Px(3)) });
            }
            if (Selected || palette.HighContrast)
                using (var border = new Pen(ink, Px(1)) { Alignment = PenAlignment.Inset }) g.DrawPath(border, shape);
        }
        g.Restore(saved);
        if (close != null) palette.PaintCloseGlyph(g, CloseBounds, ink, fill, hovered == PageMenuAction.Close, removeBookmark: bookmark == null);
        else if (bookmark != null && Pinned) palette.PaintCloseGlyph(g, ButtonBounds(0), SystemColors.GrayText, fill, false);
        if (pin != null) palette.PaintPinGlyph(g, PinBounds, ink, fill, Pinned, hovered == PageMenuAction.Pin);
        if (bookmark != null) palette.PaintBookmarkGlyph(g, BookmarkBounds, ink, fill, Bookmarked, hovered == PageMenuAction.Bookmark);
        int titleLeft = face.Left + ActionsWidth + Px(22);
        var titleBox = new Rectangle(titleLeft, face.Top, Math.Max(0, cellLeft - Px(7) - titleLeft), face.Height);
        int sectionLeft = cellLeft + Px(7), sectionRight = face.Right - Px(7);
        var sectionInk = palette.NotebookInk(sectionFill);
        if (HasScopedPicker)
        {
            sectionLeft += Px(22);
            sectionRight = PickerBounds.Left - Px(7);
            if (!SectionCloseBounds.IsEmpty)
                palette.PaintCloseGlyph(g, SectionCloseBounds, removeSection == null ? SystemColors.GrayText : sectionInk,
                    sectionFill, removeSection != null && hovered == PageMenuAction.RemoveSection, removeBookmark: removeSection != null);
            palette.PaintGroupGlyph(g, PickerBounds, GroupGlyph.Expand, sectionInk, sectionFill, hovered == PageMenuAction.Browse);
        }
        var sectionBox = new Rectangle(sectionLeft, face.Top, Math.Max(0, sectionRight - sectionLeft), face.Height);
        if (HasPage) TextRenderer.DrawText(g, title, Font, titleBox, ink, Draw);
        else if (showShrug)
        {
            var emptyFace = Rectangle.FromLTRB(face.Left + Px(4), face.Top, cellLeft - Px(4), face.Bottom);
            if (emptyFace.Width > 0)
                TextRenderer.DrawText(g, @"¯\_(ツ)_/¯", Font, emptyFace, ink,
                    Measure | TextFormatFlags.VerticalCenter | TextFormatFlags.HorizontalCenter);
        }
        TextRenderer.DrawText(g, SectionName, sectionFont, sectionBox, sectionInk, Draw);
    }
}
