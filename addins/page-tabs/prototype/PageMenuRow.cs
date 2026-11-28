using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;

internal enum PageMenuAction { None, Close, Pin, Bookmark, Detach }

// Handle inline buttons before a normal menu-item release can open a page and dismiss the list.
internal sealed class PageActionMenu : ToolStripDropDownMenu
{
    private ToolStripItem pressedItem;
    private PageMenuAction pressedAction;
    private bool canceledPress;

    private static PageMenuAction ActionAt(ToolStripItem item, Point point)
    {
        if (item == null || !item.Enabled) return PageMenuAction.None;
        point.Offset(-item.Bounds.Left, -item.Bounds.Top);
        var row = item as PageMenuRow;
        if (row != null) return row.ActionAt(point);
        var header = item as BookmarkHeader;
        return header != null && header.DetachBounds.Contains(point) ? PageMenuAction.Detach : PageMenuAction.None;
    }
    protected override void OnMouseDown(MouseEventArgs e)
    {
        if (e.Button != MouseButtons.Left) return;
        canceledPress = false;
        pressedItem = GetItemAt(e.Location);
        pressedAction = ActionAt(pressedItem, e.Location);
        // Only the arrow acts on a heading. Its name and the rest of the band are inert.
        if (pressedAction == PageMenuAction.None && !(pressedItem is BookmarkHeader)) base.OnMouseDown(e);
    }
    protected override void OnMouseUp(MouseEventArgs e)
    {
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
                else ((BookmarkHeader)item).Detach();
            }
            return;
        }
        if (!(item is BookmarkHeader)) base.OnMouseUp(e);
    }
    protected override void OnMouseCaptureChanged(EventArgs e)
    {
        if (!Capture && pressedItem != null) canceledPress = true;
        base.OnMouseCaptureChanged(e);
    }
    protected override bool ProcessCmdKey(ref Message message, Keys keys)
    {
        if (keys == Keys.Enter || keys == Keys.Space)
        {
            var header = Items.OfType<BookmarkHeader>().FirstOrDefault(item => item.Selected && item.Enabled);
            if (header != null) { header.Detach(); return true; }
        }
        if (keys == Keys.Delete || keys == (Keys.Control | Keys.P) || keys == (Keys.Control | Keys.D))
        {
            var row = Items.OfType<PageMenuRow>().FirstOrDefault(item => item.Selected && item.Enabled);
            var action = keys == Keys.Delete ? PageMenuAction.Close :
                keys == (Keys.Control | Keys.P) ? PageMenuAction.Pin : PageMenuAction.Bookmark;
            if (row != null && row.InvokeAction(action)) return true;
        }
        return base.ProcessCmdKey(ref message, keys);
    }
}

// Both page menus use native menu items for keyboard navigation and accessibility.
internal sealed class PageMenuRow : ToolStripMenuItem
{
    internal readonly string SectionName;
    internal Color SectionColor { get; private set; }
    internal int SectionWidth;
    private readonly string title;
    private readonly Font sectionFont;
    private readonly uint dpi;
    private readonly bool bottom;
    private readonly Action close, pin, bookmark;
    internal bool Pinned, Bookmarked;
    private PageMenuAction hovered;
    private readonly string description;
    private const TextFormatFlags Measure = TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding;
    private const TextFormatFlags Draw = Measure | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.Left;

    internal PageMenuRow(SavedPage page, BookmarkLocation location, Color accent, bool current, Font font, Font sectionFont, uint dpi, bool bottom,
        Action close, Action pin, Action bookmark = null)
        : base(page.BookmarkTitle.Replace("&", "&&"))
    {
        title = page.BookmarkTitle;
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
        AccessibleName = title;
        description = SectionName + " - " + page.Caption;
        AccessibleDescription = description + (bookmark == null ?
            ". Delete removes the bookmark. Ctrl+P opens it as a pinned tab." :
            ". Delete closes the tab. Ctrl+P toggles its pin. Ctrl+D toggles its bookmark.");
        ToolTipText = description;
    }

    private int Px(int value) { return HostChrome.Px(value, dpi); }
    internal int ActionsWidth { get { return (bookmark == null ? 2 : 3) * Px(22); } }
    internal Rectangle CloseBounds { get { return ButtonBounds(0); } }
    internal Rectangle PinBounds { get { return ButtonBounds(1); } }
    internal Rectangle BookmarkBounds { get { return bookmark == null ? Rectangle.Empty : ButtonBounds(2); } }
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
        return PageMenuAction.None;
    }
    internal bool InvokeAction(PageMenuAction action)
    {
        Action callback = action == PageMenuAction.Close ? close : action == PageMenuAction.Pin ? pin :
            action == PageMenuAction.Bookmark ? bookmark : null;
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
            default: ToolTipText = description; break;
        }
        Invalidate();
    }
    internal int MeasuredSectionWidth
    {
        get { return TextRenderer.MeasureText(SectionName, sectionFont, Size.Empty, Measure).Width + 2 * Px(7); }
    }
    internal static Rectangle FaceBounds(ToolStripItem item, uint dpi)
    {
        int width = Math.Min(item.Width, item.Owner.DisplayRectangle.Right - item.Bounds.Left);
        return Rectangle.Inflate(new Rectangle(0, 0, width, item.Height), -HostChrome.Px(4, dpi), -HostChrome.Px(2, dpi));
    }
    public override Size GetPreferredSize(Size constrainingSize)
    {
        if (dpi == 0) return base.GetPreferredSize(constrainingSize);
        int text = TextRenderer.MeasureText(title, Font, Size.Empty, Measure).Width;
        int width = Math.Max(Px(190), Math.Min(Px(380), text + Px(40)) + SectionWidth) + ActionsWidth;
        return new Size(width, Math.Max(Font.Height + Px(12), Px(30)));
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var palette = (TabRenderer)Owner.Renderer;
        var g = e.Graphics;
        g.Clear(palette.Surface);
        var face = FaceBounds(this, dpi);
        if (face.Width < 2 || face.Height < 2) return;
        Color fill = palette.HighContrast ? (Checked || Selected ? SystemColors.Highlight : SystemColors.Window) :
            palette.PageFill(SectionColor, SectionName, Checked, Selected, Pressed);
        Color ink = palette.HighContrast ? (Checked || Selected ? SystemColors.HighlightText : SystemColors.WindowText) : palette.NotebookInk(fill);
        Color sectionFill = palette.SectionFill(SectionColor, SectionName);
        int cellLeft = Math.Max(0, face.Width - SectionWidth);
        var saved = g.Save();
        g.TranslateTransform(face.Left, face.Top);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        using (var shape = TabRenderer.TabOutline(face.Width - 1, face.Height - 1, TabRenderer.CornerRadius(dpi), bottom))
        using (var body = new SolidBrush(fill))
        using (var cell = new SolidBrush(sectionFill))
        {
            g.FillPath(body, shape);
            g.SetClip(shape, CombineMode.Intersect);
            g.FillRectangle(cell, cellLeft, 0, face.Width - cellLeft, face.Height);
            int stripe = Px(3);
            using (var line = new SolidBrush(palette.HighContrast ? ink : sectionFill))
                g.FillRectangle(line, 0, bottom ? face.Height - 1 - stripe : 0, cellLeft, stripe);
            if (Checked)
            {
                int cy = face.Height / 2;
                using (var check = new Pen(ink, Px(2)) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round })
                    g.DrawLines(check, new[] { new Point(ActionsWidth + Px(7), cy), new Point(ActionsWidth + Px(10), cy + Px(3)), new Point(ActionsWidth + Px(16), cy - Px(3)) });
            }
            if (Selected || palette.HighContrast)
                using (var border = new Pen(ink, Px(1))) g.DrawPath(border, shape);
        }
        g.Restore(saved);
        palette.PaintCloseGlyph(g, CloseBounds, ink, fill, hovered == PageMenuAction.Close);
        palette.PaintPinGlyph(g, PinBounds, ink, fill, Pinned, hovered == PageMenuAction.Pin);
        if (bookmark != null) palette.PaintBookmarkGlyph(g, BookmarkBounds, ink, fill, Bookmarked, hovered == PageMenuAction.Bookmark);
        var titleBox = new Rectangle(face.Left + ActionsWidth + Px(22), face.Top, Math.Max(0, cellLeft - ActionsWidth - Px(29)), face.Height);
        var sectionBox = new Rectangle(face.Left + cellLeft + Px(7), face.Top,
            Math.Max(0, face.Width - cellLeft - 2 * Px(7)), face.Height);
        TextRenderer.DrawText(g, title, Font, titleBox, ink, Draw);
        TextRenderer.DrawText(g, SectionName, sectionFont, sectionBox, palette.NotebookInk(sectionFill), Draw);
    }
}
