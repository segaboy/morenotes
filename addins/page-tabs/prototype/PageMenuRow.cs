using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;

// Handle the inline buttons before a normal menu-item release can open a page and dismiss the list.
internal sealed class GroupPageMenu : ToolStripDropDownMenu
{
    private ToolStripItem pressedButton;

    private static ToolStripItem ButtonAt(ToolStripItem item, Point point)
    {
        if (item == null || !item.Enabled) return null;
        point.Offset(-item.Bounds.Left, -item.Bounds.Top);
        var row = item as PageMenuRow;
        if (row != null && row.CloseBounds.Contains(point)) return row;
        var header = item as BookmarkHeader;
        return header != null && header.DetachBounds.Contains(point) ? header : null;
    }
    protected override void OnMouseDown(MouseEventArgs e)
    {
        pressedButton = null;
        var item = GetItemAt(e.Location);
        if (e.Button == MouseButtons.Left) pressedButton = ButtonAt(item, e.Location);
        // Only the arrow acts on a heading. Its name and the rest of the band are inert.
        if (pressedButton == null && !(item is BookmarkHeader)) base.OnMouseDown(e);
    }
    protected override void OnMouseUp(MouseEventArgs e)
    {
        var item = GetItemAt(e.Location);
        if (e.Button == MouseButtons.Left)
        {
            var pressed = pressedButton;
            pressedButton = null;
            var released = ButtonAt(item, e.Location);
            if (pressed != null || released != null)
            {
                if (pressed != null && pressed == released)
                {
                    var row = pressed as PageMenuRow;
                    if (row != null) row.CloseTab();
                    else ((BookmarkHeader)pressed).Detach();
                }
                return;
            }
        }
        if (!(item is BookmarkHeader)) base.OnMouseUp(e);
    }
    protected override void OnMouseCaptureChanged(EventArgs e)
    {
        if (!Capture) pressedButton = null;
        base.OnMouseCaptureChanged(e);
    }
    protected override bool ProcessCmdKey(ref Message message, Keys keys)
    {
        if (keys == Keys.Enter || keys == Keys.Space)
        {
            var header = Items.OfType<BookmarkHeader>().FirstOrDefault(item => item.Selected && item.Enabled);
            if (header != null) { header.Detach(); return true; }
        }
        if (keys == Keys.Delete)
        {
            var row = Items.OfType<PageMenuRow>().FirstOrDefault(item => item.Selected && item.Enabled);
            if (row != null) { row.CloseTab(); return true; }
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
    private readonly Action closeTab;
    private bool closeHovered;
    private const TextFormatFlags Measure = TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding;
    private const TextFormatFlags Draw = Measure | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.Left;

    internal PageMenuRow(SavedPage page, BookmarkLocation location, Color accent, bool current, Font font, Font sectionFont, uint dpi, bool bottom,
        Action closeTab = null)
        : base(page.BookmarkTitle.Replace("&", "&&"))
    {
        title = page.BookmarkTitle;
        SectionName = location == null || location.SectionName == null ? "Unknown section" : location.SectionName;
        SectionColor = accent;
        this.sectionFont = sectionFont;
        this.dpi = dpi;
        this.bottom = bottom;
        this.closeTab = closeTab;
        Checked = current;
        Font = font;
        AccessibleName = title;
        AccessibleDescription = ToolTipText = SectionName + " - " + page.Caption;
        if (closeTab != null) AccessibleDescription += ". Press Delete to close this tab.";
    }

    private int Px(int value) { return HostChrome.Px(value, dpi); }
    private int CloseWidth { get { return closeTab == null ? 0 : Px(22); } }
    internal Rectangle CloseBounds
    {
        get
        {
            if (closeTab == null || Owner == null) return Rectangle.Empty;
            var face = FaceBounds(this, dpi);
            return new Rectangle(face.Left, face.Top, Math.Min(face.Width, CloseWidth), face.Height);
        }
    }
    internal void CloseTab() { if (closeTab != null) closeTab(); }
    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        SetCloseHover(CloseBounds.Contains(e.Location));
    }
    protected override void OnMouseLeave(EventArgs e)
    {
        SetCloseHover(false);
        base.OnMouseLeave(e);
    }
    private void SetCloseHover(bool hovered)
    {
        if (closeHovered == hovered) return;
        closeHovered = hovered;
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
        int width = Math.Max(Px(190), Math.Min(Px(380), text + Px(40)) + SectionWidth) + CloseWidth;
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
                    g.DrawLines(check, new[] { new Point(CloseWidth + Px(7), cy), new Point(CloseWidth + Px(10), cy + Px(3)), new Point(CloseWidth + Px(16), cy - Px(3)) });
            }
            if (Selected || palette.HighContrast)
                using (var border = new Pen(ink, Px(1))) g.DrawPath(border, shape);
        }
        g.Restore(saved);
        if (closeTab != null) palette.PaintCloseGlyph(g, CloseBounds, ink, fill, closeHovered);
        var titleBox = new Rectangle(face.Left + CloseWidth + Px(22), face.Top, Math.Max(0, cellLeft - CloseWidth - Px(29)), face.Height);
        var sectionBox = new Rectangle(face.Left + cellLeft + Px(7), face.Top,
            Math.Max(0, face.Width - cellLeft - 2 * Px(7)), face.Height);
        TextRenderer.DrawText(g, title, Font, titleBox, ink, Draw);
        TextRenderer.DrawText(g, SectionName, sectionFont, sectionBox, palette.NotebookInk(sectionFill), Draw);
    }
}
