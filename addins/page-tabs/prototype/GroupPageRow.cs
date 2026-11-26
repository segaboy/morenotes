using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

// A standard menu item keeps native keyboard navigation, checked state and UI
// Automation. Only the page row is drawn like a tab. Commands stay conventional.
internal sealed class GroupPageRow : ToolStripMenuItem
{
    private readonly string title, section;
    private readonly Color accent;
    private readonly Font sectionFont;
    private readonly uint dpi;
    private readonly bool bottom;
    private const TextFormatFlags Measure = TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding;
    private const TextFormatFlags Flags = Measure | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis;

    internal GroupPageRow(SavedTab tab, Color accent, bool current, Font font, Font sectionFont, uint dpi, bool bottom)
        : base(tab.Page.BookmarkTitle.Replace("&", "&&"))
    {
        title = tab.Page.BookmarkTitle;
        section = tab.Page.Location == null ? null : tab.Page.Location.SectionName;
        this.accent = accent;
        this.sectionFont = sectionFont;
        this.dpi = dpi;
        this.bottom = bottom;
        Checked = current;
        Font = font;
        Tag = tab.Key;
        AccessibleName = title;
        AccessibleDescription = ToolTipText = String.IsNullOrEmpty(section) ? tab.Page.Caption : section + " · " + tab.Page.Caption;
    }
    private int Px(int pixels) { return HostChrome.Px(pixels, dpi); }
    public override Size GetPreferredSize(Size constrainingSize)
    {
        if (dpi == 0) return base.GetPreferredSize(constrainingSize);
        int text = TextRenderer.MeasureText(title, Font, Size.Empty, Measure).Width;
        if (!String.IsNullOrEmpty(section))
            text += Px(18) + TextRenderer.MeasureText(section, sectionFont, Size.Empty, Measure).Width;
        return new Size(Math.Min(Px(420), Math.Max(Px(190), text + Px(45))), Math.Max(Font.Height + Px(12), Px(30)));
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var palette = (TabRenderer)Owner.Renderer;
        var g = e.Graphics;
        g.Clear(palette.Surface);
        var bounds = Rectangle.Inflate(new Rectangle(Point.Empty, Size), -Px(4), -Px(2));
        if (bounds.Width < 2 || bounds.Height < 2) return;
        Color fill = palette.HighContrast ? (Checked || Selected ? SystemColors.Highlight : SystemColors.Window) :
            palette.PageFill(accent, section, Checked, Selected, Pressed);
        Color ink = palette.HighContrast ? (Checked || Selected ? SystemColors.HighlightText : SystemColors.WindowText) : palette.NotebookInk(fill);
        Color stripe = palette.HighContrast ? ink : palette.SectionFill(accent, section);
        var saved = g.Save();
        g.TranslateTransform(bounds.Left, bounds.Top);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        using (var shape = TabRenderer.TabOutline(bounds.Width - 1, bounds.Height - 1, TabRenderer.CornerRadius(dpi), bottom))
        using (var brush = new SolidBrush(fill))
        using (var line = new SolidBrush(stripe))
        {
            g.FillPath(brush, shape);
            if (Selected || palette.HighContrast)
                using (var border = new Pen(ink, Px(1))) g.DrawPath(border, shape);
            g.SetClip(shape, CombineMode.Intersect);
            int edge = Px(3);
            g.FillRectangle(line, 0, bottom ? bounds.Height - 1 - edge : 0, bounds.Width, edge);
            if (Checked)
            {
                int cy = bounds.Height / 2;
                using (var check = new Pen(ink, Px(2)) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round })
                    g.DrawLines(check, new[] { new Point(Px(7), cy), new Point(Px(10), cy + Px(3)), new Point(Px(16), cy - Px(3)) });
            }
        }
        g.Restore(saved);
        var text = Rectangle.FromLTRB(bounds.Left + Px(22), bounds.Top, bounds.Right - Px(9), bounds.Bottom);
        if (text.Width <= 0) return;
        if (!String.IsNullOrEmpty(section))
        {
            int width = Math.Min(text.Width / 3, TextRenderer.MeasureText(section, sectionFont, Size.Empty, Measure).Width + Px(2));
            Rectangle context = Rectangle.FromLTRB(text.Right - width, text.Top, text.Right, text.Bottom);
            TextRenderer.DrawText(g, section, sectionFont, context, ink, Flags | TextFormatFlags.Right);
            text.Width = Math.Max(0, text.Width - width - Px(12));
        }
        TextRenderer.DrawText(g, title, Font, text, ink, Flags);
    }
}
