using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;

// The strip, caption, toolbox and its buttons have independent paint surfaces.
// Each draws its slice of the same frame after painting its contents.
internal sealed class GroupDropFrame
{
    private readonly PageStrip strip;
    private readonly NotebookTabLabel target, source;
    internal int Opacity;

    internal GroupDropFrame(PageStrip strip, NotebookTabLabel target, NotebookTabLabel source)
    {
        this.strip = strip;
        this.target = target;
        this.source = source;
    }

    internal void Paint(Graphics graphics, Point origin)
    {
        var size = target.EffectBounds.Size;
        if (Opacity == 0 || size.Width < 2 || size.Height < 2) return;
        var palette = (TabRenderer)strip.Renderer;
        int edge = HostChrome.Px(3, palette.Dpi), trim = HostChrome.Px(1, palette.Dpi);
        var state = graphics.Save();
        try
        {
            graphics.TranslateTransform(origin.X, origin.Y);
            graphics.SmoothingMode = SmoothingMode.AntiAlias;
            graphics.PixelOffsetMode = PixelOffsetMode.Half;
            var bands = source.BandColors;
            Color primary = source.GroupFill;
            if (primary.IsEmpty && source.Notebook != null)
                primary = palette.NotebookCover(source.Notebook.Color, source.Notebook.GroupKey);
            if (primary.IsEmpty) primary = palette.ActiveMarker;
            if (palette.HighContrast) { primary = SystemColors.Highlight; bands = null; }
            else if (bands == null && source.IsCombined && source.Books.Length > 1)
                bands = source.Books.Select(book => {
                    Color cover = palette.NotebookCover(book.Color, book.GroupKey);
                    return cover.IsEmpty ? palette.ActiveMarker : cover;
                }).ToArray();
            using (var color = FrameBrush(primary, bands, size.Width, false, palette))
            using (var keyline = FrameBrush(primary, bands, size.Width, true, palette))
            {
                Stroke(graphics, size, edge, 0, color);
                Stroke(graphics, size, trim, edge, keyline);
            }
        }
        finally { graphics.Restore(state); }
    }

    private Brush FrameBrush(Color primary, Color[] bands, int width, bool keyline, TabRenderer palette)
    {
        // The inner hairline keeps the source color legible even over an identical band.
        int alpha = keyline && !palette.HighContrast ? Opacity * 2 / 3 : Opacity;
        Func<Color, Color> color = c => Color.FromArgb(alpha, keyline ? palette.NotebookInk(c) : c);
        if (bands == null || bands.Length < 2 || source.Width <= 0) return new SolidBrush(color(primary));
        // Sample one row of the incoming band's own segment geometry, including the user's blend setting.
        using (var stripe = new Bitmap(width, 1))
        {
            using (var g = Graphics.FromImage(stripe))
            {
                g.CompositingMode = CompositingMode.SourceCopy;
                g.ScaleTransform(width / (float)source.Width, 1f);
                source.PaintSegments(g, 0, 1, bands.Select(color).ToArray());
            }
            return new TextureBrush(stripe, WrapMode.Tile);
        }
    }

    private void Stroke(Graphics graphics, Size size, int width, int inset, Brush brush)
    {
        int shrink = 2 * inset + width;
        if (size.Width <= shrink || size.Height <= shrink) return;
        int radius = Math.Max(1, TabRenderer.CornerRadius(target.Dpi) - shrink / 2);
        using (var outline = TabRenderer.TabOutline(size.Width - shrink, size.Height - shrink, radius, strip.AtBottom))
        using (var shift = new Matrix())
        using (var pen = new Pen(brush, width))
        {
            shift.Translate(shrink / 2f, shrink / 2f);
            outline.Transform(shift);
            graphics.DrawPath(pen, outline);
        }
    }
}
