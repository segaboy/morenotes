using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Linq;

// An owned, click-through popup can follow a captured drag outside the strip and across child windows.
internal sealed class GroupDragGhost : LayeredPopup
{
    private readonly Size grabOffset;

    internal GroupDragGhost(NotebookTabLabel source, Point grabScreen)
    {
        var host = source.Parent == null ? null : source.Parent.Parent as StripHost;
        var strip = host == null ? null : host.Controls.OfType<PageStrip>().FirstOrDefault();
        if (strip == null || source.EffectBounds.Width < 2 || source.EffectBounds.Height < 2) return;
        var bounds = strip.RectangleToScreen(source.EffectBounds);
        grabOffset = new Size(grabScreen.X - bounds.X, grabScreen.Y - bounds.Y);
        var owner = NativeLayout.RootOf(source.Handle);
        if (owner == IntPtr.Zero) return;

        using (var silhouette = DrawSilhouette(source, (TabRenderer)strip.Renderer, strip.AtBottom))
        {
            CreateSurface(owner, bounds, "MoreTabs notebook drag preview");
            if (!Upload(silhouette)) DestroyHandle();
        }
    }

    internal static Bitmap DrawSilhouette(NotebookTabLabel source, TabRenderer palette, bool bottomDock)
    {
        Size size = source.EffectBounds.Size;
        var image = new Bitmap(size.Width, size.Height, PixelFormat.Format32bppPArgb);
        Color color = source.GroupFill;
        if (color.IsEmpty && source.Notebook != null) color = palette.NotebookCover(source.Notebook.Color, source.Notebook.GroupKey);
        if (color.IsEmpty) color = palette.ActiveMarker;
        if (palette.HighContrast) color = SystemColors.Highlight;
        using (var g = Graphics.FromImage(image))
        using (var outline = TabRenderer.TabOutline(size.Width - 1, size.Height - 1, TabRenderer.CornerRadius(source.Dpi), bottomDock))
        using (var tint = new SolidBrush(Color.FromArgb(34, color)))
        using (var edge = new Pen(Color.FromArgb(palette.HighContrast ? 245 : 175, color), HostChrome.Px(2, source.Dpi)) { Alignment = PenAlignment.Inset })
        using (var hairline = new Pen(Color.FromArgb(144, palette.NotebookInk(color)), HostChrome.Px(1, source.Dpi)) { Alignment = PenAlignment.Inset })
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.Half;
            g.FillPath(tint, outline);
            if (!palette.HighContrast && source.BandColors != null)
            {
                var state = g.Save();
                g.SetClip(outline);
                g.CompositingMode = CompositingMode.SourceCopy;
                source.PaintSegments(g, 0, size.Height, source.BandColors.Select(c => Color.FromArgb(tint.Color.A, c)).ToArray());
                g.Restore(state);
            }
            if (source.Pattern != GroupPattern.None && !palette.HighContrast)
            {
                var state = g.Save();
                g.SetClip(outline);
                source.PaintPattern(g, new Rectangle(Point.Empty, size), Point.Empty, 48);
                g.Restore(state);
            }
            g.DrawPath(edge, outline);
            g.DrawPath(hairline, outline);
        }
        return image;
    }

    internal void MoveTo(Point screen)
    {
        var location = screen - grabOffset;
        if (location != LastPosition) ShowAt(location, IntPtr.Zero);
    }
}
