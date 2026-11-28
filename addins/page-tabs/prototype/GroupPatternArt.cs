using System;
using System.Drawing;
using System.Drawing.Drawing2D;

internal enum GroupPattern { None, PolkaDots, PawPrints, DiagonalLines, Pinstripes, Crosshatch, Checks, Diamonds, Waves, Chevrons, Stars }

internal static class GroupPatternArt
{
    internal static string DisplayName(GroupPattern pattern)
    {
        if (pattern == GroupPattern.PolkaDots) return "Polka dots";
        if (pattern == GroupPattern.PawPrints) return "Paw prints";
        if (pattern == GroupPattern.DiagonalLines) return "Diagonal lines";
        return pattern.ToString();
    }

    // Use the same light/dark division as NotebookInk. Near that division,
    // shade away from the label so a pattern never costs the text its contrast.
    internal static Color Shade(Color face)
    {
        bool blackText = TabRenderer.Luminance(face) > .179;
        Color shade = Mix(face, blackText ? 0 : 255);
        return (TabRenderer.Luminance(shade) > .179) == blackText ? shade : Mix(face, blackText ? 255 : 0);
    }

    private static Color Mix(Color face, int target)
    {
        return Color.FromArgb(face.A, (face.R * 82 + target * 18) / 100,
            (face.G * 82 + target * 18) / 100, (face.B * 82 + target * 18) / 100);
    }

    internal static void Paint(Graphics g, Rectangle area, Point origin, uint dpi, GroupPattern pattern, Color face)
    {
        if (pattern == GroupPattern.None || face.IsEmpty) return;
        using (var ink = new SolidBrush(Shade(face))) Paint(g, area, origin, dpi, pattern, ink);
    }

    // Only tile the damaged rectangle. All positions are measured from the same
    // origin, including when WinForms paints a slice in another child window.
    internal static void Paint(Graphics g, Rectangle area, Point origin, uint dpi, GroupPattern pattern, Brush ink)
    {
        var clip = Rectangle.Intersect(area, Rectangle.Ceiling(g.VisibleClipBounds));
        if (pattern == GroupPattern.None || clip.Width <= 0 || clip.Height <= 0) return;
        int period = Math.Max(1, HostChrome.Px(16, dpi));
        int firstX = origin.X + (int)Math.Floor((clip.Left - origin.X) / (double)period) * period;
        int firstY = origin.Y + (int)Math.Floor((clip.Top - origin.Y) / (double)period) * period;
        int columns = (clip.Right - firstX + period - 1) / period;
        var saved = g.Save();
        try
        {
            g.SetClip(area, CombineMode.Intersect);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.Half;
            using (var stamp = Tile(pattern))
            using (var field = new GraphicsPath(FillMode.Winding))
            using (var place = new Matrix(period / 16f, 0, 0, period / 16f, firstX, firstY))
            using (var across = new Matrix(1, 0, 0, 1, period, 0))
            using (var nextRow = new Matrix(1, 0, 0, 1, -columns * period, period))
            {
                stamp.Transform(place);
                for (int y = firstY; y < clip.Bottom; y += period)
                {
                    for (int i = 0; i < columns; i++)
                    {
                        field.AddPath(stamp, false);
                        stamp.Transform(across);
                    }
                    stamp.Transform(nextRow);
                }
                g.FillPath(ink, field);
            }
        }
        finally { g.Restore(saved); }
    }

    private static GraphicsPath Tile(GroupPattern pattern)
    {
        var tile = new GraphicsPath(FillMode.Winding);
        switch (pattern)
        {
            case GroupPattern.PolkaDots:
                tile.AddEllipse(2, 2, 4, 4);
                tile.AddEllipse(10, 10, 4, 4);
                break;
            case GroupPattern.PawPrints:
                tile.AddEllipse(2, 5, 2.5f, 3.5f);
                tile.AddEllipse(5, 2, 2.5f, 3.5f);
                tile.AddEllipse(8.5f, 2, 2.5f, 3.5f);
                tile.AddEllipse(11.5f, 5, 2.5f, 3.5f);
                tile.StartFigure();
                tile.AddBezier(3.5f, 11, 5, 9, 6, 6.5f, 8, 6.5f);
                tile.AddBezier(8, 6.5f, 10, 6.5f, 11, 9, 12.5f, 11);
                tile.AddBezier(12.5f, 11, 14, 16, 9, 13, 8, 13);
                tile.AddBezier(8, 13, 7, 13, 2, 16, 3.5f, 11);
                tile.CloseFigure();
                break;
            case GroupPattern.DiagonalLines:
            case GroupPattern.Crosshatch:
                AddDiagonal(tile);
                if (pattern == GroupPattern.Crosshatch)
                {
                    using (var reverse = (GraphicsPath)tile.Clone())
                    using (var flip = new Matrix(-1, 0, 0, 1, 16, 0))
                    {
                        reverse.Transform(flip);
                        reverse.Reverse();
                        tile.AddPath(reverse, false);
                    }
                }
                break;
            case GroupPattern.Pinstripes:
                tile.AddRectangle(new Rectangle(3, 0, 1, 16));
                tile.AddRectangle(new Rectangle(6, 0, 1, 16));
                break;
            case GroupPattern.Checks:
                tile.AddRectangle(new Rectangle(0, 0, 8, 8));
                tile.AddRectangle(new Rectangle(8, 8, 8, 8));
                break;
            case GroupPattern.Diamonds:
                tile.AddPolygon(new[] { new Point(8, 2), new Point(12, 8), new Point(8, 14), new Point(4, 8) });
                break;
            case GroupPattern.Waves:
                tile.AddBezier(0, 8, 3, 2, 5, 2, 8, 8);
                tile.AddBezier(8, 8, 11, 14, 13, 14, 16, 8);
                tile.AddLine(16, 8, 16, 10);
                tile.AddBezier(16, 10, 13, 16, 11, 16, 8, 10);
                tile.AddBezier(8, 10, 5, 4, 3, 4, 0, 10);
                tile.CloseFigure();
                break;
            case GroupPattern.Chevrons:
                tile.AddPolygon(new[] { new Point(0, 3), new Point(8, 9), new Point(16, 3),
                    new Point(16, 6), new Point(8, 12), new Point(0, 6) });
                break;
            case GroupPattern.Stars:
                var tips = new PointF[10];
                for (int i = 0; i < tips.Length; i++)
                {
                    double angle = -Math.PI / 2 + i * Math.PI / 5;
                    int radius = (i & 1) == 0 ? 6 : 3;
                    tips[i] = new PointF(8 + (float)Math.Cos(angle) * radius, 8 + (float)Math.Sin(angle) * radius);
                }
                tile.AddPolygon(tips);
                break;
        }
        return tile;
    }

    private static void AddDiagonal(GraphicsPath tile)
    {
        tile.AddPolygon(new[] { new Point(0, 15), new Point(15, 0), new Point(16, 0),
            new Point(16, 1), new Point(1, 16), new Point(0, 16) });
        tile.AddPolygon(new[] { new Point(0, 0), new Point(1, 0), new Point(0, 1) });
        tile.AddPolygon(new[] { new Point(16, 16), new Point(15, 16), new Point(16, 15) });
    }
}
