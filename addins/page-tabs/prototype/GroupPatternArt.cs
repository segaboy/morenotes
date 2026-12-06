using System;
using System.Drawing;
using System.Drawing.Drawing2D;

internal enum GroupPattern { None, PolkaDots, PawPrints, DiagonalLines, Pinstripes, Crosshatch, Checks, Diamonds, Waves, Chevrons, Stars, MapleLeaves }

internal static class GroupPatternArt
{
    internal const int FrameCount = 48;
    internal const int FrameMilliseconds = 80;
    private static readonly System.Diagnostics.Stopwatch clock = System.Diagnostics.Stopwatch.StartNew();
    // A newly opened bookmark menu joins the moving strip at the same point in the loop.
    internal static int CurrentFrame { get { return (int)(clock.ElapsedMilliseconds / FrameMilliseconds % FrameCount); } }
    private const int TileSize = 20;
    private const int TintPercent = 7;
    internal static string DisplayName(GroupPattern pattern)
    {
        if (pattern == GroupPattern.PolkaDots) return "Polka dots";
        if (pattern == GroupPattern.PawPrints) return "Paw prints";
        if (pattern == GroupPattern.DiagonalLines) return "Diagonal lines";
        if (pattern == GroupPattern.MapleLeaves) return "Maple leaves";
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
        int keep = 100 - TintPercent, tint = target * TintPercent + 50;
        return Color.FromArgb(face.A, (face.R * keep + tint) / 100,
            (face.G * keep + tint) / 100, (face.B * keep + tint) / 100);
    }

    internal static void Paint(Graphics g, Rectangle area, Point origin, uint dpi, ArtChoice<GroupPattern> choice, Color face, int frame = 0)
    {
        if (choice == GroupPattern.None || face.IsEmpty) return;
        using (var ink = new SolidBrush(Shade(face))) Paint(g, area, origin, dpi, choice, ink, frame);
    }

    // Only tile the damaged rectangle. All positions are measured from the same
    // origin, including when WinForms paints a slice in another child window.
    internal static void Paint(Graphics g, Rectangle area, Point origin, uint dpi, ArtChoice<GroupPattern> choice, Brush ink, int frame = 0)
    {
        var pattern = choice.Slot;
        // A rounded GDI+ clip can report its top/left one pixel inside the
        // antialias fringe. Include that fringe when choosing which tiles to draw.
        var dirty = Rectangle.Ceiling(g.VisibleClipBounds);
        dirty.Inflate(1, 1);
        var clip = Rectangle.Intersect(area, dirty);
        if (pattern == GroupPattern.None || clip.Width <= 0 || clip.Height <= 0) return;
        int period = Math.Max(1, HostChrome.Px(TileSize, dpi));
        // Four columns by two rows is a repeat of every motif, including the
        // staggered ones. Move the geometry up and right through the stationary
        // ink; this also carries the 45-degree stripes visibly across the band.
        int phaseFrame = frame % FrameCount;
        if (phaseFrame < 0) phaseFrame += FrameCount;
        origin.Offset((4 * period * phaseFrame + FrameCount / 2) / FrameCount,
            -(2 * period * phaseFrame + FrameCount / 2) / FrameCount);
        // Place individual symbols along rising trails. Waves and chevrons
        // instead line up their ends so the continuous strokes meet.
        bool trails = pattern == GroupPattern.PawPrints || pattern == GroupPattern.Diamonds ||
            pattern == GroupPattern.Stars || pattern == GroupPattern.Waves || pattern == GroupPattern.MapleLeaves;
        bool byRow = !trails;
        int laneOrigin = byRow ? origin.Y : origin.X, alongOrigin = byRow ? origin.X : origin.Y;
        int laneStart = byRow ? clip.Top : clip.Left, laneEnd = byRow ? clip.Bottom : clip.Right;
        int alongStart = byRow ? clip.Left : clip.Top, alongEnd = byRow ? clip.Right : clip.Bottom;
        int firstLane = (int)Math.Floor((laneStart - laneOrigin) / (double)period);
        var saved = g.Save();
        try
        {
            g.SetClip(area, CombineMode.Intersect);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.Half;
            using (var motif = Tile(pattern, choice.Provider == null ? null : choice.Provider.Artwork))
            using (var field = new GraphicsPath(FillMode.Winding))
            using (var step = new Matrix(1, 0, 0, 1, byRow ? period : 0, byRow ? 0 : period))
            {
                for (int lane = firstLane; laneOrigin + lane * period < laneEnd; lane++)
                {
                    int across = laneOrigin + lane * period;
                    float phase = trails ? ColumnPhase(pattern, lane, period) :
                        pattern == GroupPattern.Chevrons ? (lane & 1) * (period / 2f) : 0;
                    float start = alongOrigin + phase + period * (float)Math.Floor((alongStart - alongOrigin - phase) / period);
                    using (var stamp = (GraphicsPath)motif.Clone())
                    using (var place = new Matrix(period / 16f, 0, 0, period / 16f, byRow ? start : across, byRow ? across : start))
                    {
                        stamp.Transform(place);
                        for (float at = start; at < alongEnd; at += period)
                        {
                            field.AddPath(stamp, false);
                            stamp.Transform(step);
                        }
                    }
                }
                g.FillPath(ink, field);
            }
        }
        finally { g.Restore(saved); }
    }

    private static float ColumnPhase(GroupPattern pattern, int column, int period)
    {
        int step = column & 3;
        if (pattern == GroupPattern.Waves) return step * (period / 4f);
        // Each track rises two tiles in four strides, with the two middle
        // impressions slightly staggered to keep the trail from looking ruled.
        return -step * (period / 2f) + (step == 1 || step == 2 ? period / 10f : 0);
    }

    private static GraphicsPath Tile(GroupPattern pattern, ThemeSprites artwork)
    {
        var tile = new GraphicsPath(FillMode.Winding);
        if (artwork != null && artwork.PatternTile != null)
        {
            if (artwork.PatternTile.Length > 0) tile.AddRectangles(artwork.PatternTile);
            return tile;
        }
        switch (pattern)
        {
            case GroupPattern.PolkaDots:
                tile.AddEllipse(2, 2, 4, 4);
                tile.AddEllipse(10, 10, 4, 4);
                break;
            case GroupPattern.MapleLeaves:
                tile.AddPolygon(FallPalette.MapleOutline);
                tile.AddPolygon(new[] { new PointF(6.7f, 10), new PointF(7.7f, 10), new PointF(6.6f, 14.4f), new PointF(5.6f, 14.4f) });
                Tilt(tile, 26);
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
                // Point the toes along the trail's two-right, one-up direction.
                Tilt(tile, 63);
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
                // Parallel fine pinstripes retain their three-pixel separation
                // and meet the next tile exactly at both edges.
                AddPinstripe(tile, 3);
                AddPinstripe(tile, 6);
                break;
            case GroupPattern.Checks:
                // Put the checkerboard on point. Ink and face form equal checks.
                tile.AddPolygon(new[] { new Point(8, 0), new Point(16, 8), new Point(8, 16), new Point(0, 8) });
                break;
            case GroupPattern.Diamonds:
                tile.AddPolygon(new[] { new Point(8, 2), new Point(12, 8), new Point(8, 14), new Point(4, 8) });
                Tilt(tile, 32);
                break;
            case GroupPattern.Waves:
                tile.AddBezier(0, 8, 3, 2, 5, 2, 8, 8);
                tile.AddBezier(8, 8, 11, 14, 13, 14, 16, 8);
                tile.AddLine(16, 8, 16, 10);
                tile.AddBezier(16, 10, 13, 16, 11, 16, 8, 10);
                tile.AddBezier(8, 10, 5, 4, 3, 4, 0, 10);
                tile.CloseFigure();
                // Its right edge is four units lower than its left, matching
                // the next column's phase. Crests remain smooth across tiles.
                using (var incline = new Matrix(1, .25f, 0, 1, 0, -2)) tile.Transform(incline);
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
                Tilt(tile, 24);
                break;
        }
        return tile;
    }

    private static void Tilt(GraphicsPath tile, float degrees)
    {
        using (var rotation = new Matrix())
        {
            rotation.RotateAt(degrees, new PointF(8, 8));
            tile.Transform(rotation);
        }
    }

    private static void AddDiagonal(GraphicsPath tile)
    {
        tile.AddPolygon(new[] { new Point(0, 15), new Point(15, 0), new Point(16, 0),
            new Point(16, 1), new Point(1, 16), new Point(0, 16) });
        tile.AddPolygon(new[] { new Point(0, 0), new Point(1, 0), new Point(0, 1) });
        tile.AddPolygon(new[] { new Point(16, 16), new Point(15, 16), new Point(16, 15) });
    }

    private static void AddPinstripe(GraphicsPath tile, int inset)
    {
        tile.AddPolygon(new[] { new Point(inset, 0), new Point(inset + 1, 0),
            new Point(0, inset + 1), new Point(0, inset) });
        tile.AddPolygon(new[] { new Point(16, inset), new Point(16, inset + 1),
            new Point(inset + 1, 16), new Point(inset, 16) });
    }
}
