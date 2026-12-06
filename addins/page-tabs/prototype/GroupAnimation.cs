using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;

internal enum GroupEffect { None, Flames, Snowfall, FallingLeaves, LavaLamp, RoboCopVisor, InkRipple, ShootingStars, SpeedTrails, DriftingPetals }

// Groups using the same effect share its tiles. The strip and caption backgrounds
// sample the same coordinates so the artwork continues across the two windows.
internal sealed class GroupAnimation : IDisposable
{
    internal const int FrameCount = 48;
    internal readonly ArtChoice<GroupEffect> Kind;
    internal int Frame;
    private Bitmap sheet;
    private readonly TextureBrush[] frames = new TextureBrush[FrameCount];
    private int tileHeight, tileWidth;

    internal GroupAnimation(ArtChoice<GroupEffect> kind)
    {
        Kind = kind;
        sheet = kind.Provider == null ? null : kind.Provider.Artwork.EffectSheet;
    }
    internal int VisibleFrame { get { return sheet == null ? Frame : Frame * 8 / FrameCount; } }

    internal static string DisplayName(GroupEffect kind)
    {
        if (kind == GroupEffect.FallingLeaves) return "Falling Leaves";
        if (kind == GroupEffect.LavaLamp) return "Lava Lamp";
        if (kind == GroupEffect.RoboCopVisor) return "RoboCop Visor";
        if (kind == GroupEffect.InkRipple) return "Ink Ripple";
        if (kind == GroupEffect.ShootingStars) return "Shooting Stars";
        if (kind == GroupEffect.DriftingPetals) return "Drifting Petals";
        if (kind == GroupEffect.SpeedTrails) return "Speed Trails";
        return kind.ToString();
    }

    internal void Paint(Graphics g, Rectangle area, Point origin, int height, uint dpi, bool menuViewport = false)
    {
        if (area.Width <= 0 || area.Height <= 0 || height <= 0) return;
        int logicalWidth = sheet != null || Kind == GroupEffect.Flames ? 112 : GroupEffectArt.Width;
        int width = HostChrome.Px(logicalWidth, dpi);
        // A notebook menu can span hundreds of rows. Anchor a field of native-sized
        // tiles to the whole group, so the shapes keep their proportions as it grows.
        int rasterHeight = menuViewport ? HostChrome.Px(GroupEffectArt.Height, dpi) : height;
        if (tileWidth != width || tileHeight != rasterHeight)
        {
            ClearFrames();
            tileWidth = width;
            tileHeight = rasterHeight;
        }
        var brush = frames[Frame] ?? (frames[Frame] = MakeFrame(width, rasterHeight, logicalWidth));
        brush.ResetTransform();
        brush.TranslateTransform(origin.X, origin.Y);
        if (menuViewport)
        {
            int rows = Math.Max(1, (int)Math.Round(height / (double)rasterHeight));
            float scale = height / ((float)rows * rasterHeight);
            brush.ScaleTransform(scale, scale);
        }
        g.FillRectangle(brush, area);
    }

    private TextureBrush MakeFrame(int width, int height, int logicalWidth)
    {
        using (var bitmap = new Bitmap(width, height, PixelFormat.Format32bppPArgb))
        {
            using (var g = Graphics.FromImage(bitmap))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.ScaleTransform(width / (float)logicalWidth, height / (float)GroupEffectArt.Height);
                double progress = Frame / (double)FrameCount;
                if (sheet != null)
                {
                    int cell = Frame * 8 / FrameCount;
                    g.DrawImage(sheet, new Rectangle(0, 0, 112, 40), new Rectangle(cell * 112, 0, 112, 40), GraphicsUnit.Pixel);
                }
                else if (Kind == GroupEffect.Flames)
                {
                    double phase = progress * 2 * Math.PI;
                    DrawLayer(g, phase, 0, 33, Color.FromArgb(52, 238, 83, 23));
                    DrawLayer(g, phase, 9, 18, Color.FromArgb(61, 255, 154, 44));
                    DrawLayer(g, phase, 4, 8, Color.FromArgb(58, 255, 214, 110));
                }
                else if (Kind == GroupEffect.LavaLamp) GroupEffectArt.DrawLava(g, progress);
                else if (Kind == GroupEffect.RoboCopVisor) GroupEffectArt.DrawVisor(g, progress);
                else if (Kind == GroupEffect.InkRipple) GroupEffectArt.DrawInk(g, progress);
                else if (Kind == GroupEffect.ShootingStars) GroupEffectArt.DrawStars(g, progress);
                else if (Kind == GroupEffect.SpeedTrails) GroupEffectArt.DrawSpeedTrails(g, progress);
                else if (Kind == GroupEffect.Snowfall || Kind == GroupEffect.FallingLeaves || Kind == GroupEffect.DriftingPetals)
                    GroupEffectArt.DrawFalling(g, progress, Kind.Slot);
            }
            return new TextureBrush(bitmap, WrapMode.Tile);
        }
    }

    private static void DrawLayer(Graphics g, double phase, int offset, int height, Color color)
    {
        using (var shape = new GraphicsPath())
        using (var fill = new SolidBrush(color))
        {
            // Four different tongues repeat exactly at either edge of the tile.
            const int step = 28;
            for (int i = -1; i < 4; i++)
            {
                double seed = ((i + 4) % 4) * 1.85 + offset;
                float x = offset + i * step;
                float tip = 40 - height * (.86f + .13f * (float)Math.Sin(phase + seed)
                    + .10f * (float)Math.Cos(2 * phase - seed));
                float sway = 4.3f * (float)Math.Sin(phase + seed);
                float valley = 40 - height * .22f;
                shape.StartFigure();
                shape.AddLine(x, 41, x, valley);
                shape.AddBezier(x, valley, x + 9, valley + 2, x + 5 + sway, tip + 7, x + 13 + sway, tip);
                float fork = tip + (valley - tip) * .56f;
                shape.AddBezier(x + 13 + sway, tip, x + 10 + sway, tip + 7, x + 19, fork + 1, x + 19, fork + 3);
                shape.AddBezier(x + 19, fork + 3, x + 21, fork + 1, x + 21, fork - 1, x + 21, fork - 4);
                shape.AddBezier(x + 21, fork - 4, x + 26, fork + 1, x + 23, valley - 1, x + step, valley);
                shape.AddLine(x + step, valley, x + step, 41);
                shape.CloseFigure();
            }
            g.FillPath(fill, shape);
        }
    }

    internal void ClearFrames()
    {
        if (tileWidth == 0) return;
        tileWidth = tileHeight = 0;
        for (int i = 0; i < frames.Length; i++)
        {
            if (frames[i] != null) frames[i].Dispose();
            frames[i] = null;
        }
    }

    public void Dispose() { ClearFrames(); }
}
