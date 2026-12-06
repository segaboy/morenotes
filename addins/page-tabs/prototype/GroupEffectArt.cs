using System;
using System.Drawing;
using System.Drawing.Drawing2D;

internal static class GroupEffectArt
{
    internal const int Width = 168;
    internal const int Height = 40;
    internal const int VisorY = 14;
    private static readonly Color[] leaves = { Color.FromArgb(186, 220, 102, 39), Color.FromArgb(188, 246, 178, 50),
        Color.FromArgb(176, 179, 66, 57), Color.FromArgb(174, 203, 154, 69) };

    internal static void DrawFalling(Graphics g, double progress, GroupEffect kind)
    {
        // Fixed starting positions keep particles continuous across frames. The
        // travel wraps just outside the row so a flake or leaf can enter gradually.
        bool drifting = kind != GroupEffect.Snowfall;
        int count = drifting ? 9 : 26;
        for (int i = 0; i < count; i++)
        {
            double phase = 2 * Math.PI * progress + i * 2.4;
            int laps = i % 4 == 0 ? 2 : 1;
            float x = (float)((i * 67 + 13) % Width + (drifting ? 10 : 4) * Math.Sin(phase));
            float y = (float)(((progress * laps + i * .618034 + .14) % 1) * 58 - 9);
            DrawParticle(g, x, y, i, phase, kind);
            if (x < 9) DrawParticle(g, x + Width, y, i, phase, kind);
            else if (x > Width - 9) DrawParticle(g, x - Width, y, i, phase, kind);
        }
    }

    private static void DrawParticle(Graphics g, float x, float y, int i, double phase, GroupEffect kind)
    {
        if (kind != GroupEffect.Snowfall)
        {
            var saved = g.Save();
            g.TranslateTransform(x, y);
            g.RotateTransform((float)(i * 47 + 46 * Math.Sin(phase)));
            g.ScaleTransform(.42f + .58f * (float)Math.Abs(Math.Cos(phase)), 1);
            float size = .57f + .11f * (i % 4);
            if (kind == GroupEffect.DriftingPetals)
            {
                g.ScaleTransform(size, size);
                using (var petal = new GraphicsPath())
                using (var pink = new SolidBrush(i % 2 == 0 ? Color.FromArgb(210, 251, 180, 202) : Color.FromArgb(210, 233, 134, 177)))
                {
                    petal.AddBezier(0, 5, -8, 1, -6, -6, -1, -4);
                    petal.AddBezier(-1, -4, 3, -8, 6, -2, 0, 5);
                    g.FillPath(pink, petal);
                }
            }
            else
            {
                FallPalette.DrawLeaf(g, 0, .65f, size, 0, Color.FromArgb(75, 90, 49, 38));
                FallPalette.DrawLeaf(g, 0, 0, size, 0, leaves[i % leaves.Length]);
            }
            g.Restore(saved);
            return;
        }
        float radius = i % 4 == 0 ? 2.9f + .3f * (i % 3) : .75f + .3f * (i % 3);
        if (radius < 2)
        {
            using (var rim = new SolidBrush(Color.FromArgb(95, 98, 144, 177)))
                g.FillEllipse(rim, x - radius, y - radius + .6f, 2 * radius, 2 * radius);
            using (var snow = new SolidBrush(Color.FromArgb(172, 234, 247, 255)))
                g.FillEllipse(snow, x - radius, y - radius, 2 * radius, 2 * radius);
            return;
        }
        var state = g.Save();
        g.TranslateTransform(x, y);
        g.RotateTransform((float)(i * 19 + 12 * Math.Sin(phase)));
        using (var rim = new Pen(Color.FromArgb(108, 78, 132, 173), 1.6f))
        using (var snow = new Pen(Color.FromArgb(216, 240, 250, 255), .9f))
        {
            foreach (var pen in new[] { rim, snow })
                for (int arm = 0; arm < 6; arm++)
                {
                    g.DrawLine(pen, 0, 0, 0, -radius);
                    g.DrawLine(pen, 0, -radius * .46f, .9f, -radius * .74f);
                    g.RotateTransform(60);
                }
        }
        g.Restore(state);
    }

    // The ripple expands in place, fading in and out before the next drop.
    internal static void DrawInk(Graphics g, double progress)
    {
        for (int drop = 0; drop < 3; drop++)
            for (int ring = 0; ring < 2; ring++)
            {
                double age = (progress + drop / 3d + ring * .27) % 1;
                float opacity = (float)Math.Sin(Math.PI * age);
                float radius = (float)(2 + 20 * age);
                float x = 25 + 57 * drop, y = 10 + 9 * drop;
                var oval = new RectangleF(x - radius, y - radius * .33f, radius * 2, radius * .66f);
                using (var ink = new Pen(Color.FromArgb((int)(85 * opacity), 43, 62, 106), 1.4f))
                using (var shine = new Pen(Color.FromArgb((int)(95 * opacity), 206, 226, 252), .8f))
                {
                    g.DrawEllipse(ink, oval);
                    oval.Offset(0, -.6f);
                    g.DrawArc(shine, oval, 195, 145);
                }
            }
    }

    internal static void DrawStars(Graphics g, double progress)
    {
        // Each meteor enters and leaves at zero opacity. The full stroke stays
        // inside the tile vertically and its horizontal copies meet at the seam.
        for (int i = 0; i < 3; i++)
        {
            double age = (progress + i / 3d) % 1;
            float opacity = (float)Math.Sin(Math.PI * age);
            float x = (float)((21 + 61 * i + 103 * age) % Width);
            float y = (float)(30 + i * 1.5 - 25 * age);
            using (var tail = new Pen(Color.FromArgb((int)(112 * opacity), 119, 182, 199), 1.5f))
            using (var streak = new Pen(Color.FromArgb((int)(191 * opacity), 251, 222, 164), 1))
            using (var glow = new SolidBrush(Color.FromArgb((int)(199 * opacity), 255, 237, 191)))
            {
                for (int tile = -1; tile <= 1; tile++)
                {
                    float head = x + tile * Width;
                    if (head < -3 || head > Width + 17) continue;
                    g.DrawLine(tail, head - 16, y + 4, head, y);
                    g.DrawLine(streak, head - 8, y + 2, head, y);
                    g.FillPolygon(glow, new[] { new PointF(head, y - 3), new PointF(head + .65f, y - .65f),
                        new PointF(head + 3, y), new PointF(head + .65f, y + .65f), new PointF(head, y + 3),
                        new PointF(head - .65f, y + .65f), new PointF(head - 3, y), new PointF(head - .65f, y - .65f) });
                }
            }
        }
    }

    internal static void DrawSpeedTrails(Graphics g, double progress)
    {
        // Parallel flashes in three livery colors. Each lane travels a whole
        // number of tile widths per loop so the last frame leads into the first.
        using (var red = new SolidBrush(Color.FromArgb(124, 241, 74, 66)))
        using (var gold = new SolidBrush(Color.FromArgb(121, 255, 191, 66)))
        using (var ice = new SolidBrush(Color.FromArgb(116, 192, 232, 245)))
        using (var highlight = new Pen(Color.FromArgb(136, 247, 248, 243), .8f))
        {
            Brush[] lanes = { red, ice, gold, ice, red };
            for (int lane = 0; lane < lanes.Length; lane++)
            {
                float x = (float)((18 + 65 * lane + Width * progress * (1 + lane % 2)) % Width);
                float y = 5 + lane * 7, length = 18 + lane % 3 * 7;
                // The tapered tail can cross the left edge after the head wraps.
                for (int tile = 0; tile <= 1; tile++)
                {
                    float head = x + tile * Width;
                    if (head > Width + length) continue;
                    g.FillPolygon(lanes[lane], new[] { new PointF(head - length, y + 1.6f),
                        new PointF(head, y - 1), new PointF(head - 2, y + 1.6f) });
                    g.DrawLine(highlight, head - length * .64f, y + 3.4f, head - 6, y + 3.4f);
                }
            }
        }
    }

    internal static void DrawVisor(Graphics g, double progress)
    {
        // Smoothly track back and forth. The readout stays visible in the still frame.
        double phase = progress * 2 * Math.PI;
        float x = Width / 2f - 57 * (float)Math.Cos(phase);
        const float y = VisorY;
        using (var scanline = new Pen(Color.FromArgb(31, 111, 184, 207), .55f))
        using (var steel = new Pen(Color.FromArgb(140, 131, 209, 230), 1))
        using (var shadow = new Pen(Color.FromArgb(95, 25, 47, 62), 2))
        using (var glow = new LinearGradientBrush(new RectangleF(x - 23, y - 2, 46, 4),
            Color.Transparent, Color.Transparent, LinearGradientMode.Horizontal))
        {
            for (int row = 4; row < 40; row += 5) g.DrawLine(scanline, 0, row, Width, row);
            // Slim red optical slit and the four clipped corners of the visor readout.
            glow.InterpolationColors = new ColorBlend {
                Positions = new[] { 0f, .32f, .5f, .68f, 1f },
                Colors = new[] { Color.FromArgb(0, 230, 42, 51), Color.FromArgb(127, 224, 38, 47),
                    Color.FromArgb(226, 255, 120, 103), Color.FromArgb(127, 224, 38, 47), Color.FromArgb(0, 230, 42, 51) }
            };
            g.FillRectangle(glow, x - 23, y - 1.6f, 46, 3.2f);
            using (var core = new Pen(Color.FromArgb(218, 255, 192, 153), .85f))
                g.DrawLine(core, x - 5, y, x + 5, y);
            foreach (int dx in new[] { -1, 1 })
                foreach (int dy in new[] { -1, 1 })
                {
                    var corner = new[] { new PointF(x + dx * 16, y + dy * 2.5f), new PointF(x + dx * 16, y + dy * 5),
                        new PointF(x + dx * 13, y + dy * 8), new PointF(x + dx * 8, y + dy * 8) };
                    g.DrawLines(shadow, corner);
                    g.DrawLines(steel, corner);
                }
            // The small illuminated divisions follow the optic across the lower rail.
            for (int tick = 4; tick < Width; tick += 8)
            {
                float height = (tick - 4) % 32 == 0 ? 3.5f : 1.8f;
                g.DrawLine(Math.Abs(tick - x) < 14 ? steel : scanline, tick, 38 - height, tick, 38);
            }
        }
    }

    private static readonly Color[] lava = { Color.Turquoise, Color.Orchid, Color.Coral, Color.DeepSkyBlue, Color.HotPink };
    internal static void DrawLava(Graphics g, double progress)
    {
        double phase = progress * 2 * Math.PI;
        for (int i = 0; i < lava.Length; i++)
        {
            double angle = phase + i * 2.6;
            float x = (float)((i + .45) * Width / lava.Length + 11 * Math.Sin(angle));
            float y = (float)(20 + 14 * Math.Cos(angle));
            float rx = (float)(11 + i % 3 + 2.5 * Math.Sin(angle));
            float ry = (float)(8 + i % 4 - 2 * Math.Sin(angle));
            var points = new PointF[10];
            for (int p = 0; p < points.Length; p++)
            {
                double theta = 2 * Math.PI * p / points.Length;
                double wobble = 1 + .19 * Math.Sin(3 * theta + angle) + .09 * Math.Cos(2 * theta - phase);
                points[p] = new PointF((float)(rx * wobble * Math.Cos(theta)), (float)(ry * wobble * Math.Sin(theta)));
            }
            using (var blob = new GraphicsPath())
            {
                blob.AddClosedCurve(points);
                using (var glow = new PathGradientBrush(blob) { CenterPoint = new PointF(-rx * .27f, -ry * .3f),
                    CenterColor = Color.FromArgb(142, lava[i]), SurroundColors = new[] { Color.FromArgb(69, lava[(i + 1) % lava.Length]) } })
                using (var edge = new Pen(Color.FromArgb(86, lava[i]), .8f))
                {
                    for (int tile = -1; tile <= 1; tile++)
                    {
                        float cx = x + tile * Width;
                        if (cx < -22 || cx > Width + 22) continue;
                        var saved = g.Save();
                        g.TranslateTransform(cx, y);
                        g.FillPath(glow, blob);
                        g.DrawPath(edge, blob);
                        g.Restore(saved);
                    }
                }
            }
        }
    }
}
