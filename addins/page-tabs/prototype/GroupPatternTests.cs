using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

internal static class GroupPatternTests
{
    internal static void Run()
    {
        var palette = new TabRenderer(Color.White, 96, false, false, MoreTabsTheme.NotebookColors);
        var faces = new[] { Color.White, Color.Black, Color.FromArgb(118, 118, 118), Color.FromArgb(120, 120, 120),
            Color.SeaGreen, Color.Indigo, Color.Gold, Color.Bisque };
        foreach (Color face in faces)
        {
            Color shade = GroupPatternArt.Shade(face);
            double text = TabRenderer.Luminance(palette.NotebookInk(face)), tint = TabRenderer.Luminance(shade);
            Check(shade.ToArgb() != face.ToArgb() && (Math.Max(text, tint) + .05) / (Math.Min(text, tint) + .05) >= 4.5,
                "The pattern shade lost contrast with the label on " + face);
        }

        var signatures = new HashSet<string>();
        foreach (GroupPattern pattern in Enum.GetValues(typeof(GroupPattern)))
        {
            using (var full = new Bitmap(48, 36))
            using (var slice = new Bitmap(27, 19))
            {
                foreach (var image in new[] { full, slice })
                    using (var g = Graphics.FromImage(image))
                    {
                        g.Clear(Color.Indigo);
                        GroupPatternArt.Paint(g, new Rectangle(Point.Empty, image.Size),
                            image == full ? Point.Empty : new Point(-11, -7), 120, pattern, Color.Indigo);
                    }
                for (int y = 0; y < slice.Height; y++)
                    for (int x = 0; x < slice.Width; x++)
                        Check(Equal(full.GetPixel(11 + x, 7 + y), slice.GetPixel(x, y)),
                            "The " + pattern + " pattern restarted across child windows.");
                var pixels = (from x in Enumerable.Range(0, 20) from y in Enumerable.Range(0, 20)
                    select (char)full.GetPixel(x, y).R).ToArray();
                Check(signatures.Add(new string(pixels)), "Two patterns rendered identically.");
            }
        }
        Check(signatures.Count == 11, "Expected ten patterns and the plain fill.");

        using (var row = new Panel { Dock = DockStyle.Top })
        using (var label = new NotebookTabLabel { Palette = palette, Dpi = 96, IsCombined = true, Collapsed = true,
            GroupFill = Color.SeaGreen, BandColors = new[] { Color.SeaGreen, Color.Indigo }, Pattern = GroupPattern.Checks,
            Books = new[] { new BookmarkNotebook("a", "First", Color.SeaGreen), new BookmarkNotebook("b", "Second", Color.Indigo) } })
        using (var snowfall = new GroupAnimation(GroupEffect.Snowfall))
        {
            row.Controls.Add(label);
            foreach (int width in new[] { 160, 320 })
            {
                label.Align(0, width, 36, 96);
                label.EffectBounds = label.Bounds;
                foreach (bool gradient in new[] { true, false })
                {
                    label.Gradient = gradient;
                    using (var baseRow = new Bitmap(width, 1))
                    using (var inkRow = new Bitmap(width, 1))
                    using (var painted = new Bitmap(width, 36))
                    {
                        using (var g = Graphics.FromImage(baseRow)) label.PaintSegments(g, 0, 1);
                        using (var g = Graphics.FromImage(inkRow))
                            label.PaintSegments(g, 0, 1, label.BandColors.Select(GroupPatternArt.Shade).ToArray());
                        using (var g = Graphics.FromImage(painted)) label.PaintBand(g, 36, 0);
                        int blended = 0;
                        for (int x = 8; x < width - 8; x++)
                        {
                            var fill = baseRow.GetPixel(x, 0);
                            if (!label.BandColors.Any(c => Equal(c, fill))) blended++;
                            int inside = x % 16 < 8 ? 4 : 12;
                            Check(Equal(painted.GetPixel(x, inside), inkRow.GetPixel(x, 0))
                                && Equal(painted.GetPixel(x, 16 - inside), fill),
                                "Pattern tint and background seams diverged at x=" + x + " (ink " +
                                painted.GetPixel(x, inside) + "/" + inkRow.GetPixel(x, 0) + ", face " +
                                painted.GetPixel(x, 16 - inside) + "/" + fill + ").");
                        }
                        Check(blended == (gradient ? 8 : 0), "Changing group width changed the eight-pixel blend.");
                    }
                }
            }
            // Compare the production caption's paint order with an explicit effect overlay.
            using (var combined = new Bitmap(label.Width, label.Height))
            using (var overlay = new Bitmap(label.Width, label.Height))
            {
                using (var g = Graphics.FromImage(overlay))
                {
                    label.PaintBand(g, label.Height, 0);
                    label.Animation = snowfall;
                    label.PaintEffect(g, label.ClientRectangle, Point.Empty);
                }
                using (var g = Graphics.FromImage(combined)) label.PaintBand(g, label.Height, 0);
                for (int x = 8; x < label.Width - 8; x++)
                    for (int y = 0; y < label.Height; y++)
                        Check(Equal(combined.GetPixel(x, y), overlay.GetPixel(x, y)), "A pattern covered the animation.");
            }

            // The caption and strip are separate native windows. Move the shared
            // origin when their order flips, keeping the actual seam and motif on-grid.
            label.Animation = null;
            label.Gradient = true;
            label.Pattern = GroupPattern.Waves;
            const int captionHeight = 17, stripHeight = 23;
            foreach (bool above in new[] { true, false })
            {
                row.Dock = above ? DockStyle.Top : DockStyle.Bottom;
                int captionY = above ? 0 : stripHeight, stripY = above ? captionHeight : 0;
                using (var full = new Bitmap(label.Width, captionHeight + stripHeight))
                using (var caption = new Bitmap(label.Width, captionHeight))
                using (var strip = new Bitmap(label.Width, stripHeight))
                {
                    using (var g = Graphics.FromImage(full))
                    {
                        label.PaintSegments(g, 0, full.Height);
                        label.PaintPattern(g, new Rectangle(Point.Empty, full.Size), Point.Empty);
                    }
                    using (var g = Graphics.FromImage(caption)) label.PaintBand(g, captionHeight, -captionY);
                    using (var g = Graphics.FromImage(strip))
                    {
                        label.PaintSegments(g, 0, strip.Height);
                        label.PaintPattern(g, new Rectangle(Point.Empty, strip.Size), new Point(0, -stripY));
                    }
                    for (int y = 0; y < full.Height; y++)
                    {
                        bool inCaption = y >= captionY && y < captionY + captionHeight;
                        var part = inCaption ? caption : strip;
                        for (int x = 8; x < full.Width - 8; x++)
                            Check(Equal(full.GetPixel(x, y), part.GetPixel(x, y - (inCaption ? captionY : stripY))),
                                "Docking misaligned the two parts of a notebook's patterned gradient.");
                    }
                }
            }
        }
        Console.WriteLine("PASS ten distinct patterns, shared DPI-scaled canvas, text contrast, fixed seams and effect layering.");
    }

    private static bool Equal(Color left, Color right) { return left.ToArgb() == right.ToArgb(); }
    private static void Check(bool ok, string message) { if (!ok) throw new InvalidOperationException(message); }
}
