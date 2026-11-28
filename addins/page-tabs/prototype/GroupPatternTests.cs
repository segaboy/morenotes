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
            int difference = Math.Max(Math.Abs(face.R - shade.R), Math.Max(Math.Abs(face.G - shade.G), Math.Abs(face.B - shade.B)));
            Check(difference > 0 && difference <= 18, "The motif must stay close to the host color on " + face);
            Check((Math.Max(text, tint) + .05) / (Math.Min(text, tint) + .05) >= 4.5,
                "The pattern shade lost contrast with the label on " + face);
        }

        var signatures = new HashSet<string>();
        foreach (GroupPattern pattern in Enum.GetValues(typeof(GroupPattern)))
        {
            if (pattern != GroupPattern.None)
                foreach (uint dpi in new uint[] { 96, 144 }) CheckRepeatDirection(pattern, dpi);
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
            foreach (uint dpi in new uint[] { 96, 120, 144, 192 })
                foreach (int width in new[] { 160, 320 })
                    foreach (bool gradient in new[] { true, false })
                        CheckSeam(label, dpi, width, gradient);
            label.Dpi = 96;
            label.Align(0, 320, 36, label.Dpi);
            label.EffectBounds = label.Bounds;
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
                                "Docking misaligned the two parts of a notebook's patterned gradient at " + x + "," + y +
                                " in " + row.Dock + " (" + full.GetPixel(x, y) + "/" + part.GetPixel(x, y - (inCaption ? captionY : stripY)) + ").");
                    }
                }
            }
        }
        Console.WriteLine("PASS ten distinct diagonal repeats, shared DPI-scaled canvas, text contrast, fixed seams and effect layering.");
    }

    private static void CheckRepeatDirection(GroupPattern pattern, uint dpi)
    {
        int period = HostChrome.Px(16, dpi);
        using (var field = new Bitmap(4 * period, 4 * period))
        {
            using (var g = Graphics.FromImage(field))
                GroupPatternArt.Paint(g, new Rectangle(Point.Empty, field.Size), Point.Empty, dpi, pattern, Brushes.White);
            if (pattern == GroupPattern.Checks)
            {
                // On-point checks narrow to a tip: the upper corner is bare,
                // but the same column near the middle contains solid ink.
                Check(field.GetPixel(period / 4, period / 8).A == 0 &&
                    field.GetPixel(period / 4, period / 2).A == 255, "Checks reverted to a square grid.");
                return;
            }
            var repeat = new Point(period, period / 4);
            switch (pattern)
            {
                case GroupPattern.DiagonalLines:
                case GroupPattern.Pinstripes:
                    repeat = new Point(period / 4, -period / 4);
                    break;
                case GroupPattern.Crosshatch:
                case GroupPattern.PolkaDots:
                    repeat = new Point(period / 2, period / 2);
                    break;
                case GroupPattern.Chevrons:
                    repeat = new Point(period / 2, period);
                    break;
            }
            int horizontalDifferences = 0;
            for (int y = period; y < 2 * period; y++)
                for (int x = period; x < 2 * period; x++)
                {
                    int alpha = field.GetPixel(x, y).A;
                    Check(Math.Abs(alpha - field.GetPixel(x + repeat.X, y + repeat.Y).A) <= 1,
                        pattern + " lost its diagonal repeat at " + dpi + " DPI.");
                    if (Math.Abs(alpha - field.GetPixel(x + repeat.X, y).A) > 16) horizontalDifferences++;
                }
            Check(horizontalDifferences > 0, pattern + " repeats horizontally at the intended diagonal offset.");
        }
    }

    private static void CheckSeam(NotebookTabLabel label, uint dpi, int width, bool gradient)
    {
        int height = HostChrome.Px(36, dpi);
        label.Align(0, width, height, dpi);
        label.Dpi = dpi;
        label.EffectBounds = label.Bounds;
        label.Gradient = gradient;
        using (var baseRow = new Bitmap(width, 1))
        using (var inkRow = new Bitmap(width, 1))
        using (var mask = new Bitmap(width, height))
        using (var painted = new Bitmap(width, height))
        {
            using (var g = Graphics.FromImage(baseRow)) label.PaintSegments(g, 0, 1);
            using (var g = Graphics.FromImage(inkRow))
                label.PaintSegments(g, 0, 1, label.BandColors.Select(GroupPatternArt.Shade).ToArray());
            using (var g = Graphics.FromImage(mask))
                GroupPatternArt.Paint(g, new Rectangle(Point.Empty, mask.Size), Point.Empty, dpi, label.Pattern, Brushes.Black);
            using (var g = Graphics.FromImage(painted)) label.PaintBand(g, height, 0);
            int blended = 0, inkSamples = 0, faceSamples = 0;
            int inset = TabRenderer.CornerRadius(dpi) + 1;
            for (int x = inset; x < width - inset; x++)
            {
                var fill = baseRow.GetPixel(x, 0);
                var ink = inkRow.GetPixel(x, 0);
                if (!label.BandColors.Any(c => Equal(c, fill))) blended++;
                for (int y = 1; y < height - 1; y++)
                {
                    int coverage = mask.GetPixel(x, y).A;
                    if (coverage == 255) inkSamples++;
                    else if (coverage == 0) faceSamples++;
                    else continue;
                    Check(Equal(painted.GetPixel(x, y), coverage == 255 ? ink : fill),
                        "Pattern tint and background seams diverged at " + new Point(x, y) + " at " + dpi + " DPI.");
                }
            }
            Check(inkSamples > 0 && faceSamples > 0, "The sample must include both faces of the checks.");
            Check(blended == (gradient ? HostChrome.Px(16, dpi) : 0),
                "The blend must be sixteen logical pixels across regardless of the group's width.");
        }
    }

    private static bool Equal(Color left, Color right) { return left.ToArgb() == right.ToArgb(); }
    private static void Check(bool ok, string message) { if (!ok) throw new InvalidOperationException(message); }
}
