using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

internal static class NavigationBackdropTests
{
    private static void Check(bool success, string failure)
    {
        if (!success) throw new InvalidOperationException(failure);
    }

    private static bool Near(Color a, Color b)
    {
        return Math.Max(Math.Abs(a.R - b.R), Math.Max(Math.Abs(a.G - b.G), Math.Abs(a.B - b.B))) <= 2;
    }

    internal static void Run()
    {
        // Distinct RGB values from a tinted surface, interspersed with text pixels.
        var header = Enumerable.Range(0, 12).Select(i => ColorTranslator.ToWin32(
            Color.FromArgb(35 + i / 3, 27 + i % 3, 43 + i / 4))).ToList();
        header.Add(ColorTranslator.ToWin32(Color.White));
        header.Add(ColorTranslator.ToWin32(Color.Gold));
        Color surface;
        Check(HostChrome.NavigationSurface(header, out surface) && Near(surface, Color.FromArgb(37, 28, 44)),
            "The vertical notebook tint needed exact repeated RGB values.");

        NavigationBackdrop profile;
        var flat = Color.FromArgb(32, 29, 35);
        Check(HostChrome.ResolveNavigationBand(Enumerable.Repeat(flat, 13).ToArray(), out surface, out profile) &&
            surface.ToArgb() == flat.ToArgb() && profile == null, "Flat Office chrome lost its original color.");
        Check(!HostChrome.ResolveNavigationBand(new Color[13], out surface, out profile),
            "An entirely occluded navigation row produced a new surface.");
        var subtle = Enumerable.Range(0, 13).Select(i => Color.FromArgb(32 + i / 3, 23, 35)).ToArray();
        Check(HostChrome.ResolveNavigationBand(subtle, out surface, out profile) && profile != null,
            "A four-level wallpaper tint was flattened to one Office color.");
        var edge = Enumerable.Range(0, 13).Select(i => Color.FromArgb(32 + 4 * i, 23, 35)).ToArray();
        edge[1] = Color.OrangeRed;
        Check(HostChrome.ResolveNavigationBand(edge, out surface, out profile) && profile != null,
            "A glyph near the end of the native row discarded the backdrop.");
        using (var line = new Bitmap(10, 1))
        using (var g = Graphics.FromImage(line))
        {
            profile.Paint(g, new Rectangle(0, 0, line.Width, 1), 2, 120);
            Check(line.GetPixel(0, 0).ToArgb() == edge[0].ToArgb(),
                "A neighboring glyph displaced the first observable material color.");
        }

        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(900, 140) })
        using (var strip = new PageStrip(frame.Handle, null, delegate {}, e => { throw e; }))
        {
            frame.Show();
            int height = HostChrome.StripHeight(96);
            strip.Attach(new Rectangle(0, 0, frame.ClientSize.Width, height));
            var chrome = new HostChrome { Dpi = 96, Inset = 25 };
            var nativeBounds = new Rectangle(360, 0, strip.Host.Width - 420, 24);
            chrome.NavigationBounds = strip.Host.RectangleToScreen(nativeBounds);
            foreach (int level in new[] { 28, 195 })
            {
                var samples = Enumerable.Range(0, 13).Select(i => Color.FromArgb(level + 2 * i, level + 4, level + 24 - i)).ToArray();
                var obstructed = (Color[])samples.Clone();
                obstructed[4] = Color.Empty;
                obstructed[8] = Color.OrangeRed;
                Check(HostChrome.ResolveNavigationBand(obstructed, out surface, out profile) && profile != null,
                    "A clean row with one unobservable station and a tab accent lost its backdrop.");
                using (var line = new Bitmap(121, 1))
                using (var g = Graphics.FromImage(line))
                {
                    profile.Paint(g, new Rectangle(0, 0, 121, 1), 0, 121);
                    for (int i = 0; i <= 12; i++)
                        Check(Near(line.GetPixel(i * 10, 0), samples[i]), "Tab or overlay colors leaked into the navigation background.");
                }
                Color previous = Color.Empty;
                for (int i = 0; i < 2; i++)
                {
                    if (i != 0) Array.Reverse(samples);
                    profile = NavigationBackdrop.FromSamples(samples, out surface);
                    Check(profile != null && (i == 0 || previous.ToArgb() == surface.ToArgb()),
                        "Reversing a spatial tint changed its representative color.");
                    Check(profile.Equals(NavigationBackdrop.FromSamples((Color[])samples.Clone(), out surface)) &&
                        (i == 0 || !profile.Equals(chrome.Backdrop)), "Backdrop equality lost the sampled order.");
                    previous = surface;
                    chrome.Surface = surface;
                    chrome.Backdrop = profile;
                    strip.ApplyAppearance(chrome);
                    CheckRendered(strip, profile, surface, nativeBounds);
                }
            }
            chrome.HighContrast = true;
            chrome.Surface = SystemColors.Window;
            strip.ApplyAppearance(chrome);
            CheckRendered(strip, null, SystemColors.Window, nativeBounds);
            chrome.HighContrast = false;
            chrome.Backdrop = null;
            chrome.Surface = flat;
            strip.ApplyAppearance(chrome);
            CheckRendered(strip, null, flat, nativeBounds);
        }
        Console.WriteLine("PASS horizontal and vertical navigation tint sampling, live gradient replacement, flat and high contrast surfaces.");
    }

    internal static void CheckBottomGutters(PageStrip strip)
    {
        var host = strip.Host;
        var bounds = new Rectangle(140, 0, host.Width - 210, host.Height);
        var stops = new[] { Color.FromArgb(47, 30, 52), Color.FromArgb(35, 28, 42), Color.FromArgb(24, 26, 32) };
        Color surface;
        var profile = NavigationBackdrop.FromSamples(stops, out surface);
        strip.ApplyAppearance(new HostChrome { Dpi = ((TabRenderer)strip.Renderer).Dpi, Surface = surface, Inset = 25,
            Backdrop = profile, NavigationBounds = host.RectangleToScreen(bounds) });
        using (var image = new Bitmap(host.Width, host.Height))
        {
            host.DrawToBitmap(image, host.ClientRectangle);
            foreach (int y in new[] { 0, host.Height / 2, host.Height - 1 })
                Check(image.GetPixel(0, y).ToArgb() == stops[0].ToArgb() &&
                    image.GetPixel(host.Width - 1, y).ToArgb() == stops[2].ToArgb(),
                    "The bottom gutter must extend the nearest material color beyond either end of the native header.");
            Check(Near(image.GetPixel(bounds.Left + bounds.Width / 2, 0), stops[1]),
                "Bottom-dock padding sampled the wrong part of the navigation header.");
        }
    }

    private static void CheckRendered(PageStrip strip, NavigationBackdrop profile, Color surface, Rectangle nativeBounds)
    {
        var host = strip.Host;
        using (var expected = new Bitmap(host.Width, 1))
        using (var g = Graphics.FromImage(expected))
        using (var actual = new Bitmap(host.Width, host.Height))
        {
            g.Clear(surface);
            if (profile != null) profile.Paint(g, new Rectangle(0, 0, host.Width, 1), nativeBounds.Left, nativeBounds.Width);
            host.DrawToBitmap(actual, host.ClientRectangle);
            foreach (int x in new[] { host.Width / 3, 2 * host.Width / 3 })
            {
                var reference = expected.GetPixel(x, 0);
                Check(Near(actual.GetPixel(x, strip.Top + strip.Height / 2), reference) &&
                    Near(actual.GetPixel(x, host.Captions.Top + host.Captions.Height / 2), reference),
                    "The toolbar and caption backgrounds lost their shared horizontal position at x=" + x + ".");
            }
            int arrowX = host.MoveButton.Left + 3;
            Check(Near(actual.GetPixel(arrowX, host.MoveButton.Top + 3), expected.GetPixel(arrowX, 0)),
                "The dock arrow's background did not continue the navigation tint.");
        }
    }
}
