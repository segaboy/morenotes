using System;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

internal static class NativeSectionHeaderTests
{
    [DllImport("user32.dll")] private static extern IntPtr ChildWindowFromPointEx(IntPtr parent, Point point, uint flags);

    private static void Check(bool success, string message)
    {
        if (!success) throw new InvalidOperationException(message);
    }

    private static void CheckPaint(PageStrip strip, NativeLayout layout, Color accent, Color surface)
    {
        var header = strip.SectionHeader;
        Check(header != null && header.Visible && header.Handle == layout.SectionHeaderWindow &&
            NativeLayout.Bounds(header.Handle, layout.Frame) == layout.HiddenSectionHeaderBounds,
            "The visible section accent did not occupy its reserved frame bounds.");
        var bounds = layout.HiddenSectionHeaderBounds;
        foreach (int x in new[] { bounds.Left + 4, bounds.Right - 5 })
            Check(ChildWindowFromPointEx(layout.Frame, new Point(x, bounds.Bottom - 1), 1) == header.Handle,
                "The section accent was behind another window above the editor or page list.");
        int gap = HostChrome.Px(4, layout.Dpi);
        Check(header.Height == gap + TabRenderer.CornerRadius(layout.Dpi),
            "The hidden section header did not reserve the normal gap plus one corner radius.");
        using (var image = new Bitmap(header.Width, header.Height))
        {
            header.DrawToBitmap(image, header.ClientRectangle);
            int mid = image.Width / 2, right = image.Width - 1, bottom = image.Height - 1;
            for (int y = 0; y < gap; y++)
                Check(image.GetPixel(mid, y).ToArgb() == surface.ToArgb(),
                    "The section accent painted into the gap above the content.");
            var topColor = image.GetPixel(mid, gap);
            var bottomColor = image.GetPixel(mid, bottom);
            Check(topColor.ToArgb() == accent.ToArgb() && bottomColor.ToArgb() == accent.ToArgb(),
                String.Format("Expected section band {0:X8}, got {1:X8} at the top and {2:X8} at the bottom.",
                    accent.ToArgb(), topColor.ToArgb(), bottomColor.ToArgb()));
            Check(image.GetPixel(0, gap).ToArgb() == surface.ToArgb() &&
                image.GetPixel(right, gap).ToArgb() == surface.ToArgb(),
                "The section accent lost a rounded top corner.");
            Check(image.GetPixel(1, bottom).ToArgb() == accent.ToArgb() &&
                image.GetPixel(right - 1, bottom).ToArgb() == accent.ToArgb(),
                "The section accent rounded its bottom corners above the editor.");
        }
    }

    internal static void Run()
    {
        foreach (bool bottom in new[] { false, true })
        foreach (bool pinned in new[] { false, true })
            CheckInsetBackdrop(bottom, pinned);
        Console.WriteLine("PASS section-header theme pixels across both document margins and rounded ends in both docks, including beside a pinned notebook pane.");
        var pages = new PrototypeTests.TestPages();
        var store = new SessionStore(null);
        string key;
        store.Change(s => s.KeepTab(new SavedPage("a/1", pages.Caption("a/1"), ""), out key));
        pages.Navigate("b/1"); // Native navigation before attaching, with no open MoreTabs tab for this page.
        using (var host = new NativeSectionTabTests.Editor())
        using (var strip = new PageStrip(host.Frame.Handle, pages, delegate {}, e => { throw e; }, store))
        {
            var layout = host.Layout;
            strip.Attach(layout.Reserve(), layout);
            strip.RestoreOrSeed();
            var toggle = PrototypeTests.Option(strip, "Tab layout", "Show OneNote section tabs");
            Check(toggle.Checked && (strip.SectionHeader == null || !strip.SectionHeader.Visible),
                "The replacement accent appeared over the visible native row.");
            toggle.PerformClick();
            var light = new HostChrome { Dpi = layout.Dpi, Surface = Color.Gainsboro };
            strip.ApplyAppearance(light);
            strip.RefreshActive();
            Check(strip.IsSelected("b/1") && strip.TabCount == 2,
                "Attaching to a different native page should select it and preserve the saved tab.");
            CheckPaint(strip, layout, SectionPalette.Native(pages.SectionColor("b/1"), false), light.Surface);

            pages.Navigate("a/1");
            strip.RefreshActive();
            var stored = pages.SectionColor("a/1");
            CheckPaint(strip, layout, SectionPalette.Native(stored, false), light.Surface);
            PrototypeTests.Option(strip, "Appearance", "Fall").PerformClick();
            CheckPaint(strip, layout, SectionPalette.Native(stored, false), light.Surface);

            host.Vertical = true;
            host.Arrange();
            strip.Attach(layout.Reserve(atBottom: true), layout);
            var dark = new HostChrome { Dpi = layout.Dpi, Surface = Color.FromArgb(31, 29, 33) };
            strip.ApplyAppearance(dark);
            Check(layout.VerticalTabs && layout.HiddenSectionHeaderBounds.Bottom <= strip.Host.Top,
                "The replacement section accent did not stay above the vertical layout's content when docked below.");
            CheckPaint(strip, layout, SectionPalette.Native(stored, true), dark.Surface);
            strip.ApplyAppearance(new HostChrome { Dpi = layout.Dpi, Surface = SystemColors.Window, HighContrast = true });
            CheckPaint(strip, layout, SystemColors.Highlight, SystemColors.Window);

            toggle.PerformClick();
            Check(toggle.Checked && layout.HiddenSectionHeaderBounds.IsEmpty &&
                (strip.SectionHeader == null || !strip.SectionHeader.Visible),
                "Restoring native tabs left a visible replacement accent or an empty gap.");
        }
        Console.WriteLine("PASS live section-header toggle, top-only rounded paint, native tracked and untracked page colors, dark and contrast palettes.");
        if (!SystemInformation.HighContrast)
        {
            CheckHiddenThemeChange(false, false);
            CheckHiddenThemeChange(true, true);
            Console.WriteLine("PASS running Office theme changes with projected tabs, cached wallpaper tint, read-only strip and active section colors.");
        }
    }

    private static void CheckInsetBackdrop(bool bottom, bool pinned)
    {
        using (var host = new NativeSectionTabTests.Editor { Pinned = pinned, PagesOnLeft = bottom })
        {
            var layout = host.Layout;
            host.HorizontalGutter = HostChrome.Px(8, layout.Dpi);
            host.Arrange();
            var pages = new PrototypeTests.TestPages();
            pages.Navigate("a/1");
            var store = new SessionStore(null);
            store.Change(s => s.ShowNativeSectionTabs = false);
            using (var strip = new PageStrip(host.Frame.Handle, pages, delegate {}, e => { throw e; }, store))
            {
                strip.Attach(layout.Reserve(atBottom: bottom), layout);
                strip.RestoreOrSeed();
                var band = layout.HiddenSectionHeaderBounds;
                var area = Rectangle.FromLTRB(band.Left - host.HorizontalGutter, band.Top,
                    band.Right + host.HorizontalGutter, band.Bottom);
                var header = strip.SectionHeader;
                Check(header != null && NativeLayout.Bounds(header.Handle, layout.Frame) == area,
                    "The section-header background did not cover both inset margins. Expected " + area +
                    ", observed " + (header == null ? Rectangle.Empty : NativeLayout.Bounds(header.Handle, layout.Frame)) + ".");
                foreach (int x in new[] { area.Left, area.Right - 1 })
                {
                    var hit = ChildWindowFromPointEx(layout.Frame, new Point(x, area.Bottom - 1), 1);
                    Check(hit == header.Handle, "The section accent margin at " + x + " reached " + hit +
                        " instead of the header " + header.Handle + " (document " + layout.Document +
                        ", frame " + layout.Frame + ", pinned=" + pinned + ", bottom=" + bottom + ").");
                }
                int left = band.Left - area.Left, right = band.Right - area.Left;
                foreach (var ends in new[] { new[] { Color.FromArgb(43, 32, 38), Color.FromArgb(25, 19, 22) },
                    new[] { Color.FromArgb(231, 227, 224), Color.FromArgb(209, 217, 229) },
                    new[] { Color.DimGray, Color.DimGray } })
                {
                    Color surface;
                    var profile = NavigationBackdrop.FromSamples(ends, out surface);
                    var chrome = new HostChrome { Dpi = layout.Dpi, Surface = surface, Backdrop = profile,
                        NavigationBounds = strip.Host.RectangleToScreen(strip.Host.ClientRectangle) };
                    strip.ApplyAppearance(chrome);
                    using (var expected = new Bitmap(strip.Host.Width, 1))
                    using (var graphics = Graphics.FromImage(expected))
                    using (var image = new Bitmap(header.Width, header.Height))
                    {
                        graphics.Clear(surface);
                        strip.Host.PaintBackdrop(graphics, new Rectangle(0, 0, expected.Width, 1), 0);
                        header.DrawToBitmap(image, header.ClientRectangle);
                        int gap = NativeSectionHeader.GapFor(layout.Dpi);
                        for (int x = 0; x < image.Width; x++)
                        {
                            int background = expected.GetPixel(area.Left - strip.Host.Left + x, 0).ToArgb();
                            int rows = x < left || x >= right ? image.Height : gap;
                            for (int y = 0; y < rows; y++)
                                Check(image.GetPixel(x, y).ToArgb() == background,
                                    "The section-header margin or padding breaks the theme backdrop at " + x + ", " + y + ".");
                            if (x == left || x == right - 1)
                                Check(image.GetPixel(x, gap).ToArgb() == background,
                                    "The space outside a rounded end has the wrong theme color.");
                        }
                        foreach (int x in new[] { left + 1, right - 2 })
                            Check(image.GetPixel(x, image.Height - 1).ToArgb() == header.AccentColor.ToArgb(),
                                "The section color no longer lines up with the native content.");
                    }
                }
                var settled = host.Frame.ClientSize;
                foreach (int delta in new[] { 67, -43 })
                {
                    host.ResizeHost(new Size(settled.Width + delta, settled.Height));
                    strip.FollowResize(layout.PreviewResize(host.Frame.ClientSize), layout, preview: true);
                    var resized = area;
                    resized.Width += delta;
                    Check(NativeLayout.Bounds(header.Handle, layout.Frame) == resized,
                        "Dragging the window edge exposed a section-header margin.");
                    strip.Attach(layout.Reserve(atBottom: bottom), layout);
                    Check(NativeLayout.Bounds(header.Handle, layout.Frame) == resized,
                        "The section-header background shifted when the resize settled.");
                }
            }
        }
    }

    private static void CheckHiddenThemeChange(bool vertical, bool bottom)
    {
        var preference = new OfficeThemePreference(5, 1);
        var pages = new PrototypeTests.TestPages();
        pages.Navigate("a/1");
        using (var host = new NativeSectionTabTests.Editor(() => preference) { Vertical = vertical, PagesOnLeft = vertical })
        using (var strip = new PageStrip(host.Frame.Handle, pages, delegate {}, e => { throw e; }, new SessionStore(null)))
        {
            host.Arrange();
            var layout = host.Layout;
            var slot = layout.Reserve(atBottom: bottom);
            strip.Attach(slot, layout);
            strip.RestoreOrSeed();

            // The fixture is offscreen. Seed the last good measurement from the visible native row.
            var chrome = layout.Appearance(true);
            Color tint;
            var profile = NavigationBackdrop.FromSamples(new[] { Color.Lavender, Color.MistyRose }, out tint);
            chrome.Backdrop = profile;
            chrome.Surface = tint;
            chrome.Measured = true;
            chrome.NavigationBounds = host.Frame.RectangleToScreen(new Rectangle(0, 80, 900, 36));
            PrototypeTests.Option(strip, "Tab layout", "Show OneNote section tabs").PerformClick();
            Check(layout.ProjectionActive, "The theme test could not establish the hidden native layout.");
            preference = new OfficeThemePreference(5, 0); // An explicit Office theme ignores Windows app mode.
            layout.InvalidateAppearance();
            strip.Attach(slot, layout);
            Check(ReferenceEquals(chrome.Backdrop, profile) && strip.Host.BackColor.ToArgb() == tint.ToArgb(),
                "Hiding the native row discarded the same Office theme's measured wallpaper tint: expected " + tint +
                ", observed " + chrome.Surface + ", measured=" + chrome.Measured + ", ribbon=" + host.Frame.Bounds + ".");

            preference = new OfficeThemePreference(3, 1);
            if (vertical) layout.InvalidateAppearance();
            else System.Threading.Thread.Sleep(2100); // Office can change theme without a Windows broadcast.
            strip.Attach(slot, layout);
            Color gray = Color.FromArgb(62, 62, 62), black = Color.FromArgb(26, 25, 25);
            Check(!chrome.Measured && chrome.Backdrop == null && strip.Host.BackColor.ToArgb() == gray.ToArgb(),
                "The hidden native tabs kept a previous Office theme's measured color or wallpaper tint.");
            CheckPaint(strip, layout, SectionPalette.Native(pages.SectionColor("a/1"), true), gray);

            // File > Account permits choosing another dark Office theme while the strip is read-only.
            strip.ShowReadOnlyRow(layout.RowBounds, slot);
            preference = new OfficeThemePreference(4, 1);
            layout.InvalidateAppearance();
            strip.ShowReadOnlyRow(layout.RowBounds, slot);
            Check(!strip.Host.Enabled && strip.Host.BackColor.ToArgb() == black.ToArgb(),
                "The read-only strip did not update from Dark Gray to Black.");
            strip.Attach(slot, layout);
            CheckPaint(strip, layout, SectionPalette.Native(pages.SectionColor("a/1"), true), black);

            preference = new OfficeThemePreference(0, 1);
            layout.InvalidateAppearance();
            strip.Attach(slot, layout);
            var light = Color.FromArgb(244, 244, 244);
            Check(strip.Host.Enabled && strip.Host.BackColor.ToArgb() == light.ToArgb(),
                "The running strip did not return to the light Office theme.");
            CheckPaint(strip, layout, SectionPalette.Native(pages.SectionColor("a/1"), false), light);
            preference = new OfficeThemePreference(6, 0); // Use system setting.
            layout.InvalidateAppearance();
            strip.Attach(slot, layout);
            Check(strip.Host.BackColor.ToArgb() == black.ToArgb(), "The system Office theme did not follow Windows dark mode.");
            preference = new OfficeThemePreference(6, 1);
            layout.InvalidateAppearance();
            strip.Attach(slot, layout);
            Check(strip.Host.BackColor.ToArgb() == light.ToArgb(), "The system Office theme did not follow Windows light mode.");
            host.CheckHidden();
        }
    }
}
