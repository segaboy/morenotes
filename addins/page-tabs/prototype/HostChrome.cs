using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// Sample OneNote chrome only. Never sample the page editor.
internal sealed partial class HostChrome
{
    internal uint Dpi;
    internal int Inset;
    internal Color Surface;
    internal NavigationBackdrop Backdrop;
    internal Rectangle NavigationBounds;
    internal bool InsetMeasured { get; private set; }
    internal Color SectionBand;
    private bool? nativeDark;
    internal bool DarkSections { get { return nativeDark ?? (Surface.GetBrightness() < 0.5f); } }
    internal bool Measured, HighContrast;
    internal bool AllowAnimation = true;
    private readonly Func<OfficeThemePreference> readTheme;
    private OfficeThemePreference? previousTheme;

    internal HostChrome(Func<OfficeThemePreference> readTheme = null)
    {
        this.readTheme = readTheme ?? OfficeThemePreference.Read;
    }
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern bool SystemParametersInfo(uint action, uint parameter, out int value, uint flags);
    private DateTime nextRead;
    private bool verticalTabs;
    private bool backdropFromRibbon;
    private IntPtr previousHeader, previousPane, previousRibbon;
    private Size ribbonSize;
    private uint ribbonDpi;
    private Size ribbonInsets;
    private DateTime nextRibbonRead;

    internal static int Px(int logical, uint dpi) { return (int)Math.Round(logical * dpi / 96.0); }
    internal static int TabSideMargin(uint dpi) { return Px(1, dpi); }
    internal static int TabGroupPadding(uint dpi) { return 2 * TabSideMargin(dpi); }

    internal static Font CaptionFont(uint dpi)
    {
        using (var menu = SystemFonts.MenuFont)
            return new Font(menu.FontFamily, menu.SizeInPoints * dpi / 72f * 0.84f, FontStyle.Regular, GraphicsUnit.Pixel);
    }
    private static uint captionDpi;
    private static int captionHeight;
    internal static int CaptionHeight(uint dpi)
    {
        if (captionDpi != dpi)
        {
            using (var font = CaptionFont(dpi)) captionHeight = font.Height;
            captionDpi = dpi;
        }
        return captionHeight;
    }
    internal static int CaptionRowHeight(uint dpi) { return CaptionHeight(dpi) + Px(3, dpi); }
    internal static int ContentGap(uint dpi, bool atBottom) { return atBottom ? Px(4, dpi) : 0; }
    internal static int StripHeight(uint dpi, bool captions = true, bool atBottom = false)
    {
        return Px(27, dpi) + (captions ? CaptionHeight(dpi) : 0) + ContentGap(dpi, atBottom);
    }

    // Office paints the ribbon card inside its HWND. Its drop shadow is outside the card.
    internal Rectangle RibbonFace(IntPtr ribbon, Rectangle dock, uint dpi, bool measure = true)
    {
        if (dpi != ribbonDpi)
        {
            if (ribbonDpi != 0)
                ribbonInsets = new Size((int)Math.Round(ribbonInsets.Width * (double)dpi / ribbonDpi),
                    (int)Math.Round(ribbonInsets.Height * (double)dpi / ribbonDpi));
            ribbonDpi = dpi;
            nextRibbonRead = DateTime.MinValue;
        }
        if (measure && (dock.Size != ribbonSize || DateTime.UtcNow >= nextRibbonRead))
        {
            ribbonSize = dock.Size;
            nextRibbonRead = DateTime.UtcNow.AddSeconds(2);
            Size measured;
            if (TryReadRibbonInsets(ribbon, dock.Size, dpi, out measured)) ribbonInsets = measured;
        }
        return Rectangle.FromLTRB(dock.Left + ribbonInsets.Width, dock.Top, dock.Right - ribbonInsets.Height, dock.Bottom);
    }

    private static bool TryReadRibbonInsets(IntPtr ribbon, Size size, uint dpi, out Size insets)
    {
        insets = Size.Empty;
        int width = Px(24, dpi), step = Px(6, dpi), startY = size.Height - Px(24, dpi);
        var origin = Point.Empty;
        if (width < 4 || startY < 0 || size.Width < 2 * width || !ClientToScreen(ribbon, ref origin)) return false;
        using (var left = new Bitmap(width, 1))
        using (var right = new Bitmap(width, 1))
        using (var lg = Graphics.FromImage(left))
        using (var rg = Graphics.FromImage(right))
        {
            var votes = new Dictionary<Size, int>();
            for (int row = 0; row < 3; row++)
            {
                int y = origin.Y + startY + row * step;
                int rightX = origin.X + size.Width - width;
                bool visible = true;
                foreach (int x in new[] { origin.X, origin.X + width - 1, rightX, rightX + width - 1 })
                {
                    if (!OwnsPoint(ribbon, new Point(x, y))) { visible = false; break; }
                }
                if (!visible) continue;
                try
                {
                    lg.CopyFromScreen(origin.X, y, 0, 0, left.Size);
                    rg.CopyFromScreen(rightX, y, 0, 0, right.Size);
                }
                catch (Win32Exception) { return false; }
                int l = RibbonInset(left, false, dpi), r = RibbonInset(right, true, dpi);
                if (left.GetPixel(l, 0) != right.GetPixel(width - 1 - r, 0)) continue;
                var pair = new Size(l, r);
                int count;
                votes.TryGetValue(pair, out count);
                if (count == 1) { insets = pair; return true; }
                votes[pair] = count + 1;
            }
        }
        return false;
    }

    internal static int RibbonInset(Bitmap edge, bool fromRight, uint dpi)
    {
        int direction = fromRight ? -1 : 1, start = fromRight ? edge.Width - 1 : 0;
        int run = Math.Max(3, Px(3, dpi));
        Color previous = edge.GetPixel(start, 0);
        for (int inset = 1; inset <= edge.Width - run; inset++)
        {
            int x = start + inset * direction;
            Color c = edge.GetPixel(x, 0);
            int delta = Math.Max(Math.Abs(c.R - previous.R), Math.Max(Math.Abs(c.G - previous.G), Math.Abs(c.B - previous.B)));
            previous = c;
            if (delta < 6) continue;
            int flat = 1;
            while (flat < run && edge.GetPixel(x + flat * direction, 0) == c) flat++;
            if (flat == run) return inset;
        }
        return 0;
    }

    internal void InvalidateAppearance()
    {
        nextRead = nextRibbonRead = DateTime.MinValue;
    }

    internal void Update(IntPtr navigation, uint dpi, bool force = false, bool vertical = false,
        IntPtr pinnedPane = default(IntPtr), IntPtr ribbon = default(IntPtr))
    {
        bool contrast = SystemInformation.HighContrast;
        bool layoutChanged = verticalTabs != vertical || previousHeader != navigation || previousPane != pinnedPane;
        if (!force && Dpi == dpi && HighContrast == contrast && !layoutChanged && previousRibbon == ribbon && DateTime.UtcNow < nextRead) return;
        nextRead = DateTime.UtcNow.AddSeconds(2);
        int animations;
        if (SystemParametersInfo(0x1042, 0, out animations, 0)) AllowAnimation = animations != 0; // SPI_GETCLIENTAREAANIMATION
        var theme = readTheme();
        if (HighContrast != contrast || (previousTheme.HasValue && !theme.SameAs(previousTheme.Value)))
        {
            // Hidden tabs can stay clipped for the whole session. Even a valid
            // wallpaper tint or section palette belongs to the previous theme.
            Measured = false;
            Backdrop = null;
            NavigationBounds = Rectangle.Empty;
            nativeDark = null;
        }
        previousTheme = theme;
        if (Dpi != dpi)
        {
            // Retain the measured logical inset when moving a covered window between monitors.
            Inset = Dpi == 0 ? Px(25, dpi) : (int)Math.Round(Inset * (double)dpi / Dpi);
        }
        if (layoutChanged)
        {
            Inset = Px(25, dpi);
            InsetMeasured = false;
        }
        previousHeader = navigation;
        previousPane = pinnedPane;
        previousRibbon = ribbon;
        verticalTabs = vertical;
        Dpi = dpi;
        HighContrast = contrast;
        SectionBand = Color.Empty;
        if (contrast)
        {
            Surface = SystemColors.Window;
            Backdrop = null;
            nativeDark = null;
            return;
        }
        Color background = Color.Empty;
        Rectangle navBounds = Rectangle.Empty, ribbonBounds = Rectangle.Empty;
        NavigationBackdrop profile = null;
        bool sampledNavigation = navigation != IntPtr.Zero &&
            TryReadNavigationBand(navigation, pinnedPane, dpi, out navBounds, out background, out profile);
        bool sampledRibbon = !sampledNavigation && ribbon != IntPtr.Zero &&
            TryReadRibbonBackdrop(ribbon, dpi, out ribbonBounds, out background, out profile);
        if (sampledNavigation || sampledRibbon)
        {
            if (background.ToArgb() != Surface.ToArgb()) nativeDark = null;
            backdropFromRibbon = sampledRibbon;
            NavigationBounds = sampledRibbon ? ribbonBounds : navBounds;
            Backdrop = profile;
            Surface = background;
            Measured = true;
        }
        else if (vertical && navigation != IntPtr.Zero && (layoutChanged || Backdrop == null) &&
            TryReadNavigationSurface(navigation, dpi, out background))
        {
            Surface = background;
            Backdrop = null;
            nativeDark = null;
            Measured = true;
        }
        else if (!layoutChanged && Backdrop != null)
        {
            // A task pane can leave the ribbon wider than the document. Keep a
            // covered gradient anchored to the surface it was measured across.
            var bounds = backdropFromRibbon ? ribbonBounds : navBounds;
            if (!bounds.IsEmpty) NavigationBounds = bounds;
        }
        if (navigation != IntPtr.Zero && !vertical)
        {
            Color iconSurface, band;
            int left;
            if (TryRead(navigation, dpi, pinnedPane == IntPtr.Zero, out iconSurface, out left, out band))
            {
                if (left >= 0)
                {
                    Inset = left;
                    InsetMeasured = true;
                    if (!sampledNavigation && !sampledRibbon && Backdrop == null)
                    {
                        if (Surface.ToArgb() != iconSurface.ToArgb()) nativeDark = null;
                        Surface = iconSurface;
                        Measured = true;
                    }
                }
                SectionBand = band;
                nativeDark = SectionPalette.DarkPalette(band) ?? nativeDark;
            }
        }
        if (!Measured) Surface = theme.FallbackSurface;
    }

    private static Rectangle ScreenBounds(IntPtr window)
    {
        var origin = Point.Empty;
        RECT rect;
        return window != IntPtr.Zero && ClientToScreen(window, ref origin) && GetClientRect(window, out rect)
            ? new Rectangle(origin, new Size(rect.Right, rect.Bottom)) : Rectangle.Empty;
    }

    // Read only the upper margin, above the colored section tabs. A pinned notebook pane
    // occupies the left end of the same band. Window ownership is checked at every station.
    private static bool TryReadNavigationBand(IntPtr header, IntPtr pinnedPane, uint dpi, out Rectangle bounds,
        out Color surface, out NavigationBackdrop profile)
    {
        var row = ScreenBounds(header);
        var pane = ScreenBounds(pinnedPane);
        bounds = row;
        surface = Color.Empty;
        profile = null;
        int margin = Math.Max(1, Px(3, dpi)), depth = Math.Max(5, Px(7, dpi));
        if (row.Width < 2 * margin + 1 || row.Height <= depth) return false;
        if (pane.Width > 2 * margin && pane.Top == row.Top && pane.Right == row.Left && pane.Height >= row.Height)
            bounds = Rectangle.FromLTRB(pane.Left, row.Top, row.Right, row.Bottom);
        var samples = new Color[17];
        return ReadBandStations(header, bounds, row.Top + 1, depth, margin, samples, row.Left - bounds.Left, pinnedPane) &&
            ResolveNavigationBand(samples, out surface, out profile);
    }

    private static bool ReadBandStations(IntPtr owner, Rectangle bounds, int top, int depth, int margin, Color[] samples,
        int split = 0, IntPtr leftPane = default(IntPtr))
    {
        var columns = new int[samples.Length];
        var owners = new IntPtr[samples.Length];
        using (var region = new Region())
        {
            region.MakeEmpty();
            int visible = 0;
            for (int i = 0; i < samples.Length; i++)
            {
                int x = bounds.Left + (int)((long)(bounds.Width - 1) * i / (samples.Length - 1));
                bool inPane = x < bounds.Left + split;
                int left = bounds.Left + (inPane ? 0 : split), right = inPane ? bounds.Left + split : bounds.Right;
                x = Math.Max(left + margin, Math.Min(x, right - margin - 1));
                IntPtr source = inPane ? leftPane : owner;
                if (!OwnsPoint(source, new Point(x, top)) || !OwnsPoint(source, new Point(x, top + depth / 2)) ||
                    !OwnsPoint(source, new Point(x, top + depth - 1))) continue;
                columns[i] = x - bounds.Left;
                owners[i] = source;
                region.Union(new Rectangle(columns[i], 0, 1, depth));
                visible++;
            }
            if (visible * 3 < 2 * samples.Length) return false;
            using (var band = new Bitmap(bounds.Width, depth))
            {
                var origin = new Point(bounds.Left, top);
                if (!CopyColumns(band, region, origin)) return false;
                var colors = new List<int>(depth);
                for (int i = 0; i < samples.Length; i++)
                {
                    if (owners[i] == IntPtr.Zero ||
                        !OwnsPoint(owners[i], new Point(origin.X + columns[i], origin.Y + depth / 2))) continue;
                    colors.Clear();
                    for (int y = 0; y < depth; y++) colors.Add(ColorTranslator.ToWin32(band.GetPixel(columns[i], y)));
                    Color station;
                    if (NavigationSurface(colors, out station)) samples[i] = station;
                }
            }
        }
        return true;
    }

    // Copy all verified columns in one desktop readback. The destination clip excludes
    // everything between stations, including any unrelated windows over the navigation.
    private static bool CopyColumns(Bitmap image, Region columns, Point origin)
    {
        IntPtr desktop = GetDC(IntPtr.Zero);
        if (desktop == IntPtr.Zero) return false;
        try
        {
            using (var g = Graphics.FromImage(image))
            {
                IntPtr clip = columns.GetHrgn(g);
                try
                {
                    IntPtr target = g.GetHdc();
                    try
                    {
                        return SelectClipRgn(target, clip) != 0 &&
                            BitBlt(target, 0, 0, image.Width, image.Height, desktop, origin.X, origin.Y, 0x00CC0020);
                    }
                    finally { g.ReleaseHdc(target); }
                }
                finally { columns.ReleaseHrgn(clip); }
            }
        }
        finally { ReleaseDC(IntPtr.Zero, desktop); }
    }

    private static bool OwnsPoint(IntPtr owner, Point point)
    {
        // WindowFromPoint can still name an offscreen window. Reading from
        // the desktop there, or in a gap between monitors, can yield black.
        if (owner == IntPtr.Zero || MonitorFromPoint(point, 0) == IntPtr.Zero) return false;
        IntPtr hit = WindowFromPoint(point);
        return hit == owner || IsChild(owner, hit);
    }

    internal static bool ResolveNavigationBand(Color[] samples, out Color surface, out NavigationBackdrop profile)
    {
        surface = Color.Empty;
        profile = null;
        if (samples.Length < 3) return false;
        var clean = (Color[])samples.Clone();
        // A native glyph can cover a single station even when every hit belongs to OneNote.
        for (int i = 0; i < clean.Length; i++)
        {
            if (samples[i].IsEmpty) continue;
            int a = i == 0 ? 1 : i - 1;
            int b = i == 0 ? 2 : i == clean.Length - 1 ? i - 2 : i + 1;
            if (!samples[a].IsEmpty && !samples[b].IsEmpty && Distance(samples[a], samples[b]) <= 24 &&
                Distance(samples[i], samples[a]) > 24 && Distance(samples[i], samples[b]) > 24)
                clean[i] = Color.Empty;
        }
        int valid = 0, gap = 0;
        Color previous = Color.Empty;
        foreach (Color color in clean)
        {
            if (color.IsEmpty)
            {
                if (++gap > Math.Max(1, samples.Length / 4)) return false;
                continue;
            }
            if (!previous.IsEmpty && Distance(color, previous) > 36 * (gap + 1)) return false;
            previous = color;
            valid++;
            gap = 0;
        }
        if (valid * 3 < 2 * clean.Length) return false;
        profile = NavigationBackdrop.FromSamples(clean, out surface);
        return true;
    }

    private static int Distance(Color a, Color b)
    {
        return Math.Max(Math.Abs(a.R - b.R), Math.Max(Math.Abs(a.G - b.G), Math.Abs(a.B - b.B)));
    }

    private static bool TryReadNavigationSurface(IntPtr header, uint dpi, out Color surface)
    {
        surface = Color.Empty;
        Point origin = Point.Empty;
        RECT client;
        if (!ClientToScreen(header, ref origin) || !GetClientRect(header, out client)) return false;
        var dc = GetDC(IntPtr.Zero);
        if (dc == IntPtr.Zero) return false;
        var colors = new List<int>();
        try
        {
            // Stay in the notebook end of the header. Page-list and editor windows can overlap its bounds.
            for (int y = 4; y < 32 && Px(y, dpi) < client.Bottom; y += 8)
                for (int x = 6; x < 64 && Px(x, dpi) < client.Right; x += 12)
                {
                    var p = new Point(origin.X + Px(x, dpi), origin.Y + Px(y, dpi));
                    if (!OwnsPoint(header, p)) continue;
                    int rgb = GetPixel(dc, p.X, p.Y);
                    if (rgb != -1) colors.Add(rgb);
                }
        }
        finally { ReleaseDC(IntPtr.Zero, dc); }
        return NavigationSurface(colors, out surface);
    }
    internal static bool NavigationSurface(List<int> colors, out Color surface)
    {
        var pixels = colors.ConvertAll(ColorTranslator.FromWin32);
        int best = 0, minError = Int32.MaxValue;
        surface = Color.Empty;
        foreach (Color candidate in pixels)
        {
            int count = 0, error = 0;
            foreach (Color pixel in pixels)
            {
                int distance = Distance(candidate, pixel);
                if (distance > 6) continue;
                count++;
                error += distance;
            }
            if (count > best || (count == best && error < minError))
            {
                surface = candidate;
                best = count;
                minError = error;
            }
        }
        return best >= 3 && best * 2 > pixels.Count;
    }

    private static bool TryRead(IntPtr navigation, uint dpi, bool lookForIcon, out Color surface, out int left, out Color band)
    {
        surface = Color.Empty;
        band = Color.Empty;
        left = -1;
        Point origin = Point.Empty;
        RECT client;
        if (!ClientToScreen(navigation, ref origin) || !GetClientRect(navigation, out client)) return false;
        var size = new Size(Math.Min(client.Right, Px(48, dpi)), Math.Min(client.Bottom, Px(60, dpi)));
        if (size.Width < Px(30, dpi) || size.Height < Px(18, dpi)) return false;
        // A console, tooltip or another window covering this patch must not set the theme.
        int margin = Px(4, dpi);
        foreach (int x in new[] { margin, size.Width / 2, size.Width - margin - 1 })
            foreach (int y in new[] { margin, size.Height / 2, size.Height - margin - 1 })
            {
                if (!OwnsPoint(navigation, new Point(origin.X + x, origin.Y + y))) return false;
            }
        using (var image = new Bitmap(size.Width, size.Height))
        using (var graphics = Graphics.FromImage(image))
        {
            try { graphics.CopyFromScreen(origin, Point.Empty, size); }
            catch (Win32Exception) { return false; }
            if (lookForIcon && !FindIcon(image, dpi, out surface, out left)) left = -1;
            if (left < 0) surface = image.GetPixel(margin, margin);
            if (size.Height == client.Bottom) band = ReadSectionBand(image, dpi, surface);
            return true;
        }
    }

    internal static Color ReadSectionBand(Bitmap image, uint dpi, Color surface)
    {
        // The native selected section continues as a solid rule below the notebook icon.
        int left = Px(13, dpi), right = image.Width - Px(5, dpi);
        if (left >= right || image.Height < 2) return Color.Empty;
        Color band = image.GetPixel(left, image.Height - 1);
        if (band.ToArgb() == surface.ToArgb()) return Color.Empty;
        for (int x = left; x < right; x++)
            for (int y = image.Height - 2; y < image.Height; y++)
                if (image.GetPixel(x, y).ToArgb() != band.ToArgb()) return Color.Empty;
        return band;
    }

    internal static bool FindIcon(Bitmap image, uint dpi, out Color surface, out int left)
    {
        int margin = Px(4, dpi), bottom = image.Height - Px(6, dpi);
        var histogram = new Dictionary<int, int>();
        int peak = 0, background = 0;
        for (int x = margin; x < image.Width - margin; x++)
            for (int y = margin; y < bottom; y++)
            {
                int pixel = image.GetPixel(x, y).ToArgb(), count;
                histogram.TryGetValue(pixel, out count);
                histogram[pixel] = ++count;
                if (count > peak) { peak = count; background = pixel; }
            }
        surface = Color.FromArgb(background);
        left = 0;
        if (peak < (image.Width - 2 * margin) * (bottom - margin) / 4) return false;
        int start = -1;
        for (int x = margin; x < image.Width - margin; x++)
        {
            int ink = 0;
            for (int y = margin; y < bottom; y++)
            {
                Color c = image.GetPixel(x, y);
                if (Math.Max(Math.Abs(c.R - surface.R), Math.Max(Math.Abs(c.G - surface.G), Math.Abs(c.B - surface.B))) >= 38) ink++;
            }
            if (ink >= Px(7, dpi) && ink <= Px(27, dpi))
            {
                if (start < 0) start = x;
                if (x - start + 1 >= Px(6, dpi)) { left = start; return true; }
            }
            else start = -1;
        }
        return false;
    }
    [StructLayout(LayoutKind.Sequential)] private struct RECT { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] private static extern bool GetClientRect(IntPtr h, out RECT rect);
    [DllImport("user32.dll")] private static extern bool ClientToScreen(IntPtr h, ref Point p);
    [DllImport("user32.dll")] private static extern IntPtr WindowFromPoint(Point p);
    [DllImport("user32.dll")] private static extern IntPtr MonitorFromPoint(Point point, uint flags);
    [DllImport("user32.dll")] private static extern bool IsChild(IntPtr parent, IntPtr child);
    [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr window);
    [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr window, IntPtr dc);
    [DllImport("gdi32.dll")] private static extern int GetPixel(IntPtr dc, int x, int y);
    [DllImport("gdi32.dll")] private static extern int SelectClipRgn(IntPtr dc, IntPtr region);
    [DllImport("gdi32.dll")] private static extern bool BitBlt(IntPtr dest, int x, int y, int width, int height,
        IntPtr source, int sourceX, int sourceY, uint operation);
}
