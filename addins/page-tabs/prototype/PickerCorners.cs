using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

// USER window regions are binary. Clip the interactive menu to the opaque
// silhouette and composite its outline above both the rows and native scrollbar.
internal sealed class PickerCorners : LayeredPopup
{
    private Size renderedSize;
    private TabRenderer renderedPalette;

    internal static int BorderWidth(uint dpi) { return Math.Max(1, HostChrome.Px(1, dpi)); }

    internal static void PaintBorder(Graphics graphics, Rectangle bounds, TabRenderer palette)
    {
        if (bounds.Width <= 0 || bounds.Height <= 0) return;
        int width = BorderWidth(palette.Dpi);
        int radius = Math.Min(TabRenderer.CornerRadius(palette.Dpi), Math.Min(bounds.Width, bounds.Height) / 2);
        using (var ring = BookmarkScopeItem.FaceOutline(bounds, radius, true, true))
        using (var inner = BookmarkScopeItem.FaceOutline(Rectangle.Inflate(bounds, -width, -width), radius - width, true, true))
        using (var brush = new SolidBrush(palette.HighContrast ? palette.Ink : palette.Hover))
        {
            ring.FillMode = FillMode.Alternate;
            if (inner.PointCount != 0) ring.AddPath(inner, false);
            var state = graphics.Save();
            graphics.SmoothingMode = SmoothingMode.AntiAlias;
            graphics.PixelOffsetMode = PixelOffsetMode.Half;
            graphics.FillPath(brush, ring);
            graphics.Restore(state);
        }
    }

    internal void Update(HierarchyPickerMenu menu, TabRenderer palette)
    {
        Size size = menu.ClientSize;
        if (size.Width < 2 || size.Height < 2) return;
        if (Handle == IntPtr.Zero || size != renderedSize || palette != renderedPalette)
        {
            int radius = Math.Min(TabRenderer.CornerRadius(palette.Dpi), Math.Min(size.Width, size.Height) / 2);
            var bounds = new Rectangle(Point.Empty, size);
            using (var image = new Bitmap(size.Width, size.Height, PixelFormat.Format32bppPArgb))
            using (var outline = BookmarkScopeItem.FaceOutline(bounds, radius, true, true))
            {
                using (var g = Graphics.FromImage(image))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.PixelOffsetMode = PixelOffsetMode.Half;
                    g.FillPath(Brushes.White, outline);
                }
                var opaque = new Region(bounds);
                for (int y = 0; y < radius; y++)
                {
                    Trim(opaque, image, y, radius);
                    Trim(opaque, image, size.Height - 1 - y, radius);
                }
                using (var g = Graphics.FromImage(image))
                {
                    g.Clear(Color.Transparent);
                    PaintBorder(g, bounds, palette);
                }
                // An independent surface leaves WinForms in control of its cascading menu owners.
                if (Handle == IntPtr.Zero) CreateSurface(IntPtr.Zero, menu.Bounds, "MoreTabs picker edge");
                if (Upload(image))
                    menu.Region = opaque;
                else
                {
                    opaque.Dispose();
                    Dispose();
                    menu.Region = new Region(outline);
                    return;
                }
            }
            renderedSize = size;
            renderedPalette = palette;
        }
        Align(menu);
    }

    internal void Align(HierarchyPickerMenu menu)
    {
        if (Handle == IntPtr.Zero) return;
        var above = GetWindow(menu.Handle, 3); // GW_HWNDPREV
        // Match the menu's topmost band even when it is the first window in that band.
        bool topmost = (GetWindowLong(menu.Handle, -20) & 8) != 0;
        if (above == IntPtr.Zero || (GetWindowLong(above, -20) & 8) != (topmost ? 8 : 0))
            above = topmost ? (IntPtr)(-1) : IntPtr.Zero;
        ShowAt(menu.PointToScreen(Point.Empty), above);
    }

    [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr window, uint command);
    [DllImport("user32.dll")] private static extern int GetWindowLong(IntPtr window, int index);

    private static void Trim(Region opaque, Bitmap image, int y, int radius)
    {
        int left = 0, right = image.Width;
        while (left < radius && image.GetPixel(left, y).A < 255) left++;
        while (right > image.Width - radius && image.GetPixel(right - 1, y).A < 255) right--;
        if (left > 0) opaque.Exclude(new Rectangle(0, y, left, 1));
        if (right < image.Width) opaque.Exclude(new Rectangle(right, y, image.Width - right, 1));
    }
}
