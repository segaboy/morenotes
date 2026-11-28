using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// An owned, click-through popup can follow a captured drag outside the strip and across child windows.
internal sealed class GroupDragGhost : NativeWindow, IDisposable
{
    private readonly Size grabOffset;
    private Point? lastPosition;

    internal GroupDragGhost(NotebookTabLabel source, Point grabScreen)
    {
        var host = source.Parent == null ? null : source.Parent.Parent as StripHost;
        var strip = host == null ? null : host.Controls.OfType<PageStrip>().FirstOrDefault();
        if (strip == null || source.EffectBounds.Width < 2 || source.EffectBounds.Height < 2) return;
        var bounds = strip.RectangleToScreen(source.EffectBounds);
        grabOffset = new Size(grabScreen.X - bounds.X, grabScreen.Y - bounds.Y);
        var owner = NativeLayout.RootOf(source.Handle);
        if (owner == IntPtr.Zero) return;

        using (var silhouette = DrawSilhouette(source, (TabRenderer)strip.Renderer, strip.AtBottom))
        {
            CreateHandle(new CreateParams {
                Caption = "MoreTabs notebook drag preview", Parent = owner,
                Style = unchecked((int)0x80000000), // WS_POPUP
                ExStyle = 0x00080000 | 0x00000020 | 0x08000000 | 0x00000080, // LAYERED, TRANSPARENT, NOACTIVATE, TOOLWINDOW
                X = bounds.X, Y = bounds.Y, Width = bounds.Width, Height = bounds.Height
            });
            if (!Upload(silhouette)) DestroyHandle();
        }
    }

    internal static Bitmap DrawSilhouette(NotebookTabLabel source, TabRenderer palette, bool bottomDock)
    {
        Size size = source.EffectBounds.Size;
        var image = new Bitmap(size.Width, size.Height, PixelFormat.Format32bppPArgb);
        Color color = source.GroupFill;
        if (color.IsEmpty && source.Notebook != null) color = palette.NotebookCover(source.Notebook.Color, source.Notebook.GroupKey);
        if (color.IsEmpty) color = palette.ActiveMarker;
        if (palette.HighContrast) color = SystemColors.Highlight;
        using (var g = Graphics.FromImage(image))
        using (var outline = TabRenderer.TabOutline(size.Width - 1, size.Height - 1, TabRenderer.CornerRadius(source.Dpi), bottomDock))
        using (var tint = new SolidBrush(Color.FromArgb(34, color)))
        using (var edge = new Pen(Color.FromArgb(palette.HighContrast ? 245 : 175, color), HostChrome.Px(2, source.Dpi)) { Alignment = PenAlignment.Inset })
        using (var hairline = new Pen(Color.FromArgb(144, palette.NotebookInk(color)), HostChrome.Px(1, source.Dpi)) { Alignment = PenAlignment.Inset })
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.Half;
            g.FillPath(tint, outline);
            if (!palette.HighContrast && source.BandColors != null)
            {
                var state = g.Save();
                g.SetClip(outline);
                g.CompositingMode = CompositingMode.SourceCopy;
                source.PaintSegments(g, 0, size.Height, source.BandColors.Select(c => Color.FromArgb(tint.Color.A, c)).ToArray());
                g.Restore(state);
            }
            if (source.Pattern != GroupPattern.None && !palette.HighContrast)
            {
                var state = g.Save();
                g.SetClip(outline);
                source.PaintPattern(g, new Rectangle(Point.Empty, size), Point.Empty, 48);
                g.Restore(state);
            }
            g.DrawPath(edge, outline);
            g.DrawPath(hairline, outline);
        }
        return image;
    }

    private bool Upload(Bitmap image)
    {
        var dc = CreateCompatibleDC(IntPtr.Zero);
        if (dc == IntPtr.Zero) return false;
        try
        {
            var bitmap = image.GetHbitmap(Color.FromArgb(0));
            try
            {
                var old = SelectObject(dc, bitmap);
                if (old == IntPtr.Zero || old == (IntPtr)(-1)) return false;
                try
                {
                    var size = image.Size;
                    var origin = Point.Empty;
                    var blend = new BlendFunction { ConstantAlpha = 255, AlphaFormat = 1 }; // AC_SRC_ALPHA
                    return UpdateLayeredWindow(Handle, IntPtr.Zero, IntPtr.Zero, ref size, dc, ref origin, 0, ref blend, 2); // ULW_ALPHA
                }
                finally { SelectObject(dc, old); }
            }
            finally { DeleteObject(bitmap); }
        }
        finally { DeleteDC(dc); }
    }

    internal void MoveTo(Point screen)
    {
        var location = screen - grabOffset;
        if (Handle == IntPtr.Zero || location == lastPosition) return;
        const uint show = 0x0040 | 0x0010 | 0x0200 | 0x0001; // SHOWWINDOW, NOACTIVATE, NOOWNERZORDER, NOSIZE
        if (SetWindowPos(Handle, IntPtr.Zero, location.X, location.Y, 0, 0, show)) lastPosition = location;
    }

    protected override void WndProc(ref Message message)
    {
        if (message.Msg == 0x0084) { message.Result = (IntPtr)(-1); return; } // WM_NCHITTEST: HTTRANSPARENT
        if (message.Msg == 0x0021) { message.Result = (IntPtr)3; return; } // WM_MOUSEACTIVATE: MA_NOACTIVATE
        base.WndProc(ref message);
    }

    public void Dispose() { if (Handle != IntPtr.Zero) DestroyHandle(); }

    [StructLayout(LayoutKind.Sequential)]
    private struct BlendFunction { internal byte BlendOp, BlendFlags, ConstantAlpha, AlphaFormat; }
    [DllImport("user32.dll")] private static extern bool UpdateLayeredWindow(IntPtr window, IntPtr destinationDC, IntPtr destination,
        ref Size size, IntPtr sourceDC, ref Point origin, uint key, ref BlendFunction blend, uint flags);
    [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int width, int height, uint flags);
    [DllImport("gdi32.dll")] private static extern IntPtr CreateCompatibleDC(IntPtr dc);
    [DllImport("gdi32.dll")] private static extern IntPtr SelectObject(IntPtr dc, IntPtr obj);
    [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr obj);
    [DllImport("gdi32.dll")] private static extern bool DeleteDC(IntPtr dc);
}
