using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

internal class LayeredPopup : NativeWindow, IDisposable
{
    protected Point? LastPosition { get; private set; }

    protected void CreateSurface(IntPtr owner, Rectangle bounds, string caption)
    {
        CreateHandle(new CreateParams {
            Caption = caption, Parent = owner,
            Style = unchecked((int)0x80000000), // WS_POPUP
            ExStyle = 0x00080000 | 0x00000020 | 0x08000000 | 0x00000080, // LAYERED, TRANSPARENT, NOACTIVATE, TOOLWINDOW
            X = bounds.X, Y = bounds.Y, Width = bounds.Width, Height = bounds.Height
        });
    }

    protected bool Upload(Bitmap image)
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

    internal void ShowAt(Point location, IntPtr after)
    {
        if (Handle == IntPtr.Zero || (after == Handle && location == LastPosition)) return;
        const uint show = 0x0040 | 0x0010 | 0x0200 | 0x0001; // SHOWWINDOW, NOACTIVATE, NOOWNERZORDER, NOSIZE
        uint flags = after == Handle ? show | 0x0004u : show; // Already at the requested z-order.
        if (SetWindowPos(Handle, after, location.X, location.Y, 0, 0, flags)) LastPosition = location;
    }

    protected override void WndProc(ref Message message)
    {
        if (message.Msg == 0x0084) { message.Result = (IntPtr)(-1); return; } // WM_NCHITTEST: HTTRANSPARENT
        if (message.Msg == 0x0021) { message.Result = (IntPtr)3; return; } // WM_MOUSEACTIVATE: MA_NOACTIVATE
        base.WndProc(ref message);
    }

    public void Dispose() { if (Handle != IntPtr.Zero) DestroyHandle(); LastPosition = null; }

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
