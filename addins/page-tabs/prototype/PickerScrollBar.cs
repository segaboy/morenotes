using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// A standard SCROLLBAR handles dragging, repeat clicks and accessibility. Office
// and Windows can use different themes, so draw its parts with the menu palette.
internal sealed class PickerScrollBar : NativeWindow
{
    private TabRenderer palette;
    private readonly ScrollFace face;

    internal PickerScrollBar() { face = new ScrollFace(this); }

    internal void SetPalette(TabRenderer value)
    {
        palette = value;
        if (Handle != IntPtr.Zero)
            SetWindowTheme(Handle, value.HighContrast ? null : "", value.HighContrast ? null : "");
        if (face.Handle != IntPtr.Zero) InvalidateRect(face.Handle, IntPtr.Zero, false);
    }

    internal void HideFace()
    {
        if (face.Handle != IntPtr.Zero) face.DestroyHandle();
    }

    internal void PlaceFace(IntPtr parent, int x, int y, int width, int height)
    {
        if (palette.HighContrast)
        {
            HideFace();
            return;
        }
        // The native thumb tracker draws directly during capture. Keep the Office
        // face above it as an input-transparent sibling throughout the drag.
        if (face.Handle == IntPtr.Zero)
            face.CreateHandle(new CreateParams { Parent = parent, X = x, Y = y, Width = width, Height = height,
                Style = 0x58000000 }); // WS_CHILD | WS_VISIBLE | WS_DISABLED
        SetWindowPos(face.Handle, IntPtr.Zero, x, y, width, height, 0x0050); // HWND_TOP | SWP_NOACTIVATE | SWP_SHOWWINDOW
        InvalidateRect(face.Handle, IntPtr.Zero, false);
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct BarInfo
    {
        public int Size, Left, Top, Right, Bottom, Button, ThumbTop, ThumbBottom, Reserved;
        public uint BarState, UpState, BeforeState, ThumbState, AfterState, DownState;
    }

    [DllImport("user32.dll")] private static extern bool GetScrollBarInfo(IntPtr hwnd, int objectId, ref BarInfo info);
    [DllImport("user32.dll")] private static extern bool InvalidateRect(IntPtr hwnd, IntPtr area, bool erase);
    [DllImport("user32.dll")] private static extern bool ValidateRect(IntPtr hwnd, IntPtr area);
    [DllImport("uxtheme.dll", CharSet = CharSet.Unicode)] private static extern int SetWindowTheme(IntPtr hwnd, string app, string classes);
    [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hwnd, IntPtr after, int x, int y, int width, int height, uint flags);

    private void Draw(Graphics graphics, BarInfo bar)
    {
        int width = bar.Right - bar.Left, height = bar.Bottom - bar.Top;
        int end = Math.Min(bar.Button, height / 2);
        Color track = palette.Surface, ink = palette.Ink;
        using (var fill = new SolidBrush(track)) graphics.FillRectangle(fill, 0, 0, width, height);
        int inset = Math.Max(1, width / 5);
        bool pressed = (bar.ThumbState & 8) != 0;
        using (var thumb = new SolidBrush(TabRenderer.Blend(track, ink, pressed ? 77 : 56)))
            graphics.FillRectangle(thumb, inset, bar.ThumbTop, Math.Max(1, width - 2 * inset), Math.Max(0, bar.ThumbBottom - bar.ThumbTop));
        if (end == 0) return;
        int center = width / 2, half = Math.Max(1, Math.Min(end, width) / 4);
        using (var brush = new SolidBrush(ink))
        {
            int top = end / 2 - half / 2, bottom = height - 1 - top;
            graphics.FillPolygon(brush, new[] {new Point(center, top), new Point(center - half, top + half), new Point(center + half, top + half)});
            graphics.FillPolygon(brush, new[] {new Point(center, bottom), new Point(center - half, bottom - half), new Point(center + half, bottom - half)});
        }
    }

    private bool PaintFace(IntPtr hwnd, IntPtr dc)
    {
        var info = new BarInfo { Size = Marshal.SizeOf(typeof(BarInfo)) };
        if (!GetScrollBarInfo(Handle, -4, ref info)) return false; // OBJID_CLIENT
        using (var graphics = dc == IntPtr.Zero ? Graphics.FromHwnd(hwnd) : Graphics.FromHdc(dc))
            Draw(graphics, info);
        return true;
    }

    private sealed class ScrollFace : NativeWindow
    {
        private readonly PickerScrollBar owner;
        internal ScrollFace(PickerScrollBar owner) { this.owner = owner; }
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x0084) { m.Result = (IntPtr)(-1); return; } // HTTRANSPARENT
            if (m.Msg == 0x0014) { m.Result = (IntPtr)1; return; }
            if (m.Msg == 0x000F)
            {
                ValidateRect(m.HWnd, IntPtr.Zero);
                owner.PaintFace(m.HWnd, IntPtr.Zero);
                return;
            }
            if ((m.Msg == 0x0317 || m.Msg == 0x0318) && m.WParam != IntPtr.Zero && owner.PaintFace(m.HWnd, m.WParam)) return;
            base.WndProc(ref m);
        }
    }

    protected override void WndProc(ref Message m)
    {
        if (palette != null && !palette.HighContrast && (m.Msg == 0x0317 || m.Msg == 0x0318) &&
            m.WParam != IntPtr.Zero && PaintFace(m.HWnd, m.WParam)) return;
        base.WndProc(ref m);
        if (face != null && face.Handle != IntPtr.Zero &&
            (m.Msg == 0x00E9 || m.Msg == 0x0201 || m.Msg == 0x0202 || m.Msg == 0x0215 || m.Msg == 0x031A))
            InvalidateRect(face.Handle, IntPtr.Zero, false);
    }
}
