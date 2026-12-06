using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// One decorative frame child spans the native page list and editor, including when MoreTabs is docked below them.
internal sealed class NativeSectionHeader : Control
{
    private readonly IntPtr frame;
    private readonly StripHost host;
    private Rectangle reserved;
    private uint dpi;
    private int hostOffset, backdropRevision;
    private int bandLeft, bandWidth;
    internal Color AccentColor { get; private set; }
    internal static int GapFor(uint dpi) { return HostChrome.Px(4, dpi); }
    internal static int HeightFor(uint dpi) { return GapFor(dpi) + TabRenderer.CornerRadius(dpi); }

    internal NativeSectionHeader(IntPtr frame, StripHost host)
    {
        this.frame = frame;
        this.host = host;
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
            ControlStyles.Opaque | ControlStyles.ResizeRedraw, true);
        SetStyle(ControlStyles.Selectable, false);
        TabStop = false;
        Enabled = false;
        Visible = false;
    }

    protected override CreateParams CreateParams
    {
        get
        {
            var cp = base.CreateParams;
            cp.Parent = frame;
            cp.Style |= 0x40000000; // WS_CHILD
            cp.ExStyle |= 0x08000000; // WS_EX_NOACTIVATE
            return cp;
        }
    }

    [DllImport("user32.dll")] private static extern IntPtr ChildWindowFromPointEx(IntPtr parent, Point point, uint flags);
    [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int width, int height, uint flags);

    internal void Place(Rectangle area, Rectangle band, NativeLayout layout, Color color)
    {
        int offset = area.Left - host.Left;
        int inset = band.Left - area.Left;
        bool repaint = AccentColor != color || dpi != layout.Dpi || hostOffset != offset || backdropRevision != host.BackdropRevision ||
            bandLeft != inset || bandWidth != band.Width;
        bandLeft = inset;
        bandWidth = band.Width;
        AccentColor = color;
        dpi = layout.Dpi;
        hostOffset = offset;
        backdropRevision = host.BackdropRevision;
        BackColor = host.BackColor;
        reserved = area;
        if (Bounds != area) Bounds = area;
        else if (NativeLayout.Bounds(Handle, frame) != area) NativeLayout.Move(Handle, area);
        if (!Visible) Show();
        // OneNote may raise its opaque document above this sibling after an Office layout pass.
        // Leave dialogs and the File pane at their own z-order.
        var hit = ChildWindowFromPointEx(frame, new Point(area.Left + area.Width / 2, area.Top + area.Height / 2), 1);
        if (hit == layout.Document || hit == frame)
            SetWindowPos(Handle, IntPtr.Zero, 0, 0, 0, 0, 0x0053); // SHOWWINDOW | NOACTIVATE | NOMOVE | NOSIZE
        if (repaint) Invalidate();
    }

    protected override void SetVisibleCore(bool value)
    {
        if (!value) reserved = Rectangle.Empty;
        base.SetVisibleCore(value);
    }
    protected override void WndProc(ref Message message)
    {
        if (!Disposing && StripHost.HoldFrameReservation(ref message, reserved, false)) return;
        if (message.Msg == 0x0084) { message.Result = new IntPtr(-1); return; } // HTTRANSPARENT
        if (message.Msg == 0x0021) { message.Result = new IntPtr(3); return; } // MA_NOACTIVATE
        base.WndProc(ref message);
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var graphics = e.Graphics;
        graphics.Clear(BackColor);
        host.PaintBackdrop(graphics, e.ClipRectangle, hostOffset);
        int gap = GapFor(dpi), height = Height - gap;
        if (height <= 0 || bandWidth <= 0) return;
        var saved = graphics.Save();
        graphics.TranslateTransform(bandLeft, gap);
        graphics.SmoothingMode = SmoothingMode.AntiAlias;
        graphics.PixelOffsetMode = PixelOffsetMode.Half;
        using (var band = TabRenderer.TabOutline(bandWidth, height, TabRenderer.CornerRadius(dpi), true))
        using (var fill = new SolidBrush(AccentColor))
            graphics.FillPath(fill, band);
        graphics.Restore(saved);
    }
}
