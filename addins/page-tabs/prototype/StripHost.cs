using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// The arrow has its own column to the right of the ToolStrip's built-in overflow menu.
internal sealed class StripHost : Panel
{
    private readonly IntPtr frame;
    private readonly ToolStrip tabRow;
    private Rectangle reservedRow;
    private bool settingBounds;
    private NavigationBackdrop backdrop;
    private int backdropLeft, backdropWidth;
    internal int BackdropRevision { get; private set; }
    [StructLayout(LayoutKind.Sequential)]
    private struct WindowPos { public IntPtr Window, After; public int X, Y, Width, Height; public uint Flags; }
    internal event Action<string> OpenPage;
    internal Rectangle StripBounds
    {
        get { return Rectangle.FromLTRB(Left + Padding.Left, Top, Right - Padding.Right, Bottom); }
    }
    internal void Place(Rectangle row, Rectangle strip)
    {
        var padding = new Padding(strip.Left - row.Left, Padding.Top, row.Right - strip.Right, 0);
        reservedRow = row;
        if (Bounds == row && Padding == padding)
        {
            if (IsHandleCreated && NativeLayout.Bounds(Handle, frame) != row) NativeLayout.Move(Handle, row);
            return;
        }
        SuspendLayout();
        try { Padding = padding; Bounds = row; }
        finally { ResumeLayout(true); }
    }
    internal void SetContentGap(int top)
    {
        Padding = new Padding(Padding.Left, top, Padding.Right, 0);
    }
    internal readonly Panel Captions = new Panel { TabStop = false };
    internal readonly DockArrow MoveButton = new DockArrow {
        Dock = DockStyle.Right, FlatStyle = FlatStyle.Flat, UseVisualStyleBackColor = false, UseMnemonic = false
    };
    internal StripHost(IntPtr frame, ToolStrip strip)
    {
        this.frame = frame;
        tabRow = strip;
        SetStyle(ControlStyles.ResizeRedraw, true);
        Text = PageMenuCommand.HostName;
        Visible = false;
        MoveButton.FlatAppearance.BorderSize = 0;
        strip.Dock = DockStyle.Fill;
        Controls.Add(strip);
        Controls.Add(Captions);
        Controls.Add(MoveButton);
        Captions.Paint += delegate(object sender, PaintEventArgs e) { PaintBackdrop(e.Graphics, e.ClipRectangle, Captions.Left); };
    }

    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr window, int message, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int width, int height, uint flags);

    internal void RestoreTabRow()
    {
        if (!Visible || !IsHandleCreated || !IsWindowVisible(Handle) || tabRow.IsDisposed) return;
        // The captions and grids are sibling windows. They can survive an Office startup
        // layout that hid, froze or resized just the ToolStrip inside the reserved host.
        var area = DisplayRectangle;
        area.Width = Math.Max(0, area.Width - MoveButton.Width);
        if (Captions.Visible)
        {
            area.Height = Math.Max(0, area.Height - Captions.Height);
            if (Captions.Dock == DockStyle.Top) area.Y += Captions.Height;
        }
        if (area.Width == 0 || area.Height == 0) return;
        var window = tabRow.Handle;
        bool hidden = !IsWindowVisible(window);
        if (!hidden && NativeLayout.Bounds(window, Handle) == area) return;
        if (hidden)
        {
            // WM_SETREDRAW(FALSE) removes WS_VISIBLE even when WinForms still reports Visible.
            SendMessage(window, 0x000B, (IntPtr)1, IntPtr.Zero);
            tabRow.Show();
        }
        const uint showWithoutActivatingOrReordering = 0x0040 | 0x0010 | 0x0004;
        SetWindowPos(window, IntPtr.Zero, area.X, area.Y, area.Width, area.Height, showWithoutActivatingOrReordering);
        tabRow.PerformLayout();
        tabRow.Invalidate();
    }
    internal void SetBackdrop(NavigationBackdrop profile, Rectangle nativeBounds)
    {
        int left = 0, width = ClientSize.Width;
        if (profile != null && nativeBounds.Width > 0)
        {
            left = PointToClient(nativeBounds.Location).X;
            width = nativeBounds.Width;
        }
        if (Object.Equals(backdrop, profile) && (profile == null || (left == backdropLeft && width == backdropWidth))) return;
        backdrop = profile;
        backdropLeft = left;
        backdropWidth = width;
        BackdropRevision++;
        Invalidate(true);
    }
    // offsetX is the start of the drawing control in host client coordinates.
    internal bool PaintBackdrop(Graphics graphics, Rectangle area, int offsetX)
    {
        if (backdrop == null || backdropWidth <= 0) return false;
        backdrop.Paint(graphics, area, backdropLeft - offsetX, backdropWidth);
        return true;
    }
    protected override void OnPaintBackground(PaintEventArgs e)
    {
        base.OnPaintBackground(e);
        PaintBackdrop(e.Graphics, e.ClipRectangle, 0);
    }
    protected override CreateParams CreateParams
    {
        get { var cp = base.CreateParams; cp.Parent = frame; cp.Style |= 0x40000000; return cp; }
    }
    protected override void SetVisibleCore(bool value)
    {
        if (!value) reservedRow = Rectangle.Empty;
        base.SetVisibleCore(value);
    }
    protected override void SetBoundsCore(int x, int y, int width, int height, BoundsSpecified specified)
    {
        settingBounds = true;
        try { base.SetBoundsCore(x, y, width, height, specified); }
        finally { settingBounds = false; }
    }
    internal static bool HoldFrameReservation(ref Message message, Rectangle reserved, bool settingBounds)
    {
        if (!reserved.IsEmpty)
        {
            // Office lays out its frame children in a batch. It may temporarily hide, zero
            // or freeze them while the sizing loop is still consuming mouse messages.
            if (message.Msg == 0x000B && message.WParam == IntPtr.Zero) return true; // WM_SETREDRAW(FALSE)
            if (message.Msg == 0x0046 && !settingBounds) // WM_WINDOWPOSCHANGING
            {
                var pos = (WindowPos)Marshal.PtrToStructure(message.LParam, typeof(WindowPos));
                pos.Flags &= ~0x0080u; // SWP_HIDEWINDOW
                pos.X = reserved.X; pos.Y = reserved.Y;
                pos.Width = reserved.Width; pos.Height = reserved.Height;
                Marshal.StructureToPtr(pos, message.LParam, false);
            }
        }
        return false;
    }
    protected override void WndProc(ref Message message)
    {
        if (!Disposing && HoldFrameReservation(ref message, reservedRow, settingBounds)) return;
        if (message.Msg == 0x0084 && Padding.Horizontal != 0) // WM_NCHITTEST
        {
            int x = PointToClient(new Point(unchecked((int)message.LParam.ToInt64()))).X;
            if (x < Padding.Left || x >= ClientSize.Width - Padding.Right)
            {
                message.Result = new IntPtr(-1); // HTTRANSPARENT: decorative gutter
                return;
            }
        }
        if (message.Msg == PageMenuCommand.CopyData && Visible && Enabled && OpenPage != null)
        {
            string id = PageMenuCommand.Read(message);
            if (id != null)
            {
                // Return to OneNote before making any COM calls back into its editor.
                BeginInvoke(OpenPage, id);
                message.Result = new IntPtr(1);
                return;
            }
        }
        base.WndProc(ref message);
    }
    internal void Style(TabRenderer palette)
    {
        BackColor = MoveButton.BackColor = palette.Surface;
        Captions.BackColor = palette.Surface;
        // Center the names in all of the space between the tab edge and the edge of the band.
        Captions.Height = HostChrome.CaptionHeight(palette.Dpi) + HostChrome.Px(3, palette.Dpi);
        MoveButton.ForeColor = palette.Ink;
        MoveButton.FlatAppearance.MouseOverBackColor = palette.Hover;
        MoveButton.FlatAppearance.MouseDownBackColor = palette.Active;
        MoveButton.Width = HostChrome.Px(32, palette.Dpi);
    }
}

internal sealed class DockArrow : Button
{
    internal bool PointsUp;
    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        float scale = Width / 32f;
        float x = Width / 2f, y = Height / 2f, step = (PointsUp ? -1 : 1) * scale;
        bool hovered = ClientRectangle.Contains(PointToClient(Cursor.Position));
        bool highlighted = SystemInformation.HighContrast && hovered;
        var host = Parent as StripHost;
        if (host != null && !hovered && host.PaintBackdrop(e.Graphics, e.ClipRectangle, Left) && Focused && ShowFocusCues)
            ControlPaint.DrawFocusRectangle(e.Graphics, Rectangle.Inflate(ClientRectangle, -2, -2), ForeColor, BackColor);
        using (var pen = new Pen(highlighted ? SystemColors.HighlightText : ForeColor, 1.6f * scale))
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            pen.StartCap = pen.EndCap = LineCap.Round;
            pen.LineJoin = LineJoin.Round;
            e.Graphics.DrawLine(pen, x, y - 5 * step, x, y + 5 * step);
            e.Graphics.DrawLines(pen, new[] { new PointF(x - 4 * scale, y + step), new PointF(x, y + 5 * step),
                new PointF(x + 4 * scale, y + step) });
        }
    }
}
