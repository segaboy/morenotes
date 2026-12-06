using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// Let Windows own the scrollbar, including thumb tracking, accessibility and capture.
// The flow layout keeps the original menu items and their submenu and keyboard behavior.
internal class HierarchyPickerMenu : ToolStripDropDown
{
    private Rectangle editorArea, popupArea;
    private int widthLimit, contentHeight, offset, wheelRemainder;
    private bool measurePages, layingOut, scrolling, printing;
    private Size fitted;
    private readonly PickerScrollBar scrollBar = new PickerScrollBar();
    private readonly PickerCorners corners = new PickerCorners();
    private PickerCommandItem header;
    private int HeaderHeight { get { return header == null ? 0 : header.Height + header.Margin.Vertical; } }
    private int BodyTop { get { return Padding.Top + HeaderHeight; } }
    private int BodyHeight { get { return contentHeight - HeaderHeight; } }
    internal Color Accent { get; private set; }
    internal int MaximumOffset { get { return Math.Max(0, BodyHeight - ViewHeight); } }
    private int ViewHeight { get { return Math.Max(1, Height - BodyTop - Padding.Bottom); } }

    internal HierarchyPickerMenu()
    {
        AutoSize = false;
        LayoutStyle = ToolStripLayoutStyle.Flow;
        var flow = (FlowLayoutSettings)LayoutSettings;
        flow.FlowDirection = FlowDirection.TopDown;
        flow.WrapContents = false;
        Padding = new Padding(1);
    }

    internal void SetAnchor(Control source, Rectangle anchor, bool? above)
    {
        var work = (anchor.IsEmpty || anchor.Size.IsEmpty ? Screen.FromPoint(anchor.Location) : Screen.FromRectangle(anchor)).WorkingArea;
        Control root = source;
        while (root is ToolStripDropDown && !(root is HierarchyPickerMenu))
        {
            var outer = (ToolStripDropDown)root;
            root = outer.OwnerItem == null ? null : outer.OwnerItem.GetCurrentParent();
        }
        var parent = root as HierarchyPickerMenu;
        editorArea = work;
        if (parent != null) editorArea = parent.editorArea;
        else if (root != null)
        {
            var frame = NativeLayout.ClientScreenBounds(NativeLayout.RootOf(root.Handle));
            int gap = HostChrome.Px(4, ((TabRenderer)Renderer).Dpi);
            int top = Math.Max(work.Top, frame.Top + gap), bottom = Math.Min(work.Bottom, frame.Bottom - gap);
            if (frame.IntersectsWith(work) && bottom > top) editorArea = Rectangle.FromLTRB(work.Left, top, work.Right, bottom);
        }
        popupArea = editorArea;
        if (above.HasValue)
        {
            int upper = Math.Max(0, anchor.Top - editorArea.Top), lower = Math.Max(0, editorArea.Bottom - anchor.Bottom);
            int minimum = HostChrome.Px(80, ((TabRenderer)Renderer).Dpi);
            bool openUp = above.Value ? upper >= minimum || upper > lower : lower < minimum && upper > lower;
            int top = openUp ? editorArea.Top : Math.Max(editorArea.Top, anchor.Bottom);
            int bottom = openUp ? Math.Min(editorArea.Bottom, anchor.Top) : editorArea.Bottom;
            if (bottom > top) popupArea = Rectangle.FromLTRB(work.Left, top, work.Right, bottom);
        }
    }

    internal void Configure(int logicalWidth, Color accent, bool fitTitles)
    {
        Accent = accent;
        measurePages = fitTitles;
        widthLimit = Math.Min(popupArea.Width, HostChrome.Px(logicalWidth, ((TabRenderer)Renderer).Dpi));
        offset = wheelRemainder = 0;
        scrollBar.SetPalette((TabRenderer)Renderer);
    }

    public override Size GetPreferredSize(Size constrainingSize)
    {
        return fitted.IsEmpty ? base.GetPreferredSize(constrainingSize) : fitted;
    }

    public override Rectangle DisplayRectangle
    {
        get
        {
            var view = base.DisplayRectangle;
            if (layingOut) view.Y -= offset;
            return view;
        }
    }

    protected override void OnLayout(LayoutEventArgs e)
    {
        if (widthLimit == 0) { base.OnLayout(e); return; }
        if (layingOut) return;
        layingOut = true;
        try
        {
            if (!scrolling)
            {
                var palette = (TabRenderer)Renderer;
                contentHeight = 0;
                header = Items.Count > 0 && Items[0].Available ? Items[0] as PickerCommandItem : null;
                int wanted = 1, commandWidth = 0;
                foreach (ToolStripItem item in Items)
                {
                    if (!item.Available) continue;
                    contentHeight += (item.AutoSize ? item.GetPreferredSize(Size.Empty).Height : item.Height) + item.Margin.Vertical;
                    if (!measurePages) continue;
                    var row = item as PickerRow;
                    int width = row != null ? row.PageWidth(palette.Dpi) :
                        TextRenderer.MeasureText(item.Text, item.Font).Width + HostChrome.Px(item is PickerCommandItem ? 48 : 12, palette.Dpi);
                    if (item == header) commandWidth = width + item.Margin.Horizontal;
                    else wanted = Math.Max(wanted, width + item.Margin.Horizontal);
                }
                int height = Math.Min(popupArea.Height, contentHeight + Padding.Vertical);
                int bar = contentHeight + Padding.Vertical > height ? BarWidth : 0;
                fitted = new Size(measurePages ? Math.Min(widthLimit, Math.Max(commandWidth, wanted + bar) + Padding.Horizontal) : widthLimit, Math.Max(1, height));
                Size = fitted;
                offset = Math.Min(offset, MaximumOffset);
                SyncScrollBar();
                foreach (ToolStripItem item in Items)
                {
                    int rowWidth = Math.Max(1, fitted.Width - Padding.Horizontal - (item == header ? 0 : bar));
                    if (!item.AutoSize && item.Width != rowWidth) item.Width = rowWidth;
                }
            }
            base.OnLayout(e);
        }
        finally { layingOut = false; }
    }

    private void UpdateOutline()
    {
        if (corners == null || !IsHandleCreated || !Visible) return;
        var palette = Renderer as TabRenderer;
        if (palette != null) corners.Update(this, palette);
        else { corners.Dispose(); Region = null; }
    }

    protected override void OnVisibleChanged(EventArgs e)
    {
        base.OnVisibleChanged(e);
        if (Visible) UpdateOutline();
        else if (corners != null) corners.Dispose();
    }

    protected override void OnOpened(EventArgs e)
    {
        base.OnOpened(e);
        corners.Align(this);
    }

    protected override void OnSizeChanged(EventArgs e)
    {
        base.OnSizeChanged(e);
        UpdateOutline();
    }

    protected override void OnRendererChanged(EventArgs e)
    {
        base.OnRendererChanged(e);
        var palette = Renderer as TabRenderer;
        if (palette != null) Padding = new Padding(PickerCorners.BorderWidth(palette.Dpi));
        UpdateOutline();
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        if (header == null || offset == 0) base.OnPaint(e);
        else PaintScrolledList(e);

        // If Windows could not create the composited edge, draw the outline on the menu itself.
        if (!printing && corners.Handle == IntPtr.Zero && Renderer is TabRenderer)
            PickerCorners.PaintBorder(e.Graphics, ClientRectangle, (TabRenderer)Renderer);
    }

    private void PaintScrolledList(PaintEventArgs e)
    {
        var state = e.Graphics.Save();
        e.Graphics.SetClip(new Rectangle(0, BodyTop, Width, ViewHeight + Padding.Bottom), CombineMode.Intersect);
        base.OnPaint(e);
        e.Graphics.Restore(state);
        state = e.Graphics.Save();
        e.Graphics.SetClip(header.Bounds, CombineMode.Intersect);
        e.Graphics.TranslateTransform(header.Bounds.Left, header.Bounds.Top);
        header.PaintCommand(e.Graphics, this);
        e.Graphics.Restore(state);
    }

    // Scrolled rows can pass behind the header. Route header input through the strip
    // above the scrollbar, which belongs exclusively to the full-width command.
    private MouseEventArgs HeaderMouse(MouseEventArgs e)
    {
        return header != null && offset != 0 && header.Bounds.Contains(e.Location)
            ? new MouseEventArgs(e.Button, e.Clicks, header.Bounds.Right - 1, e.Y, e.Delta) : e;
    }
    protected override void OnMouseMove(MouseEventArgs e) { base.OnMouseMove(HeaderMouse(e)); }
    protected override void OnMouseDown(MouseEventArgs e) { base.OnMouseDown(HeaderMouse(e)); }
    protected override void OnMouseUp(MouseEventArgs e) { base.OnMouseUp(HeaderMouse(e)); }
    protected bool IsInHeader(Point point) { return header != null && header.Bounds.Contains(point); }

    private void ScrollTo(int value)
    {
        value = Math.Max(0, Math.Min(value, MaximumOffset));
        if (value == offset) return;
        foreach (var branch in Items.OfType<ToolStripDropDownItem>())
            if (branch.HasDropDownItems && branch.DropDown.Visible) branch.HideDropDown();
        offset = value;
        if (scrollBar.Handle != IntPtr.Zero)
        {
            var info = new ScrollInfo { Size = Marshal.SizeOf(typeof(ScrollInfo)), Mask = Position, Pos = offset };
            SetScrollInfo(scrollBar.Handle, ScrollControl, ref info, true);
        }
        scrolling = true;
        try { PerformLayout(); }
        finally { scrolling = false; }
        Invalidate();
    }

    private int LineHeight { get { return HostChrome.Px(28, ((TabRenderer)Renderer).Dpi); } }
    protected override void OnMouseWheel(MouseEventArgs e)
    {
        base.OnMouseWheel(e);
        wheelRemainder += e.Delta;
        int ticks = wheelRemainder / SystemInformation.MouseWheelScrollDelta;
        wheelRemainder %= SystemInformation.MouseWheelScrollDelta;
        int lines = SystemInformation.MouseWheelScrollLines;
        ScrollTo(offset - ticks * (lines < 0 ? ViewHeight : lines * LineHeight));
    }

    protected override bool ProcessDialogKey(Keys keyData)
    {
        bool handled = base.ProcessDialogKey(keyData);
        if (handled && (keyData == Keys.Down || keyData == Keys.Up || keyData == Keys.Home || keyData == Keys.End))
        {
            var item = Items.Cast<ToolStripItem>().FirstOrDefault(i => i.Selected);
            if (item != null && item != header)
            {
                if (item.Bounds.Top < BodyTop) ScrollTo(offset + item.Bounds.Top - BodyTop);
                else if (item.Bounds.Bottom > Height - Padding.Bottom) ScrollTo(offset + item.Bounds.Bottom - Height + Padding.Bottom);
            }
        }
        return handled;
    }

    // WinForms can reposition an owned dropdown after layout, using the monitor's
    // bounds. Constrain the actual HWND move, including a resize after discovery.
    [StructLayout(LayoutKind.Sequential)]
    private struct WindowPosition { public IntPtr Window, After; public int X, Y, Width, Height; public uint Flags; }
    private void FitToAnchorArea(IntPtr windowPosition)
    {
        const uint noSize = 1, noMove = 2, showWindow = 0x40;
        var pos = (WindowPosition)Marshal.PtrToStructure(windowPosition, typeof(WindowPosition));
        if ((pos.Flags & (noMove | noSize | showWindow)) == (noMove | noSize)) return;
        var size = (pos.Flags & noSize) == 0 ? new Size(pos.Width, pos.Height) : Size;
        var point = (pos.Flags & noMove) == 0 ? new Point(pos.X, pos.Y) : Location;
        int x = Math.Max(popupArea.Left, Math.Min(point.X, popupArea.Right - size.Width));
        int y = Math.Max(popupArea.Top, Math.Min(point.Y, popupArea.Bottom - size.Height));
        if (x == point.X && y == point.Y) return;
        pos.X = x; pos.Y = y;
        pos.Flags &= ~noMove;
        Marshal.StructureToPtr(pos, windowPosition, false);
    }
    internal void ShowAt(Control source, Rectangle anchor, bool above)
    {
        var point = StripMenuButton.MenuLocation(anchor, above, Size, popupArea);
        Show(source, source.PointToClient(point));
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct ScrollInfo
    {
        internal int Size, Mask, Min, Max, Page, Pos, TrackPos;
    }
    private const int ScrollControl = 2, Position = 4, RangePagePosition = 7, TrackPosition = 16;
    [DllImport("user32.dll")] private static extern int SetScrollInfo(IntPtr window, int bar, ref ScrollInfo info, bool redraw);
    [DllImport("user32.dll")] private static extern bool GetScrollInfo(IntPtr window, int bar, ref ScrollInfo info);
    [DllImport("user32.dll")] private static extern int GetSystemMetricsForDpi(int index, uint dpi);
    [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int width, int height, uint flags);
    [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr window, int command);
    private int BarWidth { get { return GetSystemMetricsForDpi(2, ((TabRenderer)Renderer).Dpi); } } // SM_CXVSCROLL
    internal IntPtr ScrollBarHandle { get { return scrollBar.Handle; } }

    private void SyncScrollBar()
    {
        if (!IsHandleCreated || widthLimit == 0 || scrollBar == null) return;
        if (MaximumOffset == 0)
        {
            if (scrollBar.Handle != IntPtr.Zero) ShowWindow(scrollBar.Handle, 0);
            scrollBar.HideFace();
            return;
        }
        if (scrollBar.Handle == IntPtr.Zero)
        {
            // Keep the bar inside the menu's client area. A nonclient scrollbar click is
            // treated as an outside click by the WinForms menu loop before Windows can track it.
            scrollBar.CreateHandle(new CreateParams { ClassName = "SCROLLBAR", Caption = "Scroll list",
                X = ClientSize.Width - Padding.Right - BarWidth, Y = BodyTop, Width = BarWidth, Height = ViewHeight,
                Parent = Handle, Style = 0x44000001 }); // WS_CHILD | WS_CLIPSIBLINGS | SBS_VERT
            scrollBar.SetPalette((TabRenderer)Renderer);
        }
        var info = new ScrollInfo { Size = Marshal.SizeOf(typeof(ScrollInfo)), Mask = RangePagePosition,
            Max = Math.Max(0, BodyHeight - 1), Page = ViewHeight, Pos = offset };
        SetScrollInfo(scrollBar.Handle, ScrollControl, ref info, true);
        SetWindowPos(scrollBar.Handle, IntPtr.Zero, ClientSize.Width - Padding.Right - BarWidth, BodyTop,
            BarWidth, ViewHeight, 0x0050); // SWP_NOACTIVATE | SWP_SHOWWINDOW
        scrollBar.PlaceFace(Handle, ClientSize.Width - Padding.Right - BarWidth, BodyTop, BarWidth, ViewHeight);
    }
    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        UpdateOutline();
        SyncScrollBar();
    }
    protected override void OnHandleDestroyed(EventArgs e)
    {
        if (corners != null) corners.Dispose();
        if (scrollBar != null && scrollBar.Handle != IntPtr.Zero)
        {
            scrollBar.HideFace();
            scrollBar.DestroyHandle();
        }
        base.OnHandleDestroyed(e);
    }
    protected override void WndProc(ref Message m)
    {
        if (m.Msg == 0x0046 && !popupArea.IsEmpty) FitToAnchorArea(m.LParam); // WM_WINDOWPOSCHANGING
        // A printed menu omits its separate edge window. Include the same outline
        // after Windows has painted the client and any requested child controls.
        if ((m.Msg == 0x0318 || (m.Msg == 0x0317 && (m.LParam.ToInt64() & 4) != 0)) && // WM_PRINTCLIENT or WM_PRINT + PRF_CLIENT
            !printing && m.WParam != IntPtr.Zero && Renderer is TabRenderer)
        {
            printing = true;
            try
            {
                base.WndProc(ref m);
                using (var graphics = Graphics.FromHdc(m.WParam))
                    PickerCorners.PaintBorder(graphics, ClientRectangle, (TabRenderer)Renderer);
            }
            finally { printing = false; }
            return;
        }
        if (m.Msg == 0x0115 && scrollBar != null && m.LParam == scrollBar.Handle && MaximumOffset > 0) // WM_VSCROLL
        {
            switch ((int)m.WParam.ToInt64() & 0xffff)
            {
                case 0: ScrollTo(offset - LineHeight); break;
                case 1: ScrollTo(offset + LineHeight); break;
                case 2: ScrollTo(offset - ViewHeight); break;
                case 3: ScrollTo(offset + ViewHeight); break;
                case 4: case 5:
                    var info = new ScrollInfo { Size = Marshal.SizeOf(typeof(ScrollInfo)), Mask = TrackPosition };
                    if (GetScrollInfo(scrollBar.Handle, ScrollControl, ref info)) ScrollTo(info.TrackPos);
                    break;
                case 6: ScrollTo(0); break;
                case 7: ScrollTo(MaximumOffset); break;
            }
            return;
        }
        base.WndProc(ref m);
        // Windows may reorder a cascading popup without changing its screen location.
        if (m.Msg == 0x0047 && Visible && corners != null && corners.Handle != IntPtr.Zero) // WM_WINDOWPOSCHANGED
            corners.Align(this);
    }
}
