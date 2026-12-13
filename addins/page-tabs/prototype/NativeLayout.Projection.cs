using System;
using System.Drawing;
using System.Runtime.InteropServices;

internal sealed partial class NativeLayout
{
    internal bool ProjectionActive { get { return projectionDpi != 0; } }
    private uint projectionDpi;
    private Point projectionOffset;
    private int projectionRight;
    private int headerLeft, headerRight, headerTop, headerHeight, projectedSidebarWidth;
    private IntPtr documentMask, readMask;
    private Rectangle maskBody, maskSide;

    internal Rectangle LogicalDocumentBounds { get { return applied; } }
    private Rectangle ProjectionHeaderBounds
    {
        get
        {
            return !ProjectionActive || applied.IsEmpty || headerHeight == 0 ? Rectangle.Empty :
                Rectangle.FromLTRB(applied.Left + headerLeft, applied.Top + headerTop,
                    applied.Right - headerRight, applied.Top + headerTop + headerHeight);
        }
    }

    // Office is free to lay out the editor and page list at their native coordinates.
    // Move their common parent so those coordinates land inside the reserved viewport.
    // For a hidden page list the parent grows by that column's width. Office
    // then anchors the canvas, scrollbar and page commands to the same edge.
    private Rectangle PhysicalDocument(Rectangle logical)
    {
        if (!ProjectionActive) return logical;
        return Rectangle.FromLTRB(logical.Left + projectionOffset.X, logical.Top + projectionOffset.Y,
            logical.Right + projectionRight, logical.Bottom);
    }

    private Rectangle LogicalDocument(Rectangle observed)
    {
        if (!ProjectionActive) return observed;
        var expected = PhysicalDocument(applied);
        return Rectangle.FromLTRB(observed.Left == expected.Left ? applied.Left : observed.Left,
            observed.Top == expected.Top ? applied.Top : observed.Top,
            observed.Right == expected.Right ? applied.Right : observed.Right, observed.Bottom);
    }

    private bool InstallTabProjection(int offsetLeft, int offsetTop, Rectangle headerInLogicalDocument, int sidebarWidth, int rightExtension)
    {
        if (applied.IsEmpty || offsetLeft > 0 || rightExtension < 0 ||
            headerInLogicalDocument.Left < 0 || headerInLogicalDocument.Right > applied.Width) return false;
        // A document with its own custom region must keep that geometry and hit area.
        if (!ProjectionActive)
        {
            RECT box;
            if (GetWindowRgnBox(Document, out box) != 0) return false;
        }
        projectionOffset = new Point(offsetLeft, offsetTop);
        projectionRight = rightExtension;
        headerLeft = headerInLogicalDocument.Left;
        headerRight = applied.Width - headerInLogicalDocument.Right;
        headerTop = headerInLogicalDocument.Top;
        headerHeight = headerInLogicalDocument.Height;
        projectedSidebarWidth = sidebarWidth;
        projectionDpi = Dpi;
        bool installed = false;
        try { return installed = PlaceDocument(applied); }
        finally { if (!installed) ReleaseTabProjection(); }
    }

    private bool PlaceDocument(Rectangle logical)
    {
        var physical = PhysicalDocument(logical);
        if (ProjectionActive)
        {
            // Crop on the native parent, before moving it. The Office tab row can
            // change its own window region and still cannot draw into this space.
            int x = Math.Max(0, -projectionOffset.X);
            int y = Math.Max(0, headerTop + headerHeight - projectionOffset.Y);
            var body = Rectangle.FromLTRB(x, y, physical.Width - projectionRight, physical.Height);
            // A pinned notebook pane or a separate app rail starts above the
            // page header. Only that verified left lane keeps its full hit area.
            var side = projectedSidebarWidth > 0 ?
                Rectangle.FromLTRB(x, Math.Max(0, -projectionOffset.Y), x + projectedSidebarWidth, y) : Rectangle.Empty;
            if (body.Width <= 0 || body.Height <= 0 || !SetDocumentMask(body, side)) return false;
        }
        if (DocumentBounds != physical) Move(Document, physical);
        return true;
    }

    private static IntPtr RectRegion(Rectangle r) { return CreateRectRgn(r.Left, r.Top, r.Right, r.Bottom); }
    private bool SetDocumentMask(Rectangle body, Rectangle side)
    {
        if (readMask == IntPtr.Zero) readMask = RectRegion(Rectangle.Empty);
        if (readMask == IntPtr.Zero) return false;
        int kind = GetWindowRgn(Document, readMask);
        bool owns = documentMask != IntPtr.Zero && kind != 0 && EqualRgn(readMask, documentMask);
        if (owns && body == maskBody && side == maskSide) return true;
        if (kind != 0 && !owns) return false;
        IntPtr desired = RectRegion(body), extension = IntPtr.Zero, transfer = IntPtr.Zero;
        try
        {
            if (desired == IntPtr.Zero) return false;
            if (side.Width > 0 && side.Height > 0)
            {
                extension = RectRegion(side);
                if (extension == IntPtr.Zero || CombineRgn(desired, desired, extension, 2) == 0) return false; // OR
            }
            transfer = RectRegion(Rectangle.Empty);
            if (transfer == IntPtr.Zero || CombineRgn(transfer, desired, IntPtr.Zero, 5) == 0 ||
                SetWindowRgn(Document, transfer, true) == 0) return false; // COPY; Windows takes ownership on success
            transfer = IntPtr.Zero;
            FreeMask(ref documentMask);
            documentMask = desired;
            desired = IntPtr.Zero;
            maskBody = body;
            maskSide = side;
            return true;
        }
        finally { FreeMask(ref desired); FreeMask(ref extension); FreeMask(ref transfer); }
    }

    private void ReleaseTabProjection()
    {
        if (!ProjectionActive) return;
        try
        {
            if (GetParent(Document) != Frame) return;
            var observed = DocumentBounds;
            var logical = LogicalDocument(observed);
            if (observed != logical && logical.Width > 0 && logical.Height > 0) Move(Document, logical);
        }
        finally
        {
            if (documentMask != IntPtr.Zero && GetParent(Document) == Frame && GetWindowRgn(Document, readMask) != 0 &&
                EqualRgn(readMask, documentMask)) SetWindowRgn(Document, IntPtr.Zero, true);
            projectionDpi = 0;
            FreeMask(ref documentMask);
            FreeMask(ref readMask);
        }
    }

    private static void FreeMask(ref IntPtr region)
    {
        if (region != IntPtr.Zero) DeleteObject(region);
        region = IntPtr.Zero;
    }
    [DllImport("user32.dll")] private static extern int GetWindowRgnBox(IntPtr window, out RECT box);
    [DllImport("user32.dll")] private static extern int GetWindowRgn(IntPtr window, IntPtr region);
    [DllImport("user32.dll")] private static extern int SetWindowRgn(IntPtr window, IntPtr region, bool redraw);
    [DllImport("gdi32.dll")] private static extern IntPtr CreateRectRgn(int left, int top, int right, int bottom);
    [DllImport("gdi32.dll")] private static extern int CombineRgn(IntPtr result, IntPtr a, IntPtr b, int mode);
    [DllImport("gdi32.dll")] private static extern bool EqualRgn(IntPtr a, IntPtr b);
    [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr region);
}
