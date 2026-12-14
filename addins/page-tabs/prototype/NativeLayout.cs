using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Text;

internal sealed class OneNoteFrameOwner : System.Windows.Forms.IWin32Window
{
    public IntPtr Handle { get; private set; }
    internal OneNoteFrameOwner(IntPtr frame) { Handle = frame; }
}

// Experimental native window classes observed in OneNote build 16.0.20715.20004.
internal sealed partial class NativeLayout : IDisposable
{
    internal readonly IntPtr Frame;
    internal readonly IntPtr Document;
    internal readonly IntPtr Ribbon;
    private readonly IntPtr knownRow, knownWorkspace;
    private IntPtr landmark;
    private readonly HostChrome chrome;
    private bool foreground;
    internal void InvalidateAppearance() { chrome.InvalidateAppearance(); }
    internal IntPtr NavigationHeader { get; private set; }
    internal IntPtr PinnedNavigationPane { get; private set; }
    internal bool VerticalTabs { get; private set; }
    internal string WaitReason { get; private set; }
    internal HostChrome Appearance(bool force = false, bool editorVisible = true)
    {
        bool active = GetForegroundWindow() == Frame;
        bool editor = editorVisible && GetParent(Document) == Frame;
        var navigation = editor && GetParent(NavigationHeader) == Document ? NavigationHeader : IntPtr.Zero;
        var pinnedPane = editor && GetParent(PinnedNavigationPane) == Document ? PinnedNavigationPane : IntPtr.Zero;
        var ribbon = (HidingSectionTabs || navigation == IntPtr.Zero) && GetParent(Ribbon) == Frame ? Ribbon : IntPtr.Zero;
        chrome.Update(navigation, Dpi, force || active != foreground, VerticalTabs, pinnedPane, ribbon);
        foreground = active;
        return chrome;
    }
    private Rectangle original, applied, editorSlot;
    private Size reservedClientSize;
    private IntPtr filePane;
    private Rectangle fileFull, fileReduced;
    internal bool HasReservation { get { return !applied.IsEmpty; } }
    internal bool HidingSectionTabs { get { return !wantNativeTabs; } }
    internal bool AtBottom { get; private set; }
    internal Rectangle RowBounds { get; private set; }
    internal Rectangle PreviewRowBounds { get; private set; }
    internal Rectangle PreviewSectionHeaderBounds { get; private set; }
    internal IntPtr StripWindow;
    internal IntPtr PageCanvas
    {
        get
        {
            IntPtr result = IntPtr.Zero;
            foreach (var workspace in Children(Document, "OneNote::CWorkspace"))
                foreach (var canvas in Children(workspace, "OneNote::DocumentCanvas"))
                {
                    if (result != IntPtr.Zero) return IntPtr.Zero;
                    result = canvas;
                }
            return result;
        }
    }
    internal bool ShowCaptions = true;
    internal Func<int, uint, bool, int> ExtraCaptionHeight;
    private int StripHeight(int width, bool bottom)
    {
        return HostChrome.StripHeight(Dpi, ShowCaptions, bottom) +
            (ShowCaptions && ExtraCaptionHeight != null ? ExtraCaptionHeight(width, Dpi, bottom) : 0);
    }

    internal NativeLayout(IntPtr frame, IntPtr document, IntPtr ribbon, IntPtr navigationRow = default(IntPtr),
        IntPtr workspace = default(IntPtr), Func<OfficeThemePreference> readTheme = null)
    {
        Frame = frame;
        Document = document;
        Ribbon = ribbon;
        knownRow = landmark = navigationRow;
        knownWorkspace = workspace;
        chrome = new HostChrome(readTheme);
    }

    private static IEnumerable<IntPtr> EditorFrames(int hostPid)
    {
        foreach (IntPtr frame in Children(IntPtr.Zero, "Framework::CFrame"))
        {
            if (hostPid != 0)
            {
                uint pid;
                GetWindowThreadProcessId(frame, out pid);
                if (pid != hostPid) continue;
            }
            if (!LiveFloatieWindow.IsLive(frame)) yield return frame;
        }
    }

    // Do not use Discover for the supervisor. An attached strip already occupies
    // the space between the ribbon and document, and minimized editors keep it.
    internal static Dictionary<IntPtr, int> FindEditorFrames(ICollection<IntPtr> attached)
    {
        var result = new Dictionary<IntPtr, int>();
        foreach (var frame in EditorFrames(0))
        {
            uint pid;
            // Keep the worker pinned while Office rebuilds the document inside its frame.
            if ((attached.Contains(frame) || FindWindowEx(frame, IntPtr.Zero, "OneNote::MainWindow", null) != IntPtr.Zero) &&
                GetWindowThreadProcessId(frame, out pid) != 0) result[frame] = (int)pid;
        }
        return result;
    }

    internal static List<NativeLayout> Discover(bool requireMatch = true, int hostPid = 0, IntPtr requested = default(IntPtr))
    {
        var result = new List<NativeLayout>();
        var observed = new List<string>();
        foreach (var frame in EditorFrames(hostPid))
        {
            if (requested != IntPtr.Zero && frame != requested) continue;
            if (IsIconic(frame) || !IsWindowEnabled(frame)) { observed.Add("Frame " + frame + " minimized or modal"); continue; }
            MatchDpi(frame);
            observed.Add("Frame " + frame + " at " + GetDpiForWindow(frame) + " DPI");
            foreach (IntPtr doc in Children(frame, "OneNote::MainWindow"))
            {
                Rectangle body = Bounds(doc, frame);
                observed.Add("document " + body);
                foreach (IntPtr dock in Children(frame, "MsoCommandBarDock"))
                {
                    Rectangle top = Bounds(dock, frame);
                    observed.Add("ribbon dock " + top);
                    if (top.Height <= 0 || top.Bottom != body.Top || !OverlapsHorizontally(top, body)) continue;
                    var layout = new NativeLayout(frame, doc, dock);
                    if (layout.SelectLandmark(body)) result.Add(layout);
                }
            }
        }
        if (requireMatch && result.Count == 0) throw new InvalidOperationException(observed.Count == 0
            ? "Native discovery found no visible Framework::CFrame windows on this desktop."
            : "Native discovery found no adjacent ribbon and document with reachable navigation or page editor. Observed: " + String.Join("; ", observed));
        return result;
    }

    internal static IntPtr RootOf(IntPtr handle)
    {
        const uint root = 2; // GA_ROOT follows parents, never owners of other top-level windows.
        return GetAncestor(handle, root);
    }

    internal static void MatchDpi(IntPtr frame)
    {
        if (SetThreadDpiAwarenessContext(GetWindowDpiAwarenessContext(frame)) == IntPtr.Zero)
            throw new Win32Exception(Marshal.GetLastWin32Error(), "Could not match the host's DPI context.");
    }

    internal Rectangle DocumentBounds { get { return Bounds(Document, Frame); } }
    internal Rectangle LandmarkBounds { get { return Bounds(landmark, Frame); } }
    internal Rectangle RibbonBounds { get { return Bounds(Ribbon, Frame); } }
    internal Rectangle RibbonFaceBounds { get { return chrome.RibbonFace(Ribbon, RibbonBounds, Dpi); } }
    private static bool OverlapsHorizontally(Rectangle a, Rectangle b) { return Math.Max(a.Left, b.Left) < Math.Min(a.Right, b.Right); }
    internal Rectangle ClientBounds
    {
        get
        {
            RECT r;
            if (!GetClientRect(Frame, out r)) throw new Win32Exception(Marshal.GetLastWin32Error());
            return Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom);
        }
    }
    internal static Rectangle ClientScreenBounds(IntPtr frame)
    {
        RECT r;
        if (!GetClientRect(frame, out r)) return Rectangle.Empty;
        var origin = Point.Empty;
        MapWindowPoints(frame, IntPtr.Zero, ref origin, 1);
        return new Rectangle(origin.X, origin.Y, r.Right - r.Left, r.Bottom - r.Top);
    }
    internal bool StillReserved(Rectangle slot)
    {
        if (!Alive || slot.IsEmpty || DocumentBounds != PhysicalDocument(applied) || !SelectLandmark(DocumentBounds)) return false;
        if (AtBottom)
        {
            var ribbon = RibbonFaceBounds;
            return slot.Left == ribbon.Left && slot.Right == ribbon.Right && slot.Bottom == ClientBounds.Bottom &&
                slot.Top == applied.Bottom && applied.Top == ribbon.Bottom;
        }
        return slot.Left == applied.Left && slot.Width == applied.Width && slot.Top == RibbonBounds.Bottom && slot.Bottom == applied.Top;
    }
    private uint lastFrameDpi = 96;
    internal uint Dpi
    {
        get
        {
            // WinForms can do a final layout after OneNote destroys the frame.
            // GetDpiForWindow then returns zero. Keep the last usable measurements.
            uint dpi = GetDpiForWindow(Frame);
            if (dpi != 0) lastFrameDpi = dpi;
            return lastFrameDpi;
        }
    }
    internal void CheckHitTargets(IntPtr strip, Rectangle slot)
    {
        // Inspect child stacking inside the host, even when another app is in front.
        Rectangle target = LandmarkBounds;
        var ribbon = RibbonBounds;
        CheckRow(ribbon, ribbon.Bottom - 1, Ribbon, "ribbon");
        if (strip != IntPtr.Zero)
        {
            CheckRow(slot, slot.Top + slot.Height / 2, strip, "tab strip");
            if (AtBottom) CheckRow(applied, slot.Top - 1, Document, "document above bottom strip");
        }
        bool editor = VerticalTabs || hiddenTabs != null;
        foreach (var point in SamplePoints(target, editor, Dpi))
        {
            string name = editor ? "page editor" : "navigation";
            CheckChildAt(Frame, point, Document, "document at " + name);
            var local = point;
            MapWindowPoints(Frame, Document, ref local, 1);
            CheckChildAt(Document, local, landmark, name);
        }
    }
    private void CheckRow(Rectangle span, int y, IntPtr expected, string row)
    {
        foreach (int x in new[] { span.Left + span.Width / 10, span.Left + span.Width / 2, span.Right - 1 - span.Width / 10 })
            CheckChildAt(Frame, new Point(x, y), expected, row);
    }
    private static void CheckChildAt(IntPtr parent, Point p, IntPtr expected, string row)
    {
        const uint skipHiddenDisabledTransparent = 7;
        IntPtr hit = ChildWindowFromPointEx(parent, p, skipHiddenDisabledTransparent);
        if (hit != expected)
            throw new InvalidOperationException(String.Format("Hit test for {0} at ({1},{2}) in parent {3} reached {4}, expected {5}.",
                row, p.X, p.Y, parent, hit, expected));
    }
    internal bool Alive { get { return IsWindow(Frame) && GetParent(Document) == Frame && GetParent(Ribbon) == Frame; } }
    internal bool FrameEnabled { get { return IsWindowEnabled(Frame); } }
    internal bool FrameVisible { get { return IsWindowVisible(Frame); } }
    internal bool ReadyForAutomation
    {
        get { return Alive && FrameVisible && FrameEnabled && !IsIconic(Frame) &&
            IsWindowVisible(Document) && IsWindowVisible(Ribbon); }
    }
    internal bool DocumentDisplaced
    {
        get
        {
            if (!HasReservation || GetParent(Document) != Frame) return false;
            try { return DocumentBounds != PhysicalDocument(applied); }
            catch (Win32Exception) { return false; }
        }
    }

    // Backstage can put a frame-sized child in front of the page. Make physical space
    // at its edge, and give that space back only if our dimensions are still in effect.
    internal void ReleaseFilePane()
    {
        if (filePane != IntPtr.Zero && GetParent(filePane) == Frame && Bounds(filePane, Frame) == fileReduced)
            Move(filePane, fileFull);
        filePane = IntPtr.Zero;
    }

    internal bool HasFilePane { get { return filePane != IntPtr.Zero; } }
    internal bool HoldFileRow(out Rectangle row, out Rectangle slot, bool paneOnly = false)
    {
        row = slot = Rectangle.Empty;
        if (!IsWindow(Frame) || applied.IsEmpty || editorSlot.IsEmpty) return false;
        var client = ClientBounds;
        var editor = Rectangle.Intersect(original, client);
        if (editor.IsEmpty) return false;
        var mid = new Point(editor.Left + editor.Width / 2, editor.Top + editor.Height / 2);
        // Include disabled children: Options owns input while this frame is dimmed.
        var front = ChildWindowFromPointEx(Frame, mid, 5);
        if (filePane != IntPtr.Zero && front != filePane) ReleaseFilePane();
        if (front != Document && FrameEnabled && HasClass(front, "OneNote::MainWindow"))
        {
            ReleaseFilePane();
            return false; // An ordinary replacement editor must go through discovery and COM binding.
        }
        int height = StripHeight(editorSlot.Width, AtBottom);
        var pane = front != IntPtr.Zero && front != Frame ? Bounds(front, Frame) : Rectangle.Empty;
        var full = front == filePane && pane == fileReduced ? fileFull : pane;
        int inset = HostChrome.Px(12, Dpi);
        bool replacesPage = front != Document || (!IsWindowVisible(Ribbon) && full.Top < original.Top);
        bool coversEditor = front != Frame && front != StripWindow && replacesPage &&
            full.Left <= editor.Left + inset && full.Right >= editor.Right - inset && full.Top <= editor.Top + inset &&
            full.Bottom >= editor.Bottom - inset && full.Height >= height + 2 * HostChrome.StripHeight(Dpi, ShowCaptions, AtBottom);
        if (coversEditor)
        {
            ReleaseTabGeometry();
            var reduced = full;
            reduced.Height -= height;
            if (!AtBottom) reduced.Y += height;
            row = Rectangle.Intersect(client, new Rectangle(full.Left, AtBottom ? reduced.Bottom : full.Top, full.Width, height));
            slot = Rectangle.Intersect(row, Rectangle.FromLTRB(editorSlot.Left, row.Top, editorSlot.Right, row.Bottom));
            if (row.Height != height || slot.Width < 120) return false;
            if (pane != reduced) Move(front, reduced);
            filePane = front; fileFull = full; fileReduced = reduced;
            return Bounds(front, Frame) == reduced;
        }
        ReleaseFilePane();
        if (paneOnly) return false;
        if (!FrameEnabled) ReleaseTabGeometry();
        // The dialog may leave the original editor visible, or hide its navigation.
        // Keep its reserved row even when OneNote has just laid the full document out again.
        bool ownsDocument = GetParent(Document) == Frame;
        var body = ownsDocument ? LogicalDocument(DocumentBounds) : Rectangle.Empty;
        if (ownsDocument && body != applied && body != original)
        {
            // Windows may resize the owner as the modal dialog opens (for example at a new DPI).
            // Recompute the slot from this frame instead of discarding both old rectangles.
            if (FrameEnabled || !Alive) return false;
            slot = Reserve(true, resizing: true, modal: true);
            if (slot.IsEmpty) return false;
            row = RowBounds;
            return true;
        }
        if (!client.Contains(editorSlot) || FreeBottom(editorSlot) < editorSlot.Bottom) return false;
        if (ownsDocument && body != applied && !PlaceDocument(applied)) return false;
        row = RowBounds;
        slot = editorSlot;
        return true;
    }

    private static IEnumerable<Point> SamplePoints(Rectangle area, bool editor, uint dpi)
    {
        int y = area.Top + (editor ? Math.Min(area.Height / 2, HostChrome.Px(24, dpi)) : area.Height / 2);
        yield return new Point(area.Left + area.Width / 10, y);
        yield return new Point(area.Left + area.Width / 2, y);
        yield return new Point(area.Right - 1 - area.Width / 10, y);
    }

    private bool TryUseLandmark(IntPtr child, Rectangle area, bool editor, uint dpi)
    {
        foreach (var point in SamplePoints(area, editor, dpi))
        {
            // During a resize or dock change our existing strip can still occupy the old slot.
            var hit = ChildWindowFromPointEx(Frame, point, 7);
            if (hit != Document && (StripWindow == IntPtr.Zero || hit != StripWindow)) return false;
            var local = point;
            MapWindowPoints(Frame, Document, ref local, 1);
            if (NativeTabChildAt(local) != child) return false;
        }
        VerticalTabs = editor;
        landmark = child;
        return true;
    }

    private bool SelectLandmark(Rectangle body)
    {
        if (hiddenTabs != null)
        {
            if (KeepHiddenLandmark(body)) return true;
            ReleaseTabGeometry(hostChanged: true);
            // Releasing a projection also restores the document's native coordinate system.
            body = DocumentBounds;
        }
        uint dpi = Dpi;
        var rows = knownRow == IntPtr.Zero ? Children(Document, "OneNote::NavigationUI") : new[] { knownRow };
        int rowBottom = body.Top;
        NavigationHeader = IntPtr.Zero;
        PinnedNavigationPane = IntPtr.Zero;
        foreach (var row in rows)
        {
            if (!IsWindowVisible(row) || GetParent(row) != Document) continue;
            var area = Bounds(row, Frame);
            if (area.Top != body.Top || area.Left < body.Left ||
                area.Height < 12 || area.Height > dpi || area.Height >= body.Height) continue;
            // In vertical view the editor can cover most of this row, leaving its notebook header at the left.
            if (area.Left == body.Left && NativeTabChildAt(new Point(HostChrome.Px(6, dpi), HostChrome.Px(6, dpi))) == row)
                NavigationHeader = row;
            if (area.Right != body.Right || area.Width < HostChrome.Px(48, dpi)) continue;
            rowBottom = Math.Max(rowBottom, area.Bottom);
            IntPtr pane = IntPtr.Zero;
            if (area.Left > body.Left)
            {
                // Pinning the notebook list gives it a separate NavigationUI sibling.
                // Only accept the shortened section row when that pane accounts for the missing width.
                pane = NativeTabChildAt(new Point((area.Left - body.Left) / 2, area.Height / 2));
                if (GetParent(pane) != Document || !HasClass(pane, WindowClass(row))) continue;
                Rectangle sidebar = Bounds(pane, Frame);
                if (sidebar.Left != body.Left || sidebar.Top != body.Top || sidebar.Right != area.Left || sidebar.Bottom <= area.Bottom) continue;
            }
            if (TryUseLandmark(row, area, false, dpi))
            {
                NavigationHeader = row;
                PinnedNavigationPane = pane;
                return true;
            }
        }
        // Vertical Tabs can leave a full-width navigation HWND behind the actual panes.
        // Only use the page workspace when it occupies that upper band and receives the hits.
        var workspace = knownWorkspace != IntPtr.Zero ? knownWorkspace : FindWindowEx(Document, IntPtr.Zero, "OneNote::CWorkspace", null);
        if (!IsWindowVisible(workspace) || GetParent(workspace) != Document ||
            (knownWorkspace == IntPtr.Zero && !IsWindowVisible(FindWindowEx(workspace, IntPtr.Zero, "OneNote::DocumentCanvas", null)))) return false;
        var editor = Rectangle.Intersect(body, Bounds(workspace, Frame));
        return editor.Width >= HostChrome.Px(48, dpi) && editor.Height >= HostChrome.Px(48, dpi) &&
            editor.Top - body.Top <= dpi && (rowBottom == body.Top || editor.Top < rowBottom) &&
            TryUseLandmark(workspace, editor, true, dpi);
    }

    // While the border is moving, follow it with our own windows. Resizing OneNote's
    // document here would synchronously trigger a second page layout on each mouse move.
    internal Rectangle PreviewResize(Size client)
    {
        PreviewRowBounds = PreviewSectionHeaderBounds = Rectangle.Empty;
        if (!HasReservation || editorSlot.IsEmpty || reservedClientSize.IsEmpty) return Rectangle.Empty;
        int widthChange = client.Width - reservedClientSize.Width;
        int top = RibbonBounds.Bottom;
        // Keep the committed shelf height while the editor still owns its old document bounds.
        int height = editorSlot.Height;
        if (client.Height - top < height + 2 * HostChrome.StripHeight(Dpi, ShowCaptions, AtBottom) ||
            editorSlot.Width + widthChange < 120) return Rectangle.Empty;
        int y = AtBottom ? client.Height - height : top;
        PreviewRowBounds = new Rectangle(RowBounds.Left, y, RowBounds.Width + widthChange, height);
        if (ProjectionActive)
        {
            var header = ProjectionHeaderBounds;
            if (!header.IsEmpty && header.Width + widthChange > 0)
                PreviewSectionHeaderBounds = new Rectangle(header.Left, (AtBottom ? top : y + height) + headerTop,
                    header.Width + widthChange, header.Height);
        }
        else if (hiddenTabs != null)
        {
            var header = hiddenTabs.Header;
            if (header.Width + widthChange > 0)
                PreviewSectionHeaderBounds = new Rectangle(applied.Left + header.Left,
                    (AtBottom ? top : y + height) + header.Top, header.Width + widthChange, header.Height);
        }
        return new Rectangle(editorSlot.Left, y, editorSlot.Width + widthChange, height);
    }

    internal Rectangle Reserve(bool waitForEditor = false, bool? atBottom = null, bool resizing = false, bool modal = false)
    {
        // A previously verified editor can briefly hide its children while processing WM_SIZE.
        // Only use that reservation for the same native document and an enabled frame.
        bool follow = resizing && HasReservation;
        if (!Alive || (!FrameEnabled && !modal) || (!follow && (!IsWindowVisible(Ribbon) || !IsWindowVisible(Document))))
            return Unavailable(waitForEditor, "OneNote replaced, disabled or hid a required layout window.");
        if (ProjectionActive && projectionDpi != Dpi) ReleaseTabGeometry(hostChanged: true);
        Rectangle observed = DocumentBounds, body = LogicalDocument(observed), ribbon = RibbonBounds;
        if (body.Top != ribbon.Bottom && (applied.IsEmpty || body.Top != applied.Top))
            return Unavailable(waitForEditor, "Unrecognized host layout. Cannot reserve a row.");
        // OneNote sizes the frame, document and navigation children in separate passes.
        if (!OverlapsHorizontally(ribbon, body) || (!follow && !SelectLandmark(observed)))
            return Unavailable(waitForEditor, "OneNote's navigation row or vertical page editor is hidden, covered or no longer aligned with the ribbon.");
        body = LogicalDocument(DocumentBounds);
        bool bottom = atBottom ?? AtBottom;
        var client = ClientBounds;
        // When the host has already laid out the full document, use its new edge. When our
        // previous bottom reservation is still in effect, put those pixels back before sizing again.
        int fullBottom = body.Bottom;
        if (follow && bottom) fullBottom = client.Bottom;
        else if (AtBottom && !applied.IsEmpty && body.Bottom == applied.Bottom)
            fullBottom = bottom ? client.Bottom : FreeBottom(Rectangle.FromLTRB(body.Left, body.Bottom, body.Right, client.Bottom));
        var full = Rectangle.FromLTRB(body.Left, ribbon.Bottom, body.Right, fullBottom);
        var face = bottom ? chrome.RibbonFace(Ribbon, ribbon, Dpi, !resizing) : ribbon;
        if (follow && bottom) face = Rectangle.Intersect(face, client);
        int height = StripHeight(bottom ? face.Width : full.Width, bottom);
        if (body.Width < 120 || full.Height < height + 2 * HostChrome.StripHeight(Dpi, ShowCaptions, bottom))
            return Unavailable(waitForEditor, "Insufficient usable document space.");
        var slot = bottom ? new Rectangle(face.Left, full.Bottom - height, face.Width, height) :
            new Rectangle(full.Left, full.Top, full.Width, height);
        var row = bottom ? FreeBottomRow(slot, client) : slot;
        if (bottom && (slot.Width < 120 || !client.Contains(slot) || slot.Bottom != client.Bottom || row.IsEmpty))
            return Unavailable(waitForEditor, "OneNote does not have a free bottom row spanning the ribbon.");
        if (follow && !bottom && FreeBottom(slot) != slot.Bottom)
            return Unavailable(waitForEditor, "Another OneNote control occupies the top row during resize.");
        var next = Rectangle.FromLTRB(full.Left, bottom ? full.Top : slot.Bottom, full.Right, bottom ? slot.Top : full.Bottom);
        if (bottom && next.Bottom > body.Bottom && FreeBottom(Rectangle.FromLTRB(body.Left, body.Bottom, body.Right, next.Bottom)) != next.Bottom)
            return Unavailable(waitForEditor, "Another OneNote control occupies the space below the document.");
        if (!PlaceDocument(next))
        {
            // OneNote assigned the document its own shape. Give that shape back to
            // the host and use the ordinary per-pane layout on this document.
            ReleaseTabGeometry(hostChanged: true);
            if (!PlaceDocument(next)) return Unavailable(waitForEditor, "OneNote did not accept the reserved document bounds.");
        }
        original = full;
        applied = next;
        AtBottom = bottom;
        if (follow && !modal && hiddenTabs != null) ReflowHiddenTabs(DocumentBounds);
        if (DocumentBounds != PhysicalDocument(next) || (!follow && !SelectLandmark(DocumentBounds)) || RibbonBounds != ribbon)
            return Unavailable(waitForEditor, "OneNote did not preserve the reserved row.");
        RowBounds = row;
        editorSlot = slot;
        reservedClientSize = client.Size;
        WaitReason = null;
        if ((!wantNativeTabs || !wantPageList) && !follow && !modal && hiddenTabs == null)
            SetNativeNavigationVisible(wantNativeTabs, wantPageList);
        return slot;
    }
    // Extend the background into the free gutters. A native pane can own part of either gutter.
    private Rectangle FreeBottomRow(Rectangle slot, Rectangle client)
    {
        var row = Rectangle.FromLTRB(client.Left, slot.Top, client.Right, slot.Bottom);
        int left = row.Left, right = row.Right;
        foreach (var other in OccupiedFrameBounds())
        {
            if (!other.IntersectsWith(row)) continue;
            if (other.Right <= slot.Left) left = Math.Max(left, other.Right);
            else if (other.Left >= slot.Right) right = Math.Min(right, other.Left);
            else return Rectangle.Empty;
        }
        return Rectangle.FromLTRB(left, row.Top, right, row.Bottom);
    }
    internal void KeepStripVisible(Rectangle slot)
    {
        // A host layout pass may have hidden our HWND or raised its document over the strip.
        var hit = ChildWindowFromPointEx(Frame, new Point(slot.Left + slot.Width / 2, slot.Top + slot.Height / 2), 7);
        if (IsWindowVisible(StripWindow) && hit == StripWindow) return;
        if (hit != Document && hit != Frame && hit != StripWindow) return;
        ShowStripWithoutActivating();
    }
    internal bool FileRowIsVisible(Rectangle slot)
    {
        var hit = ChildWindowFromPointEx(Frame, new Point(slot.Left + slot.Width / 2, slot.Top + slot.Height / 2), 5);
        return IsWindowVisible(StripWindow) && hit == StripWindow;
    }
    internal void ShowStripWithoutActivating()
    {
        const uint showWithoutMovingOrActivating = 0x0040 | 0x0001 | 0x0002 | 0x0010;
        if (!SetWindowPos(StripWindow, IntPtr.Zero, 0, 0, 0, 0, showWithoutMovingOrActivating))
            throw new Win32Exception(Marshal.GetLastWin32Error());
    }
    private int FreeBottom(Rectangle band)
    {
        int limit = band.Bottom;
        if (band.Height <= 0) return limit;
        foreach (var other in OccupiedFrameBounds())
            if (other.IntersectsWith(band)) limit = Math.Min(limit, Math.Max(band.Top, other.Top));
        return limit;
    }
    private IEnumerable<Rectangle> OccupiedFrameBounds()
    {
        foreach (IntPtr child in Children(Frame, null))
        {
            if (child == Document || child == StripWindow || child == SectionHeaderWindow) continue;
            // OneNote's disabled DropShadow straddles the lower ribbon edge, including
            // the first pixels of our top slot. It is chrome, not an occupied control.
            if (!IsWindowEnabled(child) && HasClass(child, "DropShadow")) continue;
            var other = Bounds(child, Frame);
            if (other.Width > 0 && other.Height > 0) yield return other;
        }
    }
    private static string WindowClass(IntPtr child)
    {
        var name = new StringBuilder(64);
        return GetClassName(child, name, name.Capacity) > 0 ? name.ToString() : null;
    }
    private static bool HasClass(IntPtr child, string expected) { return expected != null && WindowClass(child) == expected; }
    private Rectangle Unavailable(bool waitForEditor, string reason)
    {
        WaitReason = reason;
        if (waitForEditor) return Rectangle.Empty;
        throw new InvalidOperationException(reason);
    }
    internal void ReleaseForDialog()
    {
        ReleaseTabGeometry();
        if (applied.IsEmpty || !Alive || DocumentBounds != applied) return;
        var restore = original;
        if (AtBottom) restore.Height = RestoreBottom(applied) - restore.Top;
        Move(Document, restore);
        applied = Rectangle.Empty;
    }
    private int RestoreBottom(Rectangle body)
    {
        return FreeBottom(Rectangle.FromLTRB(body.Left, body.Bottom, body.Right, Math.Min(original.Bottom, ClientBounds.Bottom)));
    }

    public void Dispose()
    {
        ExceptionDispatchInfo failure = null;
        RestoreWindowState(Document, Frame, delegate { ReleaseTabGeometry(); }, ref failure);
        RestoreWindowState(Document, Frame, delegate { notebookCollapse.Restore(Document, finalAttempt: true); }, ref failure);
        RestoreWindowState(filePane, Frame, ReleaseFilePane, ref failure);
        RestoreWindowState(Document, Frame, ReleaseDocumentReservation, ref failure);
        if (failure != null) failure.Throw();
    }

    // Office can destroy any one of these windows between the ownership check
    // and the native call. Always finish restoring the other surviving surfaces.
    private static void RestoreWindowState(IntPtr window, IntPtr parent, Action restore, ref ExceptionDispatchInfo failure)
    {
        try { restore(); }
        catch (Exception error)
        {
            if (error is Win32Exception && (!IsWindow(parent) || GetParent(window) != parent)) return;
            if (failure == null) failure = ExceptionDispatchInfo.Capture(error);
        }
    }

    private void ReleaseDocumentReservation()
    {
        if (!applied.IsEmpty && IsWindow(Frame) && GetParent(Document) == Frame)
        {
            Rectangle body = DocumentBounds;
            // Only release a strip we still own. Preserve any intervening host resize.
            if (AtBottom && body.Bottom == applied.Bottom)
                Move(Document, Rectangle.FromLTRB(body.Left, body.Top, body.Right, RestoreBottom(body)));
            else if (!AtBottom && body.Top == applied.Top)
            {
                int top = GetParent(Ribbon) == Frame ? RibbonBounds.Bottom : original.Top;
                if (top < body.Bottom) Move(Document, Rectangle.FromLTRB(body.Left, top, body.Right, body.Bottom));
            }
        }
        applied = Rectangle.Empty;
    }

    internal static Rectangle Bounds(IntPtr handle, IntPtr parent)
    {
        RECT rect;
        if (!GetWindowRect(handle, out rect)) throw new Win32Exception(Marshal.GetLastWin32Error());
        Point p = new Point(rect.Left, rect.Top);
        if (!ScreenToClient(parent, ref p)) throw new Win32Exception(Marshal.GetLastWin32Error());
        return new Rectangle(p.X, p.Y, rect.Right - rect.Left, rect.Bottom - rect.Top);
    }

    internal static void Move(IntPtr handle, Rectangle box)
    {
        if (!SetWindowPos(handle, IntPtr.Zero, box.X, box.Y, box.Width, box.Height, 0x0014))
        {
            var error = new Win32Exception(Marshal.GetLastWin32Error());
            throw new Win32Exception(error.NativeErrorCode, "Could not move window " + handle + " to " + box + ". " + error.Message);
        }
    }

    internal static void RepaintChildren(IntPtr host, Rectangle area)
    {
        var bounds = new RECT { Left = area.Left, Top = area.Top, Right = area.Right, Bottom = area.Bottom };
        // Invalidate and paint all intersecting child windows in this frame of the drag animation.
        const uint invalidate = 0x0001, erase = 0x0004, allChildren = 0x0080, updateNow = 0x0100;
        RedrawWindow(host, ref bounds, IntPtr.Zero, invalidate | erase | allChildren | updateNow);
    }

    private static IEnumerable<IntPtr> Children(IntPtr parent, string className)
    {
        IntPtr child = IntPtr.Zero;
        while ((child = FindWindowEx(parent, child, className, null)) != IntPtr.Zero)
            if (IsWindowVisible(child)) yield return child;
    }

    [StructLayout(LayoutKind.Sequential)] private struct RECT { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] private static extern bool RedrawWindow(IntPtr handle, ref RECT bounds, IntPtr region, uint flags);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern int GetClassName(IntPtr window, StringBuilder name, int capacity);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string name, string title);
    [DllImport("user32.dll", SetLastError=true)] private static extern bool GetWindowRect(IntPtr window, out RECT bounds);
    [DllImport("user32.dll", SetLastError=true)] private static extern bool GetClientRect(IntPtr window, out RECT bounds);
    [DllImport("user32.dll", SetLastError=true)] private static extern bool ScreenToClient(IntPtr window, ref Point point);
    [DllImport("user32.dll", SetLastError=true)] private static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int width, int height, uint flags);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] private static extern bool IsWindowEnabled(IntPtr window);
    [DllImport("user32.dll")] internal static extern bool IsWindow(IntPtr window);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
    [DllImport("user32.dll")] internal static extern bool IsIconic(IntPtr window);
    [DllImport("user32.dll")] internal static extern IntPtr GetParent(IntPtr window);
    [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr window, uint flags);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern IntPtr ChildWindowFromPointEx(IntPtr parent, Point point, uint flags);
    [DllImport("user32.dll")] private static extern int MapWindowPoints(IntPtr from, IntPtr to, ref Point point, uint count);
    [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr window);
    [DllImport("user32.dll")] private static extern IntPtr GetWindowDpiAwarenessContext(IntPtr window);
    [DllImport("user32.dll", SetLastError=true)] private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
}
