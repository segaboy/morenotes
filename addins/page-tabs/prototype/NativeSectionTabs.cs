using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Runtime.ExceptionServices;

internal sealed partial class NativeLayout
{
    private NativeTabLayout hiddenTabs;
    private readonly Dictionary<IntPtr, NativeTabClip> sectionClips = new Dictionary<IntPtr, NativeTabClip>();
    private readonly NativeNotebookCollapse notebookCollapse = new NativeNotebookCollapse();
    internal event Action NativeSidebarChanged
    {
        add { notebookCollapse.StateChanged += value; }
        remove { notebookCollapse.StateChanged -= value; }
    }
    private bool wantNativeTabs = true;
    internal bool SectionTabsUnavailable { get; private set; }
    internal IntPtr SectionHeaderWindow;
    internal Rectangle HiddenSectionHeaderBounds
    {
        get
        {
            if (hiddenTabs == null) return Rectangle.Empty;
            if (ProjectionActive) return ProjectionHeaderBounds;
            var area = hiddenTabs.Header;
            area.Offset(DocumentBounds.Location);
            return area;
        }
    }

    // The accent follows the paper and page list. Its background also covers their
    // narrow native margins, up to the document edge or a separate navigation pane.
    internal Rectangle SectionHeaderBackdropBounds(Rectangle band, bool preview)
    {
        int left = applied.Left + hiddenTabs.HeaderBackdropLeft;
        int right = applied.Right + (preview ? PreviewRowBounds.Width - RowBounds.Width : 0);
        int trim = HostChrome.Px(8, Dpi);
        if (band.Left < left || band.Left - left > trim) left = band.Left;
        if (band.Right > right || right - band.Right > trim) right = band.Right;
        return Rectangle.FromLTRB(left, band.Top, right, band.Bottom);
    }

    internal bool SectionTabWindowDisplaced(IntPtr window)
    {
        return hiddenTabs != null && hiddenTabs.Displaced(window);
    }

    // A child layout replay can arrive between ordinary timer ticks. Repair
    // only an established editor at its last settled size. New layouts, File
    // and modal windows must still pass through the normal reservation path.
    internal bool TryRepairSectionPanes(IntPtr source)
    {
        if (source == IntPtr.Zero || hiddenTabs == null || wantNativeTabs || !Alive || !FrameEnabled || HasFilePane ||
            IsIconic(Frame) || !IsWindowVisible(Ribbon) || !IsWindowVisible(Document)) return false;
        try
        {
            if (ClientBounds.Size != reservedClientSize || DocumentBounds != PhysicalDocument(applied)) return false;
            var middle = new Point(applied.Left + applied.Width / 2, applied.Top + applied.Height / 2);
            if (ChildWindowFromPointEx(Frame, middle, 5) != Document) return false;
            return ProjectionActive ? hiddenTabs.TryRepairProjectedSidebar(source) : hiddenTabs.Maintain();
        }
        catch (Win32Exception) { return false; }
    }

    private IntPtr NativeTabChildAt(Point point)
    {
        var hit = ChildWindowFromPointEx(Document, point, 7);
        if (sectionClips.Count == 0 || hiddenTabs != null) return hit;
        // Hit testing skips an empty window region. During a layout change,
        // measure the original native stack without letting the tabs repaint.
        foreach (var child in Children(Document, null))
        {
            if (child == hit) break;
            NativeTabClip clip;
            if (sectionClips.TryGetValue(child, out clip) && clip.Matches(WindowClass(child)) &&
                IsWindowEnabled(child) && Bounds(child, Document).Contains(point)) return child;
        }
        return hit;
    }

    internal void SetNativeSectionTabsVisible(bool visible)
    {
        if (visible && wantNativeTabs && hiddenTabs == null && sectionClips.Count == 0 && !notebookCollapse.NeedsRestore) return;
        // Reserve has already checked our child geometry on an ordinary Attach.
        if (!visible && !wantNativeTabs && hiddenTabs != null)
        {
            // Office can reopen a hierarchy painted inside a shared HWND
            // without moving a pane. Check its own collapse state on idle
            // attachment ticks; the resize path only moves our strip.
            if (hiddenTabs.FollowsNativeCollapse) notebookCollapse.TryCollapse(Document);
            return;
        }
        wantNativeTabs = visible;
        SectionTabsUnavailable = false;
        try { UpdateNativeTabs(visible); }
        catch (Win32Exception)
        {
            // Office can replace a child between enumeration and measurement.
            ReleaseTabGeometry(hostChanged: !visible);
            SectionTabsUnavailable = !visible;
        }
    }

    private void UpdateNativeTabs(bool visible)
    {
        if (visible)
        {
            ReleaseTabGeometry();
            notebookCollapse.Restore(Document);
            if (Alive && FrameEnabled) SelectLandmark(DocumentBounds);
            return;
        }
        if (!Alive || !HasReservation || !FrameEnabled || HasFilePane || !IsWindowVisible(Document)) return;
        var body = DocumentBounds;
        if (!SelectLandmark(body) || hiddenTabs != null) return;
        if (!VerticalTabs) notebookCollapse.Restore(Document);
        var workspace = knownWorkspace != IntPtr.Zero ? knownWorkspace :
            FindWindowEx(Document, IntPtr.Zero, "OneNote::CWorkspace", null);
        if (workspace == IntPtr.Zero) return;
        var plan = new NativeTabLayout(Document, workspace, VerticalTabs, sectionClips, Dpi);
        var client = new Rectangle(Point.Empty, body.Size);
        bool recognized = VerticalTabs ? PlanVerticalTabs(plan, client, NavigationHeader, workspace) :
            PlanHorizontalTabs(plan, client, landmark, workspace);
        bool collapsed = false;
        if (VerticalTabs && !recognized)
        {
            bool editorAtLeft = NavigationHeader == IntPtr.Zero && plan.Original(workspace).Left <= HostChrome.Px(8, Dpi);
            bool nativeCommand = notebookCollapse.TryCollapse(Document);
            collapsed = editorAtLeft || nativeCommand;
            bool confirmed = editorAtLeft || notebookCollapse.ConfirmedCollapsed;
            if (NavigationHeader == IntPtr.Zero || notebookCollapse.ConfirmedCollapsed)
                recognized = PlanCollapsedVerticalTabs(plan, client, workspace, confirmed);
            plan.FollowsNativeCollapse = recognized && nativeCommand;
            collapsed |= recognized;
        }
        if (recognized && (plan.ApplyProjection(this) || plan.Apply()))
        {
            hiddenTabs = plan;
            if (KeepHiddenLandmark(body))
            {
                ReleaseUnusedClips(plan);
                return;
            }
            ReleaseTabGeometry(hostChanged: true);
            SelectLandmark(body);
        }
        SectionTabsUnavailable = !collapsed;
        // A splitter or WM_SIZE can arrive in pieces. Keep an already
        // identified tab clipped between those samples; drop it immediately
        // if the same HWND has visibly become a different kind of surface.
        ReleaseUnusedClips(null, pendingLayout: true);
    }

    private bool KeepHiddenLandmark(Rectangle body)
    {
        return ReflowHiddenTabs(body);
    }

    private bool ReflowHiddenTabs(Rectangle body)
    {
        if (hiddenTabs == null) return false;
        try
        {
            if (!hiddenTabs.Maintain()) return false;
            if (IsWindowVisible(hiddenTabs.Workspace))
            {
                var editor = Rectangle.Intersect(body, Bounds(hiddenTabs.Workspace, Frame));
                if (editor.Width < HostChrome.Px(48, Dpi) || editor.Height < HostChrome.Px(48, Dpi)) return false;
            }
            // A transient Office hover control can sit over a previously verified
            // editor. Its presence doesn't change which navigation HWNDs we own.
            VerticalTabs = hiddenTabs.Vertical;
            landmark = hiddenTabs.Workspace;
            return true;
        }
        catch (Win32Exception) { return false; }
    }

    private void ReleaseTabGeometry(bool hostChanged = false)
    {
        var plan = hiddenTabs;
        hiddenTabs = null;
        ExceptionDispatchInfo failure = null;
        if (plan != null) RestoreWindowState(Document, Frame, delegate { plan.Restore(hostChanged); }, ref failure);
        if (ProjectionActive) RestoreWindowState(Document, Frame, ReleaseTabProjection, ref failure);
        if (!hostChanged) RestoreWindowState(Document, Frame, delegate { ReleaseUnusedClips(null); }, ref failure);
        if (failure != null) failure.Throw();
    }

    private void ReleaseUnusedClips(NativeTabLayout keep, bool pendingLayout = false)
    {
        if (sectionClips.Count == 0) return;
        foreach (var hwnd in new List<IntPtr>(sectionClips.Keys))
        {
            var clip = sectionClips[hwnd];
            bool same = GetParent(hwnd) == Document && clip.Matches(WindowClass(hwnd));
            if (same && keep != null && keep.Suppresses(hwnd)) continue;
            if (pendingLayout && same)
            {
                if (!IsWindowVisible(hwnd)) continue;
                try
                {
                    var bounds = Bounds(hwnd, Document);
                    if (clip.Column ? VerticalTabs && bounds.Left <= HostChrome.Px(64, Dpi) && bounds.Height > Dpi :
                        bounds.Height <= Dpi) continue;
                }
                catch (Win32Exception)
                {
                    // Keep the installed clip if its owner survives and is
                    // merely between measurements. A vanished owner's saved
                    // GDI region must still be freed below.
                    if (GetParent(hwnd) == Document && clip.Matches(WindowClass(hwnd))) continue;
                }
            }
            clip.Release(GetParent(hwnd) == Document && clip.Matches(WindowClass(hwnd)) ? hwnd : IntPtr.Zero);
            sectionClips.Remove(hwnd);
        }
    }

    // Only the verified editor, page list and section controls participate.
    // Office can add hover helpers or replay its original bounds at any time.
    private sealed class NativeTabLayout
    {
        private sealed class Child
        {
            internal string Class;
            internal Rectangle Before, After;
            internal bool Changed;
            internal bool Suppress;
        }
        private readonly IntPtr document;
        private readonly Dictionary<IntPtr, NativeTabClip> clips;
        private readonly int trim;
        internal readonly IntPtr Workspace;
        internal readonly bool Vertical;
        internal bool FollowsNativeCollapse;
        internal Rectangle Header;
        internal int HeaderBackdropLeft;
        private Point? offset;
        private IntPtr sectionRow, bookColumn, sidePane;
        private bool projected;
        private readonly Dictionary<IntPtr, Child> children = new Dictionary<IntPtr, Child>();
        private readonly List<IntPtr> moves = new List<IntPtr>();

        internal NativeTabLayout(IntPtr document, IntPtr workspace, bool vertical, Dictionary<IntPtr, NativeTabClip> clips, uint dpi)
        {
            this.document = document;
            this.clips = clips;
            trim = HostChrome.Px(8, dpi);
            Workspace = workspace;
            Vertical = vertical;
            foreach (var hwnd in Children(document, null))
            {
                var bounds = Bounds(hwnd, document);
                children[hwnd] = new Child { Class = WindowClass(hwnd), Before = bounds, After = bounds };
            }
        }

        internal Rectangle Original(IntPtr hwnd)
        {
            Child child;
            return children.TryGetValue(hwnd, out child) ? child.Before : Rectangle.Empty;
        }

        internal void Place(IntPtr hwnd, Rectangle bounds, bool suppress = false)
        {
            var child = children[hwnd];
            child.Suppress = suppress;
            child.After = bounds;
            moves.Add(hwnd);
        }

        // The document moves as a unit. OneNote remains responsible for the
        // page list and editor and can replay their original bounds at any time.
        internal void Project(Point translation, IntPtr row, IntPtr notebooks, IntPtr sidebar)
        {
            offset = translation;
            sectionRow = row;
            bookColumn = notebooks;
            sidePane = sidebar;
        }

        internal bool ApplyProjection(NativeLayout layout)
        {
            if (!offset.HasValue || !layout.InstallTabProjection(offset.Value.X, offset.Value.Y, Header, Original(sidePane).Width)) return false;
            projected = true;
            bool ready = false;
            try { return ready = Maintain(); }
            finally
            {
                if (!ready)
                {
                    Restore();
                    projected = false;
                    layout.ReleaseTabProjection();
                }
            }
        }

        internal bool Suppresses(IntPtr hwnd)
        {
            Child child;
            return children.TryGetValue(hwnd, out child) && child.Suppress;
        }

        internal bool Displaced(IntPtr hwnd)
        {
            try
            {
                if (projected) return hwnd == sidePane && sidePane != IntPtr.Zero && IsWindowVisible(hwnd) &&
                    Bounds(hwnd, document).Location != new Point(-offset.Value.X, -offset.Value.Y);
                return moves.Contains(hwnd) && IsWindowVisible(hwnd) && Bounds(hwnd, document) != children[hwnd].After;
            }
            catch (Win32Exception) { return true; }
        }

        private bool IsOriginalWindow(IntPtr hwnd, Child child)
        {
            return GetParent(hwnd) == document && HasClass(hwnd, child.Class);
        }

        private bool ProjectionTopologyValid()
        {
            int leading = Int32.MaxValue, nativeLeading = Int32.MaxValue;
            foreach (var hwnd in moves)
            {
                var child = children[hwnd];
                if (!IsOriginalWindow(hwnd, child)) return false;
                if (!IsWindowVisible(hwnd)) continue;
                var bounds = Bounds(hwnd, document);
                if (hwnd == sectionRow && (bounds.Top != 0 || bounds.Left != child.Before.Left ||
                    bounds.Height != child.Before.Height)) return false;
                if (hwnd == bookColumn && (bounds.Left != child.Before.Left || bounds.Width != child.Before.Width))
                    return false;
                if (!child.Suppress)
                {
                    if (bounds.Top != child.Before.Top) return false;
                    leading = Math.Min(leading, bounds.Left);
                    nativeLeading = Math.Min(nativeLeading, child.Before.Left);
                }
            }
            // A hidden HWND with zero bounds is normal halfway through an
            // Office layout. A leading content edge moving away from its
            // native column indicates a changed navigation layout.
            return Math.Abs(leading - nativeLeading) <= trim;
        }

        private bool MaintainProjection()
        {
            return ProjectionTopologyValid() && MaintainClips() && (sidePane == IntPtr.Zero || AlignProjectedSidebar());
        }

        internal bool TryRepairProjectedSidebar(IntPtr source)
        {
            return projected && source == sidePane && sidePane != IntPtr.Zero && ProjectionTopologyValid() && AlignProjectedSidebar();
        }

        private bool AlignProjectedSidebar()
        {
            var side = children[sidePane];
            if (!IsOriginalWindow(sidePane, side) || !IsWindowVisible(sidePane)) return false;
            var current = Bounds(sidePane, document);
            var desired = new Point(-offset.Value.X, -offset.Value.Y);
            if (current.Location == desired) return true;
            if (current.Location != Point.Empty || current.Width != side.Before.Width) return false;
            // The independently pinned notebook pane or app rail still starts
            // at the old document origin. Keep that one control in its lane.
            var position = new Rectangle(desired, new Size(current.Width, current.Bottom - desired.Y));
            Move(sidePane, position);
            side.Changed = true;
            side.After = position;
            return true;
        }

        private static bool RebaseEdge(int current, ref int before, ref int after)
        {
            if (before != after) return current == before || current == after;
            before = after = current;
            return true;
        }

        private static bool Rebase(Child child, Rectangle current)
        {
            // Preserve a host resize of each unconstrained edge. The page list
            // and editor don't need to receive the new splitter position in the
            // same message. Changed owned edges require fresh role discovery.
            int x = child.Before.Left, y = child.Before.Top, r = child.Before.Right, b = child.Before.Bottom;
            int xx = child.After.Left, yy = child.After.Top, rr = child.After.Right, bb = child.After.Bottom;
            if (!RebaseEdge(current.Left, ref x, ref xx) || !RebaseEdge(current.Top, ref y, ref yy) ||
                !RebaseEdge(current.Right, ref r, ref rr) || !RebaseEdge(current.Bottom, ref b, ref bb)) return false;
            child.Before = Rectangle.FromLTRB(x, y, r, b);
            child.After = Rectangle.FromLTRB(xx, yy, rr, bb);
            return true;
        }

        internal bool Maintain()
        {
            if (projected) return MaintainProjection();
            int left = Int32.MaxValue, right = Int32.MinValue;
            Child horizontalRow = null;
            foreach (var hwnd in moves)
            {
                var child = children[hwnd];
                if (!IsOriginalWindow(hwnd, child)) return false;
                // OneNote can hide a live child and briefly zero its bounds in
                // the middle of a layout pass. Keep the clip through re-show.
                if (IsWindowVisible(hwnd))
                {
                    var bounds = Bounds(hwnd, document);
                    if (!child.Suppress && bounds.Top != child.Before.Top && bounds.Top != child.After.Top)
                        return false;
                    if (bounds != child.After && bounds != child.Before && !Rebase(child, bounds)) return false;
                }
                if (child.Suppress) horizontalRow = child;
                else
                {
                    left = Math.Min(left, child.After.Left);
                    right = Math.Max(right, child.After.Right);
                }
            }
            // For horizontal tabs the content spans the measured native row.
            // A notebook column appearing in that space indicates a switch to
            // vertical tabs, even if the editor's new top matches our header.
            if (!Vertical && horizontalRow != null &&
                (Math.Abs(left - horizontalRow.Before.Left) > trim || Math.Abs(right - horizontalRow.Before.Right) > trim))
                return false;
            if (!Vertical && horizontalRow != null) HeaderBackdropLeft = horizontalRow.Before.Left;
            if (left < right) Header = Rectangle.FromLTRB(left, Header.Top, right, Header.Bottom);
            if (!MaintainClips()) return false;
            foreach (var hwnd in moves)
            {
                var child = children[hwnd];
                if (!IsWindowVisible(hwnd)) continue;
                var bounds = Bounds(hwnd, document);
                if (bounds == child.After) continue;
                if (!IsOriginalWindow(hwnd, child) || (bounds != child.Before && !Rebase(child, bounds))) return false;
                Move(hwnd, child.After);
                child.Changed = true;
            }
            return true;
        }
        private bool MaintainClips()
        {
            // Apply every clip before moving anything. Keep it installed while
            // correcting host resets so a native redraw cannot reveal the tabs.
            foreach (var hwnd in moves)
            {
                var child = children[hwnd];
                if (!child.Suppress) continue;
                NativeTabClip clip;
                if (clips.TryGetValue(hwnd, out clip) && !clip.Matches(child.Class))
                {
                    clip.Release(IntPtr.Zero);
                    clips.Remove(hwnd);
                }
                if (!clips.TryGetValue(hwnd, out clip)) clips[hwnd] = clip = new NativeTabClip(child.Class);
                clip.Column = Vertical && child.After.Right <= 0;
                if (!clip.Maintain(hwnd)) return false;
            }
            return true;
        }

        internal bool Apply()
        {
            bool success = false;
            try { return success = moves.Count > 0 && Maintain(); }
            catch (Win32Exception) { return false; }
            finally { if (!success) Restore(); }
        }

        internal void Restore(bool hostChanged = false)
        {
            if (projected)
            {
                if (sidePane != IntPtr.Zero && children[sidePane].Changed && IsOriginalWindow(sidePane, children[sidePane]))
                {
                    try
                    {
                        var bounds = Bounds(sidePane, document);
                        if (bounds.Location == new Point(-offset.Value.X, -offset.Value.Y))
                            Move(sidePane, new Rectangle(0, 0, bounds.Width, bounds.Bottom));
                    }
                    catch (Win32Exception) { /* Office can replace this pane during the transition. */ }
                }
                return;
            }
            // If the header is still parked offscreen, OneNote can have resized a
            // page pane independently. Undo the edges we own and keep that resize.
            // When the host has laid out a different orientation, its new edges win.
            bool stillParked = false;
            foreach (var hwnd in moves)
            {
                var child = children[hwnd];
                if (!child.Changed || !child.Suppress ||
                    GetParent(hwnd) != document || !HasClass(hwnd, child.Class)) continue;
                try { stillParked = Bounds(hwnd, document) == child.After; }
                catch (Win32Exception) { }
                if (stillParked) break;
            }
            for (int i = moves.Count - 1; i >= 0; i--)
            {
                var hwnd = moves[i];
                var child = children[hwnd];
                if (!child.Changed || GetParent(hwnd) != document || !HasClass(hwnd, child.Class)) continue;
                // OneNote has repositioned the navigation source and started a
                // different layout. A new editor edge may coincidentally equal
                // our old edge (e.g. the vertical header at 12 DIP).
                if (hostChanged && !stillParked && !child.Suppress) continue;
                try
                {
                    var current = Bounds(hwnd, document);
                    if (current == child.After) Move(hwnd, child.Before);
                    else if (stillParked)
                    {
                        var restored = Rectangle.FromLTRB(
                            current.Left == child.After.Left ? child.Before.Left : current.Left,
                            current.Top == child.After.Top ? child.Before.Top : current.Top,
                            current.Right == child.After.Right ? child.Before.Right : current.Right,
                            current.Bottom == child.After.Bottom ? child.Before.Bottom : current.Bottom);
                        if (restored != current && restored.Width > 0 && restored.Height > 0) Move(hwnd, restored);
                    }
                }
                catch (Win32Exception) { /* The host may have destroyed its panes during close. */ }
            }
        }
    }
}
