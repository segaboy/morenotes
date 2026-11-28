using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;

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
            var area = hiddenTabs.Header;
            area.Offset(DocumentBounds.Location);
            return area;
        }
    }

    internal bool SectionTabWindowDisplaced(IntPtr window)
    {
        return hiddenTabs != null && hiddenTabs.Displaced(window);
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
        if (recognized && plan.Apply())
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
        if (plan != null) plan.Restore(hostChanged);
        if (!hostChanged) ReleaseUnusedClips(null);
    }

    private void ReleaseUnusedClips(NativeTabLayout keep, bool pendingLayout = false)
    {
        if (sectionClips.Count == 0) return;
        foreach (var hwnd in new List<IntPtr>(sectionClips.Keys))
        {
            if (keep != null && keep.Suppresses(hwnd)) continue;
            var clip = sectionClips[hwnd];
            bool same = GetParent(hwnd) == Document && clip.Matches(WindowClass(hwnd));
            if (pendingLayout && same)
            {
                if (!IsWindowVisible(hwnd)) continue;
                var bounds = Bounds(hwnd, Document);
                if (clip.Column ? VerticalTabs && bounds.Left <= HostChrome.Px(64, Dpi) && bounds.Height > Dpi :
                    bounds.Height <= Dpi) continue;
            }
            clip.Release(same ? hwnd : IntPtr.Zero);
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

        internal bool Suppresses(IntPtr hwnd)
        {
            Child child;
            return children.TryGetValue(hwnd, out child) && child.Suppress;
        }

        internal bool Displaced(IntPtr hwnd)
        {
            if (!moves.Contains(hwnd)) return false;
            try { return IsWindowVisible(hwnd) && Bounds(hwnd, document) != children[hwnd].After; }
            catch (Win32Exception) { return true; }
        }

        private bool IsOriginalWindow(IntPtr hwnd, Child child)
        {
            return GetParent(hwnd) == document && HasClass(hwnd, child.Class);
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
            if (left < right) Header = Rectangle.FromLTRB(left, Header.Top, right, Header.Bottom);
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

        internal bool Apply()
        {
            bool success = false;
            try { return success = moves.Count > 0 && Maintain(); }
            catch (Win32Exception) { return false; }
            finally { if (!success) Restore(); }
        }

        internal void Restore(bool hostChanged = false)
        {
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
