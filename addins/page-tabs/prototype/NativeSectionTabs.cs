using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;

internal sealed partial class NativeLayout
{
    private NativeTabLayout hiddenTabs;
    private readonly NativeNotebookCollapse notebookCollapse = new NativeNotebookCollapse();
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

    private IntPtr NativeTabChildAt(Point point) { return ChildWindowFromPointEx(Document, point, 7); }

    internal void SetNativeSectionTabsVisible(bool visible)
    {
        if (visible && wantNativeTabs && hiddenTabs == null && !notebookCollapse.NeedsRestore) return;
        // Reserve has already checked our child geometry on an ordinary Attach.
        if (!visible && !wantNativeTabs && hiddenTabs != null) return;
        wantNativeTabs = visible;
        SectionTabsUnavailable = false;
        try { UpdateNativeTabs(visible); }
        catch (Win32Exception)
        {
            // Office can replace a child between enumeration and measurement.
            ReleaseTabGeometry();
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
        var plan = new NativeTabLayout(Document, workspace, VerticalTabs);
        var client = new Rectangle(Point.Empty, body.Size);
        bool recognized = VerticalTabs ? PlanVerticalTabs(plan, client, NavigationHeader, workspace) :
            PlanHorizontalTabs(plan, client, landmark, workspace);
        bool collapsed = false;
        if (VerticalTabs && !recognized)
        {
            bool editorAtLeft = NavigationHeader == IntPtr.Zero && plan.Original(workspace).Left <= HostChrome.Px(8, Dpi);
            collapsed = editorAtLeft || notebookCollapse.TryCollapse(Document);
            bool confirmed = editorAtLeft || notebookCollapse.ConfirmedCollapsed;
            if (NavigationHeader == IntPtr.Zero || notebookCollapse.ConfirmedCollapsed)
                recognized = PlanCollapsedVerticalTabs(plan, client, workspace, confirmed);
            collapsed |= recognized;
        }
        if (recognized && plan.Apply())
        {
            hiddenTabs = plan;
            if (KeepHiddenLandmark(body)) return;
            ReleaseTabGeometry();
            SelectLandmark(body);
        }
        SectionTabsUnavailable = !collapsed;
    }

    private bool KeepHiddenLandmark(Rectangle body)
    {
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
        if (hiddenTabs == null) return;
        var plan = hiddenTabs;
        hiddenTabs = null;
        plan.Restore(hostChanged);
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
            internal NativeTabClip Clip;
        }
        private readonly IntPtr document;
        internal readonly IntPtr Workspace;
        internal readonly bool Vertical;
        internal Rectangle Header;
        private readonly Dictionary<IntPtr, Child> children = new Dictionary<IntPtr, Child>();
        private readonly List<IntPtr> moves = new List<IntPtr>();

        internal NativeTabLayout(IntPtr document, IntPtr workspace, bool vertical)
        {
            this.document = document;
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
            if (suppress) child.Clip = new NativeTabClip();
            child.After = bounds;
            moves.Add(hwnd);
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

        internal bool Maintain()
        {
            // Validate the whole topology first. A different orientation, an
            // actual pane resize, or a replaced child requires fresh discovery.
            foreach (var hwnd in moves)
            {
                var child = children[hwnd];
                if (!IsOriginalWindow(hwnd, child)) return false;
                // OneNote can hide a live child and briefly zero its bounds in
                // the middle of a layout pass. Keep the clip through re-show.
                if (!IsWindowVisible(hwnd)) continue;
                var bounds = Bounds(hwnd, document);
                if (bounds != child.After && bounds != child.Before) return false;
            }
            // Apply every clip before moving anything. Keep it installed while
            // correcting host resets so a native redraw cannot reveal the tabs.
            foreach (var hwnd in moves)
            {
                var clip = children[hwnd].Clip;
                if (clip != null && !clip.Maintain(hwnd)) return false;
            }
            foreach (var hwnd in moves)
            {
                var child = children[hwnd];
                if (!IsWindowVisible(hwnd)) continue;
                var bounds = Bounds(hwnd, document);
                if (bounds == child.After) continue;
                if (bounds != child.Before || !IsOriginalWindow(hwnd, child)) return false;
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
                if (!child.Changed || child.Clip == null ||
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
                if (hostChanged && !stillParked && child.Clip == null) continue;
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
            // Restore visible native geometry before letting the tab controls
            // paint, preserving any custom region the host originally supplied.
            foreach (var hwnd in moves)
            {
                var child = children[hwnd];
                if (child.Clip != null) child.Clip.Release(IsOriginalWindow(hwnd, child) ? hwnd : IntPtr.Zero);
            }
        }
    }
}
