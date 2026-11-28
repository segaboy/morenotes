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
        if (recognized && plan.Apply())
        {
            hiddenTabs = plan;
            if (KeepHiddenLandmark(body)) return;
            ReleaseTabGeometry();
            SelectLandmark(body);
        }
        bool editorAtLeft = NavigationHeader == IntPtr.Zero && plan.Original(workspace).Left <= HostChrome.Px(8, Dpi);
        SectionTabsUnavailable = !(VerticalTabs && (editorAtLeft || notebookCollapse.TryCollapse(Document)));
    }

    private bool KeepHiddenLandmark(Rectangle body)
    {
        try
        {
            if (!hiddenTabs.Matches()) return false;
            var editor = Rectangle.Intersect(body, Bounds(hiddenTabs.Workspace, Frame));
            if (editor.Width < HostChrome.Px(48, Dpi) || editor.Height < HostChrome.Px(48, Dpi) ||
                !TryUseLandmark(hiddenTabs.Workspace, editor, true, Dpi)) return false;
            // The editor now receives input in the hidden row in either orientation.
            VerticalTabs = hiddenTabs.Vertical;
            return true;
        }
        catch (Win32Exception) { return false; }
    }

    private void ReleaseTabGeometry()
    {
        if (hiddenTabs == null) return;
        var plan = hiddenTabs;
        hiddenTabs = null;
        plan.Restore();
    }

    // Keep only the bounds MoreTabs owns. A OneNote relayout, tab orientation
    // change or replacement child invalidates the plan. Restore surviving moves
    // only while they still match what we applied.
    private sealed class NativeTabLayout
    {
        private sealed class Child
        {
            internal string Class;
            internal Rectangle Before, After;
            internal bool Changed;
        }
        private readonly IntPtr document;
        internal readonly IntPtr Workspace;
        internal readonly bool Vertical;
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

        internal void Place(IntPtr hwnd, Rectangle bounds)
        {
            var child = children[hwnd];
            if (bounds == child.Before) return;
            child.After = bounds;
            moves.Add(hwnd);
        }

        internal bool Matches()
        {
            int count = 0;
            foreach (var hwnd in Children(document, null))
            {
                Child child;
                if (!children.TryGetValue(hwnd, out child) || !HasClass(hwnd, child.Class) ||
                    Bounds(hwnd, document) != (child.Changed ? child.After : child.Before)) return false;
                count++;
            }
            return count == children.Count;
        }

        internal bool Apply()
        {
            bool appliedAll = false;
            try
            {
                if (moves.Count == 0 || !Matches()) return false;
                foreach (var hwnd in moves)
                {
                    var child = children[hwnd];
                    if (GetParent(hwnd) != document || !HasClass(hwnd, child.Class) || Bounds(hwnd, document) != child.Before)
                        return false;
                    Move(hwnd, child.After);
                    child.Changed = true;
                }
                appliedAll = Matches();
                return appliedAll;
            }
            catch (Win32Exception) { return false; }
            finally { if (!appliedAll) Restore(); }
        }

        internal void Restore()
        {
            // If the header is still parked offscreen, OneNote can have resized a
            // page pane independently. Undo the edges we own and keep that resize.
            // When the host has laid out a different orientation, its new edges win.
            bool stillParked = false;
            foreach (var hwnd in moves)
            {
                var child = children[hwnd];
                if (!child.Changed || (child.After.Bottom > 0 && child.After.Right > 0) ||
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
                try
                {
                    var current = Bounds(hwnd, document);
                    if (current == child.After) Move(hwnd, child.Before);
                    else if (stillParked)
                    {
                        var restored = current;
                        if (child.Before.X == child.After.X && child.Before.Width == child.After.Width &&
                            current.Top == child.After.Top && current.Bottom == child.After.Bottom)
                        {
                            restored.Y = child.Before.Y;
                            restored.Height = child.Before.Height;
                        }
                        if (child.Before.Y == child.After.Y && child.Before.Height == child.After.Height &&
                            current.Left == child.After.Left && current.Right == child.After.Right)
                        {
                            restored.X = child.Before.X;
                            restored.Width = child.Before.Width;
                        }
                        if (restored != current) Move(hwnd, restored);
                    }
                }
                catch (Win32Exception) { /* The host may have destroyed its panes during close. */ }
            }
        }
    }
}
