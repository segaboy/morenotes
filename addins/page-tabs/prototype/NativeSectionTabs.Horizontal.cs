using System;
using System.Collections.Generic;
using System.Drawing;

internal sealed partial class NativeLayout
{
    private bool PlanHorizontalTabs(NativeTabLayout plan, Rectangle body, IntPtr row, IntPtr workspace)
    {
        if (row == IntPtr.Zero || workspace == IntPtr.Zero || !IsWindowVisible(row) || !IsWindowVisible(workspace) ||
            GetParent(row) != Document || GetParent(workspace) != Document) return false;
        if (workspace != knownWorkspace && (!HasClass(workspace, "OneNote::CWorkspace") ||
            !IsWindowVisible(FindWindowEx(workspace, IntPtr.Zero, "OneNote::DocumentCanvas", null)))) return false;

        Rectangle band = plan.Original(row);
        if (band.Top != body.Top || band.Right != body.Right || band.Left < body.Left ||
            band.Height < 12 || band.Height > Dpi || band.Height >= body.Height) return false;
        int trim = HostChrome.Px(8, Dpi);
        var columns = new List<KeyValuePair<IntPtr, Rectangle>>();
        foreach (IntPtr child in Children(Document, null))
        {
            if (child == row) continue;
            // The page list can live inside the workspace or beside it, on either
            // side. A pinned notebook pane begins above these columns and stays put.
            bool navigation = HasClass(child, "OneNote::NavigationUI") || HasClass(child, "OneNote::NavigationUIHost") ||
                (knownRow != IntPtr.Zero && HasClass(child, WindowClass(knownRow)));
            if (child != workspace && !navigation) continue;
            var bounds = plan.Original(child);
            if (bounds.Left < band.Left - trim || bounds.Right > band.Right + trim ||
                Math.Abs(bounds.Top - band.Bottom) > trim || bounds.Width < HostChrome.Px(12, Dpi) ||
                bounds.Height < HostChrome.Px(32, Dpi)) continue;
            var middle = new Point(bounds.Left + bounds.Width / 2, bounds.Top + bounds.Height / 2);
            if (!body.Contains(middle) || NativeTabChildAt(middle) != child) continue;
            columns.Add(new KeyValuePair<IntPtr, Rectangle>(child, bounds));
        }

        // Only reclaim the row if the known columns account for the space below
        // it. A thin native splitter or border can separate adjacent columns.
        columns.Sort((a, b) => a.Value.Left.CompareTo(b.Value.Left));
        int right = band.Left;
        bool includesEditor = false;
        foreach (var column in columns)
        {
            if (Math.Abs(column.Value.Left - right) > trim) return false;
            includesEditor |= column.Key == workspace;
            right = column.Value.Right;
        }
        if (!includesEditor || Math.Abs(band.Right - right) > trim) return false;
        if (columns.Count == 2) plan.PageList = columns[0].Key == workspace ? columns[1].Key : columns[0].Key;

        int top = body.Top + NativeSectionHeader.HeightFor(Dpi);
        plan.Header = Rectangle.FromLTRB(columns[0].Value.Left, body.Top, right, top);
        plan.HeaderBackdropLeft = band.Left;
        int nativeTop = columns[0].Value.Top;
        if ((band.Left == body.Left || PinnedNavigationPane != IntPtr.Zero) &&
            columns.TrueForAll(column => column.Value.Top == nativeTop))
            plan.Project(new Point(0, top - nativeTop), row, IntPtr.Zero, PinnedNavigationPane);
        plan.Place(row, new Rectangle(band.Left, body.Top - band.Height, band.Width, band.Height), suppress: true);
        foreach (var column in columns)
        {
            var bounds = column.Value;
            plan.Place(column.Key, Rectangle.FromLTRB(bounds.Left, top, bounds.Right, bounds.Bottom));
        }
        return true;
    }
}
