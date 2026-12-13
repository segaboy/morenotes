using System;
using System.Drawing;

internal sealed partial class NativeLayout
{
    // Vertical Tabs can leave a nearly full-width NavigationUI header behind
    // the columns. Its bounds alone cannot distinguish notebooks from pages.
    private bool PlanVerticalTabs(NativeTabLayout plan, Rectangle body, IntPtr row, IntPtr workspace)
    {
        if (workspace == IntPtr.Zero || GetParent(workspace) != Document) return false;
        var editor = plan.Original(workspace);
        int gap = HostChrome.Px(6, Dpi);
        if (editor.Width < HostChrome.Px(48, Dpi) || Math.Abs(editor.Top - body.Top) > Dpi) return false;

        IntPtr notebooks = IntPtr.Zero, pages = IntPtr.Zero;
        bool pagesOnLeft = false;
        var header = row == IntPtr.Zero ? Rectangle.Empty : plan.Original(row);
        if (row != IntPtr.Zero && header.IsEmpty) return false;
        foreach (IntPtr column in Children(Document, null))
        {
            if (column == row || !IsVerticalNavColumn(column)) continue;
            var sectionBox = plan.Original(column);
            // Some builds leave the app rail at the left of the notebook column.
            // A narrow rail or a collapsed notebook list has no section tabs to hide.
            if (!IsTallNavColumn(sectionBox, editor, body, gap) ||
                sectionBox.Left < body.Left || sectionBox.Left - body.Left > HostChrome.Px(64, Dpi) ||
                sectionBox.Width < HostChrome.Px(64, Dpi) || sectionBox.Right > editor.Left + gap) continue;
            if (!header.IsEmpty && (header.Left > sectionBox.Left + gap || header.Right < sectionBox.Right - gap ||
                header.Top != body.Top || header.Height > Dpi || sectionBox.Top > header.Bottom + gap)) continue;

            foreach (IntPtr other in Children(Document, null))
            {
                if (other == column || other == row || !IsVerticalNavColumn(other)) continue;
                var pageBox = plan.Original(other);
                if (!IsTallNavColumn(pageBox, editor, body, gap)) continue;
                bool left = Math.Abs(pageBox.Left - sectionBox.Right) <= gap && Math.Abs(editor.Left - pageBox.Right) <= gap;
                bool right = Math.Abs(editor.Left - sectionBox.Right) <= gap && Math.Abs(pageBox.Left - editor.Right) <= gap;
                if (!left && !right) continue;
                if (!OwnsColumnCenter(column, sectionBox) || !OwnsColumnCenter(other, pageBox)) continue;
                if (notebooks != IntPtr.Zero) return false; // overlapping candidates
                notebooks = column;
                pages = other;
                pagesOnLeft = left;
            }
        }
        if (notebooks == IntPtr.Zero) return false;

        var booksBox = plan.Original(notebooks);
        var pagesBox = plan.Original(pages);
        int freed = (pagesOnLeft ? pagesBox.Left : editor.Left) - booksBox.Left;
        if (freed <= 0) return false;
        IntPtr rail = FindIndependentRail(plan, booksBox.Left, body, workspace, notebooks, pages);
        if (rail != IntPtr.Zero) plan.HeaderBackdropLeft = booksBox.Left;
        if (editor.Top == pagesBox.Top && (booksBox.Left == body.Left || rail != IntPtr.Zero))
            plan.Project(new Point(-freed, body.Top + NativeSectionHeader.HeightFor(Dpi) - editor.Top),
                row, notebooks, rail);
        if (row != IntPtr.Zero)
            plan.Place(row, new Rectangle(header.Left, body.Top - header.Height, header.Width, header.Height), suppress: true);
        plan.Place(notebooks, new Rectangle(body.Left - booksBox.Width, booksBox.Top, booksBox.Width, booksBox.Height), suppress: true);
        if (pagesOnLeft) pagesBox.Offset(-freed, 0);
        PlaceVerticalContent(plan, body, workspace, Rectangle.FromLTRB(editor.Left - freed, editor.Top, editor.Right, editor.Bottom),
            pages, pagesBox);
        return true;
    }

    private void PlaceVerticalContent(NativeTabLayout plan, Rectangle body, IntPtr workspace, Rectangle editor,
        IntPtr pages, Rectangle pagesBox)
    {
        int top = body.Top + NativeSectionHeader.HeightFor(Dpi);
        var span = pages == IntPtr.Zero ? editor : Rectangle.Union(editor, pagesBox);
        plan.PageList = pages;
        plan.Header = Rectangle.FromLTRB(span.Left, body.Top, span.Right, top);
        if (pages != IntPtr.Zero)
            plan.Place(pages, Rectangle.FromLTRB(pagesBox.Left, top, pagesBox.Right, pagesBox.Bottom));
        plan.Place(workspace, Rectangle.FromLTRB(editor.Left, top, editor.Right, editor.Bottom));
    }

    private IntPtr FindIndependentRail(NativeTabLayout plan, int right, Rectangle body, IntPtr workspace,
        IntPtr notebooks, IntPtr pages)
    {
        if (right <= body.Left || right - body.Left > HostChrome.Px(64, Dpi)) return IntPtr.Zero;
        var rail = NativeTabChildAt(new Point((body.Left + right) / 2, body.Top + body.Height / 2));
        if (rail == workspace || rail == notebooks || rail == pages) return IntPtr.Zero;
        var bounds = plan.Original(rail);
        return bounds.Left == body.Left && bounds.Right == right && bounds.Top == body.Top && bounds.Bottom == body.Bottom ?
            rail : IntPtr.Zero;
    }

    // Some versions collapse the shared notebook surface themselves. Reserve
    // the accent only if the editor and (optional) page pane account for the
    // entire remaining width. Never clip a shared navigation surface.
    private bool PlanCollapsedVerticalTabs(NativeTabLayout plan, Rectangle body, IntPtr workspace, bool confirmed)
    {
        var editor = plan.Original(workspace);
        int trim = HostChrome.Px(8, Dpi);
        if (!IsTallNavColumn(editor, editor, body, trim) || !OwnsColumnCenter(workspace, editor)) return false;
        IntPtr pages = IntPtr.Zero;
        var pageBox = Rectangle.Empty;
        foreach (IntPtr hwnd in Children(Document, null))
        {
            if (!IsVerticalNavColumn(hwnd)) continue;
            var bounds = plan.Original(hwnd);
            if (!IsTallNavColumn(bounds, editor, body, trim) || !OwnsColumnCenter(hwnd, bounds) ||
                (Math.Abs(bounds.Right - editor.Left) > trim && Math.Abs(bounds.Left - editor.Right) > trim)) continue;
            if (pages != IntPtr.Zero) return false;
            pages = hwnd;
            pageBox = bounds;
        }
        var span = pages == IntPtr.Zero ? editor : Rectangle.Union(editor, pageBox);
        if (span.Left < body.Left || span.Left - body.Left > HostChrome.Px(64, Dpi) ||
            Math.Abs(body.Right - span.Right) > trim) return false;
        if (!confirmed)
        {
            // An already collapsed notebook tree can leave just the page list
            // at the left and expose no UIA toggle. Use existing headroom only:
            // neither the editor nor any native navigation surface moves.
            int height = NativeSectionHeader.HeightFor(Dpi);
            if (pages == IntPtr.Zero || pageBox.Right > editor.Left + trim ||
                pageBox.Top != editor.Top || editor.Top - body.Top != height) return false;
            var middle = new Point(pageBox.Left + pageBox.Width / 2, body.Top + height / 2);
            if (IsVerticalNavColumn(NativeTabChildAt(middle))) return false;
        }
        var rail = FindIndependentRail(plan, span.Left, body, workspace, IntPtr.Zero, pages);
        if (rail != IntPtr.Zero) plan.HeaderBackdropLeft = span.Left;
        if (pages == IntPtr.Zero || pageBox.Top == editor.Top)
        {
            if (span.Left - body.Left <= trim || rail != IntPtr.Zero)
                plan.Project(new Point(0, body.Top + NativeSectionHeader.HeightFor(Dpi) - editor.Top),
                    IntPtr.Zero, IntPtr.Zero, rail);
        }
        PlaceVerticalContent(plan, body, workspace, editor, pages, pageBox);
        return true;
    }

    private static bool IsVerticalNavColumn(IntPtr window)
    {
        string name = WindowClass(window);
        return name == "OneNote::NavigationUI" || name == "OneNote::NavigationUIHost";
    }

    private bool IsTallNavColumn(Rectangle pane, Rectangle editor, Rectangle body, int gap)
    {
        return pane.Width >= HostChrome.Px(48, Dpi) && pane.Height > body.Height / 2 &&
            pane.Top >= body.Top && pane.Top - body.Top <= Dpi && Math.Abs(pane.Bottom - editor.Bottom) <= gap;
    }

    private bool OwnsColumnCenter(IntPtr window, Rectangle box)
    {
        return NativeTabChildAt(new Point(box.Left + box.Width / 2, box.Top + box.Height / 2)) == window;
    }
}
