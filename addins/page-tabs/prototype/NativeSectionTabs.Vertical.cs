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
        if (row != IntPtr.Zero) plan.Place(row, new Rectangle(header.Left, body.Top - header.Height, header.Width, header.Height));
        plan.Place(notebooks, new Rectangle(body.Left - booksBox.Width, booksBox.Top, booksBox.Width, booksBox.Height));
        if (pagesOnLeft)
        {
            pagesBox.Offset(-freed, 0);
            plan.Place(pages, pagesBox);
        }
        plan.Place(workspace, Rectangle.FromLTRB(editor.Left - freed, editor.Top, editor.Right, editor.Bottom));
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
