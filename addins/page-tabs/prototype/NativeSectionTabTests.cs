using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// The child classes match OneNote's window tree. Let the host reapply its own
// child geometry on every document resize, as it does on a ribbon or dock change.
internal static class NativeSectionTabTests
{
    private const int RowHeight = 36, BookWidth = 138, PageWidth = 151;
    [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr handle, int command);
    [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr handle, IntPtr after, int x, int y, int w, int h, uint flags);
    [DllImport("user32.dll")] private static extern IntPtr ChildWindowFromPointEx(IntPtr parent, Point p, uint skip);

    private sealed class Editor : IDisposable
    {
        internal readonly Form Frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(900, 570) };
        private readonly Panel ribbon = new Panel { Height = 80, Width = 900 };
        private readonly Panel document = new Panel { Bounds = new Rectangle(0, 80, 900, 490) };
        internal readonly IntPtr Row, Books, Pages, Workspace;
        internal readonly NativeLayout Layout;
        internal bool Vertical, Pinned, PagesOnLeft, Collapsed;

        internal Editor()
        {
            Frame.Controls.AddRange(new Control[] { ribbon, document });
            Frame.Show();
            Row = Child(document.Handle, "OneNote::NavigationUI");
            Books = Child(document.Handle, "OneNote::NavigationUI");
            Pages = Child(document.Handle, "OneNote::NavigationUI");
            Workspace = Child(document.Handle, "OneNote::CWorkspace");
            Child(Workspace, "OneNote::DocumentCanvas");
            document.SizeChanged += delegate { Arrange(); };
            Arrange();
            Layout = new NativeLayout(Frame.Handle, document.Handle, ribbon.Handle);
        }

        private static IntPtr Child(IntPtr parent, string name)
        {
            return RibbonShadowFixture.CreateChild(parent, name, new Rectangle(0, 0, 40, 40));
        }

        internal void Arrange()
        {
            int w = document.ClientSize.Width, h = document.ClientSize.Height;
            int left = Vertical ? (Collapsed ? 0 : BookWidth) : (Pinned ? BookWidth : 0);
            int top = Vertical ? 12 : RowHeight;
            NativeLayout.Move(Row, Rectangle.FromLTRB(Vertical ? 0 : left, 0, w, RowHeight));
            NativeLayout.Move(Books, Rectangle.FromLTRB(0, Vertical ? RowHeight : 0, BookWidth, h));
            NativeLayout.Move(Pages, new Rectangle(PagesOnLeft ? left : w - PageWidth, top, PageWidth, h - top));
            NativeLayout.Move(Workspace, Rectangle.FromLTRB(left + (PagesOnLeft ? PageWidth : 0),
                top, PagesOnLeft ? w : w - PageWidth, h));
            ShowWindow(Books, (Vertical && !Collapsed) || (!Vertical && Pinned) ? 8 : 0);
            ShowWindow(Row, Vertical && Collapsed ? 0 : 8);
            // In vertical layout the page editor and page list cover the header
            // everywhere except above the notebook column.
            SetWindowPos(Row, Vertical ? new IntPtr(1) : IntPtr.Zero, 0, 0, 0, 0, 0x13);
        }

        internal void ResizeHost()
        {
            Frame.ClientSize = new Size(1010, 620);
            ribbon.Width = Frame.ClientSize.Width;
            document.Bounds = Rectangle.FromLTRB(0, ribbon.Bottom, Frame.ClientSize.Width, Frame.ClientSize.Height);
        }

        internal Rectangle Bounds(IntPtr control) { return NativeLayout.Bounds(control, document.Handle); }
        internal IntPtr Hit(int x, int y) { return ChildWindowFromPointEx(document.Handle, new Point(x, y), 7); }

        internal void CheckHidden()
        {
            var page = Bounds(Pages);
            var editor = Bounds(Workspace);
            Check(Layout.VerticalTabs == Vertical, "Hiding tabs changed the detected native orientation.");
            Check(page.Width == PageWidth && Hit(page.Left + PageWidth / 2, page.Top + 15) == Pages,
                "The separate OneNote page list lost width or its mouse hit target.");
            if (Vertical)
            {
                Check((PagesOnLeft ? page.Left == 0 && editor.Left == page.Right : editor.Left == 0 && editor.Right == page.Left) &&
                    Hit(8, RowHeight + 10) == (PagesOnLeft ? Pages : Workspace) && Hit(editor.Left + 24, editor.Top + 18) == Workspace,
                    "Hiding the vertical notebook column failed to give its space to the page editor and list.");
            }
            else
            {
                Check(page.Top == 0 && editor.Top == 0 && Hit(editor.Left + 21, 8) == Workspace &&
                    Hit(page.Left + 17, 8) == Pages, "The editor or page list did not reclaim the horizontal section row.");
                if (Pinned) Check(Bounds(Books).Width == BookWidth && Hit(12, 8) == Books,
                    "Hiding the horizontal section row displaced the pinned notebook pane.");
            }
        }

        internal void CheckVisible()
        {
            Check(Hit(Vertical ? 6 : Bounds(Row).Left + 8, 6) == Row, "The native section header lost its original mouse target.");
            Check(Bounds(Pages).Width == PageWidth && Hit(Bounds(Pages).Left + 10, RowHeight + 10) == Pages,
                "Restoring section tabs displaced the OneNote page list.");
            if (Vertical) Check(Hit(20, RowHeight + 20) == Books, "The vertical notebook tree was not restored.");
        }

        public void Dispose() { Layout.Dispose(); Frame.Dispose(); }
    }

    private static void Check(bool passed, string message)
    {
        if (!passed) throw new InvalidOperationException(message);
    }

    internal static void Run()
    {
        foreach (bool dockBottom in new[] { false, true })
        foreach (bool pagesLeft in new[] { false, true })
        using (var host = new Editor { Pinned = !pagesLeft, PagesOnLeft = pagesLeft })
        {
            host.Arrange();
            var slot = host.Layout.Reserve(atBottom: dockBottom);
            host.CheckVisible();
            host.Layout.SetNativeSectionTabsVisible(false);
            host.CheckHidden();
            Check(host.Layout.StillReserved(slot), "Hiding native tabs invalidated the MoreTabs reservation.");
            host.Layout.CheckHitTargets(IntPtr.Zero, slot);
            host.Layout.SetNativeSectionTabsVisible(true);
            host.CheckVisible();
            host.Layout.SetNativeSectionTabsVisible(false);
            // Switch the real host layout in-place, reusing the same native HWNDs.
            host.Vertical = true;
            host.Arrange();
            slot = host.Layout.Reserve(atBottom: !dockBottom);
            host.CheckHidden();
            host.Layout.CheckHitTargets(IntPtr.Zero, slot);
            host.ResizeHost();
            slot = host.Layout.Reserve(atBottom: dockBottom);
            Check(host.Layout.StillReserved(slot), "Resizing hid or dislodged the MoreTabs strip.");
            host.CheckHidden();
            host.Layout.SetNativeSectionTabsVisible(true);
            host.CheckVisible();
            host.Layout.SetNativeSectionTabsVisible(false);
            host.Vertical = false;
            host.Arrange();
            host.Layout.Reserve(atBottom: dockBottom);
            host.CheckHidden();
            host.Layout.Dispose();
            host.CheckVisible();
        }
        using (var host = new Editor { Vertical = true, PagesOnLeft = true, Collapsed = true })
        {
            host.Arrange();
            var slot = host.Layout.Reserve();
            var before = host.Bounds(host.Pages);
            host.Layout.SetNativeSectionTabsVisible(false);
            host.Layout.Reserve();
            host.Layout.SetNativeSectionTabsVisible(true);
            Check(host.Layout.StillReserved(slot) && host.Bounds(host.Pages) == before &&
                host.Hit(12, RowHeight + 10) == host.Pages, "An already collapsed vertical layout lost its native page list.");
        }
        using (var host = new Editor { Vertical = true, PagesOnLeft = true })
        {
            host.Arrange();
            host.Layout.Reserve();
            // A single undocumented navigation host could contain both sections and
            // pages. There is no independently identifiable page list to move.
            var joint = Rectangle.Union(host.Bounds(host.Books), host.Bounds(host.Pages));
            ShowWindow(host.Books, 0);
            NativeLayout.Move(host.Pages, joint);
            var editor = host.Bounds(host.Workspace);
            host.Layout.SetNativeSectionTabsVisible(false);
            host.Layout.Reserve();
            Check(host.Bounds(host.Pages) == joint && host.Bounds(host.Workspace) == editor &&
                host.Hit(20, RowHeight + 20) == host.Pages, "An ambiguous navigation pane lost its page list.");
        }
        using (var host = new Editor { PagesOnLeft = true })
        {
            host.Arrange();
            host.Layout.Reserve();
            host.Layout.SetNativeSectionTabsVisible(false);
            host.CheckHidden();
            // Do not replace a later native pane allocation with our saved width.
            var newer = host.Bounds(host.Pages);
            newer.Width += 20;
            NativeLayout.Move(host.Pages, newer);
            host.Layout.SetNativeSectionTabsVisible(true);
            var restored = host.Bounds(host.Pages);
            Check(restored.Width == newer.Width && restored.Left == newer.Left && restored.Bottom == newer.Bottom &&
                restored.Top == RowHeight, "Restoring the native row lost a newer pane width or left page titles behind the row.");
        }
        Console.WriteLine("PASS native section tab visibility, reclaimed editor space, page-list hits, pinned notebooks, orientation changes, resizing and restoration in both docks.");
    }
}
