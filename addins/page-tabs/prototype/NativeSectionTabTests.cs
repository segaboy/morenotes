using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// The child classes match OneNote's window tree. Let the host reapply its own
// child geometry on every document resize, as it does on a ribbon or dock change.
internal static class NativeSectionTabTests
{
    private const int RowHeight = 36, BookWidth = 138;
    [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr handle, int command);
    [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr handle, IntPtr after, int x, int y, int w, int h, uint flags);
    [DllImport("user32.dll")] private static extern IntPtr ChildWindowFromPointEx(IntPtr parent, Point p, uint skip);
    [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr handle);
    [DllImport("user32.dll")] private static extern int GetWindowRgn(IntPtr handle, IntPtr region);
    [DllImport("user32.dll")] private static extern int SetWindowRgn(IntPtr handle, IntPtr region, bool redraw);
    [DllImport("user32.dll")] private static extern void NotifyWinEvent(uint kind, IntPtr handle, int obj, int child);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr handle, uint message, IntPtr wParam, IntPtr lParam);
    [DllImport("gdi32.dll")] private static extern IntPtr CreateRectRgn(int x, int y, int right, int bottom);
    [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr obj);
    [DllImport("gdi32.dll")] private static extern bool EqualRgn(IntPtr first, IntPtr second);

    private sealed class FixtureFrame : Form
    {
        protected override bool ShowWithoutActivation { get { return true; } }
    }

    // Observe the synchronous host moves, including anything restored and hidden
    // again within one Reserve call. Checking only the final bounds misses a flash.
    private sealed class RowObserver : NativeWindow, IDisposable
    {
        private readonly Action inspect;
        internal Action Hover;
        internal RowObserver(IntPtr row, Action inspect) { this.inspect = inspect; AssignHandle(row); }
        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (m.Msg == 0x0200 && Hover != null) Hover();
            if (m.Msg == 0x0047 || m.Msg == 0x0018 || m.Msg == 0x000F) inspect();
        }
        public void Dispose() { ReleaseHandle(); }
    }

    internal sealed class Editor : IDisposable
    {
        internal readonly Form Frame = new FixtureFrame { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(900, 570) };
        private readonly Panel ribbon = new Panel { Height = 80, Width = 900 };
        private readonly Panel document = new Panel { Bounds = new Rectangle(0, 80, 900, 490) };
        internal readonly IntPtr Row, Books, Pages, Workspace;
        private readonly IntPtr navigationBacking;
        private int pageWidth = 151;
        internal readonly NativeLayout Layout;
        internal bool Vertical, Pinned, PagesOnLeft, Collapsed;

        internal Editor()
        {
            Frame.Controls.AddRange(new Control[] { ribbon, document });
            Frame.Show();
            // The horizontal desktop layout also has a full-document navigation
            // window behind the actual section and page controls.
            navigationBacking = Child(document.Handle, "OneNote::NavigationUI");
            Child(navigationBacking, "OneNote::NavigationUIHost");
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
            int top = Vertical ? HostChrome.Px(12, Layout.Dpi) : RowHeight;
            NativeLayout.Move(navigationBacking, document.ClientRectangle);
            ShowWindow(navigationBacking, Vertical ? 0 : 8);
            NativeLayout.Move(Row, Rectangle.FromLTRB(Vertical ? 0 : left, 0, w, RowHeight));
            NativeLayout.Move(Books, Rectangle.FromLTRB(0, Vertical ? RowHeight : 0, BookWidth, h));
            NativeLayout.Move(Pages, new Rectangle(PagesOnLeft ? left : w - pageWidth, top, pageWidth, h - top));
            NativeLayout.Move(Workspace, Rectangle.FromLTRB(left + (PagesOnLeft ? pageWidth : 0),
                top, PagesOnLeft ? w : w - pageWidth, h));
            ShowWindow(Books, (Vertical && !Collapsed) || (!Vertical && Pinned) ? 8 : 0);
            ShowWindow(Row, Vertical && Collapsed ? 0 : 8);
            // In vertical layout the page editor and page list cover the header
            // everywhere except above the notebook column.
            SetWindowPos(Row, Vertical ? new IntPtr(1) : IntPtr.Zero, 0, 0, 0, 0, 0x13);
            SetWindowPos(navigationBacking, new IntPtr(1), 0, 0, 0, 0, 0x13);
        }

        internal void ResizeHost()
        {
            ResizeHost(new Size(1010, 620));
        }
        internal void ResizeHost(Size size)
        {
            Frame.ClientSize = size;
            ribbon.Width = Frame.ClientSize.Width;
            document.Bounds = Rectangle.FromLTRB(0, ribbon.Bottom, Frame.ClientSize.Width, Frame.ClientSize.Height);
        }

        internal void ExerciseNativeReflow()
        {
            var section = Vertical ? Books : Row;
            int flashes = 0;
            Action checkPaint = delegate { if (TabCanPaint(section) || (Vertical && TabCanPaint(Row))) flashes++; };
            using (var sectionMonitor = new RowObserver(section, checkPaint))
            using (var headerMonitor = Vertical ? new RowObserver(Row, checkPaint) : null)
            {
                // Office returns the whole document to its native position,
                // then sizes each child. MoreTabs must still own the clip while
                // putting the document back in its reserved slot.
                ResizeHost(Frame.ClientSize);
                Layout.Reserve();
                Check(flashes == 0, "Reapplying the document reservation exposed native section tabs.");
                CheckHidden();

                // A splitter moves the page list before the workspace catches
                // up. Exercise a normal poll in the middle of that sequence.
                var list = Bounds(Pages);
                pageWidth += 19;
                if (!PagesOnLeft) list.X -= 19;
                list.Width = pageWidth;
                NativeLayout.Move(Pages, list);
                Layout.Reserve(true);
                Arrange();
                Layout.Reserve();
                Check(flashes == 0, "A mixed page-list and editor layout temporarily exposed native section tabs.");
                CheckHidden();
                Check(Vertical || TabCanPaint(navigationBacking), "Hiding sections clipped the full-document backing window.");
            }
        }

        internal Rectangle Bounds(IntPtr control) { return NativeLayout.Bounds(control, document.Handle); }
        internal IntPtr Hit(int x, int y) { return ChildWindowFromPointEx(document.Handle, new Point(x, y), 7); }

        private bool TabCanPaint(IntPtr handle)
        {
            if (!IsWindowVisible(handle) || !document.ClientRectangle.IntersectsWith(Bounds(handle))) return false;
            // An empty window region suppresses painting even if OneNote calls
            // ShowWindow and puts its original rectangle back before the next tick.
            var region = CreateRectRgn(0, 0, 0, 0);
            try { return GetWindowRgn(handle, region) != 1; } // NULLREGION
            finally { DeleteObject(region); }
        }

        internal IDisposable WatchTabRedraw(IntPtr handle, Action exposed)
        {
            return new RowObserver(handle, delegate { if (TabCanPaint(handle)) exposed(); });
        }

        internal void ExerciseRedraw(Rectangle slot)
        {
            int flashes = 0;
            var section = Vertical ? Books : Row;
            var native = Vertical ? new Rectangle(0, RowHeight, BookWidth, document.Height - RowHeight) :
                Rectangle.FromLTRB(Pinned ? BookWidth : 0, 0, document.Width, RowHeight);
            using (var monitor = new RowObserver(section, delegate { if (TabCanPaint(section)) flashes++; }))
            {
                // A transient unrelated child appears, moves, and disappears during hover.
                var adorner = Child(document.Handle, "MoreTabsFixtureHoverAdornment");
                NativeLayout.Move(adorner, new Rectangle(document.Width - 2, document.Height - 2, 1, 1));
                Layout.Reserve();
                NativeLayout.Move(adorner, new Rectangle(document.Width - 4, document.Height - 4, 1, 1));
                Layout.Reserve();
                ShowWindow(adorner, 0);
                Layout.Reserve();
                Check(flashes == 0, "An unrelated hover adornment temporarily restored the native section tabs.");

                Action hostRedraw = delegate {
                    // OneNote can raise the source navigation HWND as it relays a
                    // mouse move or performs an idle layout pass on another window.
                    ShowWindow(section, 0);
                    Check(SetWindowPos(section, IntPtr.Zero, native.X, native.Y, native.Width, native.Height, 0x0050),
                        "The fixture could not reproduce a native navigation redraw.");
                };
                monitor.Hover = hostRedraw;
                for (int i = 0; i < 4; i++)
                {
                    if ((i & 1) == 0) SendMessage(section, 0x0200, IntPtr.Zero, new IntPtr(0x00080010));
                    else hostRedraw();
                    Check(!TabCanPaint(section) && flashes == 0,
                        "A native section control could paint after a " + ((i & 1) == 0 ? "mouse" : "background") +
                        " redraw, before the MoreTabs timer ran.");
                    Layout.Reserve();
                    Check(flashes == 0 && Layout.StillReserved(slot), "Reconciliation flashed the native section control.");
                    CheckHidden();
                }
                Arrange();
                Check(!TabCanPaint(Row) && (!Vertical || !TabCanPaint(Books)) && flashes == 0,
                    "Replaying the complete native layout exposed a section header or notebook column.");
                Layout.Reserve();
                Check(flashes == 0, "Repairing a complete host layout exposed the section tabs.");
                CheckHidden();
                // Office sometimes parks an invisible source at zero size and
                // completes the same layout in a later message.
                ShowWindow(section, 0);
                NativeLayout.Move(section, Rectangle.Empty);
                Layout.Reserve();
                Check(!Layout.HiddenSectionHeaderBounds.IsEmpty, "A temporary native hide discarded the active section layout.");
                hostRedraw();
                Check(!TabCanPaint(section) && flashes == 0, "A temporarily hidden native control flashed when OneNote showed it again.");
                Layout.Reserve();
                CheckHidden();
            }
        }

        internal void CheckLocationNotifications()
        {
            const uint locationChanged = 0x800B;
            var adorner = Child(document.Handle, "MoreTabsFixtureHoverAdornment");
            NativeLayout.Move(adorner, new Rectangle(document.Width - 3, document.Height - 3, 1, 1));
            int wakes = 0;
            using (var activity = new NativeEditorActivity(Layout, delegate {}, delegate { wakes++; }))
            {
                Check(GetForegroundWindow() != Frame.Handle, "The native layout notification fixture must remain in the background.");
                var original = Bounds(Pages);
                var displaced = original;
                displaced.Y++;
                NativeLayout.Move(Pages, displaced);
                Check(Layout.SectionTabWindowDisplaced(Pages), "A native move of the page list was not tracked.");
                NotifyWinEvent(locationChanged, Pages, 0, 0);
                WaitForWake(delegate { return wakes > 0; });
                NativeLayout.Move(Pages, original);
                Check(!Layout.SectionTabWindowDisplaced(Pages) && !Layout.SectionTabWindowDisplaced(adorner),
                    "Our own final geometry or an unrelated control requested another reservation.");
                Application.DoEvents();
                int before = wakes;
                NotifyWinEvent(locationChanged, Pages, 0, 0);
                NotifyWinEvent(locationChanged, adorner, 0, 0);
                // The frame is an unconditional wake on this same hook. Use it
                // as a fence for the preceding events instead of sleeping to
                // guess when an event that should be ignored would arrive.
                NotifyWinEvent(locationChanged, Frame.Handle, 0, 0);
                WaitForWake(delegate { return wakes > before; });
                Check(wakes == before + 1, "Settled or unrelated controls woke the native layout hook.");
            }
        }

        private static void WaitForWake(Func<bool> arrived)
        {
            var elapsed = Stopwatch.StartNew();
            while (!arrived() && elapsed.ElapsedMilliseconds < 5000)
            {
                Application.DoEvents();
                System.Threading.Thread.Sleep(1);
            }
            Check(arrived(), "The background native location event never reached MoreTabs.");
            Application.DoEvents();
        }

        internal void CheckHidden()
        {
            var page = Bounds(Pages);
            var editor = Bounds(Workspace);
            var header = Layout.HiddenSectionHeaderBounds;
            var body = Layout.DocumentBounds;
            int inset = NativeSectionHeader.HeightFor(Layout.Dpi);
            int headerLeft = !Vertical && Pinned ? BookWidth : 0;
            Check(header == new Rectangle(body.Left + headerLeft, body.Top, body.Width - headerLeft, inset) &&
                page.Top == inset && editor.Top == inset && page.Bottom == body.Height && editor.Bottom == body.Height,
                "The section header " + header + " must span the editor " + editor + " and page list " + page +
                " inside the document " + body + " (expected header inset " + headerLeft + ", vertical=" + Vertical + ").");
            Check(Layout.VerticalTabs == Vertical, "Hiding tabs changed the detected native orientation.");
            Check(page.Width == pageWidth && Hit(page.Left + pageWidth / 2, page.Top + 15) == Pages,
                "The separate OneNote page list lost width or its mouse hit target.");
            if (Vertical)
            {
                Check((PagesOnLeft ? page.Left == 0 && editor.Left == page.Right : editor.Left == 0 && editor.Right == page.Left) &&
                    Hit(8, RowHeight + 10) == (PagesOnLeft ? Pages : Workspace) && Hit(editor.Left + 24, editor.Top + 18) == Workspace,
                    "Hiding the vertical notebook column failed to give its space to the page editor and list.");
            }
            else
            {
                Check(Hit(editor.Left + 21, inset) == Workspace && Hit(page.Left + 17, inset) == Pages,
                    "The editor or page list lost its first usable row below the section color.");
                if (Pinned) Check(Bounds(Books).Width == BookWidth && Hit(12, 8) == Books,
                    "Hiding the horizontal section row displaced the pinned notebook pane.");
            }
        }

        internal void CheckVisible()
        {
            Check(Layout.HiddenSectionHeaderBounds.IsEmpty, "The replacement header still covers the restored native tabs.");
            Check(TabCanPaint(Row) && (!Vertical || TabCanPaint(Books)),
                "Restoring the native section tabs left a native navigation surface clipped.");
            Check(Hit(Vertical ? 6 : Bounds(Row).Left + 8, 6) == Row, "The native section header lost its original mouse target.");
            Check(Bounds(Pages).Width == pageWidth && Hit(Bounds(Pages).Left + 10, RowHeight + 10) == Pages,
                "Restoring section tabs displaced the OneNote page list.");
            if (Vertical) Check(Hit(20, RowHeight + 20) == Books, "The vertical notebook tree was not restored.");
        }

        public void Dispose() { Layout.Dispose(); Frame.Dispose(); }
    }

    private static void Check(bool passed, string message)
    {
        if (!passed) throw new InvalidOperationException(message);
    }

    private static void CheckRapidResize(bool vertical, bool bottom)
    {
        using (var host = new Editor { Vertical = vertical, PagesOnLeft = vertical })
        using (var drag = new Timer { Interval = 25 })
        {
            host.Arrange();
            var store = new SessionStore(null);
            store.Change(s => s.ShowNativeSectionTabs = false);
            var pages = new PrototypeTests.TestPages();
            pages.Navigate("a/1");
            using (var strip = new PageStrip(host.Frame.Handle, pages, delegate {}, error => { throw error; }, store))
            {
                var layout = host.Layout;
                strip.Attach(layout.Reserve(atBottom: bottom), layout);
                strip.RestoreOrSeed();
                int step = 0, documentWrites = 0, writesDuringDrag = 0, previews = 0, flashes = 0;
                const int steps = 24;
                bool sizingOffice = false;
                var settledBody = Rectangle.Empty;
                Exception failure = null;
                Control.FromHandle(layout.Document).SizeChanged += delegate { if (!sizingOffice) documentWrites++; };
                strip.Host.SizeChanged += delegate { if (step > 0 && step < steps) previews++; };
                drag.Tick += delegate {
                    try
                    {
                        if (step < steps)
                        {
                            if (step == 0) NotifyWinEvent(10, host.Frame.Handle, 0, 0);
                            sizingOffice = true;
                            host.ResizeHost(new Size(900 + 4 * (step + 1), 570 + 2 * (step + 1)));
                            sizingOffice = false;
                        }
                        else if (step == steps)
                        {
                            writesDuringDrag = documentWrites;
                            NotifyWinEvent(11, host.Frame.Handle, 0, 0);
                            drag.Interval = 650;
                        }
                        else if (step == steps + 1)
                        {
                            Check(previews > 0 && writesDuringDrag < steps / 3,
                                "During " + steps + " host size changes the strip preview changed " + previews +
                                " times and MoreTabs resized the native document " + writesDuringDrag + " times.");
                            var slot = strip.Host.StripBounds;
                            Check(!slot.IsEmpty && slot.Width == host.Frame.ClientSize.Width &&
                                (bottom ? slot.Top == layout.DocumentBounds.Bottom : slot.Bottom == layout.DocumentBounds.Top),
                                "The released drag did not restore the final native document reservation.");
                            host.CheckHidden();
                            // Office can briefly move an enabled editor before moving the
                            // adjacent ribbon. Wake the regular (non-resize) layout pass.
                            settledBody = layout.DocumentBounds;
                            var intermediate = settledBody;
                            intermediate.Y += 3;
                            NativeLayout.Move(layout.Document, intermediate);
                            NotifyWinEvent(0x800B, host.Frame.Handle, 0, 0);
                            drag.Interval = 60;
                        }
                        else if (step == steps + 2)
                        {
                            Check(strip.Host.Visible && strip.Host.Enabled && !layout.HiddenSectionHeaderBounds.IsEmpty &&
                                strip.AtBottom == bottom, "A transient document/ribbon mismatch detached or moved the strip.");
                            NativeLayout.Move(layout.Document, settledBody);
                            drag.Interval = 350;
                        }
                        else
                        {
                            Check(layout.StillReserved(strip.Host.StripBounds) && layout.AtBottom == bottom,
                                "The original native layout was not recovered after the transient document move.");
                            host.CheckHidden();
                            drag.Stop();
                            Application.ExitThread();
                        }
                        step++;
                    }
                    catch (Exception e) { failure = e; drag.Stop(); Application.ExitThread(); }
                };
                using (host.WatchTabRedraw(host.Row, delegate { flashes++; }))
                using (vertical ? host.WatchTabRedraw(host.Books, delegate { flashes++; }) : null)
                {
                    drag.Start();
                    Program.RunInteractive(layout, strip, null);
                }
                if (failure != null) throw failure;
                Check(step == steps + 4, "The rapid resize test exited before the frame settled.");
                Check(flashes == 0, "Native section tabs flashed during an interactive resize or its final layout.");
                Console.WriteLine("PASS " + (vertical ? "vertical" : "horizontal") + " sections, " +
                    (bottom ? "bottom" : "top") + " dock, " + steps + " rapid host size changes, " +
                    writesDuringDrag + " native document resizes from MoreTabs during the drag.");
            }
        }
    }

    internal static void Run()
    {
        foreach (bool vertical in new[] { false, true })
            foreach (bool bottom in new[] { false, true }) CheckRapidResize(vertical, bottom);
        foreach (bool dockBottom in new[] { false, true })
        foreach (bool pagesLeft in new[] { false, true })
        using (var host = new Editor { Pinned = !pagesLeft, PagesOnLeft = pagesLeft })
        {
            host.Arrange();
            var slot = host.Layout.Reserve(atBottom: dockBottom);
            host.CheckVisible();
            host.Layout.SetNativeSectionTabsVisible(false);
            host.CheckHidden();
            host.ExerciseRedraw(slot);
            host.ExerciseNativeReflow();
            host.CheckLocationNotifications();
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
            host.ExerciseRedraw(slot);
            host.ExerciseNativeReflow();
            host.CheckLocationNotifications();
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
            host.CheckHidden();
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
        foreach (bool vertical in new[] { false, true })
        using (var host = new Editor { Vertical = vertical })
        {
            host.Arrange();
            host.Layout.Reserve();
            var section = vertical ? host.Books : host.Row;
            var bounds = host.Bounds(section);
            var source = CreateRectRgn(1, 1, bounds.Width - 1, bounds.Height);
            var expected = CreateRectRgn(1, 1, bounds.Width - 1, bounds.Height);
            var actual = CreateRectRgn(0, 0, 0, 0);
            try
            {
                Check(SetWindowRgn(section, source, true) != 0, "The fixture could not set OneNote's native navigation region.");
                source = IntPtr.Zero; // USER now owns the region.
                host.Layout.SetNativeSectionTabsVisible(false);
                host.CheckHidden();
                host.Layout.SetNativeSectionTabsVisible(true);
                Check(GetWindowRgn(section, actual) != 0 && EqualRgn(expected, actual),
                    "Showing native tabs discarded OneNote's original navigation region.");
                host.CheckVisible();
            }
            finally
            {
                if (source != IntPtr.Zero) DeleteObject(source);
                DeleteObject(expected);
                DeleteObject(actual);
            }
        }
        Console.WriteLine("PASS native section tab mouse and idle redraws, header insets, page-list hits, pinned notebooks, orientation changes, resizing and restoration in both docks.");
    }
}
