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
        internal readonly IntPtr Canvas;
        internal IntPtr NestedPages;
        private IntPtr search, fullPage;

        internal void AddPageCommands()
        {
            var editor = NestedPages == IntPtr.Zero ? Workspace : Canvas;
            search = Child(editor, "MoreTabsFixtureSearch");
            fullPage = Child(editor, "MoreTabsFixtureFullPage");
            Arrange();
        }

        internal void CheckPageCommands(Rectangle expectedEditor)
        {
            var first = NativeLayout.Bounds(search, Frame.Handle);
            var last = NativeLayout.Bounds(fullPage, Frame.Handle);
            Check(first.Left == expectedEditor.Right - 64 && last.Right == expectedEditor.Right - 8 &&
                first.Top == expectedEditor.Top + 6 && last.Top == first.Top,
                "Search or Full Page View remained in the old page-list column: " + first + ", " + last + ", editor " + expectedEditor);
        }
        private readonly IntPtr navigationBacking, rail;
        private int pageWidth = 151;
        internal int RailWidth, HorizontalGutter;
        internal readonly NativeLayout Layout;
        internal bool Vertical, Pinned, PagesOnLeft, Collapsed;

        internal Editor(Func<OfficeThemePreference> readTheme = null)
        {
            Frame.Controls.AddRange(new Control[] { ribbon, document });
            Frame.Show();
            // Some installations keep a full-document navigation window
            // behind the separate section and page controls.
            navigationBacking = Child(document.Handle, "OneNote::NavigationUI");
            Child(navigationBacking, "OneNote::NavigationUIHost");
            rail = Child(document.Handle, "MoreTabsFixtureAppRail");
            Row = Child(document.Handle, "OneNote::NavigationUI");
            Books = Child(document.Handle, "OneNote::NavigationUI");
            Pages = Child(document.Handle, "OneNote::NavigationUI");
            Workspace = Child(document.Handle, "OneNote::CWorkspace");
            Canvas = Child(Workspace, "OneNote::DocumentCanvas");
            int lastWidth = document.Width;
            document.SizeChanged += delegate {
                if (lastWidth != document.Width) { DocumentWidthChanges++; lastWidth = document.Width; }
                Arrange();
            };
            Arrange();
            Layout = new NativeLayout(Frame.Handle, document.Handle, ribbon.Handle, readTheme: readTheme);
        }

        private static IntPtr Child(IntPtr parent, string name)
        {
            return RibbonShadowFixture.CreateChild(parent, name, new Rectangle(0, 0, 40, 40));
        }

        internal bool ResponsiveRow;
        internal int ExtraRowHeight, DocumentWidthChanges;

        internal void Arrange()
        {
            int w = document.ClientSize.Width, h = document.ClientSize.Height;
            int left = Vertical ? RailWidth + (Collapsed ? 0 : BookWidth) : (Pinned ? BookWidth : 0);
            int rowHeight = ResponsiveRow && !Vertical ? (w > 1000 ? 48 : 43) + ExtraRowHeight : RowHeight;
            int top = Vertical ? HostChrome.Px(12, Layout.Dpi) : rowHeight;
            NativeLayout.Move(navigationBacking, document.ClientRectangle);
            ShowWindow(navigationBacking, Vertical && Collapsed ? 0 : 8);
            NativeLayout.Move(rail, new Rectangle(0, 0, RailWidth, h));
            ShowWindow(rail, Vertical && RailWidth > 0 ? 8 : 0);
            NativeLayout.Move(Row, Rectangle.FromLTRB(Vertical ? 0 : left, 0, w, rowHeight));
            NativeLayout.Move(Books, new Rectangle(Vertical ? RailWidth : 0, Vertical ? RowHeight : 0, BookWidth,
                Vertical ? h - RowHeight : h));
            int right = w;
            if (!Vertical && HorizontalGutter > 0)
            {
                left += HorizontalGutter;
                right -= HorizontalGutter;
                top += HorizontalGutter - 1;
            }
            NativeLayout.Move(Pages, new Rectangle(PagesOnLeft ? left : right - pageWidth, top, pageWidth, h - top));
            NativeLayout.Move(Workspace, Rectangle.FromLTRB(left + (PagesOnLeft ? pageWidth : 0),
                top, PagesOnLeft ? right : right - pageWidth, h));
            if (NestedPages != IntPtr.Zero)
            {
                ShowWindow(Pages, 0);
                NativeLayout.Move(Workspace, Rectangle.FromLTRB(left, top, right, h));
                int width = right - left, height = h - top;
                NativeLayout.Move(NestedPages, new Rectangle(PagesOnLeft ? 0 : width - pageWidth, 0, pageWidth, height));
                NativeLayout.Move(Canvas, new Rectangle(PagesOnLeft ? pageWidth : 0, 0, width - pageWidth, height));
            }
            if (search != IntPtr.Zero)
            {
                // Office lays these out from the document width on its own layout pass.
                // Merely resizing CWorkspace or DocumentCanvas does not reposition them.
                int editorWidth = right - left - pageWidth;
                NativeLayout.Move(search, new Rectangle(editorWidth - 64, 6, 22, 22));
                NativeLayout.Move(fullPage, new Rectangle(editorWidth - 30, 6, 22, 22));
            }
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

        internal void SetPageListWidth(int width)
        {
            pageWidth = width;
            Arrange();
        }

        internal void PutPagesInWorkspace()
        {
            NestedPages = Child(Workspace, "OneNote::NavigationUIHost");
            Arrange();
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
        private IntPtr FrameHit(int x, int y)
        {
            var point = new Point(x, y);
            IntPtr child = ChildWindowFromPointEx(Frame.Handle, point, 7);
            if (child != document.Handle) return child;
            var local = document.PointToClient(Frame.PointToScreen(point));
            return Hit(local.X, local.Y);
        }

        internal Rectangle EditorArea()
        {
            int height = HostChrome.StripHeight(Layout.Dpi, Layout.ShowCaptions, Layout.AtBottom);
            return Rectangle.FromLTRB(0, ribbon.Bottom + (Layout.AtBottom ? 0 : height), Frame.ClientSize.Width,
                Frame.ClientSize.Height - (Layout.AtBottom ? height : 0));
        }

        internal void CheckReplayBeforePoll()
        {
            // The live failure was a page list and editor jumping by one notebook
            // column while everything in front of that column remained clipped.
            // Check where those two real HWNDs appear and take input during each
            // native layout, before any MoreTabs event, timer or repair can run.
            var list = NativeLayout.Bounds(Pages, Frame.Handle);
            var editor = NativeLayout.Bounds(Workspace, Frame.Handle);
            for (int i = 0; i < 12; i++)
            {
                if ((i & 3) == 2)
                {
                    // The live host sometimes replaced its own source region as
                    // it restored the tabs. Exercise that before the next poll.
                    Check(SetWindowRgn(Row, IntPtr.Zero, true) != 0, "The fixture could not restore the native row region.");
                    if (Vertical) Check(SetWindowRgn(Books, IntPtr.Zero, true) != 0,
                        "The fixture could not restore the vertical section column region.");
                }
                Arrange();
                var actualList = NativeLayout.Bounds(Pages, Frame.Handle);
                var actualEditor = NativeLayout.Bounds(Workspace, Frame.Handle);
                var cap = Layout.HiddenSectionHeaderBounds;
                int capX = cap.Left + cap.Width / 2;
                var atDock = FrameHit(capX, cap.Top - 1);
                var atBand = FrameHit(capX, cap.Bottom - 1);
                Check(actualList == list && actualEditor == editor &&
                    FrameHit(list.Left + 4, list.Top + 4) == Pages &&
                    FrameHit(editor.Left + 4, editor.Top + 4) == Workspace &&
                    atDock != Row && atBand != Row && (!Vertical || (atDock != Books && atBand != Books)),
                    "Native pane replay moved or covered visible content before the next poll: list " +
                    list + " -> " + actualList + ", editor " + editor + " -> " + actualEditor +
                    ", vertical=" + Vertical + ", pages on left=" + PagesOnLeft + ", bottom=" + Layout.AtBottom + ".");
            }
        }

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
                var original = NativeLayout.Bounds(document.Handle, Frame.Handle);
                var displaced = original;
                displaced.Y++;
                NativeLayout.Move(document.Handle, displaced);
                Check(Layout.DocumentDisplaced, "A native move of the document was not tracked.");
                NotifyWinEvent(locationChanged, document.Handle, 0, 0);
                WaitForWake(delegate { return wakes > 0; });
                NativeLayout.Move(document.Handle, original);
                Check(!Layout.DocumentDisplaced && !Layout.SectionTabWindowDisplaced(Pages) && !Layout.SectionTabWindowDisplaced(adorner),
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

        internal void CheckSidebarNotifications()
        {
            var sidebar = Vertical ? rail : Books;
            Layout.Reserve();
            var side = NativeLayout.Bounds(sidebar, Frame.Handle);
            var editor = NativeLayout.Bounds(Workspace, Frame.Handle);
            var list = NativeLayout.Bounds(Pages, Frame.Handle);
            int wakes = 0;
            using (var watcher = new NativeEditorActivity(Layout, delegate {}, delegate { wakes++; }))
            {
                Arrange();
                Check(NativeLayout.Bounds(sidebar, Frame.Handle) != side && Layout.SectionTabWindowDisplaced(sidebar),
                    "A native replay did not trigger the separate sidebar repair.");
                NotifyWinEvent(0x800B, sidebar, 0, 0);
                WaitForWake(delegate { return NativeLayout.Bounds(sidebar, Frame.Handle) == side; });
                Check(wakes == 0 && NativeLayout.Bounds(Workspace, Frame.Handle) == editor &&
                    NativeLayout.Bounds(Pages, Frame.Handle) == list,
                    "Repairing the notebook sidebar displaced content or requested a full layout.");
                CheckHidden();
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
            var page = NativeLayout.Bounds(Pages, Frame.Handle);
            var editor = NativeLayout.Bounds(Workspace, Frame.Handle);
            var header = Layout.HiddenSectionHeaderBounds;
            var body = EditorArea();
            int inset = NativeSectionHeader.HeightFor(Layout.Dpi);
            int headerLeft = Vertical ? RailWidth : (Pinned ? BookWidth : 0) + HorizontalGutter;
            int headerRight = body.Right - (Vertical ? 0 : HorizontalGutter);
            Check(header == Rectangle.FromLTRB(body.Left + headerLeft, body.Top, headerRight, body.Top + inset) &&
                page.Top == header.Bottom && editor.Top == header.Bottom && page.Bottom == body.Bottom && editor.Bottom == body.Bottom,
                "The section header " + header + " must span the editor " + editor + " and page list " + page +
                " inside the document " + body + " (expected header inset " + headerLeft + ", vertical=" + Vertical + ").");
            Check(Layout.VerticalTabs == Vertical, "Hiding tabs changed the detected native orientation.");
            Check(page.Width == pageWidth && FrameHit(page.Left + pageWidth / 2, page.Top + 15) == Pages,
                "The separate OneNote page list lost width or its mouse hit target.");
            if (Vertical)
            {
                Check((PagesOnLeft ? page.Left == RailWidth && editor.Left == page.Right : editor.Left == RailWidth && editor.Right == page.Left) &&
                    FrameHit(RailWidth + 8, header.Bottom + 10) == (PagesOnLeft ? Pages : Workspace) &&
                    FrameHit(editor.Left + 24, editor.Top + 18) == Workspace,
                    "Hiding the vertical notebook column failed to give its space to the page editor and list.");
                if (RailWidth > 0) Check(FrameHit(RailWidth / 2, header.Bottom + 24) == rail,
                    "Hiding the notebook column took the native app rail's mouse target.");
            }
            else
            {
                Check(FrameHit(editor.Left + 21, header.Bottom) == Workspace && FrameHit(page.Left + 17, header.Bottom) == Pages,
                    "The editor or page list lost its first usable row below the section color.");
                if (Pinned) Check(Bounds(Books).Width == BookWidth && FrameHit(12, body.Top + 8) == Books,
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
                                (bottom ? slot.Top == host.EditorArea().Bottom : slot.Bottom == host.EditorArea().Top),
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
        foreach (bool pagesLeft in new[] { false, true })
        foreach (bool bottom in new[] { false, true })
        using (var host = new Editor { Vertical = vertical, PagesOnLeft = pagesLeft, HorizontalGutter = vertical ? 0 : 8 })
        {
            host.Arrange();
            var slot = host.Layout.Reserve(atBottom: bottom);
            host.Layout.SetNativeSectionTabsVisible(false);
            host.CheckHidden();
            host.CheckReplayBeforePoll();
            Check(host.Layout.StillReserved(slot), "A native pane replay lost the dock.");
            host.Layout.SetNativeSectionTabsVisible(true);
            host.CheckVisible();
        }
        Console.WriteLine("PASS native page-list and editor bounds and hit targets survive repeated native child replays before a MoreTabs poll in both layouts and docks.");
        foreach (bool vertical in new[] { false, true })
            foreach (bool bottom in new[] { false, true }) CheckRapidResize(vertical, bottom);
        using (var host = new Editor { Vertical = true, PagesOnLeft = true, RailWidth = 40 })
        {
            host.Arrange();
            host.Layout.Reserve();
            host.Layout.SetNativeSectionTabsVisible(false);
            host.CheckHidden();
            host.CheckReplayBeforePoll();
            host.CheckSidebarNotifications();
            host.Layout.SetNativeSectionTabsVisible(true);
            Check(host.Bounds(host.Books).Left == host.RailWidth, "Restoring the notebook column covered the app rail.");
        }
        foreach (bool dockBottom in new[] { false, true })
        foreach (bool pagesLeft in new[] { false, true })
        using (var host = new Editor { Pinned = !pagesLeft, PagesOnLeft = pagesLeft })
        {
            host.Arrange();
            var slot = host.Layout.Reserve(atBottom: dockBottom);
            host.CheckVisible();
            host.Layout.SetNativeSectionTabsVisible(false);
            host.CheckHidden();
            if (host.Pinned)
            {
                host.CheckReplayBeforePoll();
                host.CheckSidebarNotifications();
            }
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
            host.SetPageListWidth(host.Bounds(host.Pages).Width + 20);
            var newer = NativeLayout.Bounds(host.Pages, host.Frame.Handle);
            host.Layout.SetNativeSectionTabsVisible(true);
            var restored = NativeLayout.Bounds(host.Pages, host.Frame.Handle);
            Check(restored.Width == newer.Width && restored.Bottom == newer.Bottom && restored.Left == newer.Left &&
                host.Bounds(host.Pages).Top == RowHeight, "Restoring the native row lost a newer pane width or left page titles behind the row.");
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
        using (var host = new Editor())
        {
            host.Layout.Reserve();
            var doc = host.Layout.Document;
            var original = NativeLayout.Bounds(doc, host.Frame.Handle);
            var shape = CreateRectRgn(2, 1, original.Width - 1, original.Height - 2);
            var expected = CreateRectRgn(2, 1, original.Width - 1, original.Height - 2);
            var actual = CreateRectRgn(0, 0, 0, 0);
            try
            {
                Check(SetWindowRgn(doc, shape, true) != 0, "The fixture could not set OneNote's document region.");
                shape = IntPtr.Zero;
                host.Layout.SetNativeSectionTabsVisible(false);
                host.CheckHidden();
                Check(GetWindowRgn(doc, actual) != 0 && EqualRgn(expected, actual),
                    "Hiding the native tabs replaced the host's existing document region.");
                host.Layout.SetNativeNavigationVisible(false, false);
                host.CheckHidden();
                Check(host.Layout.PageListUnavailable && !host.Layout.SectionTabsUnavailable &&
                    !host.Layout.ProjectionActive && GetWindowRgn(doc, actual) != 0 && EqualRgn(expected, actual),
                    "The page-list fallback replaced the Office mask or lost the independent section setting.");
                host.Layout.SetNativeNavigationVisible(true, true);
                Check(NativeLayout.Bounds(doc, host.Frame.Handle) == original &&
                    GetWindowRgn(doc, actual) != 0 && EqualRgn(expected, actual),
                    "Restoring the native tabs changed the document's bounds or original window region.");
            }
            finally
            {
                if (shape != IntPtr.Zero) DeleteObject(shape);
                DeleteObject(expected);
                DeleteObject(actual);
            }
        }
        Console.WriteLine("PASS native section tab mouse and idle redraws, header insets, page-list hits, pinned notebooks, orientation changes, resizing and restoration in both docks.");
    }
}
