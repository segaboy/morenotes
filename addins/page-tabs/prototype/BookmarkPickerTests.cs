using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Xml.Linq;

internal static class BookmarkPickerTests
{
    [DllImport("user32.dll")] private static extern IntPtr GetDesktopWindow();
    private static void Check(bool success, string message)
    {
        if (!success) throw new InvalidOperationException(message);
    }

    private static PickerRow Row(ToolStripDropDownItem parent, string id)
    {
        return parent.DropDownItems.OfType<PickerRow>().Single(r => (string)r.Tag == id);
    }

    private static PickerRow Browse(ToolStripDropDownItem parent, string id)
    {
        var row = Row(parent, id);
        row.ShowDropDown();
        return row;
    }

    private static void ClickStar(PickerRow row, bool saved)
    {
        Check(row.Bookmarked != saved && !row.BookmarkBounds.IsEmpty, "Wrong initial star on " + row.AccessibleName + ".");
        var owner = row.GetCurrentParent();
        string id = (string)row.Tag, name = row.AccessibleName;
        PrototypeTests.ClickInlineTarget(row, row.BookmarkBounds);
        Check(owner.Visible && owner.Items.OfType<PickerRow>().Single(r => (string)r.Tag == id).Bookmarked == saved,
            "Bookmarking " + name + " failed to update its star in the open picker.");
    }

    private static void Reopen(BookmarkButton menu)
    {
        menu.HideDropDown();
        menu.ShowDropDown();
    }

    private static BookmarkHeader Notebook(BookmarkButton menu, string id)
    {
        return menu.DropDownItems.OfType<BookmarkHeader>().Single(h => h.Notebook.Id == id);
    }

    private static PageMenuRow Page(BookmarkButton menu, string id)
    {
        return menu.DropDownItems.OfType<PageMenuRow>().Single(r => r.Available && r.HasPage && ((SavedPage)r.Tag).Id == id);
    }

    private static void CheckVisiblePages(BookmarkButton menu, params string[] ids)
    {
        var actual = menu.DropDownItems.OfType<PageMenuRow>().Where(r => r.Available && r.HasPage)
            .Select(r => ((SavedPage)r.Tag).Id).OrderBy(id => id);
        Check(menu.DropDown.Visible && actual.SequenceEqual(ids.OrderBy(id => id)),
            "The open bookmarks menu did not immediately show the expected pages: " + String.Join(", ", ids));
    }

    private static PageMenuRow BlankSection(BookmarkButton menu, string id, bool expectShrug = false)
    {
        var row = menu.DropDownItems.OfType<PageMenuRow>().Single(r => !r.HasPage && ((BookmarkLocation)r.Tag).SectionId == id);
        Check(row.CloseBounds.IsEmpty && row.PinBounds.IsEmpty && row.BookmarkBounds.IsEmpty &&
            !row.SectionCloseBounds.IsEmpty && !row.PickerBounds.IsEmpty && row.SectionCloseBounds.Right <= row.PickerBounds.Left,
            "An empty section must have its own actions and leave the page area blank.");
        using (var picture = new Bitmap(menu.DropDown.Width, menu.DropDown.Height))
        {
            menu.DropDown.DrawToBitmap(picture, menu.DropDown.ClientRectangle);
            var face = PageMenuRow.FaceBounds(row, ((TabRenderer)menu.DropDown.Renderer).Dpi);
            face.Offset(row.Bounds.Location);
            var left = Rectangle.FromLTRB(face.Left + 5, face.Top + face.Height / 4,
                face.Right - row.SectionWidth - 3, face.Bottom - face.Height / 4);
            Color fill = picture.GetPixel(left.Left, left.Top);
            int inkPixels = 0;
            for (int y = left.Top; y < left.Bottom; y++)
                for (int x = left.Left; x < left.Right; x++)
                    if (picture.GetPixel(x, y) != fill) inkPixels++;
            Check(expectShrug ? inkPixels >= 12 : inkPixels == 0,
                "Only a section left behind by its last page should show the shrug.");
        }
        return row;
    }

    private sealed class TrashPages : PrototypeTests.TestPages, IPickerTrash, INotebookDiscovery, INotebookSync
    {
        internal int Calls;
        internal bool Permanent;
        internal Action DuringDelete;
        internal string DeletedId, ParentId;
        internal string SyncedId, OpenedPath;
        internal int SyncCalls, OpenCalls;
        internal bool RefuseSync;
        internal const string ClosedPath = "https://example.test/Closed";
        public System.Threading.Tasks.Task<XElement[]> LocalNotebooks(string[] open, System.Threading.CancellationToken cancel)
        {
            return System.Threading.Tasks.Task.FromResult(new XElement[0]);
        }
        public System.Threading.Tasks.Task<XElement> CloudNotebooks(bool connect, System.Threading.CancellationToken cancel)
        {
            return System.Threading.Tasks.Task.FromResult(new XElement("result", new XElement("Notebook",
                new XAttribute("name", "Closed"), new XAttribute("path", ClosedPath))));
        }
        public BookmarkNotebook OpenExistingNotebook(string path)
        {
            OpenCalls++;
            OpenedPath = path;
            return new BookmarkNotebook("reopened", "Closed", Color.Empty, path);
        }
        public void SyncNotebook(string id)
        {
            SyncCalls++;
            if (RefuseSync) throw new InvalidOperationException("Fixture sync error.");
            SyncedId = id;
        }
        public System.Threading.Tasks.Task DeleteItem(string parentId, XElement selected, bool permanently)
        {
            ParentId = parentId;
            DeletedId = (string)selected.Attribute("ID");
            Calls++;
            Permanent = permanently;
            if (DuringDelete != null) DuringDelete();
            return System.Threading.Tasks.Task.FromResult(0);
        }
    }

    private static void ChooseDelete(PickerRow row, DialogResult choice, bool open = true, bool failed = false)
    {
        var parent = (BookmarkPickerMenu)row.Owner;
        if (open) PrototypeTests.ClickInlineTarget(row, row.TrashBounds);
        var choices = parent.DeleteChoices;
        var entries = choices.Items.OfType<ToolStripMenuItem>().ToArray();
        Check(parent.Visible && choices.Visible && choices.OwnerItem == row && choices.AccessibleName.Contains(row.AccessibleName) &&
            choices.Items.Count == 3 && entries.Length == 3 && entries[0].Selected && entries[0].Text == "Cancel" &&
            entries[1].Text == "Delete Permanently" && entries[2].Text.StartsWith("Move to "),
            "Delete must show only the three commands with Cancel selected and an accessible target.");
        var bounds = parent.RectangleToScreen(row.Bounds);
        var work = Screen.FromRectangle(bounds).WorkingArea;
        Check(work.Contains(choices.Bounds) && choices.Top < bounds.Bottom && choices.Bottom > bounds.Top &&
            (choices.Left == parent.Right - 1 || choices.Right == parent.Left + 1 ||
            (work.Right - parent.Right < choices.Width && parent.Left - work.Left < choices.Width)),
            "The delete menu must open beside the originating row on its monitor.");
        var command = choices.Items.OfType<ToolStripMenuItem>().Single(i => choice == DialogResult.Cancel ? i.Text == "Cancel" :
            choice == DialogResult.Yes ? i.Text.StartsWith("Move to ") : i.Text == "Delete Permanently");
        PrototypeTests.LeftClickItem(command);
        Check(!choices.Visible, "The delete confirmation stayed open.");
        Check(parent.Visible == (choice == DialogResult.Cancel || failed), "The originating picker should close only after a successful deletion.");
    }

    private static void CheckFolderTrash()
    {
        var pages = new TrashPages();
        var state = new WorkingSet();
        string deleteError = null;
        var picker = new BookmarkPicker(pages, () => state, edit => edit(state), delegate {}, message => deleteError = message);
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new Point(-16000, -16000) })
        using (var strip = new ToolStrip { Renderer = new TabRenderer(Color.White, 144, false, false, MoreTabsTheme.NotebookColors) })
        using (var root = new ToolStripDropDownButton("Pick a page"))
        {
            frame.Controls.Add(strip);
            strip.Items.Add(root);
            picker.Attach(root);
            frame.Show();
            root.ShowDropDown();
            var book = Browse(root, "b");
            var folder = Row(book, "g");
            Check(book.PinBounds.IsEmpty && folder.PinBounds.IsEmpty && !book.TrashBounds.IsEmpty && !folder.TrashBounds.IsEmpty &&
                book.SyncBounds.Left == book.BookmarkBounds.Right && book.SyncBounds.Right == book.TrashBounds.Left &&
                folder.SyncBounds.IsEmpty && folder.TrashBounds.Left == folder.BookmarkBounds.Right &&
                folder.TrashBounds.Right < folder.Width, "The trash target must be separate from the star and submenu arrow.");
            PrototypeTests.ClickInlineTarget(book, book.SyncBounds, false);
            Check(pages.SyncCalls == 0, "Dragging off a notebook sync button must cancel.");
            PrototypeTests.ClickInlineTarget(book, book.SyncBounds);
            Check(pages.SyncedId == "b" && pages.SyncCalls == 1 && pages.OpenCalls == 0 && pages.Calls == 0 &&
                !book.Bookmarked && root.DropDown.Visible, "The first click must sync only the requested open notebook.");
            book.Select();
            pages.RefuseSync = true;
            var f9 = Message.Create(root.DropDown.Handle, 0x0100, (IntPtr)Keys.F9, IntPtr.Zero);
            Check(root.DropDown.PreProcessMessage(ref f9) && pages.SyncCalls == 2 && deleteError.Contains("Fixture sync error"),
                "A failed keyboard sync must report the error.");
            pages.RefuseSync = false;
            deleteError = null;
            book.ShowDropDown();
            folder.ShowDropDown();
            var section = Browse(folder, "bs");
            var pick = Row(section, "b/1");
            Check(section.SyncBounds.IsEmpty && pick.SyncBounds.IsEmpty && section.PinBounds.IsEmpty &&
                section.BookmarkBounds.Right == section.TrashBounds.Left && !pick.PinBounds.IsEmpty &&
                pick.PinBounds.Right == pick.BookmarkBounds.Left && pick.TrashBounds.Left == pick.BookmarkBounds.Right, "Picker actions are out of order.");
            PrototypeTests.ClickInlineTarget(pick, pick.PinBounds);
            PrototypeTests.ClickInlineTarget(pick, pick.PinBounds);
            Check(pick.Pinned && !pick.Bookmarked && state.Tabs.Count == 1 && state.Tabs[0].Page.Id == "b/1" &&
                state.Tabs[0].Pinned && pages.Calls == 0 && section.DropDown.Visible, "The pin must keep one pinned tab and leave the picker open.");
            folder.HideDropDown();
            PrototypeTests.ClickInlineTarget(folder, folder.TrashBounds, false);
            Check(!((BookmarkPickerMenu)book.DropDown).DeleteChoices.Visible, "Dragging off the trash icon opened confirmation.");
            PrototypeTests.ClickInlineTarget(folder, folder.TrashBounds);
            var choices = ((BookmarkPickerMenu)book.DropDown).DeleteChoices;
            var enter = Message.Create(choices.Handle, 0x0100, (IntPtr)Keys.Enter, IntPtr.Zero);
            Check(choices.PreProcessMessage(ref enter), "The default cancel command did not accept Enter.");
            Application.DoEvents();
            Check(!choices.Visible && pages.Calls == 0, "Enter on the initial choice must cancel deletion.");
            PrototypeTests.ClickInlineTarget(folder, folder.TrashBounds);
            book.HideDropDown();
            Check(!choices.Visible && pages.Calls == 0, "Closing the parent also needs to cancel its pending deletion.");
            book.ShowDropDown();
            folder = Row(book, "g");
            ChooseDelete(folder, DialogResult.Cancel);
            Check(pages.Calls == 0 && Row(book, "g") == folder, "Cancel changed the hierarchy.");
            folder.SetBookmark(true);
            ChooseDelete(folder, DialogResult.Yes);
            Check(pages.Calls == 1 && pages.ParentId == "b" && pages.DeletedId == "g" && !pages.Permanent && !state.BookmarkedSections.Any() &&
                !book.DropDownItems.OfType<PickerRow>().Any(), "Recycling a folder did not update its row and bookmarks.");
            Check(!root.DropDown.Visible, "Recycling a nested item left the root picker open.");
            root.ShowDropDown();
            book = Browse(root, "b");
            folder = Row(book, "g");
            folder.Select();
            var del = Message.Create(book.DropDown.Handle, 0x0100, (IntPtr)Keys.Delete, IntPtr.Zero);
            Check(book.DropDown.PreProcessMessage(ref del), "Delete key was ignored.");
            ChooseDelete(folder, DialogResult.No, false);
            Check(pages.Calls == 2 && pages.Permanent,
                "Keyboard deletion must confirm and call the explicitly selected mode.");
            root.ShowDropDown();
            book = Browse(root, "b");
            folder = Browse(book, "g");
            section = Browse(folder, "bs");
            var page = Row(section, "b/1");
            ChooseDelete(page, DialogResult.Cancel);
            Check(pages.Calls == 2, "Cancelling page deletion changed data.");
            ChooseDelete(page, DialogResult.Yes);
            Check(pages.DeletedId == "b/1" && pages.ParentId == "bs" && !pages.Permanent, "Wrong page deleted.");
            root.ShowDropDown();
            book = Browse(root, "b");
            folder = Browse(book, "g");
            section = Row(folder, "bs");
            ChooseDelete(section, DialogResult.Yes);
            Check(pages.DeletedId == "bs" && pages.ParentId == "g", "Wrong section deleted.");
            root.ShowDropDown();
            book = Row(root, "b");
            ChooseDelete(book, DialogResult.No);
            Check(pages.DeletedId == "b" && pages.ParentId == "" && pages.Calls == 5, "Wrong notebook deleted.");
            root.ShowDropDown();
            var closed = Row(root, NotebookDiscovery.PathId + TrashPages.ClosedPath);
            ChooseDelete(closed, DialogResult.Cancel);
            Check(pages.OpenCalls == 0 && pages.DeletedId == "b" && !closed.IsDisposed, "Cancelling deleted or opened a closed notebook.");
            PrototypeTests.ClickInlineTarget(closed, closed.SyncBounds);
            Check(pages.OpenedPath == TrashPages.ClosedPath && pages.OpenCalls == 1 && pages.SyncedId == "reopened" &&
                pages.SyncCalls == 3 && pages.Calls == 5, "Sync must resolve a closed notebook to its own OneNote ID.");
            ChooseDelete(closed, DialogResult.No);
            Check(pages.DeletedId == NotebookDiscovery.PathId + TrashPages.ClosedPath && pages.Permanent && pages.Calls == 6 &&
                root.DropDownItems.Cast<ToolStripItem>().Any(l => !l.Enabled && l.Text == "No known closed notebooks"),
                "Closed notebook deletion used the wrong target or left a stale notebook in the category.");
            root.HideDropDown();
            using (var list = new BookmarkPickerMenu { Renderer = strip.Renderer })
            {
                var work = Screen.FromControl(frame).WorkingArea;
                var location = new BookmarkLocation(pages.BookB, "Sketches", Color.Empty, "bs");
                foreach (bool rightEdge in new[] { false, true })
                {
                    picker.ShowSection(list, location, frame, new Point(rightEdge ? work.Right - 1 : work.Left + 1, work.Bottom - 1), true);
                    var last = list.Items.OfType<PickerRow>().Last();
                    PrototypeTests.ClickInlineTarget(last, last.TrashBounds);
                    int press = unchecked(Environment.TickCount + 1);
                    list.DismissOnOutsidePress(list.Handle, press);
                    list.DismissOnOutsidePress(list.DeleteChoices.Handle, press);
                    Check(list.Visible && list.DeleteChoices.Visible, "Clicks inside the picker or its confirmation dismissed it.");
                    Check(rightEdge ? list.DeleteChoices.Right == list.Left + 1 : list.DeleteChoices.Left == list.Right - 1,
                        "The delete menu must open toward the available side of the picker.");
                    ChooseDelete(last, DialogResult.Cancel, false);
                    list.DismissOnOutsidePress(rightEdge ? strip.Handle : frame.Handle, unchecked(Environment.TickCount + 1));
                    Check(!list.Visible, "Clicking the strip or the editor did not dismiss the section picker.");
                }
                list.Show(work.Location);
                var lastRow = list.Items.OfType<PickerRow>().Last();
                PrototypeTests.ClickInlineTarget(lastRow, lastRow.TrashBounds);
                list.DismissOnOutsidePress(GetDesktopWindow(), unchecked(Environment.TickCount + 1));
                Check(!list.Visible && !list.DeleteChoices.Visible, "Clicking the desktop did not dismiss the whole picker.");
                list.Show(work.Location);
                var retained = list.Items.OfType<PickerRow>().First();
                pages.DuringDelete = delegate { throw new InvalidOperationException("Fixture refused deletion."); };
                ChooseDelete(retained, DialogResult.Yes, failed: true);
                Check(deleteError != null && retained.Owner == list, "A failed delete must keep the page available for retry.");
            }
        }
        var selected = XElement.Parse("<SectionGroup ID='g' name='Folder'/>");
        Check(NotebookPages.CanDeleteItem(selected, new XElement(selected)) &&
            !NotebookPages.CanDeleteItem(selected, null) &&
            !NotebookPages.CanDeleteItem(selected, XElement.Parse("<SectionGroup ID='g' name='Folder' isRecycleBin='true'/>")) &&
            !NotebookPages.CanDeleteItem(selected, XElement.Parse("<Section ID='g' name='Folder'/>")) &&
            !NotebookPages.CanDeleteItem(selected, XElement.Parse("<SectionGroup ID='h' name='Folder'/>")) &&
            !NotebookPages.CanDeleteItem(selected, XElement.Parse("<SectionGroup ID='g' name='Renamed'/>")),
            "Deletion accepted a protected, missing or changed folder.");
        Console.WriteLine("PASS notebook-only sync by click and F9, closed notebook resolution and failure feedback.");
        Console.WriteLine("PASS section picker dismissal outside the menu and preserved clicks inside its confirmation.");
        Console.WriteLine("PASS picker deletion for notebooks, section groups, sections and pages, with confirmation, cancellation and keyboard handling.");
    }

    // Called only with a section from a disposable OneNote notebook.
    internal static void CheckActivePageTrash(PageStrip strip, NotebookPages pages, string fixtureSection, string originalPage)
    {
        var originalPages = pages.PickerChildren(fixtureSection).Where(n => n.Name.LocalName == "Page")
            .Select(n => (string)n.Attribute("ID")).ToArray();
        Check(pages.Current == originalPage && originalPages.Contains(originalPage), "Expected an active disposable fixture page.");
        int originalTabs = strip.TabCount;
        Action openSection = delegate {
            var active = strip.Items.OfType<PageTabButton>().Single(b => b.Checked);
            PrototypeTests.RightClick(strip, new Point(active.Bounds.Left + active.Width / 2, active.Bounds.Top + active.Height / 2));
            Check(strip.TabSectionMenu.Visible && !strip.Capture, "The tab must release the mouse when it opens the section picker.");
        };
        openSection();
        var menu = strip.TabSectionMenu;
        Check(menu.Items[0].Text == "New page", "Missing new page command.");
        PrototypeTests.LeftClickItem(menu.Items[0]);
        string id = pages.Current;
        Check(!originalPages.Contains(id) && pages.PickerChildren(fixtureSection).Any(n => (string)n.Attribute("ID") == id) &&
            strip.IsSelected(id) && strip.TabCount == originalTabs + 1, "The disposable page did not become a new active tab.");
        openSection();
        var target = menu.Items.OfType<PickerRow>().Single(r => (string)r.Tag == id);
        PrototypeTests.ClickInlineTarget(target, target.TrashBounds);
        bool dispatched = false;
        menu.BeginInvoke((Action)delegate { dispatched = true; });
        var elapsed = System.Diagnostics.Stopwatch.StartNew();
        while (elapsed.ElapsedMilliseconds < 800) { Application.DoEvents(); System.Threading.Thread.Sleep(15); }
        Check(dispatched, "The live confirmation blocked the editor message loop.");
        Check(menu.DeleteChoices.Visible, "The live confirmation closed before a choice was made.");
        Check(pages.Current == id, "Opening confirmation changed the live editor page.");
        ChooseDelete(target, DialogResult.Cancel, false);
        Check(strip.IsSelected(id) && pages.PickerChildren(fixtureSection).Any(n => (string)n.Attribute("ID") == id),
            "Cancel changed the active page.");
        ChooseDelete(target, DialogResult.Yes);
        Check(!pages.PickerChildren(fixtureSection).Any(n => (string)n.Attribute("ID") == id) &&
            !menu.Items.OfType<PickerRow>().Any(r => (string)r.Tag == id) && strip.TabCount == originalTabs,
            "The recycled page remained in the section, the menu or the tab strip.");
        elapsed.Restart();
        while (elapsed.ElapsedMilliseconds < 1000) { strip.RefreshActive(); Application.DoEvents(); System.Threading.Thread.Sleep(15); }
        Check(!menu.Visible && pages.Current == originalPage && strip.IsSelected(originalPage) && strip.TabCount == originalTabs,
            "Recycling the active page must dismiss the picker and return to the previously selected tab.");
        Console.WriteLine("PASS live right-click deletion closes the picker and restores the previous tab automatically.");
    }

    private static void CheckDeleteNavigation()
    {
        var pages = new TrashPages();
        var store = new SessionStore(null);
        pages.Navigate("a/1");
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(1050, 350) })
        using (var strip = new PageStrip(frame.Handle, pages, delegate {}, error => { throw error; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, frame.ClientSize.Width, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed();
            string originalKey = strip.ActiveTabKey;
            strip.OpenSaved(new SavedPage("b/1", "Dashboard", ""), newTab: true);
            Action<string> recycle = id => {
                var active = strip.Items.OfType<PageTabButton>().Single(b => b.Checked);
                PrototypeTests.RightClick(strip, new Point(active.Bounds.Left + active.Width / 2, active.Bounds.Top + active.Height / 2));
                ChooseDelete(strip.TabSectionMenu.Items.OfType<PickerRow>().Single(r => (string)r.Tag == id), DialogResult.Yes);
            };
            recycle("b/child");
            Check(strip.TabCount == 2 && strip.IsSelected("b/1") && pages.Current == "b/1", "Deleting a sibling changed the selected tab.");
            pages.DuringDelete = delegate { pages.Navigate("b/sibling"); strip.RefreshActive(); };
            recycle("b/1");
            strip.RefreshActive();
            Check(strip.TabCount == 1 && strip.ActiveTabKey == originalKey && pages.Current == "a/1",
                "The automatic OneNote selection replaced the deleted tab or changed the previous tab.");
            // OneNote can also report its new selection after DeleteHierarchy returns.
            pages.DuringDelete = null;
            recycle("a/1");
            strip.RefreshActive();
            pages.Navigate("a/neighbor");
            strip.RefreshActive();
            strip.RefreshActive();
            Check(strip.TabCount == 0, "Deleting the last open page created a tab for its neighbor.");
            pages.Navigate("b/next");
            strip.RefreshActive();
            Check(strip.TabCount == 1 && strip.IsSelected("b/next"), "Deliberate navigation after deletion must still open a tab.");
        }
        Console.WriteLine("PASS picker deletion preserves other tabs and ignores immediate and delayed OneNote neighbor selections.");
    }

    internal static void CheckCreationPill(Bitmap image, Rectangle header, int bodyTop, Color accent, TabRenderer palette)
    {
        int edge = Math.Max(1, HostChrome.Px(1, palette.Dpi));
        int tabPadding = HostChrome.TabGroupPadding(palette.Dpi);
        int endPadding = tabPadding + HostChrome.TabSideMargin(palette.Dpi);
        int x = header.Right - HostChrome.Px(24, palette.Dpi), y = header.Top + header.Height / 2;
        int top = edge, bottom = bodyTop, right = image.Width - edge;
        while (top < bodyTop && image.GetPixel(x, top).ToArgb() == accent.ToArgb()) top++;
        while (bottom > top && image.GetPixel(x, bottom - 1).ToArgb() == accent.ToArgb()) bottom--;
        while (right > header.Left && image.GetPixel(right - 1, y).ToArgb() == accent.ToArgb()) right--;
        Check(top - edge == tabPadding && bodyTop - bottom == tabPadding && image.Width - edge - right == endPadding,
            "Visible creation pill spacing at " + palette.Dpi + " DPI: top " + (top - edge) +
            ", bottom " + (bodyTop - bottom) + ", right " + (image.Width - edge - right) + ".");

        // Compare the painted corners with the actual tab curves in both docking orientations.
        int radius = TabRenderer.CornerRadius(palette.Dpi), width = 3 * radius, height = bottom - top;
        using (var reference = new Bitmap(width, height))
        using (var graphics = Graphics.FromImage(reference))
        using (var button = new SolidBrush(image.GetPixel(x, top + 1)))
        foreach (bool upper in new[] { true, false })
        {
            graphics.Clear(accent);
            graphics.SmoothingMode = SmoothingMode.AntiAlias;
            graphics.PixelOffsetMode = PixelOffsetMode.Half;
            using (var path = TabRenderer.TabOutline(width, height, radius, upper)) graphics.FillPath(button, path);
            for (int dy = 0; dy < radius; dy++)
            for (int dx = 0; dx < radius; dx++)
            {
                int row = upper ? dy : height - 1 - dy;
                Color expected = reference.GetPixel(width - 1 - dx, row);
                // Only the arc and the background immediately outside it are relevant to this comparison.
                if (expected.ToArgb() == button.Color.ToArgb()) continue;
                Color actual = image.GetPixel(right - 1 - dx, top + row);
                Check(Math.Abs(expected.R - actual.R) <= 2 && Math.Abs(expected.G - actual.G) <= 2 &&
                    Math.Abs(expected.B - actual.B) <= 2, "The creation pill must use the tab's visible corner radius at " +
                    palette.Dpi + " DPI, " + (upper ? "upper" : "lower") + " corner (" + dx + ", " + dy + ").");
            }
        }
    }

    private static void CheckBookmarkColors(PageStrip strip)
    {
        var box = new Rectangle(0, 0, 45, 45);
        var accents = new System.Collections.Generic.HashSet<int>();
        using (var image = new Bitmap(box.Width, box.Height))
        using (var g = Graphics.FromImage(image))
        foreach (var theme in PrototypeTests.AvailableThemes(strip))
        {
            var palette = new TabRenderer(Color.White, 192, false, false, theme);
            var section = palette.SectionFill(Color.Gold, "Sketches");
            foreach (var face in new[] { Color.White, Color.Black, Color.Gold, section, TabRenderer.Blend(section, Color.White, 32) })
            foreach (bool hover in new[] { false, true })
            {
                var ink = palette.NotebookInk(face);
                var background = hover ? TabRenderer.Blend(face, ink, 18) : face;
                g.Clear(face);
                palette.PaintBookmarkGlyph(g, box, ink, face, true, hover);
                var star = image.GetPixel(22, 22);
                if (!hover && face == Color.White && theme.Class == ThemeClass.Default)
                    Check(accents.Add(star.ToArgb()), theme + " duplicated a built-in bookmark accent.");
                double a = TabRenderer.Luminance(background) + .05, b = TabRenderer.Luminance(star) + .05;
                Check(Math.Max(a, b) >= 3.5 * Math.Min(a, b), theme + " bookmark lost contrast against " + face);
                g.Clear(face);
                palette.PaintCloseGlyph(g, box, ink, face, hover, removeBookmark: true);
                Check(image.GetPixel(22, 22).ToArgb() == star.ToArgb(), theme + " bookmark X lost its accent.");
                g.Clear(face);
                palette.PaintCloseGlyph(g, box, ink, face, hover);
                Check(image.GetPixel(22, 22).ToArgb() == ink.ToArgb(), "Bookmark color leaked onto a tab close button.");
            }
            var high = new TabRenderer(SystemColors.Window, 192, true, false, theme);
            g.Clear(high.Surface);
            high.PaintBookmarkGlyph(g, box, high.Ink, high.Surface, true, true);
            Check(image.GetPixel(22, 22).ToArgb() == SystemColors.HighlightText.ToArgb(), "High contrast lost its bookmark ink.");
        }
        Console.WriteLine("PASS bookmark star and removal color on light, dark, yellow, themed and hovered faces, including Windows high contrast.");
    }

    private static void CheckSectionPickerAppearance()
    {
        var pages = new TrashPages();
        var state = new WorkingSet();
        var picker = new BookmarkPicker(pages, () => state, edit => edit(state), delegate {}, delegate {}, delegate {});
        var section = new BookmarkLocation(pages.BookB, "Sketches", pages.BookBColor, "bs");
        var work = Screen.PrimaryScreen.WorkingArea;
        var anchor = new Point(work.Right - 4, work.Top + 24);
        using (var frame = new Form { ShowInTaskbar = false })
        using (var menu = new BookmarkPickerMenu())
        foreach (var palette in new[] {
            new TabRenderer(Color.White, 96, false, false, MoreTabsTheme.NotebookColors),
            new TabRenderer(Color.FromArgb(40, 40, 40), 96, false, true, MoreTabsTheme.NotebookColors),
            new TabRenderer(Color.FromArgb(40, 40, 40), 144, false, true, MoreTabsTheme.Winter),
            new TabRenderer(SystemColors.Window, 96, true, false, MoreTabsTheme.NotebookColors) })
        {
            menu.Renderer = palette;
            picker.ShowSection(menu, section, frame, anchor);
            PickerCreationTests.CheckOutline(menu);
            var header = menu.Items[0];
            var rows = menu.Items.OfType<PickerRow>().Take(2).ToArray();
            rows[1].Select();
            using (var image = new Bitmap(menu.Width, menu.Height))
            {
                menu.DrawToBitmap(image, menu.ClientRectangle);
                int right = rows[0].Bounds.Right - 3;
                int headerSampleX = header.Bounds.Left + HostChrome.Px(12, palette.Dpi);
                Check(work.Contains(menu.Bounds) && menu.Width < HostChrome.Px(420, palette.Dpi) &&
                    rows.All(row => row.PageWidth(palette.Dpi) <= row.Width),
                    "The tab picker must fit on its monitor and leave room for longer page titles. Work area " + work +
                    ", menu " + menu.Bounds + ", title width " + (right - rows[0].TrashBounds.Right) + ", DPI " + palette.Dpi + ".");
                Color accent = palette.SectionFill(section.SectionColor, section.SectionName);
                if (!palette.HighContrast) CheckCreationPill(image, header.Bounds, rows[0].Bounds.Top, accent, palette);
                Check(image.GetPixel(headerSampleX, header.Bounds.Top + header.Height / 2).ToArgb() ==
                    (palette.HighContrast ? palette.Surface : accent).ToArgb(), "New page must span the picker in the section color. Header " +
                    header.Bounds + ", page " + rows[0].Bounds + ", sample x " + headerSampleX + ", painted " +
                    image.GetPixel(headerSampleX, header.Bounds.Top + header.Height / 2) + ", section " + accent + ", selected " + header.Selected + ".");
                int toolsX = rows[0].Bounds.Left + rows[0].BookmarkBounds.Left;
                Color tint = TabRenderer.Blend(accent, Color.White, 32);
                foreach (var row in rows)
                {
                    Color title = row.Selected ? palette.Hover : palette.Surface;
                    int expected = (palette.HighContrast ? title : tint).ToArgb();
                    for (int y = row.Bounds.Top; y < row.Bounds.Bottom; y++)
                        Check(image.GetPixel(toolsX, y).ToArgb() == expected && image.GetPixel(right, y).ToArgb() == title.ToArgb(),
                            "The tools column and page titles must have continuous fills on ordinary and selected rows.");
                }
            }
            menu.Close();
        }
        Console.WriteLine("PASS borderless section picker, wide page titles, Office and theme colors, scaling and high contrast.");
    }

    internal static void CheckGroupNotebookPickers()
    {
        var pages = new PrototypeTests.TestPages();
        pages.Navigate("a/1");
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(1050, 350) })
        using (var strip = new PageStrip(frame.Handle, pages, delegate {}, error => { throw error; }, new SessionStore(null)))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, frame.ClientSize.Width, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed();
            strip.OpenSaved(new SavedPage("b/1", "Dashboard", ""), newTab: true);
            var groups = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Where(l => l.Notebook != null).ToArray();
            Check(groups.Length == 2, "Expected a caption for each open notebook.");
            foreach (var label in groups)
            {
                var icon = label.Controls.OfType<GroupNotebookButton>().Single();
                var fixedBounds = icon.Bounds;
                for (int step = 0; step < 3; step++)
                {
                    Rectangle browse, name, detach;
                    label.MemberCaption(0, out browse, out name, out detach);
                    var align = label.TextAlign;
                    Check(label.GetChildAtPoint(new Point(browse.Left + browse.Width / 2, browse.Height / 2)) == icon &&
                        browse == fixedBounds && browse.Height == name.Height && browse.Top == name.Top &&
                        name.Width > 0 && name.Left >= browse.Right &&
                        (align == ContentAlignment.MiddleLeft ? name.Left == browse.Right :
                        align == ContentAlignment.MiddleCenter ? Math.Abs(name.Left + name.Right - label.Width) <= 1 :
                        name.Right == label.Width - label.Padding.Right), "Notebook icon or title misaligned at " + align);
                    if (align == ContentAlignment.MiddleCenter)
                    using (var bitmap = new Bitmap(label.Width, label.Height))
                    using (var face = new Bitmap(label.Width, label.Height))
                    {
                        label.DrawToBitmap(bitmap, label.ClientRectangle);
                        using (var g = Graphics.FromImage(face)) label.PaintCaptionBackground(g, label.ClientRectangle);
                        int firstInk = name.Right, lastInk = name.Left;
                        for (int x = name.Left; x < name.Right; x++)
                            for (int y = name.Top; y < name.Bottom; y++)
                                if (bitmap.GetPixel(x, y) != face.GetPixel(x, y))
                                {
                                    firstInk = Math.Min(firstInk, x);
                                    lastInk = Math.Max(lastInk, x);
                                }
                        Check(firstInk <= lastInk && Math.Abs(firstInk + lastInk + 1 - label.Width) <= HostChrome.Px(3, label.Dpi),
                            "Painted notebook title missed the group center: group " + label.Width + ", name " + name +
                            ", ink " + firstInk + ".." + lastInk);
                    }
                    pages.PickerReads.Clear();
                    FloatieTests.Click(icon, processEvents: false);
                    var menu = strip.TabSectionMenu;
                    string book = label.Notebook.Id, first = book == "a" ? "as" : "g";
                    var row = menu.Items.OfType<PickerRow>().Single();
                    Check(menu.Visible && (string)row.Tag == first && pages.PickerReads.SequenceEqual(new[] { book }) &&
                        label.TextAlign == align && strip.IsSelected("b/1"), "The caption click must browse only its own notebook.");
                    row.ShowDropDown();
                    menu.DismissOnOutsidePress(row.DropDown.Handle, unchecked(Environment.TickCount + 1));
                    Check(menu.Visible && row.DropDown.Visible, "A click inside a notebook submenu dismissed the picker.");
                    menu.DismissOnOutsidePress(frame.Handle, unchecked(Environment.TickCount + 1));
                    Check(!menu.Visible && !row.DropDown.Visible, "Clicking outside left a notebook picker open.");
                    PrototypeTests.ClickCaption(label, location: new Point(name.Left + name.Width / 2, name.Height / 2));
                    Check(label.TextAlign != align && icon.Bounds == fixedBounds, "Cycling the caption moved its notebook button.");
                }
            }
            var workshop = groups.Single(l => l.Notebook.Id == "b").Controls.OfType<GroupNotebookButton>().Single();
            FloatieTests.Click(workshop, processEvents: false);
            var folder = strip.TabSectionMenu.Items.OfType<PickerRow>().Single();
            folder.ShowDropDown();
            var section = Browse(folder, "bs");
            PrototypeTests.LeftClickItem(Row(section, "b/sibling"), false);
            Check(strip.IsSelected("b/sibling") && strip.TabCount == 3 && !strip.TabSectionMenu.Visible,
                "Opening a page from a group's notebook picker must select its new tab and close the picker.");
        }
        Console.WriteLine("PASS notebook-group buttons browse only their notebook, support nested page selection and remain fixed through all label alignments.");
    }

    private static void CheckEmptyMenuHover(PageStrip strip, BookmarkButton launcher)
    {
        var menu = launcher.DropDown;
        PrototypeTests.LeftClickItem(launcher);
        Check(menu.Visible && menu.Items.Count == 1, "A fresh profile should open the tools-only MoreTabs menu.");
        var picker = strip.Items[WorkingSet.PagePickerToolId];
        int x = picker.Bounds.Left + picker.Width / 2, y = picker.Bounds.Top + picker.Height / 2;
        var point = (IntPtr)((y << 16) | x);
        // Synthetic moves leave the hardware pointer still, so explicitly model
        // WinForms hot selection if the underlying tool receives the move.
        MouseEventHandler select = delegate { picker.Select(); };
        picker.MouseMove += select;
        try
        {
            PrototypeTests.SendMessage(menu.Handle, 0x02A3, IntPtr.Zero, IntPtr.Zero); // WM_MOUSELEAVE
            PrototypeTests.SendMessage(strip.Handle, 0x0200, IntPtr.Zero, point);
            Check(menu.Visible, "Moving back across the strip dismissed the empty MoreTabs menu.");
        }
        finally { picker.MouseMove -= select; }
        var row = (MenuToolsRow)menu.Items[0];
        PrototypeTests.ClickInlineTarget(row, row.ToolBounds("Settings"));
        var settings = PrototypeTests.Option(strip, "Appearance").Owner as ToolStripDropDown;
        Check(menu.Visible && settings.Visible, "The gear must still work after overshooting the menu.");
        foreach (var popup in new[] { settings, menu })
        {
            var escape = Message.Create(popup.Handle, 0x0100, (IntPtr)Keys.Escape, IntPtr.Zero);
            popup.PreProcessMessage(ref escape);
            Check(!popup.Visible, "Escape failed to dismiss the active menu.");
        }
        launcher.ShowDropDown();
        var outside = Message.Create(strip.Handle, 0x0201, (IntPtr)1, point);
        Application.FilterMessage(ref outside);
        Check(!menu.Visible, "An outside click must still dismiss the empty MoreTabs menu.");
        Console.WriteLine("PASS empty MoreTabs menu survives pointer overshoot and dismisses on Escape or outside click.");
    }

    internal static void Run()
    {
        CheckFolderTrash();
        CheckGroupNotebookPickers();
        CheckSectionPickerAppearance();
        CheckDeleteNavigation();
        PickerCreationTests.Run();
        NotebookDiscoveryTests.Run();
        var pages = new PrototypeTests.TestPages();
        pages.Navigate("a/1");
        var store = new SessionStore(null);
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(1050, 350) })
        using (var strip = new PageStrip(frame.Handle, pages, delegate {}, error => { throw error; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, frame.ClientSize.Width, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed();
            var menu = strip.Items.OfType<BookmarkButton>().Single();
            CheckBookmarkColors(strip);
            CheckEmptyMenuHover(strip, menu);
            var original = strip.ActiveTabKey;
            var plus = PrototypeTests.ClickPicker(strip);
            Check(plus.DropDownItems.OfType<PickerRow>().Select(r => (string)r.Tag).SequenceEqual(new[] { "a", "b" }),
                "The global picker must begin with all open notebooks.");
            var atlas = Row(plus, "a");
            PrototypeTests.ClickInlineTarget(atlas, atlas.BookmarkBounds, false);
            Check(!atlas.Bookmarked && !atlas.DropDown.Visible, "Dragging off a star must cancel both bookmarking and opening the row.");
            ClickStar(atlas, true);
            Check(menu.DropDown.Visible && plus.DropDown.Visible && Notebook(menu, "a").CloseBounds.Width > 0 &&
                !menu.DropDownItems.OfType<PageMenuRow>().Any(),
                "Bookmarking only a notebook must create its heading with no page rows.");
            using (var image = new Bitmap(menu.DropDown.Width, menu.DropDown.Height))
            {
                menu.DropDown.DrawToBitmap(image, menu.DropDown.ClientRectangle);
                AppearanceTests.CheckNotebookPills(menu.DropDown, image);
            }

            var book = Browse(plus, "b");
            var group = Browse(book, "g");
            ClickStar(Row(group, "empty"), true);
            Check(book.Bookmarked && group.Bookmarked, "A bookmarked section must fill its ancestors' stars.");
            var header = Notebook(menu, "b");
            var blank = BlankSection(menu, "empty");
            Check(header.Bounds.Left + header.PickerBounds.Left == blank.Bounds.Left + blank.PickerBounds.Left,
                "The notebook and section picker buttons must line up.");
            plus.HideDropDown();
            pages.PickerReads.Clear();
            PrototypeTests.ClickInlineTarget(header, header.PickerBounds);
            Check(header.DropDown.Visible && pages.PickerReads.Last() == "b" &&
                header.DropDownItems.OfType<PickerRow>().Select(r => (string)r.Tag).SequenceEqual(new[] { "g" }),
                "The notebook picker must start at its own sections and groups.");
            var section = Browse(Browse(header, "g"), "bs");
            ClickStar(Row(section, "b/1"), true);
            CheckVisiblePages(menu, "b/1");
            ClickStar(Row(section, "b/sibling"), true);
            CheckVisiblePages(menu, "b/1", "b/sibling");
            Check(section.Bookmarked && !Row(section, "b/grand").Bookmarked, "Two same-title pages shared a bookmark.");
            Check(strip.ActiveTabKey == original && pages.Current == "a/1" && strip.TabCount == 1,
                "A star in the hierarchy navigated or opened a page.");
            header.HideDropDown();
            var page = Page(menu, "b/1");
            pages.PickerReads.Clear();
            PrototypeTests.ClickInlineTarget(page, page.PickerBounds);
            Check(page.DropDown.Visible && pages.PickerReads.Last() == "bs" && Row(page, "b/sibling").Bookmarked &&
                !Row(page, "b/grand").Bookmarked && !page.DropDownItems.OfType<PickerRow>().Any(r => (string)r.Tag == "a/1"),
                "The picker at the right of a bookmark must open its exact section and reflect each page's own star.");
            ClickStar(Row(page, "b/grand"), true);
            CheckVisiblePages(menu, "b/1", "b/sibling", "b/grand");
            ClickStar(Row(page, "b/grand"), false);
            CheckVisiblePages(menu, "b/1", "b/sibling");
            // Remove the very row anchoring the picker, then its last sibling. The same popup must still accept input.
            var picker = page.DropDown;
            ClickStar(Row(page, "b/1"), false);
            CheckVisiblePages(menu, "b/sibling");
            ClickStar(picker.Items.OfType<PickerRow>().Single(r => (string)r.Tag == "b/sibling"), false);
            CheckVisiblePages(menu);
            BlankSection(menu, "bs", true);
            ClickStar(picker.Items.OfType<PickerRow>().Single(r => (string)r.Tag == "b/sibling"), true);
            ClickStar(picker.Items.OfType<PickerRow>().Single(r => (string)r.Tag == "b/1"), true);
            CheckVisiblePages(menu, "b/1", "b/sibling");
            PrototypeTests.LeftClickItem(picker.Items.OfType<PickerRow>().Single(r => (string)r.Tag == "b/1"), false);
            Check(pages.Current == "b/1" && strip.TabCount == 2 && strip.IsSelected("b/1"),
                "Opening a page title from its section picker did not select its page tab.");

            Reopen(menu);
            page = Page(menu, "b/sibling");
            PrototypeTests.ClickInlineTarget(page, page.PickerBounds);
            picker = page.DropDown;
            ClickStar(Row(page, "b/sibling"), false);
            CheckVisiblePages(menu, "b/1");
            var escape = Message.Create(picker.Handle, 0x0100, (IntPtr)Keys.Escape, IntPtr.Zero);
            Check(picker.PreProcessMessage(ref escape) && !picker.Visible && menu.DropDown.Visible,
                "Escape must return from a removed bookmark's picker to the updated bookmarks menu.");
            page = Page(menu, "b/1");
            PrototypeTests.ClickInlineTarget(page, page.PickerBounds);
            ClickStar(Row(page, "b/sibling"), true);
            CheckVisiblePages(menu, "b/1", "b/sibling");
            page.HideDropDown();
            page = Page(menu, "b/sibling");
            PrototypeTests.ClickInlineTarget(page, page.SectionCloseBounds);
            Reopen(menu);
            Check(!store.Read().Bookmarks.Any() && menu.DropDownItems.OfType<BookmarkHeader>().Count() == 2 &&
                BlankSection(menu, "empty") != null && strip.IsSelected("b/1") && strip.TabCount == 2,
                "The section X must remove just that section and its pages and preserve neighboring bookmarks and open tabs.");
            blank = BlankSection(menu, "empty");
            PrototypeTests.ClickInlineTarget(blank, blank.SectionCloseBounds);
            Check(menu.DropDown.Visible && !menu.DropDownItems.OfType<PageMenuRow>().Any() &&
                Notebook(menu, "b").GroupLast == Notebook(menu, "b"),
                "Deleting the last section must keep the notebook heading at the end of the bookmark list.");
            using (var image = new Bitmap(menu.DropDown.Width, menu.DropDown.Height))
            {
                menu.DropDown.DrawToBitmap(image, menu.DropDown.ClientRectangle);
                AppearanceTests.CheckNotebookPills(menu.DropDown, image);
            }
            header = Notebook(menu, "b");
            PrototypeTests.ClickInlineTarget(header, header.PickerBounds);
            section = Browse(Browse(header, "g"), "bs");
            ClickStar(Row(section, "b/grand"), true);
            Reopen(menu);
            header = Notebook(menu, "b");
            PrototypeTests.ClickInlineTarget(header, header.CloseBounds);
            Reopen(menu);
            Check(!store.Read().Bookmarks.Any() && !menu.DropDownItems.OfType<PageMenuRow>().Any() &&
                menu.DropDownItems.OfType<BookmarkHeader>().Single().Notebook.Id == "a" && strip.IsSelected("b/1"),
                "The notebook X must cascade through its explicit sections and pages without touching another notebook.");
            header = Notebook(menu, "a");
            PrototypeTests.ClickInlineTarget(header, header.CloseBounds);
            Reopen(menu);
            var emptyHeader = (MenuToolsRow)menu.DropDownItems[0];
            PickerCreationTests.CheckOutline(menu.DropDown);
            Check(menu.DropDownItems.Count == 1 && emptyHeader.Name == "NewTab" &&
                !emptyHeader.LogoBounds.IsEmpty && emptyHeader.LogoBounds.Right < emptyHeader.ToolsPillBounds.Left &&
                emptyHeader.ToolsPillBounds.Right == emptyHeader.HeaderBounds.Right,
                "An empty bookmarks menu must fit the full logo and the right-aligned tools.");
            menu.HideDropDown();

            Reopen(menu);
            var global = (MenuToolsRow)menu.DropDownItems[0];
            global.ShowDropDown();
            ClickStar(Row(global, "a"), true);
            Check(menu.DropDown.Visible && global.DropDown.Visible &&
                menu.DropDownItems.OfType<BookmarkHeader>().Single().Notebook.Id == "a",
                "The permanent MoreTabs launcher must update the open bookmarks menu.");
            var menuEntries = global.DropDownItems.Cast<ToolStripItem>().Select(i => i.Text).ToArray();
            menu.HideDropDown();
            var direct = (AnchoredPicker)strip.Items[WorkingSet.PagePickerToolId];
            PrototypeTests.LeftClickItem(direct);
            Check(!menu.DropDown.Visible && direct.DropDown.Visible && direct.AccessibleName == BookmarkPicker.CommandName &&
                direct.DropDownItems.Cast<ToolStripItem>().Select(i => i.Text).SequenceEqual(menuEntries),
                "The strip notebook must open the same hierarchy and footer commands directly.");
            ClickStar(Row(direct, "a"), false);
            var directPage = Row(Browse(Browse(Browse(direct, "b"), "g"), "bs"), "b/grand");
            PrototypeTests.LeftClickItem(directPage);
            Check(strip.IsSelected("b/grand") && !direct.DropDown.Visible, "Choosing a page must focus its tab and close the strip picker.");
            var source = strip.Items.OfType<PageTabButton>().Single(t => ((SavedTab)t.Tag).Page.Id == "b/1");
            var saved = (SavedTab)source.Tag;
            var atlasTab = store.Read().Tabs.Single(t => t.Page.Id == "a/1");
            strip.OpenSaved(atlasTab.Page, atlasTab);
            int originalCount = strip.TabCount;
            pages.PickerReads.Clear();
            PrototypeTests.RightClick(strip, new Point(source.Bounds.Left + source.Width / 2, source.Bounds.Top + source.Height / 2));
            var siblings = strip.TabSectionMenu;
            Check(siblings.Visible && !strip.Capture && strip.IsSelected("a/1") && pages.PickerReads.SequenceEqual(new[] { "bs" }) &&
                siblings.Items.OfType<PickerRow>().Select(r => (string)r.Tag).SequenceEqual(new[] { "b/1", "b/child", "b/grand", "b/sibling", "b/next", "b/jump" }),
                "The inactive tab's right-click picker must read only its own section, including subpages.");
            var sibling = siblings.Items.OfType<PickerRow>().Single(r => (string)r.Tag == "b/child");
            var pinnedRow = siblings.Items.OfType<PickerRow>().Single(r => (string)r.Tag == "b/1");
            PrototypeTests.ClickInlineTarget(pinnedRow, pinnedRow.PinBounds);
            Check(siblings.Visible && strip.IsSelected("a/1") && pinnedRow.Pinned && source.Group.Pinned &&
                strip.TabCount == originalCount, "Pinning an open page must move its existing tab to Pinned without navigating.");
            PrototypeTests.LeftClickItem(sibling, false);
            Check(!siblings.Visible && strip.IsSelected("b/child") && strip.TabCount == originalCount + 1 &&
                store.Read().Tabs.Exists(t => t.Key == saved.Key && t.Page.Matches(saved.Page)), "Choosing a sibling replaced the source tab.");
            Check(strip.HandleTabShortcut(source, Keys.Shift | Keys.F10) && siblings.Visible, "Keyboard section picker did not open.");
            sibling = siblings.Items.OfType<PickerRow>().Single(r => (string)r.Tag == "b/child");
            PrototypeTests.LeftClickItem(sibling, false);
            Check(strip.TabCount == originalCount + 1 && strip.IsSelected("b/child"), "An already open sibling was duplicated.");
            strip.OpenSaved(atlasTab.Page, atlasTab);
            Check(strip.HandleTabShortcut(source, Keys.Shift | Keys.F10) && siblings.Items[0].Text == "New page",
                "The tab's section menu must begin with New page.");
            PrototypeTests.LeftClickItem(siblings.Items[0]);
            Check(pages.LastNoteSection == "bs" && strip.TabCount == originalCount + 2 && strip.IsSelected(pages.Current) &&
                store.Read().Tabs.Any(t => t.Key == saved.Key), "Creating a sibling did not preserve the source tab and activate a new tab.");
        }
        Console.WriteLine("PASS bookmark edits appear immediately from global, notebook and section pickers, including after removing the picker's own bookmark.");
    }
}
