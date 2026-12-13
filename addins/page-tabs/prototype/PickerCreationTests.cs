using System;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;

internal static class PickerCreationTests
{
    internal class Source : PrototypeTests.TestPages, INotebookCreation
    {
        internal string ParentId, Folder;
        public XElement CreateSection(string parentId, string name)
        {
            ParentId = parentId;
            var section = new XElement("Section", new XAttribute("ID", "new-" + name), new XAttribute("name", name));
            ExtraNotebooks.Single(n => (string)n.Attribute("ID") == parentId).Add(section);
            return section;
        }
        public Task<XElement> CreateNotebook(string name, string folder)
        {
            Folder = folder;
            var book = new XElement("Notebook", new XAttribute("ID", name), new XAttribute("name", name),
                new XAttribute("path", folder == null ? "https://example.test/" + name : System.IO.Path.Combine(folder, name)));
            ExtraNotebooks = ExtraNotebooks.Concat(new[] { book }).ToArray();
            return Task.FromResult(book);
        }
    }

    private static void Check(bool value, string message)
    {
        if (!value) throw new InvalidOperationException(message);
    }

    private static void NameItem(ToolStripItem command, string name, bool cloud = false)
    {
        bool answered = false;
        using (var timer = new Timer { Interval = 30 })
        {
            timer.Tick += delegate {
                var dialog = Application.OpenForms.Cast<Form>().FirstOrDefault(f => f.Text == "New notebook" || f.Text == "New section");
                if (dialog == null) return;
                timer.Stop();
                var body = dialog.Controls.OfType<FlowLayoutPanel>().Single();
                if (name == null) dialog.CancelButton.PerformClick();
                else
                {
                    body.Controls.OfType<TextBox>().Single().Text = name;
                    if (cloud) body.Controls.OfType<ComboBox>().Single().SelectedIndex = 1;
                    dialog.AcceptButton.PerformClick();
                }
                answered = true;
            };
            timer.Start();
            PrototypeTests.LeftClickItem(command);
        }
        Check(answered, "Clicking the creation command did not open the naming dialog.");
    }

    [DllImport("user32.dll")] private static extern int GetWindowRgn(IntPtr window, IntPtr region);
    [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr window, uint command);

    private static bool AboveHost(Control menu, Control host)
    {
        for (var window = menu.Handle; window != IntPtr.Zero; window = GetWindow(window, 2)) // GW_HWNDNEXT
            if (window == host.Handle) return true;
        return false;
    }

    internal static void CheckOutline(ToolStripDropDown menu)
    {
        var palette = (TabRenderer)menu.Renderer;
        int radius = TabRenderer.CornerRadius(palette.Dpi), edge = Math.Max(1, HostChrome.Px(1, palette.Dpi));
        if (menu is HierarchyPickerMenu)
            Check(menu.Padding == new Padding(edge), "All four picker sides must reserve exactly the border width.");
        int border = (palette.HighContrast ? palette.Ink : palette.Hover).ToArgb();
        using (var painted = new Bitmap(menu.Width, menu.Height))
        {
            menu.DrawToBitmap(painted, menu.ClientRectangle);
            for (int inset = 0; inset < edge; inset++)
            {
                for (int x = radius; x < menu.Width - radius; x++)
                    Check(painted.GetPixel(x, inset).ToArgb() == border && painted.GetPixel(x, menu.Height - 1 - inset).ToArgb() == border,
                        "The picker needs a continuous upper and lower border at column " + x + ".");
                for (int y = radius; y < menu.Height - radius; y++)
                    Check(painted.GetPixel(inset, y).ToArgb() == border && painted.GetPixel(menu.Width - 1 - inset, y).ToArgb() == border,
                        "The picker needs a continuous border beside the header, list and scrollbar at row " + y + ".");
            }
        }
        using (var path = BookmarkScopeItem.FaceOutline(menu.ClientRectangle, radius, true, true))
        using (var mask = new Bitmap(menu.Width, menu.Height))
        using (var raster = Graphics.FromImage(mask))
        using (var expected = new Region(menu.ClientRectangle))
        using (var graphics = menu.CreateGraphics())
        {
            raster.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            raster.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.Half;
            raster.FillPath(Brushes.White, path);
            var shape = expected.GetHrgn(graphics);
            try
            {
                Check(GetWindowRgn(menu.Handle, shape) == 3, "The picker window must clip all four outside corners.");
                using (var actual = Region.FromHrgn(shape))
                {
                    for (int dx = 0; dx < radius; dx++)
                    for (int dy = 0; dy < radius; dy++)
                    foreach (int x in new[] { dx, menu.Width - 1 - dx })
                    foreach (int y in new[] { dy, menu.Height - 1 - dy })
                        Check(actual.IsVisible(x, y) == (mask.GetPixel(x, y).A == 255),
                            "The menu must leave subpixel corner coverage to the transparent edge.");
                }
            }
            finally { expected.ReleaseHrgn(shape); }
        }
    }

    private static void CheckScrollableList(HierarchyPickerMenu menu, Rectangle work)
    {
        var rows = menu.Items.OfType<PickerRow>().ToArray();
        Check(menu.Visible && work.Contains(menu.Bounds) && menu.MaximumOffset > 0 && rows.Length >= 80,
            "The entire picker must stay on the opening monitor with a bounded viewport: " + menu.Bounds + " in " + work);
        var last = rows.Last();
        var header = menu.Items[0] as PickerCommandItem;
        var bounds = header == null ? Rectangle.Empty : header.Bounds;
        var bar = NativeLayout.ClientScreenBounds(menu.ScrollBarHandle);
        int listTop = header == null ? menu.Padding.Top : bounds.Bottom + header.Margin.Bottom;
        Check(bar.Top == menu.PointToScreen(new Point(0, listTop)).Y &&
            (header == null || bounds.Right == menu.ClientSize.Width - menu.Padding.Right),
            "The creation header must span the picker and the scrollbar must start with the list.");
        var palette = (TabRenderer)menu.Renderer;
        if (!palette.HighContrast)
        {
            using (var image = new Bitmap(bar.Width, bar.Height))
            using (var graphics = Graphics.FromImage(image))
            {
                var dc = graphics.GetHdc();
                try { PrototypeTests.SendMessage(menu.ScrollBarHandle, 0x0318, dc, (IntPtr)4); } // WM_PRINTCLIENT
                finally { graphics.ReleaseHdc(dc); }
                Check(image.GetPixel(1, image.Height / 2).ToArgb() == palette.Surface.ToArgb(),
                    "The scrollbar track must use the active Office menu surface.");
            }
        }
        Check(last.Bounds.Top >= menu.Height, "The fixture did not overflow the picker.");
        PrototypeTests.SendMessage(menu.Handle, 0x0115, (IntPtr)7, menu.ScrollBarHandle); // SB_BOTTOM, via the native scrollbar
        CheckOutline(menu);
        Check(last.Bounds.Bottom <= menu.ClientSize.Height && last.Bounds.Top >= 0,
            "Scrolling to the bottom must expose the whole last item.");
        Check(header == null || (header.Bounds == bounds && menu.GetItemAt(bounds.Right - 1, bounds.Top + 4) == header),
            "The creation command must stay visible and clickable at the bottom of the list.");
        PrototypeTests.SendMessage(menu.Handle, 0x0115, (IntPtr)6, menu.ScrollBarHandle); // SB_TOP
        var pointer = menu.PointToScreen(new Point(menu.Width / 2, menu.Height / 2));
        int before = last.Bounds.Top;
        var position = (IntPtr)((pointer.Y << 16) | (pointer.X & 0xffff));
        PrototypeTests.SendMessage(menu.Handle, 0x020A, (IntPtr)(-60 << 16), position);
        Check(last.Bounds.Top == before, "A partial wheel notch skipped rows.");
        PrototypeTests.SendMessage(menu.Handle, 0x020A, (IntPtr)(-60 << 16), position);
        if (SystemInformation.MouseWheelScrollLines != 0)
        {
            int scrolled = last.Bounds.Top;
            Check(scrolled < before, "The mouse wheel must scroll down a long picker.");
            PrototypeTests.SendMessage(menu.Handle, 0x020A, (IntPtr)(120 << 16), position);
            Check(last.Bounds.Top > scrolled, "The mouse wheel must also scroll back toward the creation command.");
        }
        rows[0].Select();
        for (int i = 1; i < rows.Length; i++)
        {
            var down = Message.Create(menu.Handle, 0x0100, (IntPtr)Keys.Down, IntPtr.Zero);
            menu.PreProcessMessage(ref down);
        }
        Check(last.Selected && menu.DisplayRectangle.Contains(last.Bounds.Left + 8, last.Bounds.Top + last.Height / 2),
            "Scrolling through the full list must bring its final item into view: " + last.Bounds + " in " + menu.DisplayRectangle +
            ", selected " + String.Join(", ", rows.Where(r => r.Selected).Select(r => (string)r.Tag)) + ", first " + rows[0].Bounds + ".");
    }

    private static void CheckLongHierarchy()
    {
        var source = new Source();
        var books = Enumerable.Range(1, 80).Select(n => new XElement("Notebook",
            new XAttribute("ID", "book" + n), new XAttribute("name", "Notebook " + n), new XAttribute("color", "#8AA8E4"))).ToArray();
        var book = books.Last();
        book.Add(Enumerable.Range(1, 80).Select(n => new XElement("Section", new XAttribute("ID", "section" + n),
            new XAttribute("name", "Section " + n), new XAttribute("color", "#91BAAE"))));
        var section = book.Elements().Last();
        section.Add(Enumerable.Range(1, 100).Select(n => new XElement("Page", new XAttribute("ID", "page" + n),
            new XAttribute("name", n == 100 ? new string('W', 100) : "Page " + n))));
        source.ExtraNotebooks = books;
        var notebook = BookmarkNotebook.FromXml(book);
        var location = new BookmarkLocation(notebook, "Section 80", Color.FromArgb(145, 186, 174), "section80");
        var state = new WorkingSet();
        string createdIn = null;
        var picker = new BookmarkPicker(source, () => state, edit => edit(state), delegate {}, delegate {}, target => createdIn = target.SectionId);
        var work = Screen.AllScreens.OrderBy(s => s.WorkingArea.Top).First().WorkingArea;
        var center = new Point(work.Left + work.Width / 3, work.Top + work.Height / 2);
        using (var frame = new Form { ShowInTaskbar = false, TopMost = true, StartPosition = FormStartPosition.Manual, Location = center })
        using (var strip = new ToolStrip())
        using (var root = new ToolStripDropDownButton("Pick"))
        using (var direct = new BookmarkPickerMenu())
        {
            var palette = new TabRenderer(Color.FromArgb(40, 40, 40), 96, false, true, MoreTabsTheme.Winter);
            strip.Renderer = direct.Renderer = palette;
            frame.Controls.Add(strip);
            strip.Items.Add(root);
            picker.Attach(root);
            frame.Show();
            root.ShowDropDown();
            CheckScrollableList((HierarchyPickerMenu)root.DropDown, work);
            var bookRow = root.DropDownItems.OfType<PickerRow>().Single(r => (string)r.Tag == notebook.Id);
            bookRow.ShowDropDown();
            var sectionMenu = (HierarchyPickerMenu)bookRow.DropDown;
            Check(sectionMenu.Accent == palette.NotebookFill(palette.NotebookCover(notebook.Color, notebook.GroupKey)) &&
                sectionMenu.Items[0].Text == "New section...", "The section list must use its notebook's themed cover color.");
            CheckScrollableList(sectionMenu, work);
            var sectionRow = sectionMenu.Items.OfType<PickerRow>().Last();
            sectionRow.ShowDropDown();
            var pageMenu = (HierarchyPickerMenu)sectionRow.DropDown;
            Check(AboveHost(sectionMenu, frame) && AboveHost(pageMenu, frame),
                "The section and page lists must both stay above their host when the cascade opens.");
            CheckScrollableList(pageMenu, work);
            root.HideDropDown();
            center = frame.PointToScreen(new Point(frame.ClientSize.Width / 2, 24));
            picker.ShowSection(direct, location, frame, center);
            Check(direct.Top == center.Y || direct.Bottom == center.Y, "The right-click list opened away from its tab: " + direct.Bounds);
            Check(direct.Bottom == frame.RectangleToScreen(frame.ClientRectangle).Bottom - HostChrome.Px(4, palette.Dpi),
                "A long list below the tab must end just inside the OneNote client border.");
            Check(direct.Width == pageMenu.Width && direct.Accent == pageMenu.Accent &&
                pageMenu.Items[0].Text == "New page", "Nested and right-click page lists must share the same layout and section color.");
            Check(direct.Width == HostChrome.Px(420, palette.Dpi), "Long titles and the scrollbar must fit inside the overall width cap.");
            CheckScrollableList(direct, work);
            var rail = NativeLayout.ClientScreenBounds(direct.ScrollBarHandle);
            int press = unchecked(Environment.TickCount + 1);
            direct.DismissOnOutsidePress(new Point(rail.Left + rail.Width / 2, rail.Top + rail.Height / 2), press);
            direct.DismissOnOutsidePress(direct.PointToScreen(new Point(35, 12)), press);
            Check(direct.Visible, "Clicking the header or native scrollbar must keep the tab picker open.");
            direct.DismissOnOutsidePress(frame.PointToScreen(new Point(4, 4)), press);
            Check(!direct.Visible, "Clicking the host outside the tab picker must dismiss it.");
            picker.ShowSection(direct, location, frame, center);
            PrototypeTests.SendMessage(direct.Handle, 0x0115, (IntPtr)7, direct.ScrollBarHandle);
            PrototypeTests.LeftClickItem(direct.Items[0]);
            Check(createdIn == location.SectionId, "Clicking the pinned New page header after scrolling must invoke its command.");
            frame.Height += 120;
            picker.ShowSection(direct, location, frame, center);
            Check(direct.Bottom == frame.RectangleToScreen(frame.ClientRectangle).Bottom - 4,
                "Reopening after an editor resize must use its new bottom edge.");
            direct.Close();
            var bottom = frame.PointToScreen(new Point(40, frame.ClientSize.Height - 12));
            picker.ShowSection(direct, location, frame, bottom, true);
            Check(direct.Bottom == bottom.Y && direct.Top == frame.PointToScreen(Point.Empty).Y + 4,
                "A bottom-docked list must grow upward within the editor.");
            direct.Close();
            source.Navigate("page100");
            var store = new SessionStore(null);
            store.Change(s => s.SetBookmarked(location, true));
            using (var tabs = new PageStrip(frame.Handle, source, delegate {}, e => { throw e; }, store))
            {
                tabs.Attach(new Rectangle(0, 0, frame.ClientSize.Width, HostChrome.StripHeight(96)));
                tabs.RestoreOrSeed();
                var bookmarks = tabs.Items.OfType<BookmarkButton>().Single();
                bookmarks.ShowDropDown();
                var header = bookmarks.DropDownItems.OfType<BookmarkHeader>().Single();
                header.OpenPicker(false);
                CheckScrollableList((HierarchyPickerMenu)header.DropDown, work);
                header.HideDropDown();
                var row = bookmarks.DropDownItems.OfType<PageMenuRow>().First(i => i.Available);
                row.OpenPicker(false);
                CheckScrollableList((HierarchyPickerMenu)row.DropDown, work);
                bookmarks.HideDropDown();
            }
        }
        Console.WriteLine("PASS long notebook, section, nested page and tab pickers fit the originating monitor and scroll to their last item.");
    }

    internal static void Run()
    {
        CheckLongHierarchy();
        var source = new Source();
        source.Navigate("a/1");
        var store = new SessionStore(null);
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(1050, 350) })
        using (var strip = new PageStrip(frame.Handle, source, delegate {}, e => { throw e; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, 1050, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed();
            var root = (AnchoredPicker)strip.Items[WorkingSet.PagePickerToolId];
            root.ShowDropDown();
            var command = root.DropDownItems[0];
            Check(command.Text == "New notebook...", "Missing top-level notebook command.");
            NameItem(command, null);
            Check(root.DropDown.Visible && source.ExtraNotebooks.Length == 0, "Cancel created a notebook or closed the picker.");
            NameItem(command, "Local fixture");
            Check(source.Folder != null && root.DropDown.Visible, "The local notebook did not use the displayed folder or keep the list open.");
            NameItem(command, "Cloud fixture", true);
            Check(source.Folder == null && root.DropDownItems[0] == command, "The OneDrive choice or root command position was lost.");
            var local = root.DropDownItems.OfType<PickerRow>().Single(r => r.Text == "Local fixture");
            local.ShowDropDown();
            NameItem(local.DropDownItems[0], "First");
            var first = local.DropDownItems.OfType<PickerRow>().Single();
            Check(local.DropDown.Visible && source.ParentId == "Local fixture", "New section was not shown in its open notebook.");
            first.ShowDropDown();
            Check(first.DropDownItems.Count == 1 && first.DropDownItems[0].Text == "New page", "A new section must offer just New page.");
            PrototypeTests.LeftClickItem(first.DropDownItems[0]);
            Check(source.LastNoteSection == "new-First" && strip.IsSelected(source.Current) && strip.TabCount == 2,
                "The full picker failed to create and select a page in its new section.");
            var book = BookmarkNotebook.FromXml(source.ExtraNotebooks[0]);
            var location = new BookmarkLocation(book, "First", Color.Empty, "new-First");
            store.Change(s => s.SetBookmarked(location, true));
            var menu = strip.Items.OfType<BookmarkButton>().Single();
            menu.ShowDropDown();
            var header = menu.DropDownItems.OfType<BookmarkHeader>().Single(h => h.Notebook.Id == book.Id);
            PrototypeTests.ClickInlineTarget(header, header.PickerBounds);
            NameItem(header.DropDownItems[0], "Second");
            Check(menu.DropDown.Visible && header.DropDown.Visible && header.DropDownItems.OfType<PickerRow>().Any(r => r.Text == "Second"),
                "Creating from the bookmark notebook arrow lost its open list.");
            header.HideDropDown();
            var row = menu.DropDownItems.OfType<PageMenuRow>().First(r => r.Available && !r.HasPage && ((BookmarkLocation)r.Tag).SectionId == location.SectionId);
            PrototypeTests.ClickInlineTarget(row, row.PickerBounds);
            PrototypeTests.LeftClickItem(row.DropDownItems[0]);
            Check(source.LastNoteSection == location.SectionId && strip.IsSelected(source.Current) && strip.TabCount == 3,
                "The bookmark section arrow failed to create and activate a new tab.");
        }
        Console.WriteLine("PASS creation from the full picker and bookmark arrows, both notebook locations, cancellation and in-place section browsing.");
    }
}
