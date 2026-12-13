using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;

internal static class NotebookDiscoveryTests
{
    private const string CloudPath = "https://d.docs.live.net/123/Documents/New%20Book";

    private sealed class Source : PickerCreationTests.Source, INotebookDiscovery, IPickerTrash
    {
        internal int CloudReads, LocalReads, Opened;
        internal Task<XElement> CloudResult;
        public Task DeleteItem(string parentId, XElement node, bool permanently) { throw new InvalidOperationException("Browsing deleted a notebook."); }
        public Task<XElement> CloudNotebooks(bool connect, CancellationToken cancel)
        {
            CloudReads++;
            return CloudResult;
        }
        public Task<XElement[]> LocalNotebooks(string[] openPaths, CancellationToken cancel)
        {
            LocalReads++;
            return Task.FromResult(new[] { Book("Twin", @"C:\Notes\Twin") });
        }
        public BookmarkNotebook OpenExistingNotebook(string path)
        {
            Require(path == CloudPath, "An unopened notebook must resolve by its path.");
            Opened++;
            // The desktop assigns its own ID and makes the section hierarchy available.
            ExtraNotebooks = ExtraNotebooks.Concat(new[] { Book("New Book", path, "opened") }).ToArray();
            return new BookmarkNotebook("opened", "New Book", Color.Empty, path);
        }
    }

    private static XElement Book(string name, string path, string id = null)
    {
        return new XElement("Notebook", new XAttribute("name", name), new XAttribute("path", path),
            id == null ? null : new XAttribute("ID", id));
    }
    private static void Require(bool ok, string message)
    {
        if (!ok) throw new InvalidOperationException(message);
    }
    private static string[] Entries(ToolStripDropDownItem item)
    {
        return item.DropDownItems.Cast<ToolStripItem>().Select(i => i.Text).ToArray();
    }

    private static void CheckStarWithOpenSections(ToolStripDropDownItem opener)
    {
        var menu = opener.DropDown;
        var row = menu.Items.OfType<PickerRow>().Single(r => (string)r.Tag == "desktop");
        row.ShowDropDown();
        foreach (bool starred in new[] { true, false })
        {
            int previousTop = row.Bounds.Top;
            PrototypeTests.ClickInlineTarget(row, row.BookmarkBounds);
            var bounds = menu.RectangleToScreen(row.Bounds);
            Require(row.Bookmarked == starred && row.Bounds.Top != previousTop &&
                row.GetCurrentParent() == menu && menu.Visible && row.DropDown.Visible &&
                row.DropDown.Top < bounds.Bottom && row.DropDown.Bottom > bounds.Top,
                "Starring or unstarring a notebook must move its open sections menu with the row.");
        }
        row.HideDropDown();
    }

    private static void CheckRootAppearance(ToolStripDropDownItem opener)
    {
        var menu = (HierarchyPickerMenu)opener.DropDown;
        var palette = (TabRenderer)menu.Renderer;
        var command = (PickerCommandItem)menu.Items[0];
        var headings = menu.Items.Cast<ToolStripItem>().Where(i => i.AccessibleRole == AccessibleRole.StaticText).ToArray();
        var rows = menu.Items.OfType<PickerRow>().ToArray();
        var first = rows.First();
        Require(!menu.Accent.IsEmpty && menu.Accent == palette.StartBand && command.Text == "New notebook..." &&
            headings.Length >= 3 && headings.All(i => !i.CanSelect && i.Bounds.Left == first.Bounds.Left && i.Width == first.Width),
            "Notebook categories must be nonselectable bands that span the notebook rows below the creation command.");
        command.Select();
        var down = Message.Create(menu.Handle, 0x0100, (IntPtr)Keys.Down, IntPtr.Zero);
        menu.PreProcessMessage(ref down);
        Require(first.Selected, "Down from New notebook must skip the first group heading and select the notebook.");
        PickerCreationTests.CheckOutline(menu);
        using (var image = new Bitmap(menu.Width, menu.Height))
        {
            menu.DrawToBitmap(image, menu.ClientRectangle);
            if (!palette.HighContrast)
                BookmarkPickerTests.CheckCreationPill(image, command.Bounds, headings[0].Bounds.Top, menu.Accent, palette);
            int groupColor = (palette.HighContrast ? SystemColors.Control : TabRenderer.Blend(palette.Surface, menu.Accent, 24)).ToArgb();
            foreach (var item in headings.Where(i => i.Bounds.Bottom <= menu.Height - menu.Padding.Bottom))
            {
                int y = item.Bounds.Top + item.Height / 2;
                Require(image.GetPixel(item.Bounds.Right - HostChrome.Px(12, palette.Dpi), y).ToArgb() == groupColor,
                    "Notebook category did not fill its band in the current theme: " + item.Text);
            }
            foreach (var row in rows.Take(2).Where(i => i.Bounds.Bottom <= menu.Height - menu.Padding.Bottom))
            {
                Require(!row.TrashBounds.IsEmpty && !row.BookmarkBounds.IsEmpty, "The root fixture must expose both notebook tools.");
                int y = row.Bounds.Top + 1;
                Color title = row.Selected ? palette.Hover : palette.Surface;
                Color tool = palette.HighContrast ? title : TabRenderer.Blend(menu.Accent, Color.White, 32);
                Require(image.GetPixel(row.Bounds.Left + row.TrashBounds.Left, y).ToArgb() == tool.ToArgb() &&
                    image.GetPixel(row.Bounds.Right - 8, y).ToArgb() == title.ToArgb(),
                    "Each notebook row must show a tinted tools column beside the normal or selected title.");
            }
            foreach (var divider in menu.Items.OfType<ToolStripSeparator>().Where(i => i.Bounds.Top >= command.Bounds.Bottom &&
                i.Bounds.Bottom <= menu.Height - menu.Padding.Bottom))
            {
                int y = divider.Bounds.Top + divider.Height / 2;
                int line = (palette.HighContrast ? palette.Ink : palette.Active).ToArgb();
                for (int x = divider.Bounds.Left + 5; x < divider.Bounds.Right - 5; x++)
                    Require(image.GetPixel(x, y).ToArgb() == line, "The notebook footer needs a continuous horizontal divider.");
            }
        }
    }

    internal static void Run()
    {
        var pages = new Source();
        pages.Navigate("a/1");
        string existing = "https://d.docs.live.net/123/Documents/Open";
        pages.ExtraNotebooks = new[] { Book("Twin", existing, "desktop"), Book("Local favorite", @"C:\Notes\Favorite", "favorite") };
        var result = new XElement("result", Book("Already open", existing + "/"), Book("New Book", CloudPath));
        pages.CloudResult = Task.FromResult(result);
        var store = new SessionStore(null);
        store.Change(s => s.SetBookmarked(new BookmarkNotebook("favorite", "Local favorite", Color.Empty), true));
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(1000, 300) })
        using (var strip = new PageStrip(frame.Handle, pages, delegate {}, e => { throw e; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, 1000, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed();
            var direct = (AnchoredPicker)strip.Items[WorkingSet.PagePickerToolId];
            direct.ShowDropDown();
            var before = Entries(direct);
            CheckRootAppearance(direct);
            CheckStarWithOpenSections(direct);
            Require(before.Take(6).SequenceEqual(new[] { "New notebook...", "Bookmarked - Local", "Local favorite", "OneDrive", "Twin", "Local" }) &&
                Array.IndexOf(before, "New Book") > Array.IndexOf(before, "Closed notebooks") &&
                before.Count(s => s == "Twin") == 2 && !before.Contains("Already open") && pages.Opened == 0,
                "Notebook locations, bookmark priority, or same-name identities were lost.");
            var remote = direct.DropDownItems.OfType<PickerRow>().Single(r => r.Text == "New Book");
            remote.SetBookmark(true);
            Require(Entries(direct).Contains("Bookmarked - Closed notebooks") && !remote.HasDropDownItems && pages.Opened == 0,
                "A closed notebook should stay closed until explicitly clicked.");
            PrototypeTests.LeftClickItem(remote);
            Require(pages.Opened == 1 && pages.Current == "opened", "Clicking a closed notebook did not open and select it in OneNote.");
            direct.HideDropDown();
            var global = PrototypeTests.ClickPicker(strip);
            var cloud = (MenuToolsRow)global;
            Require(!cloud.ToolBounds("OneDrive").IsEmpty && !cloud.CloudConnected, "Missing disconnected cloud.");
            using (var popup = new ContextMenuStrip())
            {
                strip.AddCloudCommands(popup.Items);
                Require(popup.Items.Cast<ToolStripItem>().Any(i=>i.Enabled && i.Text.StartsWith("Sign in")), "Cloud has no sign-in action.");
            }
            var sharedEntries = Entries(global);
            CheckRootAppearance(global);
            CheckStarWithOpenSections(global);
            Require(sharedEntries[2] == "New Book" && pages.CloudReads == 2 && pages.LocalReads == 2,
                "Both launchers must refresh their sources independently.");
            global.HideDropDown();
            strip.Items.OfType<BookmarkButton>().Single().HideDropDown();
            direct.ShowDropDown();
            Require(Entries(direct).SequenceEqual(sharedEntries), "The two notebook buttons must show identical entries.");
            direct.HideDropDown();
            pages.ExtraNotebooks = pages.ExtraNotebooks.Where(n => (string)n.Attribute("ID") != "opened").ToArray();
            var pending = new TaskCompletionSource<XElement>();
            pages.CloudResult = pending.Task;
            direct.ShowDropDown();
            Require(Entries(direct).Contains("Local favorite"), "Local notebooks must be usable during a cloud request.");
            direct.HideDropDown();
            pages.CloudResult = Task.FromResult(new XElement("result", Book("From another client", CloudPath + "2")));
            direct.ShowDropDown();
            pending.SetResult(result);
            Application.DoEvents();
            Require(Entries(direct).Contains("From another client") && !Entries(direct).Contains("New Book"),
                "An older request repopulated a reopened picker.");
            direct.HideDropDown();
            pages.CloudResult = Task.FromResult(new XElement("result", new XAttribute("status", "connect")));
            direct.ShowDropDown();
            Require(direct.DropDownItems.Cast<ToolStripItem>().Any(i=>!i.Enabled && i.Text=="Sign in at the MoreTabs cloud icon") && Entries(direct).Contains("Local favorite"),
                "Disconnected users must see local notebooks and a passive sign-in hint.");
        }
        string root = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "PickerFolders-" + Guid.NewGuid().ToString("N"))).FullName;
        string folder = Directory.CreateDirectory(Path.Combine(root, "Fixture")).FullName;
        string marker = Path.Combine(folder, "Open Notebook.onetoc2");
        string neighbor = Path.Combine(root, "Keep.txt");
        try
        {
            File.WriteAllText(marker, "");
            File.WriteAllText(neighbor, "Unrelated file");
            var books = NotebookDiscovery.LocalFolders(new[] { root, root }, CancellationToken.None).ToArray();
            Require(books.Length == 1 && (string)books[0].Attribute("path") == folder, "The local notebook folder was not recognized.");
            var book = BookmarkNotebook.FromXml(Book("Fixture", CloudPath, "old"));
            Require(BookmarkNotebook.FromXml(book.ToXml()).Path == CloudPath &&
                new WorkingSet().SameBookmarkNotebook(book, BookmarkNotebook.FromXml(Book("Renamed", CloudPath + "/", "new"))),
                "A bookmark failed to survive reopening the same notebook under a new ID.");
            var identity = NotebookStorage.ValidateLocal(folder);
            try
            {
                NotebookStorage.DeleteLocal(folder, identity.AddMinutes(-1), true);
                throw new Exception("Deletion accepted a replaced folder.");
            }
            catch (InvalidOperationException) { }
            Require(File.Exists(marker), "A failed validation removed notebook data.");
            NotebookStorage.DeleteLocal(folder, identity, true);
            Require(!Directory.Exists(folder) && File.Exists(neighbor), "Deleting the notebook affected the wrong files.");
        }
        finally { File.Delete(neighbor); if (Directory.Exists(folder)) { File.Delete(marker); Directory.Delete(folder); } Directory.Delete(root); }
        Console.WriteLine("PASS shared live picker, cloud/local discovery, bookmark priority, duplicate names, native IDs and stale refresh cancellation.");
    }
}
