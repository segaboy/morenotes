using System;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

internal static class BookmarkPickerTests
{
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

    internal static void Run()
    {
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
                "Deleting the last section must leave the open notebook heading as a standalone pill.");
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
            Check(menu.DropDownItems.Count == 1 && menu.DropDownItems[0].Name == "NewTab",
                "An empty bookmarks menu must retain only the global picker.");
            menu.HideDropDown();

            PrototypeTests.Option(strip, "Toolbar buttons", "Bookmarks").PerformClick();
            strip.OverflowButton.ShowDropDown();
            var overflow = strip.Items.OfType<ToolStripMenuItem>().Single(i => i.Name == "OverflowBookmarks");
            overflow.ShowDropDown();
            var global = (BookmarkNewTab)overflow.DropDownItems[0];
            global.ShowDropDown();
            ClickStar(Row(global, "a"), true);
            Check(overflow.DropDown.Visible && global.DropDown.Visible &&
                overflow.DropDownItems.OfType<BookmarkHeader>().Single().Notebook.Id == "a",
                "A star from More commands must also update the open Bookmarks menu.");
            strip.OverflowButton.HideDropDown();
        }
        Console.WriteLine("PASS bookmark edits appear immediately from global, notebook and section pickers, including after removing the picker's own bookmark.");
    }
}
