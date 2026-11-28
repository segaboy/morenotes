using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Forms;

internal static class BookmarkMenuEffectTests
{
    private static void Check(bool value, string message)
    {
        if (!value) throw new InvalidOperationException(message);
    }

    private static BookmarkHeader Reopen(BookmarkButton button)
    {
        button.HideDropDown();
        button.ShowDropDown();
        var header = button.DropDownItems.OfType<BookmarkHeader>().Single(h => h.Notebook.Id == "b");
        header.Select();
        return header;
    }

    private static void Choose(BookmarkHeader header, GroupEffect current, GroupEffect next, bool processEvents = true)
    {
        var menu = (PageActionMenu)header.Owner;
        PrototypeTests.RightClickMenuItem(header);
        var popup = menu.BookmarkContextMenu;
        Check(popup != null && popup.Visible && !header.DropDown.Visible,
            "Right-clicking the notebook heading must open its effect menu.");
        var apply = popup.Items.OfType<ToolStripMenuItem>().Single(i => i.Text == "Effects");
        apply.ShowDropDown();
        var choices = apply.DropDownItems.OfType<ToolStripMenuItem>().ToArray();
        var names = Enum.GetValues(typeof(GroupEffect)).Cast<GroupEffect>().Select(GroupAnimation.DisplayName);
        Check(choices.Select(i => i.Text).SequenceEqual(names) &&
            choices.Single(i => i.Checked).Text == GroupAnimation.DisplayName(current),
            "The bookmark heading must show all tab-group effects and check the saved choice.");
        PrototypeTests.LeftClickItem(choices.Single(i => i.Text == GroupAnimation.DisplayName(next)), processEvents);
        Check(menu.Visible && !popup.Visible && !apply.DropDown.Visible,
            "Choosing an effect must return directly to the open bookmarks menu.");
    }

    private static Bitmap Snapshot(Control menu)
    {
        Check(menu.Visible, "Cannot sample a closed bookmarks menu.");
        var bitmap = new Bitmap(menu.Width, menu.Height);
        menu.DrawToBitmap(bitmap, menu.ClientRectangle);
        return bitmap;
    }

    private static Rectangle MenuFace(ToolStripItem item, uint dpi)
    {
        var face = PageMenuRow.FaceBounds(item, dpi);
        face.Offset(item.Bounds.Location);
        return face;
    }

    private static bool Different(Bitmap a, Bitmap b, Rectangle area)
    {
        for (int y = area.Top; y < area.Bottom; y++)
            for (int x = area.Left; x < area.Right; x++)
                if (a.GetPixel(x, y) != b.GetPixel(x, y)) return true;
        return false;
    }

    // Compare only flat label pixels. Text, icons and the rounded border paint over the effect.
    private static void CheckLabel(Bitmap plain, Bitmap decorated, Bitmap reference, Rectangle area, Color fill)
    {
        int samples = 0, mismatches = 0;
        for (int y = area.Top; y < area.Bottom; y++)
            for (int x = area.Left; x < area.Right; x++)
            {
                if (plain.GetPixel(x, y).ToArgb() != fill.ToArgb()) continue;
                Color expected = reference.GetPixel(x, y);
                if (expected.ToArgb() == fill.ToArgb()) continue;
                samples++;
                Color actual = decorated.GetPixel(x, y);
                if (Math.Abs(expected.R - actual.R) > 2 || Math.Abs(expected.G - actual.G) > 2 ||
                    Math.Abs(expected.B - actual.B) > 2) mismatches++;
            }
        Check(samples > 50 && mismatches <= samples / 20, "The notebook and section labels must sample one " +
            "group-sized effect frame. Mismatched " + mismatches + " of " + samples + " decoration pixels in " + area + ".");
    }

    private static void CheckCanvas(ToolStripDropDown menu, BookmarkHeader[] headers, PageMenuRow[] rows,
        Bitmap plain, Bitmap decorated, GroupPattern pattern = GroupPattern.None)
    {
        var palette = (TabRenderer)menu.Renderer;
        var viewport = Rectangle.Union(MenuFace(headers.First(), palette.Dpi), MenuFace(rows.Last(), palette.Dpi));
        using (var reference = (Bitmap)plain.Clone())
        using (var art = new GroupAnimation(GroupEffect.RoboCopVisor))
        {
            using (var graphics = Graphics.FromImage(reference))
            {
                graphics.PixelOffsetMode = PixelOffsetMode.Half;
                graphics.SmoothingMode = SmoothingMode.AntiAlias;
                foreach (var header in headers)
                {
                    var book = header.Notebook;
                    var color = book == null ? palette.PinnedBand : palette.NotebookCover(book.Color, book.GroupKey);
                    GroupPatternArt.Paint(graphics, MenuFace(header, palette.Dpi), viewport.Location, palette.Dpi, pattern, palette.NotebookFill(color));
                }
                foreach (var row in rows)
                {
                    var face = MenuFace(row, palette.Dpi);
                    var section = Rectangle.FromLTRB(face.Right - row.SectionWidth, face.Top, face.Right, face.Bottom);
                    GroupPatternArt.Paint(graphics, section, viewport.Location, palette.Dpi, pattern, palette.SectionFill(row.SectionColor, row.SectionName));
                }
                art.Paint(graphics, viewport, viewport.Location, viewport.Height, palette.Dpi, true);
            }
            foreach (var header in headers)
            {
                var book = header.Notebook;
                var color = book == null ? palette.PinnedBand : palette.NotebookCover(book.Color, book.GroupKey);
                CheckLabel(plain, decorated, reference, Rectangle.Inflate(MenuFace(header, palette.Dpi), -8, -3), palette.NotebookFill(color));
            }
            foreach (var row in rows)
            {
                var face = MenuFace(row, palette.Dpi);
                int split = face.Right - row.SectionWidth;
                CheckLabel(plain, decorated, reference, Rectangle.FromLTRB(split + 1, face.Top + 3, face.Right - 8, face.Bottom - 3),
                    palette.SectionFill(row.SectionColor, row.SectionName));
                Check(!Different(plain, decorated, Rectangle.FromLTRB(face.Left, face.Top, split, face.Bottom)),
                    "A group effect painted over a page title, action, or stripe.");
            }
        }
    }

    private static Bitmap OpenTabList(NotebookTabLabel label)
    {
        label.ListButton.ShowDropDown();
        label.ListButton.DropDownItems.OfType<PageMenuRow>().First().Select();
        return Snapshot(label.ListButton.DropDown);
    }

    private static void AddChecks(ContextMenuStrip popup)
    {
        var commands = popup.Items.OfType<ToolStripMenuItem>().ToList();
        var patterns = commands.Single(i => i.Text == "Patterns");
        Check(commands.IndexOf(patterns) + 1 == commands.FindIndex(i => i.Text == "Effects"),
            "The group context menu must put Patterns immediately above Effects.");
        patterns.ShowDropDown();
        var choices = patterns.DropDownItems.OfType<ToolStripMenuItem>().ToArray();
        var names = Enum.GetValues(typeof(GroupPattern)).Cast<GroupPattern>().Select(GroupPatternArt.DisplayName);
        Check(choices.Where(i => i.Text != "Loop pattern").Select(i => i.Text).SequenceEqual(names) &&
            !choices.Single(i => i.Text == "Loop pattern").Enabled && choices.Single(i => i.Checked).Text == "None",
            "A new group must offer all patterns and have None checked.");
        PrototypeTests.LeftClickItem(choices.Single(i => i.Text == GroupPatternArt.DisplayName(GroupPattern.Checks)), false);
    }

    private static void ApplyToTabList(NotebookTabLabel label, Bitmap plain)
    {
        label.ListButton.HideDropDown();
        var apply = PrototypeTests.OpenGroupEffects(label);
        apply.ShowDropDown();
        PrototypeTests.LeftClickItem(apply.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == "RoboCop Visor"));
        using (var decorated = OpenTabList(label))
        {
            var menu = label.ListButton.DropDown;
            var headers = menu.Items.OfType<BookmarkHeader>().ToArray();
            var rows = menu.Items.OfType<PageMenuRow>().ToArray();
            Check(headers.Length == (label.Pinned ? 1 : 2) && rows.Length == 2,
                "Expected a two-page pinned or combined notebook menu.");
            CheckCanvas(menu, headers, rows, plain, decorated);
        }
        label.ListButton.HideDropDown();
        PrototypeTests.OpenGroupEffects(label);
        AddChecks(label.ContextMenuStrip);
        using (var patterned = OpenTabList(label))
        {
            var menu = label.ListButton.DropDown;
            CheckCanvas(menu, menu.Items.OfType<BookmarkHeader>().ToArray(), menu.Items.OfType<PageMenuRow>().ToArray(),
                plain, patterned, GroupPattern.Checks);
        }
        label.ListButton.HideDropDown();
    }

    private static void CheckTabLists()
    {
        var store = new SessionStore(null);
        var pages = new PrototypeTests.TestPages();
        pages.Navigate("a/1");
        var ids = new[] { "a/1", "b/1", "a/pinned", "b/pinned" };
        var locations = pages.PageLocations(ids);
        store.Change(s => {
            foreach (string id in ids)
                s.Tabs.Add(new SavedTab(id, new SavedPage(id, id, "", locations[id]), id.EndsWith("/pinned", StringComparison.Ordinal)));
            s.SetBookmarked(locations["a/1"].Notebook, true);
            s.SetBookmarked(locations["b/1"].Notebook, true);
            s.SetGroupCollapsed(WorkingSet.PinnedGroupKey, true, "a/pinned");
            return s.Combine(locations["a/1"].Notebook.GroupKey, locations["b/1"].Notebook.GroupKey, "a/1");
        });
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(1050, 350) })
        using (var strip = new PageStrip(frame.Handle, pages, delegate {}, error => { throw error; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, frame.ClientSize.Width, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed("a/1");
            strip.ApplyAppearance(new HostChrome { Dpi = 96, Surface = Color.LightGray, AllowAnimation = false });
            var labels = strip.Host.Captions.Controls.OfType<NotebookTabLabel>();
            var combined = labels.Single(l => l.CanSeparateNotebook);
            var pinned = labels.Single(l => l.Pinned);
            using (var plainPinned = OpenTabList(pinned))
            {
                pinned.ListButton.HideDropDown();
                using (var plainCombined = OpenTabList(combined)) ApplyToTabList(combined, plainCombined);
                using (var stillPlain = OpenTabList(pinned))
                    Check(!Different(plainPinned, stillPlain, pinned.ListButton.DropDown.ClientRectangle),
                        "Applying an effect to the combined group also decorated Pinned.");
                ApplyToTabList(pinned, plainPinned);
            }
            var effects = PrototypeTests.OpenGroupEffects(combined);
            effects.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == "None").PerformClick();
            combined.ContextMenuStrip.Close();
            var bookmarks = strip.Items.OfType<BookmarkButton>().Single();
            frame.Activate();
            Application.DoEvents();
            var header = Reopen(bookmarks);
            PrototypeTests.RightClickMenuItem(header);
            var menu = (PageActionMenu)bookmarks.DropDown;
            var patterns = menu.BookmarkContextMenu.Items.OfType<ToolStripMenuItem>().Single(i => i.Text == "Patterns");
            patterns.ShowDropDown();
            Check(patterns.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == "Checks").Checked,
                "The group pattern did not reach the member's bookmark heading.");
            PrototypeTests.LeftClickItem(patterns.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == "Loop pattern"), false);
            var saved = store.Read();
            Check(combined.PatternAnimated && combined.Books.All(saved.BookmarkPatternAnimatedFor) && !pinned.PatternAnimated,
                "Toggling one heading should update its open combined group and both notebook headings.");
            bookmarks.HideDropDown();
            strip.ApplyAppearance(new HostChrome { Dpi = 96, Surface = Color.LightGray, AllowAnimation = true });
            Check(WaitForMotion(combined, Rectangle.Inflate(combined.ClientRectangle, -6, -2), 900),
                "The shared pattern must loop on the strip even when its effect is None.");
            Reopen(bookmarks);
            foreach (var member in bookmarks.DropDownItems.OfType<BookmarkHeader>())
                Check(WaitForMotion(menu, Rectangle.Inflate(MenuFace(member, 96), -10, -4), 900),
                    "The linked notebook heading must also animate without a bookmark effect.");
            bookmarks.HideDropDown();
            PrototypeTests.OpenGroupEffects(combined);
            var stripPatterns = combined.ContextMenuStrip.Items.OfType<ToolStripMenuItem>().Single(i => i.Text == "Patterns");
            stripPatterns.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == "Loop pattern").PerformClick();
            combined.ContextMenuStrip.Close();
            Check(!combined.PatternAnimated && !combined.Books.Any(store.Read().BookmarkPatternAnimatedFor) &&
                !WaitForMotion(combined, Rectangle.Inflate(combined.ClientRectangle, -6, -2), 240),
                "Stopping the group loop must restore a stationary pattern on the strip and clear the linked loop choices.");
        }
    }

    private static bool WaitForMotion(Control menu, Rectangle area, int timeout)
    {
        using (var initial = Snapshot(menu))
        {
            var elapsed = Stopwatch.StartNew();
            while (elapsed.ElapsedMilliseconds < timeout)
            {
                Thread.Sleep(30);
                Application.DoEvents();
                using (var next = Snapshot(menu))
                    if (Different(initial, next, area)) return true;
            }
            return false;
        }
    }

    private static void CheckTabPattern(PageStrip strip, PageTabButton tab)
    {
        var palette = (TabRenderer)strip.Renderer;
        Color shade = GroupPatternArt.Shade(palette.Background(tab));
        var area = Rectangle.Inflate(tab.Bounds, -5, -5);
        int matches = 0;
        using (var snapshot = new Bitmap(strip.Width, strip.Height))
        {
            strip.DrawToBitmap(snapshot, strip.ClientRectangle);
            for (int y = area.Top; y < area.Bottom; y++)
                for (int x = area.Left; x < area.Right; x++)
                    if (snapshot.GetPixel(x, y).ToArgb() == shade.ToArgb()) matches++;
        }
        Check(matches > 12, "The patterned tab did not use the shade of its current face.");
    }

    private static void CheckPagePatterns()
    {
        string path = Path.Combine(Path.GetTempPath(), "MoreTabs-bookmark-pattern-" + Guid.NewGuid().ToString("N") + ".xml");
        var store = new SessionStore(path);
        var pages = new PrototypeTests.TestPages();
        pages.Navigate("a/1");
        var owners = pages.PageLocations(new[] { "a/1", "b/1" });
        const string link = "onenote:patterns.one#Notes&page-id={4329482C-1CFE-4315-932F-8EAE0704B022}";
        var page = new SavedPage("b/1", pages.Caption("b/1"), link, owners["b/1"]);
        try
        {
            store.Change(s => {
                s.Tabs.Add(new SavedTab("active", new SavedPage("a/1", pages.Caption("a/1"), "", owners["a/1"]), false));
                s.Tabs.Add(new SavedTab("patterned", page, false));
                return s.SetBookmarked(page, true);
            });
            using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
                Location = new Point(-16000, -16000), ClientSize = new Size(1050, 350) })
            using (var strip = new PageStrip(frame.Handle, pages, delegate {}, error => { throw error; }, store))
            {
                frame.Show();
                strip.Attach(new Rectangle(0, 0, frame.ClientSize.Width, HostChrome.StripHeight(96)));
                strip.RestoreOrSeed("active");
                var chrome = new HostChrome { Dpi = 96, Surface = Color.LightGray, AllowAnimation = false };
                strip.ApplyAppearance(chrome);
                frame.Activate();
                Application.DoEvents();
                var button = strip.Items.OfType<BookmarkButton>().Single();
                var header = Reopen(button);
                var menu = (PageActionMenu)button.DropDown;
                var row = menu.Items.OfType<PageMenuRow>().Single();
                var face = row.PageFace;
                var tab = strip.Items.OfType<PageTabButton>().Single(t => ((SavedTab)t.Tag).Page.Matches(page));
                PrototypeTests.RightClickMenuItem(row, new Point(row.SectionCloseBounds.Right + 4, face.Top + face.Height / 2));
                Check(!menu.BookmarkContextMenu.Visible, "A right click on the section chip opened page patterns.");
                header.Select();
                using (var plain = Snapshot(menu))
                {
                    PrototypeTests.RightClickMenuItem(row, new Point(face.Right - 3, face.Top + face.Height / 2));
                    var popup = menu.BookmarkContextMenu;
                    Check(popup.Visible && !row.DropDown.Visible, "The page face did not open its own context menu.");
                    var patterns = popup.Items.OfType<ToolStripMenuItem>().Single();
                    Check(patterns.Text == "Patterns", "The page opened the notebook decoration menu.");
                    patterns.ShowDropDown();
                    var choices = patterns.DropDownItems.OfType<ToolStripMenuItem>().ToArray();
                    Check(choices.Single(i => i.Checked).Text == "None", "A plain bookmark selected a pattern.");
                    PrototypeTests.LeftClickItem(choices.Single(i => i.Text == GroupPatternArt.DisplayName(GroupPattern.Checks)), false);
                    Check(menu.Visible && !popup.Visible && row.Owner == menu && row.BookmarkPattern == GroupPattern.Checks &&
                        tab.BookmarkPattern == row.BookmarkPattern && pages.Current == "a/1", "A live page-pattern edit did not refresh the bookmark and its existing tab.");
                    header.Select();
                    face.Offset(row.Bounds.Location);
                    var full = MenuFace(row, 96);
                    using (var patterned = Snapshot(menu))
                    {
                        Check(Different(plain, patterned, Rectangle.Inflate(face, -4, -4)), "The bookmark page face was still plain.");
                        Check(!Different(plain, patterned, Rectangle.FromLTRB(face.Right, full.Top, full.Right, full.Bottom)),
                            "The bookmark page pattern drew over its section chip.");
                        Check(!Different(plain, patterned, new Rectangle(face.Left, face.Top, face.Width, 3)),
                            "The bookmark page pattern drew over its section stripe.");
                    }
                }
                var localHit = new Point(row.PageFace.Right - 3, row.PageFace.Top + row.PageFace.Height / 2);
                PrototypeTests.RightClickMenuItem(row, localHit);
                var patternMenu = menu.BookmarkContextMenu.Items.OfType<ToolStripMenuItem>().Single();
                patternMenu.ShowDropDown();
                var loop = patternMenu.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == "Loop pattern");
                Check(loop.Enabled && !loop.Checked, "A new page pattern should start still.");
                PrototypeTests.LeftClickItem(loop, false);
                Check(menu.Visible && row.BookmarkPatternAnimated && tab.BookmarkPatternAnimated, "Enabling a page loop did not update both views.");
                // Finish pending native menu activation before measuring successive frames.
                button.HideDropDown();
                frame.Activate();
                Application.DoEvents();
                Reopen(button);
                var sample = Rectangle.Inflate(face, -6, -4);
                Check(!WaitForMotion(menu, sample, 200), "Reduced motion must keep the page bookmark still.");
                chrome.AllowAnimation = true;
                strip.ApplyAppearance(chrome);
                Check(WaitForMotion(menu, sample, 900), "A looped page bookmark never moved against its still heading.");
                button.HideDropDown();
                CheckTabPattern(strip, tab);
                Check(WaitForMotion(strip, Rectangle.Inflate(tab.Bounds, -5, -5), 900), "The open page tab failed to animate its bookmark pattern.");
                strip.OpenSaved(page, pin: true);
                Check(tab.Pinned && tab.Checked && tab.BookmarkPattern == GroupPattern.Checks, "Pinning or activating the bookmark lost its pattern.");
                CheckTabPattern(strip, tab);
            }
            var restored = new SessionStore(path).Read();
            var live = new SavedPage("b/reopened", "Renamed", link, owners["b/1"]);
            Check(restored.Bookmarks.Single().BookmarkPattern == GroupPattern.Checks && restored.SetBookmarked(live, true) &&
                restored.Bookmarks.Single().BookmarkPattern == GroupPattern.Checks && !restored.SetBookmarkPattern(page, GroupPattern.Checks),
                "The saved page pattern was lost after a restart, rename, or renewed OneNote ID.");
            var saved = restored.Bookmarks.Single();
            Check(restored.SetBookmarked(page, false) && !restored.SetBookmarkPattern(page, GroupPattern.Stars) &&
                restored.SetBookmarked(saved, true) && restored.Bookmarks.Single().BookmarkPattern == GroupPattern.None,
                "A stale pattern edit or an old tab resurrected a removed bookmark pattern.");
        }
        finally { File.Delete(path); File.Delete(path + ".lock"); }
    }

    private static void CheckLegacyNotebook()
    {
        var state = new WorkingSet();
        var page = new SavedPage("old-page", "Timetable / Atlas", "");
        var legacy = page.NotebookForMenu();
        var atlas = new BookmarkNotebook("atlas", "Atlas", Color.Blue);
        var other = new BookmarkNotebook("other", "Atlas", Color.Green);
        var sections = new BookmarkLocation[0];
        state.SetBookmarked(page, true);
        Check(state.SetBookmarkEffect(legacy, GroupEffect.Snowfall) && state.SetBookmarkPattern(legacy, GroupPattern.Waves),
            "A legacy notebook heading could not save its pattern and effect.");
        state.UpdateBookmarkBranches(new BookmarkCatalog(new[] { atlas, other }, sections));
        Check(state.BookmarkEffectFor(legacy) == GroupEffect.Snowfall &&
            state.BookmarkEffectFor(atlas) == GroupEffect.None && state.BookmarkEffectFor(other) == GroupEffect.None &&
            state.BookmarkPatternFor(legacy) == GroupPattern.Waves && state.BookmarkPatternFor(atlas) == GroupPattern.None &&
            state.BookmarkPatternFor(other) == GroupPattern.None,
            "An ambiguous notebook name applied a bookmark effect to an identified notebook.");
        state.UpdateBookmarkBranches(new BookmarkCatalog(new[] { atlas }, sections));
        Check(state.BookmarkEffectFor(atlas) == GroupEffect.Snowfall && state.BookmarkEffectFor(legacy) == GroupEffect.None &&
            state.BookmarkEffectFor(other) == GroupEffect.None && state.EffectFor(atlas.GroupKey) == GroupEffect.None &&
            state.BookmarkPatternFor(atlas) == GroupPattern.Waves && state.BookmarkPatternFor(legacy) == GroupPattern.None &&
            state.BookmarkPatternFor(other) == GroupPattern.None && state.PatternFor(atlas.GroupKey) == GroupPattern.Waves,
            "Resolving a legacy notebook did not move its bookmark effect to the resolved identity.");
    }

    internal static void Run()
    {
        CheckLegacyNotebook();
        CheckPagePatterns();
        string path = Path.Combine(Path.GetTempPath(), "MoreTabs-bookmark-effects-" + Guid.NewGuid().ToString("N") + ".xml");
        var store = new SessionStore(path);
        var pages = new PrototypeTests.TestPages();
        pages.Navigate("a/1");
        var locations = pages.PageLocations(new[] { "a/1", "b/1", "b/parts" });
        try
        {
            using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
                Location = new Point(-16000, -16000), ClientSize = new Size(1050, 350) })
            using (var strip = new PageStrip(frame.Handle, pages, delegate {}, error => { throw error; }, store))
            {
                frame.Show();
                strip.Attach(new Rectangle(0, 0, frame.ClientSize.Width, HostChrome.StripHeight(96)));
                strip.RestoreOrSeed();
                var book = pages.BookB;
                var neighbor = locations["a/1"].Notebook;
                store.Change(s => {
                    s.SetBookmarked(neighbor, true);
                    foreach (string id in new[] { "b/1", "b/parts" }) s.SetBookmarked(new SavedPage(id, id, "", locations[id]), true);
                    s.SetBookmarkEffect(neighbor, GroupEffect.Snowfall);
                    return s.SetGroupEffect(book.GroupKey, GroupEffect.FallingLeaves);
                });
                var chrome = new HostChrome { Dpi = 96, Surface = Color.LightGray, AllowAnimation = false };
                strip.ApplyAppearance(chrome);
                var button = strip.Items.OfType<BookmarkButton>().Single();
                // Settle activation of this OneNote stand-in before showing a native menu.
                frame.Activate();
                Application.DoEvents();
                var header = Reopen(button);
                using (var plain = Snapshot(button.DropDown))
                {
                    // Assert the result of this mouse release before pumping unrelated
                    // activation messages left by the preceding offscreen OneNote window.
                    Choose(header, GroupEffect.None, GroupEffect.RoboCopVisor, false);
                    header = button.DropDownItems.OfType<BookmarkHeader>().Single(h => h.Notebook.Id == "b");
                    using (var decorated = Snapshot(button.DropDown))
                    {
                        CheckCanvas(button.DropDown, new[] { header }, button.DropDownItems.OfType<PageMenuRow>().ToArray(), plain, decorated);
                        var outside = button.DropDownItems.OfType<BookmarkHeader>().Single(h => h.Notebook.Id == "a");
                        Check(!Different(plain, decorated, MenuFace(outside, chrome.Dpi)), "A bookmark effect leaked into the adjacent notebook.");
                    }
                    PrototypeTests.RightClickMenuItem(header);
                    AddChecks(((PageActionMenu)button.DropDown).BookmarkContextMenu);
                    header = button.DropDownItems.OfType<BookmarkHeader>().Single(h => h.Notebook.Id == "b");
                    using (var patterned = Snapshot(button.DropDown))
                        CheckCanvas(button.DropDown, new[] { header }, button.DropDownItems.OfType<PageMenuRow>().ToArray(),
                            plain, patterned, GroupPattern.Checks);
                    var escape = Message.Create(button.DropDown.Handle, 0x0100, (IntPtr)Keys.Escape, IntPtr.Zero);
                    Check(button.DropDown.PreProcessMessage(ref escape) && !button.DropDown.Visible,
                        "Escape must dismiss the bookmarks menu after choosing an effect.");
                    header = Reopen(button);
                }
                var saved = new SessionStore(path).Read();
                Check(saved.BookmarkEffectFor(book) == GroupEffect.RoboCopVisor && saved.BookmarkEffectFor(neighbor) == GroupEffect.Snowfall &&
                    saved.EffectFor(book.GroupKey) == GroupEffect.FallingLeaves && pages.Current == "a/1" &&
                    saved.BookmarkPatternFor(book) == GroupPattern.Checks && saved.BookmarkPatternFor(neighbor) == GroupPattern.None &&
                    saved.PatternFor(book.GroupKey) == GroupPattern.Checks,
                    "The heading must share its notebook's pattern and preserve its independent effect after reopening.");
                var inside = Rectangle.Inflate(MenuFace(header, chrome.Dpi), -30, -4);
                Check(!WaitForMotion(button.DropDown, inside, 200), "Reduced motion must keep bookmark art still.");
                chrome.AllowAnimation = true;
                strip.ApplyAppearance(chrome);
                Check(WaitForMotion(button.DropDown, inside, 700), "Enabling Windows animations must animate an open bookmark group.");
                chrome.HighContrast = true;
                strip.ApplyAppearance(chrome);
                header = Reopen(button);
                using (var contrast = Snapshot(button.DropDown))
                {
                    chrome.HighContrast = false;
                    strip.ApplyAppearance(chrome);
                    Choose(Reopen(button), GroupEffect.RoboCopVisor, GroupEffect.None);
                    chrome.HighContrast = true;
                    strip.ApplyAppearance(chrome);
                    header = Reopen(button);
                    using (var disabled = Snapshot(button.DropDown))
                        Check(!Different(contrast, disabled, Rectangle.Union(MenuFace(header, chrome.Dpi),
                            MenuFace(button.DropDownItems.OfType<PageMenuRow>().Last(), chrome.Dpi))),
                            "A decorative bookmark effect was visible in high contrast.");
                }
                saved = new SessionStore(path).Read();
                Check(saved.BookmarkEffectFor(book) == GroupEffect.None && saved.BookmarkEffectFor(neighbor) == GroupEffect.Snowfall &&
                    saved.EffectFor(book.GroupKey) == GroupEffect.FallingLeaves, "None removed an unrelated effect or failed to persist.");
            }
        }
        finally { File.Delete(path); File.Delete(path + ".lock"); }
        CheckTabLists();
        Console.WriteLine("PASS bookmark, combined and pinned menu effects, independent persistence, shared canvas, reduced motion and high contrast.");
    }
}
