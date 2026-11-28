using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Forms;

internal static class ThemeSuiteTests
{
    private static void Check(bool value, string message)
    {
        if (!value) throw new InvalidOperationException(message);
    }

    internal static void Run()
    {
        string path = Path.Combine(Path.GetTempPath(), "MoreTabs-suite-" + Guid.NewGuid().ToString("N") + ".xml");
        try { Exercise(new SessionStore(path)); }
        finally { File.Delete(path); File.Delete(path + ".lock"); }
        Console.WriteLine("PASS whole theme suites on existing and new groups, bookmark headings, overrides, restoration and Windows motion preferences.");
    }

    private static void Exercise(SessionStore store)
    {
        var pages = new PrototypeTests.TestPages();
        pages.Navigate("a/1");
        var locations = pages.PageLocations(new[] { "a/1", "b/1", "a/pin" });
        var atlas = locations["a/1"].Notebook;
        store.Change(s => {
            foreach (var item in locations)
            {
                var page = new SavedPage(item.Key, pages.Caption(item.Key), "", item.Value);
                s.Tabs.Add(new SavedTab(item.Key, page, item.Key == "a/pin"));
                if (item.Key == "a/1") { s.SetBookmarked(page, true); s.SetBookmarkPattern(page, GroupPattern.Diamonds); }
            }
            s.Combine(atlas.GroupKey, locations["b/1"].Notebook.GroupKey, "a/1");
            string key = s.CombinedGroups.Single().Key;
            s.SetGroupPattern(key, GroupPattern.Waves);
            s.SetGroupEffect(key, GroupEffect.Flames);
            s.SetBookmarkEffect(atlas, GroupEffect.LavaLamp);
            return true;
        });
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(1200, 320) })
        using (var strip = new PageStrip(frame.Handle, pages, delegate {}, error => { throw error; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, 1200, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed(pages.Current);
            var still = new HostChrome { Dpi = 96, Surface = Color.LightGray, AllowAnimation = false };
            strip.ApplyAppearance(still);
            var suite = PrototypeTests.Option(strip, "Appearance", "Apply whole theme suite");
            var themes = PrototypeTests.Option(strip, "Appearance", "Enable themes");
            var labels = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Where(l => l.Visible);
            var combined = labels.Single(l => l.IsCombined);
            var pinned = labels.Single(l => l.Pinned);
            var racecar = PrototypeTests.Option(strip, "Appearance", "Racecar");
            racecar.PerformClick();
            Check(!suite.Checked && combined.Pattern == GroupPattern.Waves && combined.Animation.Kind == GroupEffect.Flames,
                "Picking just a palette overwrote the existing manual decoration.");
            suite.PerformClick();
            Check(suite.Checked && store.Read().UseThemeSuite, "The Appearance command failed to persist its suite choice.");
            CheckTheme(strip, "Notebook Colors", GroupPattern.Pinstripes, GroupEffect.InkRipple);
            CheckTheme(strip, "Fall", GroupPattern.MapleLeaves, GroupEffect.FallingLeaves);
            CheckTheme(strip, "RoboCop", GroupPattern.Crosshatch, GroupEffect.RoboCopVisor);
            CheckTheme(strip, "ALF", GroupPattern.PawPrints, GroupEffect.ShootingStars);
            CheckTheme(strip, "Racecar", GroupPattern.Checks, GroupEffect.SpeedTrails);
            CheckTheme(strip, "Christmas", GroupPattern.Stars, GroupEffect.Snowfall);
            strip.OpenPageInNewTab("personal/1");
            var added = labels.Single(l => l.GroupKey == "id:personal");
            Check(added.Pattern == GroupPattern.Stars && added.Animation.Kind == GroupEffect.Snowfall,
                "A new notebook group did not receive the currently selected suite.");
            CheckBookmarkCanvas(strip, true);
            strip.ApplyAppearance(new HostChrome { Dpi = 96, Surface = Color.LightGray, AllowAnimation = true });
            Check(FrameAdvances(added, 1200), "The suite effect did not animate when Windows motion was enabled.");
            strip.ApplyAppearance(still);
            Check(!FrameAdvances(added, 250), "The suite effect kept moving with Windows animations off.");
            strip.ApplyAppearance(new HostChrome { Dpi = 96, Surface = SystemColors.Window, HighContrast = true });
            Check(labels.All(l => l.Pattern == GroupPattern.None && l.Animation == null),
                "A suite drew decorative artwork on the high-contrast strip.");
            CheckBookmarkCanvas(strip, false);
            strip.ApplyAppearance(still);

            Choose(combined, "Effects", "None");
            Choose(combined, "Patterns", "Loop pattern");
            Choose(pinned, "Patterns", "None");
            var saved = store.Read();
            Check(saved.EffectFor(combined.GroupKey) == GroupEffect.None && saved.PatternFor(pinned.GroupKey) == GroupPattern.None &&
                saved.BookmarkPatternAnimatedFor(atlas) && saved.BookmarkEffectFor(atlas) == GroupEffect.Snowfall,
                "Explicit None and the combined pattern loop failed to round-trip independently of the bookmark effect.");
            racecar.PerformClick();
            Check(combined.Animation.Kind == GroupEffect.SpeedTrails && !combined.PatternAnimated && pinned.Pattern == GroupPattern.Checks,
                "Christmas edits leaked into Racecar.");
            PrototypeTests.Option(strip, "Appearance", "Christmas").PerformClick();
            Check(combined.Animation == null && combined.PatternAnimated && pinned.Pattern == GroupPattern.None,
                "Returning to a theme lost its saved layer and motion overrides.");
            themes.PerformClick();
            Check(!suite.Enabled && combined.Pattern == GroupPattern.Waves && combined.Animation.Kind == GroupEffect.Flames,
                "Disabling themes left the suite active or lost the manual artwork.");
            themes.PerformClick();
            Check(suite.Checked && combined.Animation == null && combined.PatternAnimated,
                "Enabling themes failed to restore the chosen suite.");
            suite.PerformClick();
            saved = store.Read();
            Check(!suite.Checked && !saved.UseThemeSuite && combined.Pattern == GroupPattern.Waves &&
                combined.Animation.Kind == GroupEffect.Flames && !combined.PatternAnimated && added.Pattern == GroupPattern.None &&
                saved.BookmarkEffectFor(atlas) == GroupEffect.LavaLamp && saved.Bookmarks.Single().BookmarkPattern == GroupPattern.Diamonds,
                "Switching the suite off failed to restore the original group, heading and page artwork.");
            suite.PerformClick();
            var restore = PrototypeTests.Option(strip, "Appearance", "Restore suite defaults");
            Check(restore.Available, "Editing the suite did not make its restore command available.");
            restore.PerformClick();
            Check(!restore.Available && combined.Pattern == GroupPattern.Stars && !combined.PatternAnimated &&
                combined.Animation.Kind == GroupEffect.Snowfall && pinned.Pattern == GroupPattern.Stars,
                "Restoring suite defaults did not reapply the complete Christmas suite.");
            suite.PerformClick();
            Check(combined.Pattern == GroupPattern.Waves && combined.Animation.Kind == GroupEffect.Flames,
                "Restoring the suite defaults erased the manual artwork.");
        }
    }

    private static void CheckTheme(PageStrip strip, string name, GroupPattern pattern, GroupEffect effect)
    {
        var item = PrototypeTests.Option(strip, "Appearance", name);
        item.PerformClick();
        var labels = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Where(l => l.Visible).ToArray();
        Check(item.Checked && labels.Any(l => l.IsCombined) && labels.Any(l => l.Pinned) && labels.Any(l => l.GroupKey == WorkingSet.ToolsGroupKey) &&
            labels.All(l => l.Pattern == pattern && !l.PatternAnimated && l.Animation != null && l.Animation.Kind == effect),
            name + " did not apply its coordinated pattern and effect across the strip.");
    }

    private static void Choose(NotebookTabLabel label, string layer, string name)
    {
        PrototypeTests.OpenGroupEffects(label);
        var menu = label.ContextMenuStrip;
        var options = menu.Items.OfType<ToolStripMenuItem>().Single(i => i.Text == layer);
        options.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == name).PerformClick();
        menu.Close();
    }

    private static bool FrameAdvances(NotebookTabLabel label, int timeout)
    {
        int start = label.Animation.Frame;
        var watch = Stopwatch.StartNew();
        do { Application.DoEvents(); Thread.Sleep(10); }
        while (label.Animation.Frame == start && watch.ElapsedMilliseconds < timeout);
        return label.Animation.Frame != start;
    }

    private static void CheckBookmarkCanvas(PageStrip strip, bool expectArtwork)
    {
        var button = strip.Items.OfType<BookmarkButton>().Single();
        button.ShowDropDown();
        try
        {
            var menu = (PageActionMenu)button.DropDown;
            var header = menu.Items.OfType<BookmarkHeader>().Single();
            var row = menu.Items.OfType<PageMenuRow>().Single();
            Check(row.BookmarkPattern == GroupPattern.Diamonds, "The suite changed the page bookmark's own pattern.");
            var fill = Color.DarkSlateBlue;
            var area = PageMenuRow.FaceBounds(header, 96);
            using (var image = new Bitmap(header.Width, header.Height))
            {
                using (var g = Graphics.FromImage(image))
                {
                    g.Clear(fill);
                    menu.PaintGroupDecorations(g, header, area, 96, fill);
                }
                bool decorated = Enumerable.Range(area.Left, area.Width).Any(x =>
                    Enumerable.Range(area.Top, area.Height).Any(y => image.GetPixel(x, y).ToArgb() != fill.ToArgb()));
                Check(decorated == expectArtwork, "The bookmarked notebook did not respect the suite and high-contrast settings.");
            }
        }
        finally { button.HideDropDown(); }
    }
}
