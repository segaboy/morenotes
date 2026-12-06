using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;

internal static class SpecialGroupTests
{
    private static void Check(bool success, string message)
    {
        if (!success) throw new InvalidOperationException(message);
    }

    private static ToolStripMenuItem Command(ToolStripItemCollection items, string name)
    {
        return items.OfType<ToolStripMenuItem>().Single(i => i.Text == name);
    }

    private static void PickColor(NotebookTabLabel label, string expected, string next)
    {
        PrototypeTests.OpenGroupEffects(label);
        var colors = Command(label.ContextMenuStrip.Items, "Group color");
        Check(colors.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Checked).Text == expected &&
            Command(colors.DropDownItems, "Custom color...").Enabled, "The group color menu lost the saved choice or RGB picker.");
        Command(colors.DropDownItems, next).PerformClick();
        label.ContextMenuStrip.Close();
    }

    private static void CheckToolsStripe(PageStrip strip, Color expected)
    {
        var bounds = strip.MenuTabBounds;
        using (var row = new Bitmap(strip.Width, strip.Height))
        {
            strip.DrawToBitmap(row, strip.ClientRectangle);
            int y = strip.AtBottom ? bounds.Bottom - 1 : bounds.Top;
            Check(Enumerable.Range(bounds.Left, bounds.Width).All(x => row.GetPixel(x, y).ToArgb() == expected.ToArgb()),
                "The shared Tools stripe must repaint in the selected group color across every command.");
        }
    }

    internal static void CheckSavedStyles()
    {
        string path = Path.Combine(Path.GetTempPath(), "MoreTabs-group-styles-" + Guid.NewGuid().ToString("N") + ".xml");
        try
        {
            File.WriteAllText(path, "<workingSet version='5' revision='legacy'><options gradientGroupColors='false'>" +
                "<combinedGroup key='group:left'><book key='id:a'/><book key='id:b'/></combinedGroup>" +
                "<combinedGroup key='group:right'><book key='id:c'/><book key='id:d'/></combinedGroup>" +
                "<groupPattern key='id:a' name='Checks'/><groupPattern key='bookmark:id:a' name='Stars'/>" +
                "<groupPattern key='bookmark:id:b' name='PawPrints'/><groupPattern key='bookmark:id:e' name='Stars'/>" +
                "</options><tabs/><bookmarks/><floaties/></workingSet>");
            var store = new SessionStore(path);
            var member = new BookmarkNotebook("b", "Guide", Color.Blue);
            var unopened = new BookmarkNotebook("e", "Sketches", Color.Green);
            var page = new SavedPage("p", "Page", "", new BookmarkLocation(member, "Planning", Color.Blue, "section"));
            var migrated = store.Read();
            Check(migrated.PatternFor("group:left") == GroupPattern.Checks && migrated.BookmarkPatternFor(member) == GroupPattern.Checks &&
                migrated.BookmarkPatternFor(unopened) == GroupPattern.Stars && !migrated.PatternAnimatedFor("id:a"),
                "Legacy notebook and bookmark styles did not converge while keeping the strip's existing preference.");
            Check(migrated.Separate("group:left") && migrated.PatternFor("id:a") == GroupPattern.Checks &&
                migrated.BookmarkPatternFor(member) == GroupPattern.PawPrints,
                "Separating an unedited combination should restore each member's original pattern.");
            store.Change(s => {
                Check(!s.GradientFor("group:left") && !s.GradientFor("group:right"), "Existing groups lost the old gradient setting.");
                Check(s.GradientAngledFor("group:left") && s.SetGroupGradientAngled("group:left", false) &&
                    !s.SetGroupGradientAngled("group:left", false), "The angle must be independent from the blend toggle.");
                Check(s.SetGroupGradient("group:left", true) && !s.SetGroupGradient("group:left", true),
                    "The combined group's blend choice could not be changed independently.");
                s.SetBookmarked(unopened, true);
                s.SetBookmarkPattern(unopened, GroupPattern.Diamonds);
                s.SetBookmarked(page, true);
                Check(s.SetBookmarkPattern(member, GroupPattern.Chevrons) &&
                    s.PatternFor("group:left") == GroupPattern.Chevrons && s.PatternFor("id:a") == GroupPattern.Chevrons,
                    "A bookmark heading did not update the combined strip and its other member.");
                s.SetGroupPattern("group:left", GroupPattern.Waves);
                s.SetBookmarkPatternAnimated(member, true);
                s.SetGroupEffect("group:left", GroupEffect.Snowfall);
                s.SetBookmarkPattern(page, GroupPattern.DiagonalLines);
                s.SetBookmarkPatternAnimated(page, true);
                s.SetGroupPattern("name:STUDIO", GroupPattern.Crosshatch);
                foreach (var book in new[] { new BookmarkNotebook("a", "Atlas", Color.Empty),
                    new BookmarkNotebook("c", "Workshop", Color.Empty), new BookmarkNotebook("z", "Studio", Color.Empty) })
                {
                    var tab = new SavedPage(book.Id, book.Name, "", new BookmarkLocation(book, null, Color.Empty));
                    s.Tabs.Add(new SavedTab(book.Id, tab));
                }
                return true;
            });
            var saved = new SessionStore(path).Read();
            Check(saved.GradientFor("group:left") && !saved.GradientAngledFor("group:left") && saved.GradientAngledFor("group:right") &&
                !saved.GradientFor("group:right") && saved.PatternAnimatedFor("group:left") && saved.BookmarkPatternAnimatedFor(member) &&
                saved.BookmarkPatternFor(member) == GroupPattern.Waves && saved.PatternFor(unopened.GroupKey) == GroupPattern.Diamonds &&
                saved.PatternFor("id:z") == GroupPattern.Crosshatch && saved.PatternFor("name:STUDIO") == GroupPattern.None &&
                saved.EffectFor("group:left") == GroupEffect.Snowfall && saved.PatternFor("group:left") == GroupPattern.Waves &&
                saved.Bookmarks.Single().BookmarkPattern == GroupPattern.DiagonalLines && saved.Bookmarks.Single().BookmarkPatternAnimated,
                "Reloading mixed group-specific choices lost a pattern, gradient, effect or notebook identity.");
            Check(saved.Combine("group:left", "group:right", "a"), "Could not combine two decorated groups.");
            string key = saved.CombinedGroups.Single().Key;
            Check(saved.GradientFor(key) && !saved.GradientAngledFor(key) && saved.PatternFor(key) == GroupPattern.Waves &&
                saved.PatternAnimatedFor("id:c") && saved.EffectFor(key) == GroupEffect.Snowfall &&
                saved.PatternFor("group:left") == GroupPattern.None && !saved.SetGroupPattern("group:left", GroupPattern.Stars) &&
                !saved.SetGroupGradient("group:left", false), "Joining groups lost the incoming styles or accepted a stale command.");
            Check(saved.Separate(key) && saved.PatternFor(key) == GroupPattern.None && saved.PatternFor("id:a") == GroupPattern.Waves &&
                saved.BookmarkPatternAnimatedFor(member) && saved.PatternFor("id:c") == GroupPattern.None,
                "Members explicitly styled together must keep their choice after separation; untouched members restore their own.");
            Check(saved.SetBookmarkPatternAnimated(page, false) && saved.Bookmarks.Single().BookmarkPattern == GroupPattern.DiagonalLines &&
                saved.SetBookmarkPattern(member, GroupPattern.None) && !saved.BookmarkPatternAnimatedFor(member) &&
                !saved.SetGroupPatternAnimated(member.GroupKey, true), "Clearing a shared pattern left its motion active.");
        }
        finally { File.Delete(path); File.Delete(path + ".lock"); }
    }

    internal static void Run()
    {
        CheckSavedStyles();
        string path = Path.Combine(Path.GetTempPath(), "MoreTabs-group-colors-" + Guid.NewGuid().ToString("N") + ".xml");
        var store = new SessionStore(path);
        var pages = new PrototypeTests.TestPages();
        pages.Navigate("a/1");
        Color custom = Color.FromArgb(22, 39, 72);
        try
        {
            store.Change(s => {
                s.Tabs.Add(new SavedTab("p", new SavedPage("a/1", "Page", ""), true));
                s.Tabs.Add(new SavedTab("q", new SavedPage("a/2", "Second page", ""), true));
                return s.SetGroupColor(WorkingSet.ToolsGroupKey, custom);
            });
            using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
                Location = new Point(-16000,-16000), ClientSize = new Size(780, 320) })
            using (var strip = new PageStrip(frame.Handle, pages, delegate {}, error => { throw error; }, store))
            {
                frame.Show();
                strip.Attach(new Rectangle(0, 0, frame.ClientSize.Width, HostChrome.StripHeight(96)));
                strip.RestoreOrSeed();
                var groups = strip.Host.Captions.Controls.OfType<NotebookTabLabel>();
                var tools = groups.Single(l => l.GroupKey == WorkingSet.ToolsGroupKey);
                var pinned = groups.Single(l => l.Pinned);
                var chrome = new HostChrome { Dpi = 96, Surface = Color.White, AllowAnimation = false };
                strip.ApplyAppearance(chrome);
                Check(tools.GroupFill == custom && tools.ForeColor == Color.White, "A custom Tools color or readable caption was lost.");
                PrototypeTests.RightClickMenuItem(strip.Items.OfType<BookmarkButton>().Single());
                Check(!tools.ContextMenuStrip.Visible, "The MoreTabs launcher exposed group settings.");
                PrototypeTests.OpenGroupEffects(tools);
                Check(tools.ContextMenuStrip.Visible && tools.ContextMenuStrip.SourceControl == tools &&
                    Command(tools.ContextMenuStrip.Items, "Group color").Enabled &&
                    !tools.ContextMenuStrip.Items.OfType<ToolStripMenuItem>().Any(i => i.Text == "Move to MoreTabs menu"),
                    "Right-clicking the Tools group must offer its group settings.");
                tools.ContextMenuStrip.Close();
                PrototypeTests.CheckGroupMenuTargets(strip, strip.Items.OfType<PageTabButton>().First(t => t.Group == pinned));
                PickColor(pinned, "Default", "Teal");
                var effect = PrototypeTests.OpenGroupEffects(tools);
                var commands = tools.ContextMenuStrip.Items;
                var patterns = Command(commands, "Patterns");
                Check(commands.IndexOf(patterns) + 1 == commands.IndexOf(effect) &&
                    !Command(patterns.DropDownItems, "Loop pattern").Enabled &&
                    patterns.DropDownItems.OfType<ToolStripMenuItem>().Where(i => i.Text != "Loop pattern").Select(i => i.Text).SequenceEqual(
                        Enum.GetValues(typeof(GroupPattern)).Cast<GroupPattern>().Select(GroupPatternArt.DisplayName)) &&
                    patterns.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Checked).Text == "None",
                    "Group patterns must appear above Effects with all ten choices and the current selection.");
                Command(patterns.DropDownItems, "Paw prints").PerformClick();
                tools.ContextMenuStrip.Close();
                effect = PrototypeTests.OpenGroupEffects(tools);
                Check(Command(Command(tools.ContextMenuStrip.Items, "Patterns").DropDownItems, "Paw prints").Checked,
                    "Reopening a group menu lost the selected pattern.");
                Command(effect.DropDownItems, "Snowfall").PerformClick();
                tools.ContextMenuStrip.Close();
                Check(tools.Animation != null && tools.Animation.Kind == GroupEffect.Snowfall &&
                    !tools.EffectBounds.IsEmpty && pinned.Animation == null, "The Tools effect did not stay within its group.");
                var reopened = new SessionStore(path).Read();
                Check(reopened.PatternFor(WorkingSet.ToolsGroupKey) == GroupPattern.PawPrints &&
                    reopened.PatternFor(WorkingSet.PinnedGroupKey) == GroupPattern.None,
                    "Adding a group effect should preserve its pattern without changing adjacent groups.");
                Check(reopened.GroupColors.Count == 2 && reopened.GroupColorFor(WorkingSet.ToolsGroupKey, Color.Empty) == custom &&
                    pinned.GroupFill.ToArgb() == Color.Teal.ToArgb(), "Choosing a Pinned color modified Tools or failed to persist.");
                chrome.HighContrast = true;
                strip.ApplyAppearance(chrome);
                Check(tools.GroupFill.ToArgb() == SystemColors.Control.ToArgb() && tools.Animation == null &&
                    pinned.GroupFill.IsEmpty, "Manual group colors or artwork overrode Windows high contrast.");
                chrome.HighContrast = false;
                strip.ApplyAppearance(chrome);
                Check(tools.GroupFill == custom && pinned.GroupFill.ToArgb() == Color.Teal.ToArgb(),
                    "Leaving high contrast failed to restore the user's colors.");
                PrototypeTests.Option(strip, "Appearance", "RoboCop").PerformClick();
                CheckToolsStripe(strip, custom);
                PickColor(tools, "Custom color...", "Orange");
                CheckToolsStripe(strip, Color.Orange);
                PickColor(tools, "Orange", "Default");
                CheckToolsStripe(strip, ((TabRenderer)strip.Renderer).ToolsBand);
                Check(tools.GroupFill == ((TabRenderer)strip.Renderer).ToolsBand && pinned.GroupFill.ToArgb() == Color.Teal.ToArgb(),
                    "Restoring Tools must follow the current theme and preserve the Pinned color.");
                PickColor(pinned, "Teal", "Default");
                Check(pinned.GroupFill == ((TabRenderer)strip.Renderer).PinnedBand && store.Read().GroupColors.Count == 0,
                    "Default must restore the Pinned theme color and clear the saved override.");
                PrototypeTests.ClickDisclosure(strip, pinned);
                PrototypeTests.Option(strip, "Tab layout", "Show notebook labels").PerformClick();
                pinned.ListButton.ShowDropDown();
                var fallback = Command(pinned.ListButton.DropDownItems, "Group color");
                Command(fallback.DropDownItems, "Purple").PerformClick();
                pinned.ListButton.HideDropDown();
                PrototypeTests.Option(strip, "Tab layout", "Show notebook labels").PerformClick();
                Check(pinned.GroupFill.ToArgb() == Color.Purple.ToArgb(),
                    "The collapsed Pinned list must also offer its color menu when the caption is hidden.");
            }
        }
        finally { File.Delete(path); File.Delete(path + ".lock"); }
        Console.WriteLine("PASS Tools and Pinned group colors, native context commands, independent effects, contrast and theme defaults.");
    }
}
