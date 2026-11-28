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

    internal static void CheckSavedStyles()
    {
        string path = Path.Combine(Path.GetTempPath(), "MoreTabs-group-styles-" + Guid.NewGuid().ToString("N") + ".xml");
        try
        {
            File.WriteAllText(path, "<workingSet version='5' revision='legacy'><options gradientGroupColors='false'>" +
                "<combinedGroup key='group:left'><book key='id:a'/><book key='id:b'/></combinedGroup>" +
                "<combinedGroup key='group:right'><book key='id:c'/><book key='id:d'/></combinedGroup>" +
                "</options><tabs/><bookmarks/><floaties/></workingSet>");
            var store = new SessionStore(path);
            store.Change(s => {
                Check(!s.GradientFor("group:left") && !s.GradientFor("group:right"), "Existing groups lost the old gradient setting.");
                Check(s.SetGroupGradient("group:left", true) && !s.SetGroupGradient("group:left", true),
                    "The combined group's blend choice could not be changed independently.");
                s.SetGroupPattern("group:left", GroupPattern.Waves);
                s.SetGroupEffect("group:left", GroupEffect.Snowfall);
                s.SetGroupPattern("name:ATLAS", GroupPattern.Diamonds);
                foreach (string id in new[] { "a", "c" })
                {
                    var book = new BookmarkNotebook(id, id == "a" ? "Atlas" : "Workshop", Color.Empty);
                    s.Tabs.Add(new SavedTab(id, new SavedPage(id, id, "", new BookmarkLocation(book, null, Color.Empty))));
                }
                return true;
            });
            var saved = new SessionStore(path).Read();
            Check(saved.GradientFor("group:left") && !saved.GradientFor("group:right") &&
                saved.EffectFor("group:left") == GroupEffect.Snowfall && saved.PatternFor("group:left") == GroupPattern.Waves &&
                saved.PatternFor("id:a") == GroupPattern.Diamonds && saved.PatternFor("name:ATLAS") == GroupPattern.None,
                "Reloading mixed group-specific choices lost a pattern, gradient, effect or notebook identity.");
            Check(saved.Combine("group:left", "group:right", "a"), "Could not combine two decorated groups.");
            string key = saved.CombinedGroups.Single().Key;
            Check(saved.GradientFor(key) && saved.PatternFor(key) == GroupPattern.Waves && saved.EffectFor(key) == GroupEffect.Snowfall &&
                saved.PatternFor("group:left") == GroupPattern.None && !saved.SetGroupPattern("group:left", GroupPattern.Stars) &&
                !saved.SetGroupGradient("group:left", false), "Joining groups lost the incoming styles or accepted a stale command.");
            Check(saved.Separate(key) && saved.PatternFor(key) == GroupPattern.None && saved.PatternFor("id:a") == GroupPattern.Diamonds,
                "Separating groups must remove the combination's pattern and preserve individual notebook choices.");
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
                Check(tools.ContextMenuStrip.Visible && tools.ContextMenuStrip.SourceControl == tools &&
                    Command(tools.ContextMenuStrip.Items, "Group color").Enabled, "Tools commands should open the Tools group's menu.");
                tools.ContextMenuStrip.Close();
                PrototypeTests.CheckGroupMenuTargets(strip, strip.Items.OfType<PageTabButton>().First(t => t.Group == pinned));
                PickColor(pinned, "Default", "Teal");
                var effect = PrototypeTests.OpenGroupEffects(tools);
                var commands = tools.ContextMenuStrip.Items;
                var patterns = Command(commands, "Patterns");
                Check(commands.IndexOf(patterns) + 1 == commands.IndexOf(effect) &&
                    patterns.DropDownItems.OfType<ToolStripMenuItem>().Select(i => i.Text).SequenceEqual(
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
                PickColor(tools, "Custom color...", "Default");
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
