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

    internal static void Run()
    {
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
                Command(effect.DropDownItems, "Snowfall").PerformClick();
                tools.ContextMenuStrip.Close();
                Check(tools.Animation != null && tools.Animation.Kind == GroupEffect.Snowfall &&
                    !tools.EffectBounds.IsEmpty && pinned.Animation == null, "The Tools effect did not stay within its group.");
                var reopened = new SessionStore(path).Read();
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
