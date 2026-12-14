using System;
using System.IO;
using System.Linq;
using System.Windows.Forms;

internal static class MultiWindowTests
{
    private static void CheckEditor(NativeSectionTabTests.Editor editor, PageStrip strip,
        PrototypeTests.TestPages pages, string expected)
    {
        if (strip.IsDisposed || !strip.Host.Visible || !strip.Host.Enabled ||
            NativeLayout.GetParent(strip.Host.Handle) != editor.Frame.Handle ||
            !editor.Layout.StillReserved(strip.Host.StripBounds))
            throw new InvalidOperationException("The strip left its editor when another editor opened or closed.");
        editor.CheckHidden();
        var selected = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
        var tab = (SavedTab)selected.Tag;
        if (tab.Key != strip.ActiveTabKey || tab.Page.Id != expected || pages.Current != expected)
            throw new InvalidOperationException("An editor lost its own active page or tab selection.");
    }

    private static void OpenFromList(NativeSectionTabTests.Editor editor, PrototypeTests.TestPages pages, string id)
    {
        pages.ListSelection = id;
        if (!PageMenuCommand.Request(editor.Pages, true))
            throw new InvalidOperationException("The page-list command could not reach its own editor.");
        Application.DoEvents();
    }

    internal static void Run()
    {
        string folder = Path.Combine(Path.GetTempPath(), "MoreTabs-windows-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try
        {
            // Each worker reads its own snapshot of the same saved working set.
            string path = Path.Combine(folder, "working-set.xml");
            var store = new SessionStore(path);
            store.Change(s => { s.ShowNativeSectionTabs = s.ShowNativePageList = false; return true; });
            foreach (bool onLeft in new[] { false, true })
            using (var editor = new NativeSectionTabTests.Editor { PagesOnLeft = onLeft })
            {
                editor.Arrange();
                editor.AddPageCommands();
                var original = NativeLayout.Bounds(editor.Workspace, editor.Frame.Handle);
                var list = NativeLayout.Bounds(editor.Pages, editor.Frame.Handle);
                // No strip, theme catalog or page hierarchy has been loaded yet.
                SessionStore.PrepareNavigation(editor.Layout, path);
                var paper = NativeLayout.Bounds(editor.Workspace, editor.Frame.Handle);
                var band = editor.Layout.HiddenSectionHeaderBounds;
                if (paper.Left != Math.Min(original.Left, list.Left) || paper.Right != Math.Max(original.Right, list.Right) ||
                    band.IsEmpty || band.Left != paper.Left || band.Right != paper.Right || band.Bottom != paper.Top)
                    throw new InvalidOperationException("Startup did not reclaim both native navigation areas.");
                editor.CheckPageCommands(paper);
            }
            Console.WriteLine("PASS startup hides native tabs and left or right page list before loading the strip.");
            store.Change(s => { s.ShowNativePageList = true; return true; });
            var a = new PrototypeTests.TestPages();
            var b = new PrototypeTests.TestPages();
            a.Navigate("a/1");
            b.Navigate("b/1");
            using (var first = new NativeSectionTabTests.Editor())
            {
                SessionStore.PrepareNavigation(first.Layout, path);
                first.CheckHidden();
                using (var left = new PageStrip(first.Frame.Handle, a, delegate {}, ex => { throw ex; }, store))
                {
                    left.Attach(first.Layout.Reserve(), first.Layout);
                    left.RestoreOrSeed();
                    string firstKey = left.ActiveTabKey;
                    using (var second = new NativeSectionTabTests.Editor())
                    using (var right = new PageStrip(second.Frame.Handle, b, delegate {}, ex => { throw ex; }, new SessionStore(path)))
                    {
                        right.Attach(second.Layout.Reserve(), second.Layout);
                        right.RestoreOrSeed();
                        string secondKey = right.ActiveTabKey;
                        CheckEditor(first, left, a, "a/1");
                        CheckEditor(second, right, b, "b/1");

                        // Activate the other window's page without borrowing its selection or duplicating the tab.
                        OpenFromList(first, a, "b/1");
                        CheckEditor(first, left, a, "b/1");
                        CheckEditor(second, right, b, "b/1");
                        OpenFromList(second, b, "a/1");
                        CheckEditor(first, left, a, "b/1");
                        CheckEditor(second, right, b, "a/1");
                        if (firstKey == secondKey || left.ActiveTabKey != secondKey || right.ActiveTabKey != firstKey ||
                            left.TabCount != 2 || right.TabCount != 2 || store.Read().Tabs.Count != 2)
                            throw new InvalidOperationException("The two editors did not reuse the same saved tabs.");
                        second.Frame.Close();
                    }
                    Application.DoEvents();
                    CheckEditor(first, left, a, "b/1");
                    OpenFromList(first, a, "b/parts");
                    CheckEditor(first, left, a, "b/parts");
                    if (left.TabCount != 3 || store.Read().Tabs.Count != 3)
                        throw new InvalidOperationException("Closing one editor broke the surviving editor's working set.");
                }
            }
        }
        finally { Directory.Delete(folder, true); }
        Console.WriteLine("PASS simultaneous editors retain their strips, hidden navigation, independent selections and shared tabs when one closes.");
    }
}
