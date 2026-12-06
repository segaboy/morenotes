using System;
using System.Drawing;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

internal static class EmptyPageTests
{
    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hwnd, int message, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] private static extern IntPtr GetParent(IntPtr hwnd);
    [DllImport("user32.dll")] private static extern IntPtr SetParent(IntPtr hwnd, IntPtr parent);
    [DllImport("user32.dll")] private static extern IntPtr ChildWindowFromPointEx(IntPtr hwnd, Point point, uint skip);
    private static void Check(bool ok, string message) { if (!ok) throw new InvalidOperationException(message); }

    internal static void Run()
    {
        string path = Path.Combine(Path.GetTempPath(), "MoreTabs-empty-" + Guid.NewGuid().ToString("N") + ".xml");
        try
        {
            var store = new SessionStore(path);
            var pages = new PrototypeTests.TestPages();
            pages.Navigate("a/1");
            Check(store.Read().ShowEmptyPage, "A new install must allow closing its last tab.");
            // Reproduce an upgrade from a real 0.2.14-style session with one open tab.
            store.Change(s => { string key; return s.KeepTab(new SavedPage("a/1", "Same page", ""), out key); });
            var legacy = System.Xml.Linq.XElement.Load(path);
            legacy.Element("options").SetAttributeValue("showEmptyPage", false);
            legacy.Save(path);
            using (var editor = new NativeSectionTabTests.Editor())
            using (var edit = new TextBox { Text = "Existing page text" })
            {
                var layout = editor.Layout;
                using (var strip = new PageStrip(layout.Frame, pages, delegate {}, e => { throw e; }, store))
                {
                    var slot = layout.Reserve();
                    strip.Attach(slot, layout);
                    strip.RestoreOrSeed();
                    var canvas = layout.PageCanvas;
                    SetParent(edit.Handle, canvas);
                    NativeLayout.Move(canvas, new Rectangle(Point.Empty, NativeLayout.ClientScreenBounds(editor.Workspace).Size));
                    strip.SaveBookmark(store.Read().Tabs.Single().Page);
                    var onlyTab = strip.Items.OfType<PageTabButton>().Single();
                    Check(onlyTab.CanClose && !onlyTab.CloseBounds.IsEmpty && onlyTab.Group.CloseGroup.Visible,
                        "An upgraded session must expose both X buttons on its last ordinary tab.");
                    PrototypeTests.ClickCaptionButton(onlyTab.Group, onlyTab.Group.CloseGroup);
                    strip.RefreshActive();
                    Check(strip.TabCount == 0 && strip.StartScreen != null && strip.StartScreen.Visible &&
                        pages.Current == "a/1" && pages.NotesCreated == 0, "Closing the last tab must cover the existing page.");
                    CheckGuide(strip, layout);
                    var cover = strip.StartScreen;
                    foreach (var theme in ThemeDefinition.BuiltIns)
                    {
                        PrototypeTests.Option(strip, "Appearance", theme.Name).PerformClick();
                        Check(strip.StartScreen == cover, "Switching themes replaced the page cover.");
                        CheckGuide(strip, layout);
                    }
                    var nativeTabs = PrototypeTests.Option(strip, "Tab layout", "Show OneNote section tabs");
                    if (nativeTabs.Checked) nativeTabs.PerformClick();
                    strip.Attach(layout.Reserve(), layout);
                    Check(strip.SectionHeader != null && strip.SectionHeader.Visible &&
                        strip.SectionHeader.AccentColor == ((TabRenderer)strip.Renderer).StartBand,
                        "A covered notebook leaked its section color into the start page.");
                    nativeTabs.PerformClick();
                    slot = layout.Reserve();
                    strip.Attach(slot, layout);

                    foreach (uint dpi in new uint[] { 144, 192 })
                    {
                        strip.ApplyAppearance(new HostChrome { Dpi = dpi, Surface = dpi == 144 ? Color.Black : Color.White });
                        strip.FollowResize(slot, layout, preview: true);
                        CheckGuide(strip, layout);
                        strip.Attach(slot, layout);
                    }
                    Check(ChildWindowFromPointEx(canvas, new Point(3, 3), 7) == cover.Handle, "The editor received a canvas hit through the cover.");
                    edit.Focus();
                    cover.GuardEditorFocus(edit.Handle);
                    Check(cover.Focused, "Editing focus remained on the covered control.");
                    SendMessage(cover.Handle, 0x0102, (IntPtr)'x', IntPtr.Zero);
                    SendMessage(cover.Handle, 0x0302, IntPtr.Zero, IntPtr.Zero);
                    Check(edit.Text == "Existing page text", "Typing or pasting on the start screen edited the page.");
                    strip.ApplyAppearance(new HostChrome { Dpi = layout.Dpi, Surface = SystemColors.Window, HighContrast = true });
                    CheckGuide(strip, layout);
                    strip.Attach(slot, layout);
                    var picker = (AnchoredPicker)strip.Items[WorkingSet.PagePickerToolId];
                    picker.ShowDropDown(); picker.HideDropDown();
                    var menu = (BookmarkButton)strip.Items[WorkingSet.MoreTabsToolId];
                    menu.ShowDropDown(); menu.HideDropDown();
                    Check(strip.TabCount == 0 && cover.Visible, "Dismissing a menu reopened the covered page.");
                    editor.Vertical = editor.PagesOnLeft = true;
                    editor.ResizeHost(new Size(760, 530));
                    slot = layout.Reserve(false, true);
                    strip.Attach(slot, layout);
                    int sidebar = 85;
                    var workspace = NativeLayout.ClientScreenBounds(editor.Workspace);
                    // Some builds also put navigation inside the workspace, beside DocumentCanvas.
                    NativeLayout.Move(canvas, new Rectangle(sidebar, 0, workspace.Width - sidebar, workspace.Height));
                    strip.FollowResize(slot, layout);
                    CheckGuide(strip, layout);
                    foreach (int w in new[] { workspace.Width - sidebar - 64, workspace.Width - sidebar })
                    {
                        NativeLayout.Move(canvas, new Rectangle(sidebar, 0, w, workspace.Height - (w % 23)));
                        strip.FollowResize(slot, layout, preview: true);
                        CheckGuide(strip, layout);
                    }
                    strip.Attach(slot, layout);
                    var covered = NativeLayout.ClientScreenBounds(cover.Handle);
                    Check(covered == NativeLayout.ClientScreenBounds(canvas) && covered.Left > workspace.Left &&
                        layout.StillReserved(slot), "Covering the paper obscured native navigation or disrupted the dock.");
                    PrototypeTests.Option(strip, "Tab layout", "Show OneNote section tabs").PerformClick();
                    strip.Attach(layout.Reserve(false, true), layout);
                    Check(strip.SectionHeader.Visible && strip.SectionHeader.AccentColor == ((TabRenderer)strip.Renderer).StartBand,
                        "Bottom docking lost the shared theme band.");
                    menu.ShowDropDown();
                    menu.DropDownItems.OfType<PageMenuRow>().Single(r => r.Tag is SavedPage).PerformClick();
                    Check(strip.IsSelected("a/1") && strip.StartScreen == null, "Opening a bookmark for the hidden page did not restore the editor.");
                    strip.RefreshActive();
                    Check(strip.SectionHeader.Visible && strip.SectionHeader.AccentColor != ((TabRenderer)strip.Renderer).StartBand,
                        "The real page retained the empty page's theme band.");
                    strip.OpenSaved(store.Read().Tabs.Single().Page, pin: true);
                    var pinned = strip.Items.OfType<PageTabButton>().Single();
                    Check(pinned.CanClose && !pinned.CloseBounds.IsEmpty && pinned.Group.CloseGroup.Visible, "The final pinned tab needs both X buttons.");
                    PrototypeTests.ClickInlineTarget(pinned, pinned.CloseBounds);
                    Check(strip.TabCount == 0 && strip.StartScreen != null, "The final pinned tab X did not show the start screen.");
                    strip.OpenSaved(new SavedPage("a/1", "Same page", ""), pin: true);
                    var pinnedGroup = strip.Items.OfType<PageTabButton>().Single().Group;
                    PrototypeTests.ClickCaptionButton(pinnedGroup, pinnedGroup.CloseGroup);
                    Check(strip.TabCount == 0 && strip.StartScreen != null, "Closing the last pinned group did not cover the page.");
                    pages.DelayNextNavigation = true;
                    strip.OpenSaved(new SavedPage("b/1", "Another page", ""), newTab: true);
                    Check(strip.StartScreen != null && strip.StartScreen.Visible, "A delayed open uncovered the previous page.");
                    pages.Navigate("b/1"); strip.RefreshActive();
                    Check(strip.IsSelected("b/1") && strip.StartScreen == null, "The confirmed destination remained covered.");
                    var last = strip.Items.OfType<PageTabButton>().Single();
                    PrototypeTests.ClickInlineTarget(last, last.CloseBounds);
                    Check(strip.TabCount == 0 && strip.StartScreen != null && strip.StartScreen.Visible, "The final ordinary tab X did not show the start screen.");
                }
                using (var restarted = new PageStrip(layout.Frame, pages, delegate {}, e => { throw e; }, new SessionStore(path)))
                {
                    restarted.Attach(layout.Reserve(), layout);
                    restarted.RestoreOrSeed();
                    Check(restarted.TabCount == 0 && restarted.StartScreen != null, "Restart lost the intentionally empty session.");
                    pages.Navigate("a/2"); restarted.RefreshActive();
                    Check(restarted.IsSelected("a/2") && restarted.StartScreen == null, "Native page navigation left the editor covered.");
                    restarted.CloseTab(store.Read().Tabs.Single());
                    PrototypeTests.Option(restarted, "Tab layout", "Show start screen when all tabs are closed").PerformClick();
                    Check(restarted.IsSelected("a/2") && restarted.StartScreen == null, "Turning off the preview did not restore the displayed page.");
                    Check(!new SessionStore(path).Read().ShowEmptyPage, "An explicit opt-out must survive a restart.");
                }
            }
        }
        finally { File.Delete(path); File.Delete(path + ".lock"); }
        Console.WriteLine("PASS themed empty page, protected MoreTabs logo and instructions, upper-right artwork, native and inline bands, both docks, resize, editor input and restart.");
    }
    private static void CheckGuide(PageStrip strip, NativeLayout layout)
    {
        var screen = strip.StartScreen;
        var canvas = NativeLayout.ClientScreenBounds(layout.PageCanvas);
        Check(GetParent(screen.Handle) == layout.PageCanvas && NativeLayout.ClientScreenBounds(screen.Handle) == canvas,
            "The start screen must be clipped to the native page after resize.");
        using (var bitmap = new Bitmap(canvas.Width, canvas.Height))
        {
            screen.DrawToBitmap(bitmap, screen.ClientRectangle);
            int paper = screen.BackColor.ToArgb();
            var palette = (TabRenderer)strip.Renderer;
            bool hasNativeBand = strip.SectionHeader != null && strip.SectionHeader.Visible;
            int band = hasNativeBand ? 0 : TabRenderer.CornerRadius(layout.Dpi);
            if (band > 0) Check(bitmap.GetPixel(bitmap.Width / 2, band / 2).ToArgb() == palette.StartBand.ToArgb(),
                "Missing theme band over the empty editor.");
            int edge = layout.AtBottom ? bitmap.Height - 1 : band;
            var tips = new List<int>();
            int run = -1;
            int scanWidth = Math.Min(bitmap.Width, HostChrome.Px(150, layout.Dpi));
            for (int x = 0; x <= scanWidth; x++)
            {
                bool ink = x < scanWidth && bitmap.GetPixel(x, edge).ToArgb() != paper;
                if (ink && run < 0) run = x;
                if (!ink && run >= 0) { tips.Add((run + x - 1) / 2); run = -1; }
            }
            Check(tips.Count == 2, "Expected two distinct themed arrowheads at the page edge, found " + tips.Count);
            var buttons = new[] { WorkingSet.MoreTabsToolId, WorkingSet.PagePickerToolId }
                .Select(id => strip.RectangleToScreen(strip.Items[id].Bounds))
                .Select(b => b.Left + b.Width / 2 - canvas.Left).ToArray();
            Check(Math.Abs((tips[1] - tips[0]) - (buttons[1] - buttons[0])) <= 2,
                "The arrows lost the spacing between the buttons.");
            if (buttons[0] >= HostChrome.Px(8, layout.Dpi) && buttons[1] < canvas.Width - HostChrome.Px(8, layout.Dpi))
                Check(Math.Abs(tips[0] - buttons[0]) <= 1 && Math.Abs(tips[1] - buttons[1]) <= 1,
                    "The arrows missed tools directly opposite the page edge.");

            int xLogo = Math.Min(bitmap.Width / 3, Math.Max(HostChrome.Px(48, layout.Dpi), tips[1] + HostChrome.Px(36, layout.Dpi)));
            int protectedRight = Math.Min(bitmap.Width, xLogo + HostChrome.Px(190, layout.Dpi));
            int line = HostChrome.Px(34, layout.Dpi), gap = HostChrome.Px(10, layout.Dpi);
            int brand = HostChrome.Px(28, layout.Dpi), block = brand + 2 * gap + 3 * line;
            int inset = Math.Max(0, Math.Min(HostChrome.Px(54, layout.Dpi), (bitmap.Height - band - block) / 3));
            int top = layout.AtBottom ? bitmap.Height - inset - block : band + inset;
            using (var expected = new Bitmap(MenuLogo.WidthForHeight(brand), brand))
            {
                using (var g = Graphics.FromImage(expected))
                {
                    g.Clear(screen.BackColor);
                    MenuLogo.Draw(g, new Rectangle(Point.Empty, expected.Size), screen.BackColor, palette);
                }
                int match = 0, ink = 0;
                for (int y = 0; y < brand; y++)
                    for (int x = 0; x < expected.Width && xLogo+x < bitmap.Width; x++)
                    {
                        int pixel = expected.GetPixel(x, y).ToArgb();
                        if (pixel == paper) continue;
                        ink++;
                        for (int dx = -1; dx <= 1; dx++)
                            if (bitmap.GetPixel(xLogo+x+dx, top+y).ToArgb() == pixel) { match++; break; }
                    }
                Check(ink > 50 && match > ink * .85, "The protected area must display the active theme's MoreTabs logo.");
            }
            int seam = Math.Min(bitmap.Width - 1, protectedRight - 4);
            for (int y = band; y < bitmap.Height; y += 3)
                Check(bitmap.GetPixel(seam, y).ToArgb() == paper, "Scenery entered the protected area.");
            if (bitmap.Width - protectedRight > HostChrome.Px(90, layout.Dpi))
            {
                int scene = 0;
                for (int y = band + 2; y < band + 26; y += 4)
                    for (int x = bitmap.Width - 26; x < bitmap.Width - 2; x += 4)
                        if (bitmap.GetPixel(x, y).ToArgb() != paper) scene++;
                Check(palette.HighContrast ? scene == 0 : scene > 15, "Incorrect upper-right artwork or contrast fallback.");
            }
        }
    }
}
