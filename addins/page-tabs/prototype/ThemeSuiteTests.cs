using System;
using System.Diagnostics;
using System.Collections.Generic;
using System.Security.Cryptography;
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
            CheckPanoramaProportions();
            CheckStripFade((TabRenderer)strip.Renderer);
            CheckMenuThemes(strip, still);
            CheckStripImageMenu(strip, store);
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
            CheckTheme(strip, "Summer", GroupPattern.Waves, GroupEffect.InkRipple);
            CheckTheme(strip, "Spring", GroupPattern.PolkaDots, GroupEffect.DriftingPetals);
            CheckTheme(strip, "Dream Theater", GroupPattern.Diamonds, GroupEffect.ShootingStars);
            CheckTheme(strip, "Zappa", GroupPattern.Chevrons, GroupEffect.LavaLamp);
            CheckTheme(strip, "Marillion", GroupPattern.Diamonds, GroupEffect.InkRipple);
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

    private static void CheckStripImageMenu(PageStrip strip, SessionStore store)
    {
        var host = strip.Host;
        var menu = host.Captions.Controls.OfType<NotebookTabLabel>().First(l => l.Visible).ContextMenuStrip;
        var active = strip.ActiveTabKey;
        PrototypeTests.Option(strip, "Appearance", "Fall").PerformClick();
        int x = strip.EdgeSceneBounds.Right - 48;
        foreach (bool show in new[] { false, true })
        {
            Control surface = show ? host.Captions : (Control)strip;
            var point = new Point(x - surface.Left, surface.Height / 2);
            PrototypeTests.RightClick(surface, point);
            Check(menu.Visible && menu.SourceControl == surface && menu.Items.Count == 2 &&
                menu.Items[0].Text == (show ? "Show theme image" : "Hide theme image"),
                "Right-clicking the " + (show ? "empty caption row" : "strip image") + " must offer the image toggle.");
            menu.Items[0].PerformClick();
            menu.Close();
            var saved = store.Read();
            Check(saved.HiddenStripImages.Contains("Fall") == !show && saved.ThemesEnabled &&
                saved.Theme == MoreTabsTheme.Fall && strip.ActiveTabKey == active, "Image visibility did not persist independently of theme and page.");
            foreach (var row in new Control[] { strip, host.Captions })
            using (var bitmap = new Bitmap(row.Width, row.Height))
            {
                row.DrawToBitmap(bitmap, row.ClientRectangle);
                int colors = Enumerable.Range(x - row.Left - 12, 24).Select(i => bitmap.GetPixel(i, row.Height / 2).ToArgb()).Distinct().Count();
                Check(show ? colors > 6 : colors == 1, "The tab and caption rows must repaint the same image state.");
            }
            if (show) continue;
            var launcher = strip.Items.OfType<BookmarkButton>().Single();
            launcher.ShowDropDown();
            Check(!((MenuToolsRow)launcher.DropDown.Items[0]).SceneBounds.IsEmpty, "Hiding the strip image concealed the menu artwork.");
            launcher.HideDropDown();
            PrototypeTests.Option(strip, "Appearance", "Spring").PerformClick();
            CheckMenuIdentity(strip, MoreTabsTheme.Spring, true);
            PrototypeTests.Option(strip, "Appearance", "Fall").PerformClick();
        }
    }

    private static void CheckPanoramaProportions()
    {
        // A square near the right edge must stay square and visible as either axis limits the crop.
        using (var source = new Bitmap(160, 40))
        {
            using (var g = Graphics.FromImage(source)) g.FillRectangle(Brushes.White, 144, 16, 8, 8);
            foreach (var size in new[] { new Size(64, 40), new Size(160, 40), new Size(320, 40), new Size(512, 43) })
            using (var output = new Bitmap(size.Width, size.Height))
            {
                using (var g = Graphics.FromImage(output))
                    ThemeSprites.DrawPanorama(g, source, new Rectangle(Point.Empty, size), anchorRight: true);
                int left = size.Width, right = -1, top = size.Height, bottom = -1;
                for (int y = 0; y < size.Height; y++)
                    for (int x = 0; x < size.Width; x++)
                        if (output.GetPixel(x, y).A >= 128)
                        {
                            left = Math.Min(left, x);
                            right = Math.Max(right, x);
                            top = Math.Min(top, y);
                            bottom = Math.Max(bottom, y);
                        }
                double scale = Math.Max(size.Width / 160.0, size.Height / 40.0);
                Check(Math.Abs(right - left + 1 - 8 * scale) <= 1 && Math.Abs(bottom - top + 1 - 8 * scale) <= 1 &&
                    Math.Abs(size.Width - right - 1 - 8 * scale) <= 1,
                    "The strip panorama must preserve both axes and its right-hand framing at " + size + ".");
            }
        }
    }

    private static void CheckStripFade(TabRenderer palette)
    {
        var area = new Rectangle(0, 0, 800, 40);
        using (var scene = new ThemeStripScene())
        using (var image = new Bitmap(area.Width, area.Height))
        using (var g = Graphics.FromImage(image))
        {
            foreach (bool bottom in new[] { false, true })
            foreach (int end in new[] { 210, 748, 786, 210 })
            {
                g.Clear(Color.Transparent);
                scene.Paint(g, area, area, palette, bottom, new Point(end, bottom ? area.Top : area.Bottom));
                int y = area.Height / 2;
                int floor = image.GetPixel(5, y).A;
                int beside = image.GetPixel(end, y).A;
                int mid = image.GetPixel(end + (area.Width - end) / 3, y).A;
                Check(floor > 35 && floor < 85 && Math.Abs(floor - beside) <= 3 && mid > floor + 35 &&
                    mid < 235 && image.GetPixel(area.Right - 2, y).A >= 250,
                    "The scene must retain a faint image under the tabs and a complete fade in the remaining space.");
                if (end == 786)
                {
                    int curved = bottom ? 0 : area.Height - 1;
                    int flat = area.Height - 1 - curved;
                    Check(image.GetPixel(end + 2, curved).A > image.GetPixel(end + 2, flat).A + 12,
                        "The fade must follow the trailing group's rounded corner at either dock.");
                }
            }
        }
    }

    private static string ImageKey(Bitmap bitmap)
    {
        using (var stream = new MemoryStream())
        {
            bitmap.Save(stream, System.Drawing.Imaging.ImageFormat.Png);
            stream.Position = 0;
            using (var hash = SHA256.Create()) return Convert.ToBase64String(hash.ComputeHash(stream));
        }
    }

    private static void CheckMenuThemes(PageStrip strip, HostChrome light)
    {
        var icons = new HashSet<string>();
        var scenes = new HashSet<string>();
        var panoramas = new HashSet<string>();
        var stripScenes = new HashSet<string>();
        var onLight = new HashSet<Color>();
        var onDark = new HashSet<Color>();
        foreach (var theme in PrototypeTests.AvailableThemes(strip))
        {
            var art = theme.Artwork;
            var entry = PrototypeTests.Option(strip, "Appearance", theme.Name);
            Check(entry is ThemeMenuItem && theme.Icon == art.Icon && !String.IsNullOrWhiteSpace(entry.AccessibleDescription)
                && entry.AccessibleDescription == ThemeDescriptions.For(theme), theme + " needs an emblem and a one-line description.");
            Check(art.Panorama != null && art.Panorama.Width >= 1024 && art.Panorama.Width >= 5 * art.Panorama.Height &&
                panoramas.Add(ImageKey(art.Panorama)), theme + " requires its own embedded panoramic artwork.");
            Check(art.StripPanorama.Width >= 4096 && art.StripPanorama.Height >= 96 &&
                art.StripPanorama.Width >= 40 * art.StripPanorama.Height && stripScenes.Add(ImageKey(art.StripPanorama)),
                theme + " requires its own ultrawide tab-strip artwork.");
            Check(icons.Add(ImageKey(art.Icon)) && scenes.Add(ImageKey(art.Scenery)) &&
                onLight.Add(art.WordmarkInk(Color.White)) && onDark.Add(art.WordmarkInk(Color.Black)),
                theme + " must register its own emblem, scene and wordmark palette.");
            if (theme == MoreTabsTheme.NotebookColors)
                Check(art.Icon == MenuLogo.NotebookIcon, "Notebook Colors must use the emblem from the original MoreTabs logo.");
            var name = theme.Name;
            PrototypeTests.Option(strip, "Appearance", name).PerformClick();
            foreach (var chrome in new[] { light, new HostChrome { Dpi = 144, Surface = Color.FromArgb(28, 28, 32) } })
            {
                strip.ApplyAppearance(chrome);
                CheckMenuIdentity(strip, theme, true);
            }
        }
        strip.ApplyAppearance(new HostChrome { Dpi = 96, HighContrast = true, Surface = SystemColors.Window });
        CheckMenuIdentity(strip, ((TabRenderer)strip.Renderer).Theme, false);
        strip.ApplyAppearance(light);
        var toggle = PrototypeTests.Option(strip, "Appearance", "Enable themes");
        toggle.PerformClick();
        CheckMenuIdentity(strip, MoreTabsTheme.NotebookColors, false);
        toggle.PerformClick();
    }

    private static void CheckMenuIdentity(PageStrip strip, ThemeDefinition theme, bool expectScene)
    {
        var edge = strip.EdgeSceneBounds;
        Check(edge.IsEmpty != expectScene, theme + " right-edge scene visibility disagrees with the menu.");
        if (expectScene)
        {
            var host = strip.Host;
            var tools = host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.GroupKey == WorkingSet.ToolsGroupKey);
            Check(edge.Left == host.Captions.Left + tools.Left && host.DisplayRectangle.Right - edge.Right == tools.Left &&
                edge.Height == strip.Height + host.Captions.Height, "The scene must span both rows between the ribbon insets.");
            using (var rendered = new Bitmap(host.Width, host.Height))
            {
                host.DrawToBitmap(rendered, host.ClientRectangle);
                foreach (int y in new[] { strip.Top + strip.Height / 2, host.Captions.Top + host.Captions.Height / 2 })
                {
                    var colors = new HashSet<int>();
                    int groupEnd = host.Captions.Left + host.Captions.Controls.OfType<NotebookTabLabel>().Where(l => l.Visible).Max(l => l.Right);
                    for (int x = Math.Max(groupEnd, edge.Right - edge.Width / 4); x < edge.Right - TabRenderer.CornerRadius(((TabRenderer)strip.Renderer).Dpi); x++)
                        colors.Add(rendered.GetPixel(x, y).ToArgb());
                    Check(colors.Count > 16, theme + " panorama did not show through the exposed part of both rows.");
                }
            }
        }
        var launcher = strip.Items.OfType<BookmarkButton>().Single();
        launcher.ShowDropDown();
        try
        {
            var menu = launcher.DropDown;
            var row = (MenuToolsRow)menu.Items[0];
            var palette = (TabRenderer)menu.Renderer;
            Check(palette.Theme == theme && ((TabRenderer)strip.Renderer).Theme == theme, "Stale MoreTabs menu theme: " + theme);
            var scene = row.SceneBounds;
            Check(scene.IsEmpty != expectScene, "Wrong scene visibility for " + theme);
            using (var image = new Bitmap(menu.Width, menu.Height))
            {
                menu.DrawToBitmap(image, menu.ClientRectangle);
                var origin = row.Bounds.Location;
                var pill = row.ToolsPillBounds;
                Color fill = image.GetPixel(origin.X + row.LogoBounds.Right - 1, origin.Y + row.HeaderBounds.Top + 2);
                Color ink = palette.HighContrast ? SystemColors.WindowText : palette.Artwork.WordmarkInk(fill);
                var logo = row.LogoBounds;
                bool foundInk = false;
                for (int x = logo.Left + logo.Width / 4; x < logo.Right && !foundInk; x++)
                    for (int y = logo.Top; y < logo.Bottom && !foundInk; y++)
                        foundInk = image.GetPixel(origin.X + x, origin.Y + y).ToArgb() == ink.ToArgb();
                double a = TabRenderer.Luminance(fill), b = TabRenderer.Luminance(ink);
                Check(foundInk && (Math.Max(a, b) + .05) / (Math.Min(a, b) + .05) >= 4.5, "Unreadable or stale wordmark for " + theme);
                if (!expectScene) return;
                Check(scene == row.HeaderBounds && scene.Contains(pill) && logo.Right < pill.Left &&
                    row.ToolAtMenuPoint(new Point(origin.X + (logo.Right + pill.Left) / 2, origin.Y + scene.Top + scene.Height / 2)) == null,
                    theme + " must continue under the tools and leave the scene outside the buttons inert.");
                var middleColors = new HashSet<int>();
                var glassColors = new HashSet<int>();
                bool lightGlass = TabRenderer.Luminance(fill) > .179;
                int yStart = origin.Y + pill.Top + HostChrome.Px(4, palette.Dpi);
                int yEnd = origin.Y + pill.Bottom - HostChrome.Px(4, palette.Dpi);
                for (int y = yStart; y < yEnd; y++)
                {
                    for (int x = logo.Right + HostChrome.Px(28, palette.Dpi); x < pill.Left; x++)
                        middleColors.Add(image.GetPixel(origin.X + x, y).ToArgb());
                    // Sample a column between command glyphs, clear of the hover border and the two curved ends.
                    var cell = row.ToolBounds("NewTab");
                    for (int x = cell.Left + 1; x <= cell.Left + HostChrome.Px(3, palette.Dpi); x++)
                    {
                        var pixel = image.GetPixel(origin.X + x, y);
                        glassColors.Add(pixel.ToArgb());
                        double luma = TabRenderer.Luminance(pixel);
                        Check((lightGlass ? (luma + .05) / .05 : 1.05 / (luma + .05)) >= 4.5,
                            theme + " tool ink lost contrast over the panorama.");
                    }
                }
                Check(middleColors.Count > 80 && glassColors.Count > 12,
                    theme + " lacks scene detail in the header or under its translucent tools.");
            }
        }
        finally { launcher.HideDropDown(); }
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
