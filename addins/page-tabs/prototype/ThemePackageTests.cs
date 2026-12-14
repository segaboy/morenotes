using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Windows.Forms;

internal static class ThemePackageTests
{
    internal const string Manifest = @"<moreTabsTheme format=""1"" id=""summer-postcard"" name=""Summer Postcard"">
  <palette wordmarkOnLight=""#104A65"" wordmarkOnDark=""#BAF4FA""
           light=""#187187 #BF7929 #41786D #C65D3B #335F8F #8F4772""
           dark=""#77DDE8 #FFD182 #89D7CA #FFA58D #98C7FF #EFAACE"" />
  <suite pattern=""Waves"" effect=""InkRipple"" imageEffect=""InkRipple"" />
</moreTabsTheme>";

    private static void Check(bool ok, string message) { if (!ok) throw new InvalidOperationException(message); }
    private static void Add(ZipArchive archive, string name, Bitmap bitmap)
    {
        using (var buffer = new MemoryStream())
        {
            bitmap.Save(buffer, ImageFormat.Png);
            using (var output = archive.CreateEntry(name).Open()) buffer.WriteTo(output);
        }
    }

    internal static void MakeExample(string path, string manifest, bool badIcon = false, bool omitGuides = false)
    {
        using (var file = File.Create(path))
        using (var zip = new ZipArchive(file, ZipArchiveMode.Create))
        {
            using (var writer = new StreamWriter(zip.CreateEntry("theme.xml").Open(), new UTF8Encoding(false))) writer.Write(manifest);
            var names = new Dictionary<string, string> { { "icon.png", badIcon ? "summer-strip.png" : "summer-sail.png" }, { "fallback.png", "summer-strip.png" },
                { "menu.jpg", "summer-panorama.jpg" }, { "strip.jpg", "summer-ultrawide.jpg" } };
            if (manifest.Contains("format=\"2\""))
            {
                names.Add("start.jpg", "summer-start.jpg");
                if (!omitGuides) names.Add("guides.png", "summer-guides.png");
            }
            foreach (var pair in names)
                using (var input = typeof(ThemePackageTests).Assembly.GetManifestResourceStream(pair.Value))
                using (var output = zip.CreateEntry(pair.Key).Open()) input.CopyTo(output);
            using (var motif = new Bitmap(16, 16))
            using (var frames = new Bitmap(896, 40))
            {
                using (var g = Graphics.FromImage(motif))
                {
                    g.FillPolygon(Brushes.White, new[] { new Point(4, 10), new Point(9, 2), new Point(9, 10) });
                    g.FillPolygon(Brushes.White, new[] { new Point(1, 11), new Point(14, 11), new Point(11, 14), new Point(4, 14) });
                }
                using (var g = Graphics.FromImage(frames))
                using (var light = new SolidBrush(Color.FromArgb(104, 220, 255, 255)))
                {
                    g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                    for (int frame = 0; frame < 8; frame++)
                        for (int j = 0; j < 4; j++)
                        {
                            int x = (9 + 28 * j + 14 * frame) % 112 + frame * 112;
                            int y = 9 + 6 * j;
                            int r = 2 + (frame + j) % 3;
                            g.FillPolygon(light, new[] { new Point(x, y-r), new Point(x+2*r, y), new Point(x, y+r), new Point(x-2*r, y) });
                        }
                }
                Add(zip, "pattern.png", motif);
                Add(zip, "effect.png", frames);
            }
        }
    }

    internal static void Run()
    {
        string root = Path.Combine(Path.GetTempPath(), "MoreTabs-theme-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            string package = Path.Combine(root, "example.moretabstheme");
            string folder = Path.Combine(root, "Themes"), session = Path.Combine(root, "session.xml");
            var catalog = new ThemeCatalog(folder);
            var store = new SessionStore(session, catalog);
            var pages = new PrototypeTests.TestPages();
            pages.Navigate("a/1");
            CheckLegacyModules(root);
            MakeExample(package, Manifest);
            var legacy = ThemePackage.Read(package).Artwork;
            Check(legacy.StartScene == legacy.Panorama && legacy.StartGuides.Width == 96,
                "An existing format 1 pack needs a themed start-page fallback.");
            var current = Manifest.Replace("format=\"1\"", "format=\"2\"");
            CheckCatalogLoading(root, current);
            MakeExample(package, current, omitGuides: true);
            try { ThemePackage.Read(package); throw new InvalidOperationException("Format 2 accepted a missing guide sheet."); }
            catch (InvalidDataException) { }
            MakeExample(package, current.Replace("format=\"2\"", "format=\"2\" description=\"  White sails at noon  \""));
            var described = ThemePackage.Read(package);
            Check(ThemeDescriptions.For(described) == "White sails at noon", "Theme author caption was lost.");
            var icon = described.Icon;
            var art = described.Artwork;
            Check(art.Icon == icon && icon.Width == icon.Height, "The list and strip should share a square emblem.");
            MakeExample(package, current.Replace("format=\"2\"", "format=\"2\" description=\"" + new String('a',65) + "\""));
            Check(ThemeDescriptions.For(ThemePackage.Read(package)) == "A sunny coast in teal and coral",
                "An unusable caption should fall back without disabling an existing theme.");
            Check(art.StartScene != art.Panorama && art.StartScene.Height >= 300 && art.StartGuides.Height == 32,
                "Format 2 did not load the authored start-page scene and glyphs.");
            MakeExample(package, Manifest);
            using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
                Location = new Point(-16000, -16000), ClientSize = new Size(1200, 320) })
            using (var strip = new PageStrip(frame.Handle, pages, delegate {}, ex => { throw ex; }, store))
            {
                frame.Show();
                strip.Attach(new Rectangle(0, 0, 1200, HostChrome.StripHeight(96)));
                strip.RestoreOrSeed(pages.Current);
                string active = strip.ActiveTabKey;
                Check(PrototypeTests.Option(strip, "Appearance", "Install theme...").Enabled, "The installer is missing from Appearance.");
                CheckThemePrompt(strip);
                strip.InstallTheme(package);
                var selected = store.Read().Theme;
                Check(selected.Id == "summer-postcard" && ((TabRenderer)strip.Renderer).Artwork == selected.Artwork &&
                    PrototypeTests.Option(strip, "Appearance", selected.Name).Checked && active == strip.ActiveTabKey,
                    "Installing a theme must apply it immediately and preserve the active page.");
                Check(selected.Artwork.PatternTile.Length > 0 && selected.Artwork.EffectSheet.Width == 896, "Missing original decorations.");
                PrototypeTests.Option(strip, "Appearance", "Apply whole theme suite").PerformClick();
                var group = strip.Items.OfType<PageTabButton>().First().Group;
                Check(group.Pattern == selected.Suite.Pattern && group.Animation.Kind == selected.Suite.Effect, "Package suite was not applied.");
                CheckOverlay((TabRenderer)strip.Renderer, selected);
                CheckSceneRepaint(strip);
                var menu = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().First(l => l.Visible).ContextMenuStrip;
                var spot = new Point(strip.EdgeSceneBounds.Right - strip.Left - 48, strip.Height / 2);
                PrototypeTests.RightClick(strip, spot);
                var effects = menu.Items.OfType<ToolStripMenuItem>().Single(i => i.Text == "Effects");
                Check(effects.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Checked).Text == "Ink Ripple", "Wrong manifest image effect.");
                effects.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == "None").PerformClick();
                menu.Close();
                var fresh = new SessionStore(session, new ThemeCatalog(folder)).Read();
                Check(fresh.StripEffect == GroupEffect.None && fresh.Theme.Name == selected.Name && fresh.UseThemeSuite, "Theme and override lost on restart.");
                MakeExample(package, Manifest.Replace("Summer Postcard", "Postcard Sunset"));
                strip.InstallTheme(package);
                Check(catalog.Installed.Count() == 1 && store.Read().StripEffect == GroupEffect.None &&
                    PrototypeTests.Option(strip, "Appearance", "Postcard Sunset").Checked, "Reinstall must update the same ID and keep the override.");
                PrototypeTests.Option(strip, "Appearance", "Fall").PerformClick();
                PrototypeTests.Option(strip, "Appearance", "Postcard Sunset").PerformClick();
                Check(strip.ActiveTabKey == active, "Switching installed themes changed the active page.");

                foreach (string invalid in new[] { Manifest.Replace("summer-postcard", "../outside"), Manifest.Replace("InkRipple", "Unknown"), Manifest })
                {
                    MakeExample(package, invalid, invalid == Manifest);
                    try { strip.InstallTheme(package); throw new InvalidOperationException("Invalid theme was installed."); }
                    catch (InvalidDataException) { }
                    Check(store.Read().Theme.Name == "Postcard Sunset" && new ThemeCatalog(folder).Installed.Single().Name == "Postcard Sunset",
                        "Failed install damaged a previous theme.");
                }
                CheckModules(strip, store, catalog, package, session, folder, active);
            }
        }
        finally { Directory.Delete(root, true); }
        Console.WriteLine("PASS six default themes, modular upgrades, provider-scoped artwork, uninstall, Killswitch restoration, and buffered panorama playback.");
    }

    private static void CheckCatalogLoading(string root, string manifest)
    {
        string folder = Directory.CreateDirectory(Path.Combine(root, "Catalog")).FullName;
        string valid = Path.Combine(folder, "theme-summer-postcard.moretabstheme");
        string invalid = Path.Combine(folder, "theme-invalid.moretabstheme");
        MakeExample(valid, manifest);
        MakeExample(invalid, manifest.Replace("summer-postcard", "invalid"));
        using (var file = File.Open(invalid, FileMode.Open, FileAccess.ReadWrite))
        using (var zip = new ZipArchive(file, ZipArchiveMode.Update))
        {
            zip.GetEntry("strip.jpg").Delete();
            using (var source = zip.GetEntry("menu.jpg").Open())
            using (var target = zip.CreateEntry("strip.jpg").Open()) source.CopyTo(target);
        }
        var catalog = new ThemeCatalog(folder);
        var theme = catalog.Installed.Single();
        Check(theme.Id == "summer-postcard", "The catalog must still reject an incorrectly sized panorama.");
        var icon = theme.Icon;
        // A different editor can remove or replace the file after this window has read its manifest.
        File.Delete(valid);
        var art = theme.Artwork;
        Check(art.Icon == icon && art.StripPanorama.Width >= 4096 && art.StartScene != art.Panorama &&
            art.StripPanorama != ThemeSprites.For(MoreTabsTheme.NotebookColors).StripPanorama,
            "First use must read the original theme's artwork even after its file changes.");
        Check(ThemePackage.Scene(new byte[] { 0xff, 0xd8, 0xff }, () => art.Panorama) == art.Panorama,
            "Unreadable deferred artwork must use a safe scene.");
        catalog.Refresh();
        Check(!catalog.Installed.Any(), "Refreshing retained an uninstalled theme.");
        Console.WriteLine("PASS catalog checks panorama dimensions and keeps a safe snapshot for deferred rendering.");
    }

    private static void CheckThemePrompt(PageStrip strip)
    {
        Check(PrototypeTests.Option(strip, "Appearance", "Create your own theme...").Enabled,
            "The theme prompt must be available before installing any themes.");
        // Exercise the real button without overwriting the test machine's clipboard.
        string copied = null;
        using (var dialog = new ThemePromptDialog((TabRenderer)strip.Renderer, text => copied = text))
        {
            dialog.Location = new Point(-16000, -16000);
            dialog.Show();
            var idea = dialog.ActiveControl as RichTextBox;
            var copy = dialog.Controls.OfType<Panel>().Single().Controls.OfType<Button>().Single(b => b.Text == "Copy prompt");
            Check(idea != null && idea.AccessibleName == "Your theme idea" && idea.Text.Length == 0 && copied == null,
                "The user must start in an empty idea field with their clipboard untouched.");
            copy.PerformClick();
            Check(copied.Contains("https://raw.githubusercontent.com/segaboy/morenotes/main/addins/page-tabs/themes/README.md") &&
                copied.Contains("downloadable .moretabstheme") && copied.EndsWith("[Describe the theme you want here.]"),
                "The short template needs the guide, a downloadable theme and a final placeholder.");
            idea.Text = "Blue dusk\r\nFireflies ✨";
            copy.PerformClick();
            Check(copied.EndsWith("My theme idea\r\nBlue dusk\r\nFireflies ✨") && !copied.Contains("[Describe") &&
                !copied.Contains("\r\r"), "Keep the user's entire brief last and remove the placeholder.");
        }
        Console.WriteLine("PASS theme prompt copies the guide, download request and final editable brief.");
    }

    private static void CheckModules(PageStrip strip, SessionStore store, ThemeCatalog catalog, string package, string session, string folder, string active)
    {
        var first = store.Read().Theme;
        MakeExample(package, Manifest.Replace("summer-postcard", "harbor").Replace("Summer Postcard", "Harbor"));
        strip.InstallTheme(package);
        var second = store.Read().Theme;
        PrototypeTests.Option(strip, "Appearance", "Winter").PerformClick();
        var page = store.Read().Tabs[0].Page;
        var key = WorkingSet.ToolsGroupKey;
        store.Change(s => {
            s.SetGroupPattern(key, first.Suite.Pattern);
            s.SetGroupEffect(key, second.Suite.Effect);
            s.SetBookmarked(page, true);
            s.SetBookmarkPattern(page, second.Suite.Pattern);
            s.SetStripEffect(s.Theme, first.Suite.Effect);
            return true;
        });
        var kill = strip.Items.OfType<ToolButton>().Single(t => t.Name == "Killswitch");
        PrototypeTests.ClickPlacedTool(strip, kill);
        Application.DoEvents();
        var loaded = new SessionStore(session, new ThemeCatalog(folder)).Read();
        Check(loaded.Killswitch && kill.Checked && ((TabRenderer)strip.Renderer).SuppressDecorations &&
            loaded.PatternFor(key).Provider.Id == first.Id && loaded.EffectFor(key).Provider.Id == second.Id &&
            loaded.Bookmarks[0].BookmarkPattern.Provider.Id == second.Id && loaded.StripEffect.Provider.Id == first.Id,
            "The global switch or a provider choice was lost while saving.");
        var tools = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(g => g.GroupKey == key);
        Check(tools.Pattern == GroupPattern.None && tools.Animation == null, "Killswitch left group decorations visible.");
        PrototypeTests.ClickPlacedTool(strip, kill);
        Application.DoEvents();
        Check(!kill.Checked && tools.Pattern == first.Suite.Pattern && tools.Animation.Kind == second.Suite.Effect,
            "Restoring decoration did not restore each selected provider.");
        Check(!catalog.Uninstall(MoreTabsTheme.Winter), "A default theme was removable.");
        strip.UninstallTheme(first);
        loaded = new SessionStore(session, new ThemeCatalog(folder)).Read();
        Check(loaded.Theme.Id == "Winter" && loaded.StripEffect == GroupEffect.None &&
            loaded.PatternFor(key).Provider == null && loaded.EffectFor(key).Provider.Id == second.Id &&
            loaded.Bookmarks[0].BookmarkPattern.Provider.Id == second.Id, "Removing one owner removed or retained the wrong artwork.");
        PrototypeTests.Option(strip, "Appearance", "Harbor").PerformClick();
        strip.UninstallTheme(second);
        loaded = new SessionStore(session, new ThemeCatalog(folder)).Read();
        Check(loaded.Theme == MoreTabsTheme.NotebookColors && !catalog.Installed.Any() &&
            loaded.Bookmarks[0].BookmarkPattern == GroupPattern.None && strip.ActiveTabKey == active &&
            !File.ReadAllText(session).Contains("harbor/"), "Active-pack uninstall did not clean settings and select Notebook Colors.");
    }

    private static void CheckLegacyModules(string root)
    {
        Check(ThemeDefinition.BuiltIns.Select(t => t.Name).SequenceEqual(new[] { "Notebook Colors", "Fall", "Winter", "Spring", "Summer", "Christmas" }) &&
            ThemeDefinition.BuiltIns.All(t => t.Class == ThemeClass.Default), "Unexpected protected theme set.");
        var clean = new ThemeCatalog(Path.Combine(root, "NewThemes"));
        clean.MigrateLegacy(false);
        clean.MigrateLegacy(true);
        Check(!clean.Installed.Any(), "A new profile acquired legacy modules on a later launch.");
        string folder = Path.Combine(root, "LegacyThemes");
        var catalog = new ThemeCatalog(folder);
        catalog.MigrateLegacy(true);
        Check(catalog.Installed.Count() == 6 && catalog.Installed.All(t => t.Class == ThemeClass.UserInstalled &&
            t.Suite.Pattern.Provider == null && t.Suite.Effect.Provider == null), "Legacy packs must use the Default artwork.");
        Check(catalog.Resolve("DreamTheater").Id == "dream-theater" && catalog.Uninstall(catalog.Resolve("ALF")), "Old theme IDs failed migration.");
        MakeExample(Path.Combine(folder, "theme-winter.moretabstheme"), Manifest.Replace("summer-postcard", "winter"));
        var reopened = new ThemeCatalog(folder);
        Check(reopened.Resolve("winter").Class == ThemeClass.UserInstalled && reopened.Resolve("Winter").Class == ThemeClass.Default,
            "The Winter default displaced a pre-existing pack with the lowercase ID.");
        reopened.Uninstall(reopened.Resolve("winter"));
        reopened.MigrateLegacy(true);
        Check(reopened.Resolve("ALF") == null && reopened.Installed.Count() == 5, "An uninstalled legacy pack reappeared.");
    }

    private static void CheckSceneRepaint(PageStrip strip)
    {
        int host = 0, caption = 0;
        InvalidateEventHandler onHost = (s, e) => host++;
        InvalidateEventHandler onCaption = (s, e) => caption++;
        strip.Host.Invalidated += onHost;
        strip.Host.Captions.Invalidated += onCaption;
        try
        {
            for (int i = 0; i < 12; i++) strip.AdvanceArtwork();
            Check(host == 0 && caption == 2, "Two sprite transitions must repaint the caption twice without erasing the OneNote host.");
        }
        finally { strip.Host.Invalidated -= onHost; strip.Host.Captions.Invalidated -= onCaption; }
    }

    internal static void CheckOverlay(TabRenderer palette, ThemeDefinition theme)
    {
        var area = new Rectangle(0, 0, 360, 40);
        using (var scene = new ThemeStripScene())
        using (var animation = new GroupAnimation(theme.Suite.Effect))
        using (var still = new Bitmap(area.Width, area.Height))
        using (var moving = new Bitmap(area.Width, area.Height))
        {
            animation.Frame = 24;
            using (var g = Graphics.FromImage(still)) scene.Paint(g, area, area, palette, false, new Point(120, 40), animation, false);
            using (var g = Graphics.FromImage(moving)) scene.Paint(g, area, area, palette, false, new Point(120, 40), animation, true);
            int changes = 0;
            for (int y = 0; y < area.Height; y++) for (int x = 0; x < area.Width; x++)
            {
                var a = still.GetPixel(x, y); var b = moving.GetPixel(x, y);
                Check(a.A == b.A, "A panorama effect changed the gradient mask.");
                if (a.ToArgb() != b.ToArgb()) changes++;
            }
            Check(changes > 0, "The original animation failed to advance.");
            byte[] previous = null;
            for (int tick = 0; tick < GroupAnimation.FrameCount; tick++)
            {
                animation.Frame = tick;
                using (var g = Graphics.FromImage(moving))
                {
                    g.Clear(Color.Transparent);
                    scene.Paint(g, area, area, palette, false, new Point(120, 40), animation, true);
                }
                using (var stream = new MemoryStream())
                {
                    moving.Save(stream, ImageFormat.Png);
                    byte[] current = stream.ToArray();
                    if (tick % 6 != 0) Check(previous.SequenceEqual(current), "The background changed between authored sprite cells.");
                    previous = current;
                }
            }
        }
    }
}
