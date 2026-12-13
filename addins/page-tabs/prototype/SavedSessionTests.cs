using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;

internal static class SavedSessionTests
{
    private const string PageLink = "onenote:test.one#Dashboard&page-id=%7B591DBE87-355B-47CD-B495-BB5E51479233%7D";

    private sealed class Pages : IPages
    {
        internal bool reopened;
        public string Current { get; private set; }
        public string SelectedPage(string sourceId) { return Current; }
        public IEnumerable<XElement> PickerChildren(string parentId) { return Enumerable.Empty<XElement>(); }
        public Color SectionColor(string id) { return id == "a2" ? Color.Gold : Color.Indigo; }
        public Dictionary<string, BookmarkLocation> PageLocations(IEnumerable<string> ids, bool refresh = false)
        {
            var a = new BookmarkNotebook("a", "A", Color.Coral);
            var b = new BookmarkNotebook("b", "B & C", Color.Teal);
            return ids.Where(id => id != "missing" && !(reopened && id == "b1")).ToDictionary(id => id,
                id => new BookmarkLocation(id.StartsWith("b") ? b : a, "Projects", SectionColor(id)));
        }
        public string Caption(string id) { return id.StartsWith("b") ? "Dashboard / B & C" : "Dashboard / A"; }
        public string LinkFor(string id) { return id.StartsWith("b") ? PageLink : ""; }
        public string CreateNote(string sectionId) { return "quick-" + Guid.NewGuid().ToString("N"); }
        public void Navigate(string id)
        {
            if (id == "missing" || (reopened && id == "b1")) throw new COMException("Unavailable test ID");
            Current = id;
        }
        public void NavigateLink(string link)
        {
            if (link != PageLink) throw new COMException("Unavailable test link");
            Current = "b2";
        }
    }

    private static void Check(bool success, string message)
    {
        if (!success) throw new InvalidOperationException(message);
    }
    private static string DirectoryFor(Guid run)
    {
        return Path.Combine(Path.GetTempPath(), "MoreTabs-selftest-" + run.ToString("N"));
    }

    internal static void Run()
    {
        Guid run = Guid.NewGuid();
        string directory = DirectoryFor(run);
        Directory.CreateDirectory(directory);
        try
        {
            foreach (string phase in new[] { "save", "restore", "empty", "alf-restart", "christmas-restart", "racecar-restart", "overflow", "pin-groups", "reopen-groups", "group-order", "combine", "reopen-combined", "collapse", "reopen-collapsed", "collapse-pins", "reopen-collapsed-pins", "close-group" })
            {
                var start = new ProcessStartInfo(Application.ExecutablePath, "sessiontest " + run.ToString("D") + " " + phase) {
                    UseShellExecute = false, CreateNoWindow = true, RedirectStandardError = true
                };
                using (var child = Process.Start(start))
                {
                    var errors = child.StandardError.ReadToEndAsync();
                    if (!child.WaitForExit(30000)) { child.Kill(); child.WaitForExit(); throw new TimeoutException("Session test timed out: " + phase); }
                    Check(child.ExitCode == 0, "Session test failed: " + phase + Environment.NewLine + errors.Result.Trim());
                }
            }
            ExerciseEditorLifetime(Path.Combine(directory, "reattach.xml"));
            ExerciseLegacyTabs(Path.Combine(directory, "legacy.xml"));
            ExerciseDuplicateMigration(Path.Combine(directory, "duplicate-tabs.xml"));
            ExerciseFloatieReferences(Path.Combine(directory, "floaties.xml"));
            BookmarkTreeTests.Run(Path.Combine(directory, "bookmark-tree.xml"));
            string toolsPath = Path.Combine(directory, "tools.xml");
            File.WriteAllText(toolsPath, "<workingSet version='5' revision='old'><options/><tabs/><bookmarks/><floaties/></workingSet>");
            var placements = new SessionStore(toolsPath);
            Check(placements.Read().MenuTools.SequenceEqual(WorkingSet.DefaultMenuTools), "Legacy sessions must use the compact toolstrip.");
            File.WriteAllText(toolsPath, "<workingSet version='5' revision='old'><options><menuTools><tool id='Settings'/></menuTools></options><tabs/><bookmarks/><floaties/></workingSet>");
            Check(placements.Read().MenuTools.SequenceEqual(WorkingSet.DefaultMenuTools), "The old default menu did not upgrade.");
            foreach (string tool in new[] { "NewNote", "Dock", "Killswitch" }) placements.Change(s => s.PlaceTool(tool, false));
            Check(new SessionStore(toolsPath).Read().MenuTools.SequenceEqual(new[] { "Settings" }), "An explicit Settings-only menu was migrated twice.");
            placements.Change(s => s.PlaceTool("Settings", false));
            Check(new SessionStore(toolsPath).Read().MenuTools.Count == 0, "An explicitly empty menu regained Settings after restart.");
            Parallel.ForEach(new[] { "Home", "Forward" }, id => new SessionStore(toolsPath).Change(s => s.PlaceTool(id, true)));
            var order = placements.Read().MenuTools;
            placements.Change(s => s.PlaceTool(order[0], true));
            Check(order.Count == 2 && order.Contains("Home") && order.Contains("Forward") &&
                new SessionStore(toolsPath).Read().MenuTools.SequenceEqual(order), "Concurrent or repeated moves lost a tool or changed its order.");
            var oldLayout = XElement.Load(toolsPath);
            var options = oldLayout.Element("options");
            options.Element("menuTools").Add(XElement.Parse("<tool id='Bookmarks'/>"));
            options.Element("menuTools").Add(XElement.Parse("<tool id='NewTab'/>"));
            options.Add(XElement.Parse("<hiddenTool id='NewTab'/>"));
            options.Add(XElement.Parse("<hiddenTool id='Bookmarks'/>"), XElement.Parse("<hiddenTool id='Back'/>"));
            oldLayout.Save(toolsPath);
            var repaired = new SessionStore(toolsPath).Read();
            Check(repaired.MenuTools.SequenceEqual(order) && repaired.HiddenTools.SetEquals(new[] { "Back" }) &&
                !XElement.Load(toolsPath).Descendants().Any(e => WorkingSet.IsFixedTool((string)e.Attribute("id"))),
                "Restoring the two permanent buttons must repair the saved layout and preserve other tool choices.");
            string path = Path.Combine(directory, "race.xml");
            Parallel.For(0, 8, i => new SessionStore(path).Change(s =>
                WorkingSet.Keep(s.Bookmarks, new SavedPage(i.ToString(), "Duplicate title", ""))));
            Check(new SessionStore(path).Read().Bookmarks.Count == 8, "Concurrent writers lost bookmarks.");
            File.WriteAllText(path, "<incomplete");
            try { new SessionStore(path).Change(s => true); throw new Exception("Accepted a damaged state file."); }
            catch (InvalidDataException) { Check(File.ReadAllText(path) == "<incomplete", "Damaged state was overwritten."); }
            Console.WriteLine("PASS saved working set: fresh processes, tab order, bookmark reopen/remove, changed ID, missing page, empty session, concurrent writes and damaged-file preservation.");
        }
        finally
        {
            // Every file in this newly created directory was produced by these fixture phases.
            foreach (string file in Directory.GetFiles(directory)) File.Delete(file);
            Directory.Delete(directory);
        }
    }

    private static void ExerciseFloatieReferences(string path)
    {
        File.WriteAllText(path, "<workingSet version='3' revision='old'><tabs><page tabId='slot' pinned='true' id='a' caption='Reference'/></tabs>" +
            "<bookmarks><page id='a' caption='Reference'/></bookmarks></workingSet>");
        var store = new SessionStore(path);
        var legacy = store.Read();
        Check(legacy.Floaties.Count == 0, "Upgrading a session invented Floaties.");
        var first = new SavedPage("a", "Reference", PageLink);
        var second = new SavedPage("b", "Reference", "");
        store.Change(s => WorkingSet.Keep(s.Floaties, first));
        store.Change(s => WorkingSet.Keep(s.Floaties, second));
        const string guitarist = "\U0001F469\U0001F3FD\u200D\U0001F3A4";
        Check(store.Read().Floaties.All(p => p.FloatieEmoji == null) &&
            FloatieIconPicker.IsIcon("1\uFE0F\u20E3") && FloatieIconPicker.IsIcon("\U0001F1FA\U0001F1F8") &&
            !FloatieIconPicker.IsIcon("\U0001F3B8\U0001F3B8") && !FloatieIconPicker.IsIcon("abc"),
            "The Floatie picker must accept a single composite emoji and keep existing page icons by default.");
        store.Change(s => s.SetFloatieEmoji(first, guitarist));
        var green = Color.FromArgb(50, 205, 50);
        const string paperRevision = "2026-02-12T08:00:00.000Z";
        Check(store.Read().Floaties.All(p => p.PaperColor.IsEmpty), "A Floatie without saved paper should follow Office.");
        var observed = store.Change(s => s.SetFloatiePaper(first, green, paperRevision));
        Check(store.Change(s => s.SetFloatiePaper(first, green, paperRevision)).Revision == observed.Revision,
            "Reading the same paper repeatedly rewrote the session.");
        store.Change(s => WorkingSet.Keep(s.Floaties, new SavedPage("a2", "Renamed", PageLink)));
        var otherWindow = new SessionStore(path);
        var reopened = otherWindow.Read();
        Check(reopened.Floaties.Select(f => f.Id).SequenceEqual(new[] { "a2", "b" }) && reopened.Floaties[0].Caption == "Renamed" &&
            reopened.Tabs.Single().Pinned && reopened.Bookmarks.Single().Id == "a",
            "Saving a Floatie must retain reference order, separate same-title pages, reuse a changed ID, and preserve pins and bookmarks.");
        var reference = reopened.Floaties[0];
        Check(reference.FloatieEmoji == guitarist && reopened.Floaties[1].FloatieEmoji == null &&
            reference.PaperColor.ToArgb() == green.ToArgb() && reference.PaperRevision == paperRevision &&
            reopened.Floaties[1].PaperColor.IsEmpty && reopened.Tabs[0].Page.PaperColor.IsEmpty && reopened.Bookmarks[0].PaperColor.IsEmpty,
            "A restart or new runtime page ID lost confirmed paper or applied it to another reference.");
        var savedXml = XElement.Load(path);
        Check((string)savedXml.Element("floaties").Element("page").Attribute("paperColor") == "#32CD32" &&
            savedXml.Descendants("page").Count(p => p.Attribute("paperColor") != null) == 1, "Only the matching Floatie should store paper.");
        const string newerRevision = "2026-02-12T09:00:00.000Z";
        var newer = otherWindow.Change(s => s.SetFloatiePaper(observed.Floaties[0], Color.Orchid, newerRevision));
        var defaultIcon = store.Change(s => s.SetFloatieEmoji(first, null));
        Check(defaultIcon.Floaties[0].FloatieEmoji == null && defaultIcon.Floaties[0].PaperColor.ToArgb() == Color.Orchid.ToArgb() &&
            XElement.Load(path).Descendants("page").All(p => p.Attribute("emoji") == null),
            "Resetting a Floatie icon overwrote a concurrent change to its paper or left the emoji behind.");
        var delayed = store.Change(s => s.SetFloatiePaper(reference, Color.Empty, paperRevision));
        Check(newer.Floaties[0].Id == "a2" && delayed.Revision == defaultIcon.Revision &&
            delayed.Floaties[0].PaperColor.ToArgb() == Color.Orchid.ToArgb() && delayed.Floaties[0].PaperRevision == newerRevision,
            "A late automatic-paper observation from another window erased the newer custom color.");
        reference = otherWindow.Read().Floaties[0];
        var cleared = store.Change(s => s.SetFloatiePaper(reference, Color.Empty, newerRevision));
        Check(cleared.Floaties[0].Id == "a2" && cleared.Floaties[0].PaperRevision == null &&
            new SessionStore(path).Read().Floaties[0].PaperColor.IsEmpty, "Confirmed automatic paper did not clear the stored color.");
        store.Change(s => s.Floaties.RemoveAll(first.Matches) > 0);
        store.Change(s => s.SetFloatieEmoji(first, guitarist));
        store.Change(s => s.SetFloatiePaper(first, green, paperRevision));
        reopened = new SessionStore(path).Read();
        Check(reopened.Floaties.Single().Id == "b" && reopened.Tabs.Single().Pinned && reopened.Bookmarks.Single().Id == "a",
            "Removing a Floatie affected another reference.");
        Console.WriteLine("PASS Floatie reference migration, stable links, durable paper, automatic reset and independent removal.");
    }

    private static void ExerciseLegacyTabs(string path)
    {
        var hierarchy = XElement.Parse(
            "<Notebooks xmlns='urn:test'><Notebook ID='a' name='Shared' nickname='Field book' color='#2468AC'>" +
            "<SectionGroup ID='g' name='Projects'><SectionGroup ID='h' name='Studio'><Section ID='s1' name='Drawings' color='#FFFFFF'/>" +
            "<Section ID='s3' name='Weekly'/></SectionGroup><Section ID='s4' name='Weekly'/></SectionGroup>" +
            "<SectionGroup ID='bin' name='Recycle Bin' isRecycleBin='true'><Section ID='trash' name='Drawings'/></SectionGroup></Notebook>" +
            "<Notebook ID='b' name='Shared' color='automatic'><Section ID='s2'/></Notebook><Notebook ID='c' name='Shared'/></Notebooks>");
        var sections = BookmarkLocation.IndexSections(hierarchy);
        Check(sections["s1"].Notebook.Name == "Field book" && sections["s1"].Notebook.Color.ToArgb() == Color.FromArgb(36,104,172).ToArgb() &&
            sections["s1"].SectionName == "Drawings" && sections["s1"].SectionColor.ToArgb() == Color.White.ToArgb() &&
            sections["s2"].Notebook.Id == "b" && sections["s2"].SectionColor.IsEmpty, "Nested section and notebook metadata must stay distinct.");
        var catalog = new BookmarkCatalog(hierarchy);
        var book = sections["s1"].Notebook;
        Check(catalog.FindNotebook(new BookmarkNotebook("a", "Old name", Color.Empty)).Name == "Field book" &&
            catalog.FindNotebook(new BookmarkNotebook("", "Shared", Color.Empty)) == null &&
            catalog.FindNotebook(new BookmarkNotebook("closed", "Field book", Color.Empty)) == null &&
            catalog.FindSection(new BookmarkLocation(book, "Drawings", Color.Empty)).SectionId == "s1" &&
            catalog.FindSection(new BookmarkLocation(book, "Weekly", Color.Empty)) == null &&
            catalog.FindSection(new BookmarkLocation(book, "Renamed", Color.Empty, "s3")).AncestorIds.SequenceEqual(new[] { "g", "h" }) &&
            catalog.FindSection(new BookmarkLocation(book, "Weekly", Color.Empty, "closed")) == null &&
            catalog.SectionForId("h").IsSectionGroup && catalog.SectionForId("trash") == null,
            "Scoped bookmarks must retain exact hierarchy IDs, filter recycling, and resolve a legacy name only when unique.");
        File.WriteAllText(path, "<workingSet version='1' revision='old'><tabs><page id='a' caption='First'/>" +
            "<page id='b' caption='Second'/></tabs><bookmarks><page id='a' caption='First'>" +
            "<notebook id='a' name='Field book' color='#2468AC'/></page></bookmarks></workingSet>");
        var store = new SessionStore(path);
        var legacy = store.Read();
        Check(legacy.ThemesEnabled && legacy.Theme == MoreTabsTheme.NotebookColors, "Existing sessions must keep Notebook Colors.");
        Check(legacy.ShowNativeSectionTabs, "Existing sessions must leave OneNote's own section tabs visible by default.");
        Check(legacy.ShowNativePageList, "Existing sessions must leave the native page list visible by default.");
        Check(legacy.LabelAlignment == ContentAlignment.MiddleLeft, "Existing sessions must start with left-aligned labels.");
        Check(legacy.PinnedNotebookKeys.Count == 0, "Older sessions must start without notebook pins.");
        var first = legacy.Tabs[0];
        var second = legacy.Tabs[1];
        var oldBookmark = legacy.Bookmarks.Single();
        Check(oldBookmark.Notebook.Name == "Field book" && oldBookmark.Location.SectionName == null,
            "A bookmark saved before section labels were introduced lost its notebook.");
        store.Change(s => s.UpdateBookmarkOwners(new Dictionary<string, BookmarkLocation> { { "a", sections["s1"] } }));
        Check(store.Read().Bookmarks.Single().Location.SameAs(sections["s1"]), "Could not backfill a legacy bookmark's section.");
        store.Change(s => s.UpdateTabLocations(new Dictionary<string, BookmarkLocation> { { "a", sections["s1"] } }));
        Check(store.Read().Tabs[0].Page.Location.SameAs(sections["s1"]), "Restoring an offline Fall tab lost its host section.");
        store.Change(s => s.SetNotebookPinned("name:SHARED", true));
        store.Change(s => s.UpdateTabLocations(new Dictionary<string, BookmarkLocation> { { "b", sections["s2"] } }));
        var duplicateName = new BookmarkLocation(new BookmarkNotebook("b", "Field book", Color.Teal), "Projects", Color.Empty);
        store.Change(s => s.UpdateTabLocations(new Dictionary<string, BookmarkLocation> { { "b", duplicateName } }));
        Check(store.Read().PinnedNotebookKeys.SequenceEqual(new[]{"id:b"}), "A name-only notebook pin lost its ID when the notebook was renamed.");
        Check(store.Read().NotebookPinOrder("id:a") == Int32.MaxValue, "A notebook inherited the pin of a notebook with the same name.");
        store.Change(s => s.UpdateTab(first, new SavedPage("a", "Renamed / Field book", "")));
        Check(new SessionStore(path).Read().Tabs[0].Page.Notebook.SameAs(sections["s1"].Notebook),
            "A legacy tab lost its saved notebook ID, name or color when renamed and reopened offline.");
        Check(!legacy.Tabs.Any(t => t.Pinned), "A legacy tab unexpectedly migrated as pinned.");
        store.Change(s => s.SetPinned(first.Key, true));
        store.Change(s => s.UpdateTab(first, second.Page));
        var migrated = new SessionStore(path).Read();
        Check(migrated.Tabs.Select(t => t.Key).SequenceEqual(new[] { first.Key, second.Key }) &&
            migrated.Tabs.Select(t => t.Page.Id).SequenceEqual(new[] { "a", "b" }) && migrated.Tabs[0].Pinned && !migrated.Tabs[1].Pinned &&
            migrated.Bookmarks.Single().Id == "a",
            "Navigating to an already-open page overwrote its source tab, changed its pin or retargeted the bookmark.");
        store.Change(s => s.UpdateTab(first, new SavedPage("fresh", "New target", "")));
        store.Change(s => s.UpdateTab(first, new SavedPage("stale", "Stale window", "")));
        Check(store.Read().Tabs[0].Page.Id == "fresh", "An outdated window overwrote a newer page.");
        store.Change(s => s.Tabs.RemoveAll(t => t.Key == first.Key) > 0);
        Check(store.Read().Tabs.Single().Key == second.Key, "Closing one tab closed a different page.");
        File.WriteAllText(path, "<workingSet version='2' revision='old'><options coloredLabels='false'/><tabs><page tabId='slot' id='x' caption='X'/></tabs><bookmarks/></workingSet>");
        var older = store.Read();
        Check(!older.ThemesEnabled && older.Theme == MoreTabsTheme.NotebookColors, "A saved plain-label preference was overwritten.");
        var v2 = older.Tabs.Single();
        Check(v2.Key == "slot" && !v2.Pinned, "Version 2 lost the existing tab identity or invented a pin.");
        File.WriteAllText(path, "<workingSet version='3' revision='old'><options><groupEffect key='id:atlas' name='Flames'/></options><tabs/><bookmarks/></workingSet>");
        store.Change(s => s.SetGroupEffect("pinned", GroupEffect.Snowfall));
        var effects = new SessionStore(path).Read();
        Check(effects.EffectFor("id:atlas") == GroupEffect.Flames && effects.EffectFor("pinned") == GroupEffect.Snowfall,
            "A pre-existing Flames selection must survive saving a new effect on another group.");
        Console.WriteLine("PASS migrated saved tabs, unique page tabs, persistent order, bookmarks and stale-window protection.");
    }

    private static void ExerciseDuplicateMigration(string path)
    {
        string escaped = System.Security.SecurityElement.Escape(PageLink);
        File.WriteAllText(path, "<workingSet version='4' revision='old'><options><collapsedPinned selected='third'/>" +
            "<combinedGroup key='group:xy' selected='duplicate'><book key='id:x'/><book key='id:y'/></combinedGroup></options><tabs>" +
            "<page tabId='first' id='old' caption='Review'/>" +
            "<page tabId='second' id='new' caption='Review' link='" + escaped + "' pinned='true'><notebook id='x' name='X'/></page>" +
            "<page tabId='same-title' id='other' caption='Review'><notebook id='y' name='Y'/></page>" +
            "<page tabId='third' id='old' caption='Review' link='" + escaped + "'/>" +
            "<page tabId='duplicate' id='other' caption='Review'/></tabs>" +
            "<bookmarks><page id='unrelated' caption='Review'/></bookmarks><floaties><page id='old' caption='Review'/></floaties></workingSet>");
        var store = new SessionStore(path);
        var repaired = store.Read();
        var survivor = repaired.Tabs.First();
        Check(repaired.Tabs.Select(t => t.Key).SequenceEqual(new[] { "first", "same-title" }) &&
            survivor.Pinned && survivor.Page.Link == PageLink && survivor.Page.Notebook.Id == "x" &&
            repaired.CollapsedGroups[WorkingSet.PinnedGroupKey] == survivor.Key && repaired.CombinedGroups.Single().SelectedTab == "same-title" &&
            repaired.Bookmarks.Single().Id == "unrelated" && repaired.Floaties.Single().Id == "old",
            "Repair lost tab order, pin state, durable references, group selections, or distinct pages with the same title.");
        var saved = XElement.Load(path);
        Check(saved.Element("tabs").Elements("page").Count() == 2 && repaired.Revision != "old" &&
            store.Read().Revision == repaired.Revision, "Duplicate repair was not persisted exactly once.");

        var keys = new string[8];
        Parallel.For(0, keys.Length, i => new SessionStore(path).Change(s => {
            var page = new SavedPage("updated", "Renamed", PageLink);
            return i % 2 == 0 ? s.KeepTab(page, out keys[i]) : s.PinPage(page, out keys[i]);
        }));
        var reopened = store.Read();
        Check(keys.All(k => k == survivor.Key) && reopened.Tabs.Count == 2 && reopened.Tabs[0].Pinned &&
            reopened.Tabs[0].Page.Id == "updated", "Concurrent opens created or unpinned a second tab for a changed page ID.");

        var unlinked = new SessionStore(null);
        string key = null;
        unlinked.Change(s => s.KeepTab(new SavedPage("old", "Review", ""), out key));
        unlinked.Change(s => s.PinPage(new SavedPage("new", "Review", PageLink), out key));
        var observed = unlinked.Change(s => s.KeepTab(new SavedPage("old", "Review", PageLink), out key));
        Check(observed.Tabs.Single().Key == key && observed.Tabs[0].Pinned,
            "Learning a stable link did not consolidate its two previous identities.");
        Console.WriteLine("PASS duplicate migration, page-link aliases, equal titles, pin and group preservation, and simultaneous opens.");
    }

    private static void ExerciseEditorLifetime(string path)
    {
        for (int attachment = 0; attachment < 2; attachment++)
        {
            if (attachment != 0)
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
            var source = new Pages();
            source.Navigate(attachment == 0 ? "a1" : "untracked");
            using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
                Location = new Point(-16000, -16000), ClientSize = new Size(640, 360) })
            using (var ribbon = new Panel { Bounds = new Rectangle(0, 0, 640, 80) })
            using (var body = new Panel { Bounds = new Rectangle(0, 80, 640, 280) })
            using (var row = new Panel { Dock = DockStyle.Top, Height = 32 })
            using (var file = new Panel { Visible = false, Bounds = frame.ClientRectangle })
            using (var options = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
                Bounds = new Rectangle(-15900, -15900, 240, 140) })
            {
                frame.Controls.Add(ribbon);
                frame.Controls.Add(body);
                body.Controls.Add(row);
                frame.Controls.Add(file);
                frame.Show();
                using (var shadow = new RibbonShadowFixture(frame.Handle, new Rectangle(0, ribbon.Bottom, 640, 6)))
                using (var layout = new NativeLayout(frame.Handle, body.Handle, ribbon.Handle, row.Handle))
                using (var strip = new PageStrip(frame.Handle, source, Application.ExitThread, e => { throw e; }, new SessionStore(path)))
                using (var closeHost = new Timer { Interval = 600 })
                {
                    strip.Attach(layout.Reserve(false, false), layout);
                    strip.RestoreOrSeed();
                    Check(strip.TabCount == (attachment == 0 ? 1 : 2) && strip.IsSelected(source.Current), "New editor lost the prior working set.");
                    if (attachment == 1)
                    {
                        PrototypeTests.CheckReattachedTabRow(strip, layout);
                        strip.Attach(layout.Reserve(false, true), layout);
                        PrototypeTests.CheckReattachedTabRow(strip, layout);
                    }
                    int phase = 0;
                    bool hidden = false, backstage = false, modal = false, resumed = false, reusedDocument = false;
                    var selected = strip.ActiveTabKey;
                    row.Hide();
                    closeHost.Tick += delegate
                    {
                        if (phase++ == 0)
                        {
                            hidden = strip.Visible && !strip.Host.Enabled && !strip.Host.Bounds.IntersectsWith(body.Bounds);
                            file.Show();
                            file.BringToFront();
                            return;
                        }
                        if (phase == 2)
                        {
                            backstage = strip.Visible && layout.FileRowIsVisible(strip.Host.StripBounds) && !strip.Host.Enabled && file.Height + strip.Host.Height == frame.ClientSize.Height &&
                                (layout.AtBottom ? file.Bottom == strip.Host.Top : file.Top == strip.Host.Bottom);
                            options.ShowDialog(frame);
                            return;
                        }
                        if (phase == 3)
                        {
                            modal = options.Visible && !layout.FrameEnabled && layout.FileRowIsVisible(strip.Host.StripBounds) &&
                                !strip.Host.Enabled && !strip.Host.Bounds.IntersectsWith(file.Bounds);
                            file.Hide();
                            row.Show();
                            // The owner can relayout on entry to Options while input remains disabled.
                            frame.ClientSize = new Size(664, 376);
                            ribbon.Width = frame.ClientSize.Width;
                            body.Bounds = Rectangle.FromLTRB(0, ribbon.Bottom, frame.ClientSize.Width, frame.ClientSize.Height);
                            return;
                        }
                        if (phase == 4)
                        {
                            modal &= strip.Visible && !strip.Host.Enabled && file.Size == new Size(640, 360) &&
                                strip.Host.Width == frame.ClientSize.Width && !strip.Host.Bounds.IntersectsWith(body.Bounds);
                            options.Close();
                            return;
                        }
                        if (phase == 5)
                        {
                            resumed = strip.Visible && strip.Host.Enabled && layout.StillReserved(strip.Host.StripBounds);
                            ribbon.Hide();
                            row.Hide();
                            body.Bounds = frame.ClientRectangle;
                            return;
                        }
                        if (phase == 6)
                        {
                            reusedDocument = layout.FileRowIsVisible(strip.Host.StripBounds) && !strip.Host.Enabled &&
                                !body.Bounds.IntersectsWith(strip.Host.Bounds) && body.Height + strip.Host.Height == frame.ClientSize.Height;
                            ribbon.Show();
                            row.Show();
                            body.Bounds = Rectangle.FromLTRB(0, ribbon.Bottom, frame.ClientSize.Width, frame.ClientSize.Height);
                            return;
                        }
                        resumed &= strip.Visible && strip.Host.Enabled && layout.StillReserved(strip.Host.StripBounds) &&
                            strip.ActiveTabKey == selected && layout.AtBottom == (attachment == 1);
                        if (attachment == 1 && frame.Visible)
                        {
                            frame.Hide(); // A closing OneNote frame can remain alive during background cleanup.
                            closeHost.Interval = 2000;
                        }
                        else { closeHost.Stop(); frame.Close(); }
                    };
                    closeHost.Start();
                    Check(Program.RunInteractive(layout, strip, null), "Losing the host did not request reattachment.");
                    if (attachment == 1)
                        Check(!frame.Visible && frame.IsHandleCreated, "MoreTabs must detach while the hidden editor is still alive.");
                    Check(hidden && backstage && modal && resumed && reusedDocument, String.Format(
                        "File/Options dock {0}: hidden navigation {1}, Backstage {2}, modal {3}, returned {4}, reused document {5}.",
                        attachment, hidden, backstage, modal, resumed, reusedDocument));
                }
            }
        }
        Console.WriteLine("PASS File/Options kept both dock positions visible during Backstage and a disabled editor, restored File bounds, and resumed the same tab.");
    }

    internal static void ProcessPhase(Guid run, string phase)
    {
        // Give popup menus the same window-message loop and orderly shutdown as the live strip.
        Exception failure = null;
        EventHandler execute = null;
        execute = delegate {
            Application.Idle -= execute;
            try { RunPhase(run, phase); }
            catch (Exception ex) { failure = ex; }
            finally { Application.ExitThread(); }
        };
        Application.Idle += execute;
        Application.Run();
        if (failure != null) throw failure;
    }
    private static void RunPhase(Guid run, string phase)
    {
        if (phase == "group-order")
        {
            PrototypeTests.CheckGroupOrder(new SessionStore(Path.Combine(DirectoryFor(run), "group-order.xml")));
            return;
        }
        if (phase == "close-group")
        {
            PrototypeTests.CheckCloseNotebookGroups(new SessionStore(Path.Combine(DirectoryFor(run), "close-group.xml")));
            return;
        }
        if (phase == "collapse-pins" || phase == "reopen-collapsed-pins")
        {
            PrototypeTests.CheckCollapsedPins(new SessionStore(Path.Combine(DirectoryFor(run), "pinned-stack.xml")), phase == "reopen-collapsed-pins");
            return;
        }
        if (phase == "collapse" || phase == "reopen-collapsed")
        {
            PrototypeTests.CheckCollapsedNotebook(new SessionStore(Path.Combine(DirectoryFor(run), "collapsed.xml")), phase == "reopen-collapsed");
            return;
        }
        if (phase == "combine" || phase == "reopen-combined")
        {
            PrototypeTests.CheckCombinedGroups(new SessionStore(Path.Combine(DirectoryFor(run), "combined.xml")), phase == "reopen-combined");
            return;
        }
        if (phase == "pin-groups" || phase == "reopen-groups")
        {
            PrototypeTests.CheckNotebookPins(new SessionStore(Path.Combine(DirectoryFor(run), "group-pins.xml")), phase == "reopen-groups");
            return;
        }
        if (phase == "overflow")
        {
            PrototypeTests.CheckTabOverflow(new SessionStore(Path.Combine(DirectoryFor(run), "overflow.xml")));
            return;
        }
        var store = new SessionStore(Path.Combine(DirectoryFor(run), "fixture.xml"));
        var source = new Pages { reopened = phase != "save" };
        source.Navigate(phase == "save" ? "a1" : "untracked");
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(1000, 300) })
        using (var strip = new PageStrip(frame.Handle, source, delegate { }, e => { throw e; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, frame.ClientSize.Width, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed();
            switch (phase)
            {
                case "save":
                    source.Navigate("a2"); strip.ClickKeepCurrent();
                    Check(PageMenuCommand.Request(frame.Handle, false, true), "Could not dispatch Pin tab from the current page.");
                    Application.DoEvents();
                    Check(strip.TabCount == 2 && store.Read().Tabs.Single(t => t.Page.Id == "a2").Pinned,
                        "The native Pin tab command did not save the current page's existing tab.");
                    source.Navigate("b1"); strip.ClickKeepCurrent(); strip.ClickKeepCurrent();
                    var current = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
                    PrototypeTests.ClickInlineTarget(current, current.BookmarkBounds);
                    var b = store.Read().Bookmarks.Single();
                    Check(b.Id == "b1" && b.Link == PageLink, "The tab's star did not bookmark the displayed page.");
                    store.Change(s => { s.HomePage = b; s.NewNoteSectionId = "section-b"; s.NewNoteSectionName = "B & C / Projects"; return true; });
                    strip.CloseTab(store.Read().Tabs.Single(t => t.Page.Matches(b)));
                    Check(strip.TabCount == 2 && source.Current == "a2" && strip.IsSelected("a2"),
                        "Closing the active tab must restore the previously used pinned page in the editor.");
                    var pinnedCaption = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Pinned);
                    Check(pinnedCaption.Visible, "Pinned must be visible with an individually pinned tab.");
                    PrototypeTests.ClickCaption(pinnedCaption);
                    Check(store.Read().LabelAlignment == ContentAlignment.MiddleCenter, "The Pinned caption did not cycle alignment.");
                    PrototypeTests.Option(strip, "Tab layout", "Group tabs by notebook").PerformClick();
                    var nativeTabs = PrototypeTests.Option(strip, "Tab layout", "Show OneNote section tabs");
                    Check(nativeTabs.Checked && nativeTabs.Enabled, "Native section tabs must be controllable with grouping off.");
                    nativeTabs.PerformClick();
                    PrototypeTests.Option(strip, "Tab layout", "Show OneNote page list").PerformClick();
                    PrototypeTests.Option(strip, "Appearance", "Fall").PerformClick();
                    PrototypeTests.Option(strip, "Toolbar buttons", "Forward").PerformClick();
                    break;
                case "restore":
                    var stored = store.Read();
                    var restoredNativeTabs = PrototypeTests.Option(strip, "Tab layout", "Show OneNote section tabs");
                    Check(!stored.ShowNativeSectionTabs && !restoredNativeTabs.Checked && restoredNativeTabs.Enabled,
                        "A fresh process lost the native section tabs preference while grouping was off.");
                    restoredNativeTabs.PerformClick();
                    var restoredPageList = PrototypeTests.Option(strip, "Tab layout", "Show OneNote page list");
                    Check(!stored.ShowNativePageList && !restoredPageList.Checked && !store.Read().ShowNativePageList,
                        "Restoring section tabs must preserve the independently saved hidden page list.");
                    restoredPageList.PerformClick();
                    Check(restoredPageList.Checked && store.Read().ShowNativePageList, "The page list preference did not restore.");
                    Check(store.Read().ShowNativeSectionTabs && restoredNativeTabs.Checked,
                        "Showing the native section tabs again did not save the preference.");
                    Check(stored.LabelAlignment == ContentAlignment.MiddleCenter &&
                        strip.Host.Captions.Controls.OfType<NotebookTabLabel>().All(l => l.TextAlign == ContentAlignment.MiddleCenter),
                        "Restarting MoreTabs must restore the shared label alignment. Saved " + stored.LabelAlignment + ", labels " +
                        String.Join(", ", strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Select(l => l.Text + "=" + l.TextAlign)));
                    Check(stored.HiddenTools.SetEquals(new[] { "Forward" }) &&
                        strip.Items.OfType<ToolButton>().All(t => t.Available == (t.Name != "Forward" && !stored.MenuTools.Contains(t.Name))),
                        "A fresh process did not restore individual tool visibility.");
                    Check(stored.HomePage.Matches(stored.Bookmarks.Single()) && stored.NewNoteSectionId == "section-b" &&
                        stored.NewNoteSectionName == "B & C / Projects", "A restart lost the Tools destinations.");
                    Check(stored.ThemesEnabled && stored.Theme == MoreTabsTheme.Fall && ((TabRenderer)strip.Renderer).Theme == MoreTabsTheme.Fall &&
                        stored.ShowNotebookLabels && !stored.GroupByNotebook && !strip.WantsCaptionRow &&
                        !PrototypeTests.Option(strip, "Tab layout", "Group tabs by notebook").Checked &&
                        !PrototypeTests.Option(strip, "Tab layout", "Show notebook labels").Enabled &&
                        PrototypeTests.Option(strip, "Appearance", "Enable themes").Checked &&
                        PrototypeTests.Option(strip, "Appearance", "Fall").Checked,
                        "A restart lost the dependent preferences or showed them as active with grouping off.");
                    var themeSummary = ((TabRenderer)strip.Renderer).HighContrast ? "Windows high contrast" : "Fall";
                    Check(PrototypeTests.Option(strip, "Appearance").AccessibleDescription == themeSummary &&
                        PrototypeTests.Option(strip, "Tab layout").AccessibleDescription == "Notebook grouping off" &&
                        PrototypeTests.Option(strip, "Toolbar buttons").AccessibleDescription == String.Format("{0} of {1} visible",
                            PrototypeTests.Option(strip, "Toolbar buttons").DropDownItems.Count - 1,
                            PrototypeTests.Option(strip, "Toolbar buttons").DropDownItems.Count) &&
                        PrototypeTests.Option(strip, "Page destinations").AccessibleDescription == "Home set · Custom section",
                        "The four category summaries must reflect the settings from the prior process.");
                    var pinned = strip.Items.OfType<PageTabButton>().First();
                    Check(((SavedTab)pinned.Tag).Pinned && ((SavedTab)pinned.Tag).Page.Id == "a2", "Pinned group did not survive restart.");
                    AppearanceTests.CheckGroupDividers(strip, 2);
                    Check(strip.TabCount == 3 && stored.Tabs.Select(t => t.Page.Id).SequenceEqual(new[] { "a1", "a2", "untracked" }) &&
                        source.Current == "untracked" && strip.IsSelected("untracked"), "Restoration changed the page or lost the tab order.");
                    Check(strip.Items.OfType<PageTabButton>().All(t => t.Checked == (((SavedTab)t.Tag).Page.Id == source.Current) && t.SectionColor == source.SectionColor(((SavedTab)t.Tag).Page.Id)),
                        "An inactive tab was restored without its section stripe.");
                    var saved = stored.Bookmarks.Single();
                    Check(saved.Caption == "Dashboard / B & C", "Bookmark caption did not round trip.");
                    var dropdown = strip.Items.OfType<BookmarkButton>().Single();
                    dropdown.ShowDropDown();
                    var offline = dropdown.DropDownItems.OfType<BookmarkHeader>().Single();
                    Check(offline.Text == "B & C" && offline.Notebook.Color.ToArgb() == Color.Teal.ToArgb(),
                        "An unavailable bookmark lost its notebook name or color after a restart.");
                    var offlineRow = dropdown.DropDownItems.OfType<PageMenuRow>().Single();
                    Check(offlineRow.SectionName == "Projects" && offlineRow.SectionColor.ToArgb() == Color.Indigo.ToArgb(),
                        "The closed notebook lost its saved section name or color.");
                    PrototypeTests.RightClickMenuItem(offline);
                    Check(dropdown.DropDown.Visible && offline.HasDropDownItems && !offline.DropDown.Visible &&
                        !offline.CloseBounds.IsEmpty && offline.DetachBounds.IsEmpty,
                        "Right-clicking a saved notebook must leave the menu open without opening its picker.");
                    PrototypeTests.RightClickMenuItem(offlineRow);
                    Check(offlineRow.HasDropDownItems && !offlineRow.DropDown.Visible &&
                        source.Current == "untracked" && store.Read().Bookmarks.Count == 1,
                        "Right-clicking a bookmark should leave the reference and editor alone.");
                    if (!dropdown.DropDown.Visible) dropdown.ShowDropDown();
                    offlineRow = dropdown.DropDownItems.OfType<PageMenuRow>().Single();
                    PrototypeTests.ClickInlineTarget(offlineRow, offlineRow.CloseBounds, false);
                    PrototypeTests.ClickInlineTarget(offlineRow, offlineRow.PinBounds, false);
                    Check(dropdown.DropDown.Visible && store.Read().Bookmarks.Count == 1 && source.Current == "untracked" &&
                        strip.TabCount == 3, "Dragging off a bookmark icon removed, opened, or pinned it.");
                    PrototypeTests.ClickInlineTarget(offlineRow, offlineRow.PinBounds);
                    var opened = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
                    Check(source.Current == "b2" && strip.TabCount == 4 && strip.IsSelected("b2") &&
                        opened.Bookmarked && ((SavedTab)opened.Tag).Pinned && store.Read().Bookmarks.Count == 1,
                        "Pinning a closed bookmark must resolve its changed ID and activate a single pinned, bookmarked tab.");
                    dropdown.ShowDropDown();
                    offlineRow = dropdown.DropDownItems.OfType<PageMenuRow>().Single();
                    Check(offlineRow.Pinned, "A pinned bookmark must show the filled pin when the menu opens.");
                    PrototypeTests.ClickInlineTarget(offlineRow, offlineRow.PinBounds);
                    Check(strip.TabCount == 4 && ((SavedTab)opened.Tag).Pinned && opened.Checked,
                        "Clicking an already-pinned bookmark must focus its tab and retain its pin.");
                    dropdown.ShowDropDown();
                    PrototypeTests.LeftClickItem(dropdown.DropDownItems.OfType<PageMenuRow>().Single());
                    Check(source.Current == "b2" && opened.Checked && strip.TabCount == 4, "Activating a bookmark title changed its tab identity.");
                    strip.ClickKeepCurrent();
                    Check(strip.TabCount == 4 && strip.IsSelected("b2"), "Changed runtime ID created a duplicate tab.");
                    var gone = new SavedPage("missing", "Unavailable page", "onenote:missing");
                    strip.SaveBookmark(gone);
                    Check(!strip.OpenSaved(gone) && strip.TabCount == 4 && store.Read().Bookmarks.Count == 2, "Failed navigation lost a bookmark.");
                    dropdown.ShowDropDown();
                    var missing = dropdown.DropDownItems.OfType<PageMenuRow>().Single(i => i.Text == "Unavailable page");
                    PrototypeTests.ClickInlineTarget(missing, missing.PinBounds);
                    Check(strip.TabCount == 4 && store.Read().Bookmarks.Count == 2 && source.Current == "b2",
                        "An unavailable bookmark acquired a phantom pin or changed the editor.");
                    if (!dropdown.DropDown.Visible) dropdown.ShowDropDown();
                    missing = dropdown.DropDownItems.OfType<PageMenuRow>().Single(i => i.Text == "Unavailable page");
                    PrototypeTests.ClickInlineTarget(missing, missing.CloseBounds);
                    Check(store.Read().Bookmarks.Single().Matches(saved) && source.Current == "b2" && strip.TabCount == 4,
                        "The bookmark X must remove exactly the clicked reference and preserve the editor and tabs.");
                    dropdown.HideDropDown();
                    dropdown.ShowDropDown();
                    var last = dropdown.DropDownItems.OfType<PageMenuRow>().Single(r => r.HasPage);
                    PrototypeTests.ClickInlineTarget(last, last.CloseBounds);
                    Check(strip.TabCount == 4 && store.Read().Bookmarks.Count == 0 && !opened.Bookmarked &&
                        opened.Checked && ((SavedTab)opened.Tag).Pinned, "Removing the bookmark must clear its star while keeping the active pinned tab.");
                    dropdown.ShowDropDown();
                    var emptySection = dropdown.DropDownItems.OfType<PageMenuRow>().Single();
                    Check(!emptySection.HasPage && emptySection.SectionName == "Projects",
                        "Removing the last page lost its saved section.");
                    PrototypeTests.ClickInlineTarget(emptySection, emptySection.SectionCloseBounds);
                    Check(!dropdown.DropDownItems.OfType<PageMenuRow>().Any() && dropdown.DropDownItems.OfType<BookmarkHeader>().Any(),
                        "Removing the saved section lost the notebook heading.");
                    foreach (var heading in dropdown.DropDownItems.OfType<BookmarkHeader>().ToArray())
                        PrototypeTests.ClickInlineTarget(heading, heading.CloseBounds);
                    Check(dropdown.DropDownItems.Count == 1 && dropdown.DropDownItems[0].Name == "NewTab",
                        "Removing the remaining notebook bookmarks must empty the list.");
                    dropdown.HideDropDown();
                    // Reproduce an empty working set written by an older version.
                    store.Change(s => { s.Tabs.Clear(); return true; });
                    PrototypeTests.Option(strip, "Appearance", "RoboCop").PerformClick();
                    break;
                case "empty":
                    Check(((TabRenderer)strip.Renderer).Theme.Id == "robocop",
                        "A fresh process did not restore the RoboCop theme.");
                    Check(strip.TabCount == 1 && strip.IsSelected("untracked") && store.Read().Bookmarks.Count == 0, "A legacy empty session must give the visible page one active tab.");
                    AppearanceTests.CheckGroupDividers(strip, 1);
                    PrototypeTests.Option(strip, "Appearance", "ALF").PerformClick();
                    break;
                case "alf-restart":
                    Check(((TabRenderer)strip.Renderer).Theme.Id == "alf" && strip.TabCount == 1 && strip.IsSelected("untracked"),
                        "The ALF theme did not survive a restart.");
                    PrototypeTests.Option(strip, "Appearance", "Christmas").PerformClick();
                    break;
                case "christmas-restart":
                    Check(((TabRenderer)strip.Renderer).Theme == MoreTabsTheme.Christmas && strip.TabCount == 1 && strip.IsSelected("untracked"),
                        "The Christmas theme did not survive a restart.");
                    PrototypeTests.Option(strip, "Appearance", "Racecar").PerformClick();
                    break;
                case "racecar-restart":
                    Check(((TabRenderer)strip.Renderer).Theme.Id == "racecar" && strip.TabCount == 1 && strip.IsSelected("untracked"),
                        "The Racecar theme did not survive a restart.");
                    break;
                default: throw new ArgumentException("Unknown session fixture phase.");
            }
        }
    }
}
