using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Forms;
using System.Xml.Linq;
using One = Microsoft.Office.Interop.OneNote;

internal static class PrototypeTests
{
    internal const string LongSectionName = "Materials & specifications for upcoming workshop projects";

    internal static void CheckNativePageMenu(string dll)
    {
        var assembly = System.Reflection.Assembly.LoadFrom(dll);
        var type = assembly.GetType("NativePageMenu", true);
        Check(assembly.GetName().Name != "MoreTabs.PageMenu" && type.GUID != new Guid("32CA472B-C9FF-467B-8836-C98BC8DCB8A8") &&
            System.Runtime.InteropServices.Marshal.GenerateProgIdForType(type) == PageMenuCommand.ProgId,
            "The native menu must retain its public ProgID and use separate managed and COM identities from the legacy helper.");
        var ribbon = (Microsoft.Office.Core.IRibbonExtensibility)Activator.CreateInstance(type);
        // Use two real, local COM proxies. The page menu receives its Office
        // arguments by the same IDispatch boundary, but never needs to keep them.
        var dispatch = Type.GetTypeFromProgID("Scripting.Dictionary", true);
        object app = Activator.CreateInstance(dispatch), addIn = Activator.CreateInstance(dispatch);
        var connect = type.GetMethod("OnConnection");
        connect.Invoke(ribbon, new object[] { app, Enum.ToObject(connect.GetParameters()[1].ParameterType, 0), addIn, new object[0] });
        foreach (var proxy in new[] { app, addIn })
        {
            try
            {
                var pointer = System.Runtime.InteropServices.Marshal.GetIUnknownForObject(proxy);
                System.Runtime.InteropServices.Marshal.Release(pointer);
                throw new InvalidOperationException("The idle page-menu surrogate retained a startup COM proxy.");
            }
            catch (System.Runtime.InteropServices.InvalidComObjectException) { }
        }
        Console.WriteLine("PASS the page-menu surrogate releases both startup automation references before returning to Office.");
        var actions = assembly.GetType("IPageMenuActions", true);
        var root = XElement.Parse(ribbon.GetCustomUI(""));
        XNamespace ns = "http://schemas.microsoft.com/office/2009/07/customui";
        var menus = root.Element(ns + "contextMenus").Elements(ns + "contextMenu").ToDictionary(e => (string)e.Attribute("idMso"));
        Check(menus.Count == 3, "Expected the OneNote page-list, page-area and text menus.");
        foreach (string context in new[] { "ContextMenuPage", "ContextMenuPageArea", "ContextMenuText" })
        {
            var menu = menus[context].Elements().Single();
            bool pageList = context == "ContextMenuPage";
            string before = pageList ? "RenamePageOneNote" : context == "ContextMenuText" ? "Cut" : null;
            Check(menu.Name == ns + "menu" && (string)menu.Attribute("label") == "MoreTabs" &&
                (string)menu.Attribute("insertBeforeMso") == before, "Missing or misplaced MoreTabs submenu in " + context);
            var buttons = menu.Elements().ToArray();
            Check(buttons.All(b => b.Name == ns + "button") && buttons.Select(b => (string)b.Attribute("label")).SequenceEqual(
                new[] { "Open in new tab", "Pin tab" }), "Incorrect MoreTabs commands in " + context);
            var callbacks = buttons.Select(b => (string)b.Attribute("onAction")).ToArray();
            Check(callbacks.SequenceEqual(pageList ? new[] { "OpenInNewTab", "PinTab" } : new[] { "OpenCurrentInNewTab", "PinCurrentTab" }) &&
                callbacks.All(name => actions.GetMethod(name) != null), "Incorrect COM callbacks in " + context);
        }
        Console.WriteLine("PASS compiled OneNote MoreTabs submenus, placement, labels and COM callback bindings.");
        string marker = @"Local\MoreTabs.Ribbon.Test." + Guid.NewGuid().ToString("N");
        using (var loaded = new EventWaitHandle(true, EventResetMode.ManualReset, marker))
        {
            Check(PageMenuConnection.RibbonReady(marker) == true && PageMenuConnection.RibbonReady(marker + ".new") == false &&
                PageMenuConnection.RibbonReady(null) == null, "Page menu readiness must identify the exact build's ribbon callback.");
        }
        Check(PageMenuConnection.NeedsConnection(false, 2, false) && PageMenuConnection.NeedsConnection(false, 3, false) &&
            !PageMenuConnection.NeedsConnection(false, 0, false), "Page-menu startup did not honor Office load behavior.");
        Check(!PageMenuConnection.NeedsConnection(true, 3, false) && !PageMenuConnection.NeedsConnection(false, 3, true),
            "Automatic attachment must leave a connected ribbon in place and avoid duplicate connection requests.");
        Console.WriteLine("PASS ribbon readiness, preserving an active Office menu across updates and disabled add-in handling.");
    }

    internal static IEnumerable<ThemeDefinition> AvailableThemes(PageStrip strip)
    {
        return Option(strip, "Appearance").DropDownItems.OfType<ToolStripMenuItem>()
            .Select(item => item.Tag).OfType<ThemeDefinition>().ToArray();
    }

    internal static ToolStripMenuItem Option(PageStrip strip, string category, string choice = null)
    {
        var gear = strip.Items.OfType<StripMenuButton>().Single(item => item.AccessibleName == "MoreTabs options");
        var parent = gear.DropDownItems.OfType<SettingsCategory>().Single(i => i.Text == category);
        return choice == null ? parent : parent.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == choice);
    }
    private static void Check(bool condition, string failure)
    {
        if (!condition) throw new InvalidOperationException(failure);
    }
    internal class TestPages : IPages, IFloatiePages, IBookmarkCatalog
    {
        internal int NotesCreated;
        internal bool LocationUnavailable, FailNextNavigation, DelayNextNavigation;
        internal string PendingPage;
        public string Current { get; private set; }
        internal string ListSelection;
        internal bool RejectNextMenuNavigation;
        public string SelectedPage(string sourceId) { return ListSelection; }
        internal readonly List<string> PickerReads = new List<string>();
        internal XElement[] ExtraNotebooks = new XElement[0];
        internal bool PickerUnavailable;
        internal Action DuringNavigation;
        internal string FloatieXml;
        internal Func<SavedPage, string, Color, Action<Color, string>, Color> FloatiePaper;
        internal readonly List<string> FloatieReads = new List<string>();
        internal Action<SavedPage, string> FloatiePublisher;
        internal int FloatieBinaryReads;
        public string ReadFloatie(SavedPage page, bool includeBinary = true)
        {
            if (includeBinary) FloatieBinaryReads++;
            else FloatieReads.Add(page.Id);
            return FloatieXml;
        }
        public void PublishFloatie(SavedPage page, string path)
        {
            if (FloatiePublisher != null) FloatiePublisher(page, path);
        }
        public Color ReadFloatiePaper(SavedPage page, string lastModified, Color declared, Action<Color, string> save)
        {
            return FloatiePaper == null ? declared : FloatiePaper(page, lastModified, declared, save);
        }
        private XElement PickerTree()
        {
            var tree = XElement.Parse("<Notebooks><Notebook ID='a' name='Atlas' color='#8AA8E4'><Section ID='as' name='Route plans' color='#91BAAE'>" +
                "<Page ID='a/1' name='Dashboard'/></Section></Notebook><Notebook ID='b' name='B' nickname='Workshop'>" +
                "<SectionGroup ID='bin' name='Recycle Bin' isRecycleBin='true'/><SectionGroup ID='g' name='Plans &amp; specs'>" +
                "<Section ID='bs' name='Sketches' color='#F6B078'><Page ID='b/1' name='Dashboard'/>" +
                "<Page ID='b/child' name='Notes' pageLevel='2'/><Page ID='b/grand' name='Details' pageLevel='3'/>" +
                "<Page ID='b/sibling' name='Details' pageLevel='2'/><Page ID='b/next' name='Next' pageLevel='invalid'/>" +
                "<Page ID='b/jump' name='Notes' pageLevel='3'/></Section>" +
                "<Section ID='empty' name='Archive'/></SectionGroup></Notebook></Notebooks>");
            var workshop = tree.Elements().Last();
            workshop.SetAttributeValue("nickname", BookB.Name);
            var group = workshop.Elements().Last();
            group.Add(new XElement("Section", new XAttribute("ID", "parts"), new XAttribute("name", LongSectionName),
                new XAttribute("color", "#B7C997"), new XElement("Page", new XAttribute("ID", "b/parts"), new XAttribute("name", "Parts"))));
            tree.Add(ExtraNotebooks);
            return tree;
        }
        public IEnumerable<XElement> PickerChildren(string parentId)
        {
            PickerReads.Add(parentId);
            if (PickerUnavailable) throw new System.Runtime.InteropServices.COMException("Fixture section unavailable");
            var tree = PickerTree();
            if (parentId == "") return tree.Elements();
            var parent = tree.Descendants().FirstOrDefault(x => (string)x.Attribute("ID") == parentId);
            return parent == null ? Enumerable.Empty<XElement>() : parent.Elements();
        }
        public BookmarkCatalog ReadBookmarkCatalog(bool refresh = false)
        {
            if (PickerUnavailable) return null;
            var tree = PickerTree();
            // The compact-picker fixture omits the Workshop cover. The metadata
            // source supplies it, as it already does for its pages.
            tree.Elements().Single(x => (string)x.Attribute("ID") == "b")
                .SetAttributeValue("color", "#" + (BookB.Color.ToArgb() & 0xffffff).ToString("X6"));
            return new BookmarkCatalog(tree);
        }
        internal Color BookBColor = Color.FromArgb(246,176,120);
        internal BookmarkNotebook BookB = new BookmarkNotebook("b", "Workshop", Color.FromArgb(232, 209, 153));
        public Color SectionColor(string id) { return id.StartsWith("a/") ? Color.FromArgb(145,186,174) : BookBColor; }
        public Dictionary<string, BookmarkLocation> PageLocations(IEnumerable<string> ids, bool refresh = false)
        {
            var a = new BookmarkNotebook("a", "Atlas", Color.FromArgb(138, 168, 228));
            var b = BookB;
            var personal = new BookmarkNotebook("personal", "Personal", Color.Coral);
            var ancestors = new[] { "g" };
            var owners = ids.Distinct().ToDictionary(id => id, id => id.StartsWith("personal/") ?
                new BookmarkLocation(personal, "Quick Notes", SectionColor(id), "personal/quick") :
                id.StartsWith("a/") ? new BookmarkLocation(a, "Route plans", SectionColor(id), "as") :
                id == "b/parts" ? new BookmarkLocation(b, LongSectionName, Color.FromArgb(183, 201, 151), "parts", false, ancestors) :
                new BookmarkLocation(b, "Sketches", id == "b/design" ? Color.FromArgb(171, 156, 183) : SectionColor(id), "bs", false, ancestors));
            if (ExtraNotebooks.Length != 0)
            {
                var catalog = ReadBookmarkCatalog();
                if (catalog != null)
                    foreach (var page in ExtraNotebooks.SelectMany(n => n.Descendants("Page")))
                    {
                        string id = (string)page.Attribute("ID");
                        var section = page.Ancestors("Section").FirstOrDefault();
                        if (id != null && owners.ContainsKey(id) && section != null)
                            owners[id] = catalog.SectionForId((string)section.Attribute("ID"));
                    }
            }
            return owners;
        }
        internal readonly Dictionary<string, string> Renamed = new Dictionary<string, string>();
        public string Caption(string id)
        {
            string caption;
            return Renamed.TryGetValue(id, out caption) ? caption : id == "b/1" ? "Dashboard / B" : id == "a/1" ? "Dashboard / A" :
                id.StartsWith("personal/quick/") ? "Untitled / Personal" : "Schedule / A";
        }
        internal string LastNoteSection;
        public string CreateNote(string sectionId)
        {
            if (LocationUnavailable) throw new InvalidOperationException("No configured Quick Notes section.");
            LastNoteSection = sectionId;
            return (sectionId ?? "personal/quick") + "/" + ++NotesCreated;
        }
        public void Navigate(string id)
        {
            if (RejectNextMenuNavigation)
            {
                RejectNextMenuNavigation = false;
                throw new System.Runtime.InteropServices.COMException("Editor is dismissing the menu", unchecked((int)0x80010001));
            }
            if (FailNextNavigation) { FailNextNavigation = false; throw new System.Runtime.InteropServices.COMException(); }
            if (DelayNextNavigation) { DelayNextNavigation = false; PendingPage = id; return; }
            Current = id;
            if (DuringNavigation != null) DuringNavigation();
        }
        public string LinkFor(string id) { return ""; }
        public void NavigateLink(string link) { throw new NotSupportedException(); }
    }
    internal static void ControlledWindow()
    {
        GroupPatternTests.Run();
        NavigationBackdropTests.Run();
        CheckVerticalTabs();
        NativeSectionTabTests.Run();
        ConsoleCloseTests.Run();
        EditorRecoveryTests.Run();
        MultiWindowTests.Run();
        NativeSectionHeaderTests.Run();
        StripResizeTests.Run();
        CheckLiveResize(false);
        CheckLiveResize(true);
        CheckPagePicker();
        CheckCloseNavigation();
        EmptyPageTests.Run();
        BookmarkPickerTests.Run();
        ThemeSuiteTests.Run();
        ThemePackageTests.Run();
        SettingsSyncTests.Run();
        CloudMenuTests.Run();
        PageTextLinkTests.Run();
        BookmarkMenuEffectTests.Run();
        FloatieTests.Run();
        LiveFloatieTests.Run();
        StickyNotesTests.Run();
        SpecialGroupTests.Run();
        using (var frame = new Form { Text = "MoreTabs layout test", ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(730, 420) })
        using (var ribbon = new Panel())
        using (var document = new Panel())
        using (var navigation = new Panel { Dock = DockStyle.Top, Height = 36 })
        {
            frame.Controls.Add(ribbon);
            frame.Controls.Add(document);
            document.Controls.Add(navigation);
            frame.Show();
            try
            {
                var source = new TestPages();
                Exception failure = null;
                using (var layout = new NativeLayout(frame.Handle, document.Handle, ribbon.Handle, navigation.Handle))
                {
                    Check(NativeLayout.RootOf(navigation.Handle) == frame.Handle && NativeLayout.RootOf(frame.Handle) == frame.Handle,
                        "A descendant handle and its top-level frame must resolve to the same editor.");
                    Check(NativeLayout.RootOf(IntPtr.Zero) == IntPtr.Zero, "A missing handle resolved to a frame.");
                    using (var other = new Form())
                    {
                        var both = new List<IntPtr> { frame.Handle, other.Handle };
                        Check(NotebookPages.SelectFrame(both, NativeLayout.RootOf(document.Handle), IntPtr.Zero) == frame.Handle,
                            "Current child handle did not select its editor.");
                        Check(NotebookPages.SelectFrame(both, frame.Handle, other.Handle) == other.Handle,
                            "Explicit frame did not override the current editor.");
                        both.Remove(frame.Handle);
                        Check(NotebookPages.SelectFrame(both, frame.Handle, IntPtr.Zero) == other.Handle,
                            "Unmatched active window hid the sole eligible editor.");
                        CheckSelectionFails(both, other.Handle, frame.Handle);
                        both.Add(frame.Handle);
                        CheckSelectionFails(both, IntPtr.Zero, IntPtr.Zero);
                        both.Add(frame.Handle);
                        CheckSelectionFails(both, frame.Handle, frame.Handle);
                    }
                    Console.WriteLine("PASS window selection: child handles, alternate editor, explicit choice and ambiguous matches.");
                    Rectangle expected = Rectangle.Empty;
                    using (var strip = new PageStrip(frame.Handle, source, delegate {}, delegate(Exception e) { failure = e; }))
                    {
                        Rectangle slot = Rectangle.Empty;
                        foreach (int height in new int[] { 120, 60, 120 })
                        {
                            frame.ClientSize = new Size(frame.ClientSize.Width + 40, frame.ClientSize.Height + 10);
                            ribbon.Bounds = new Rectangle(0, 0, frame.ClientSize.Width, height);
                            expected = new Rectangle(0, height, frame.ClientSize.Width - 110, frame.ClientSize.Height - height);
                            document.Bounds = expected;
                            slot = layout.Reserve();
                            strip.Attach(slot, layout);
                            layout.CheckHitTargets(strip.Host.Handle, slot);
                            Check(slot == layout.Reserve(), "A repeated tick consumed another row.");
                            Check(slot.Top == height && slot.Bottom == layout.LandmarkBounds.Top && slot.Width == expected.Width &&
                                layout.DocumentBounds.Bottom == expected.Bottom, "The test strip overlaps native controls.");
                        }
                        using (var cover = new Panel { Bounds = new Rectangle(0, 0, document.Width / 3, navigation.Height) })
                        {
                            document.Controls.Add(cover);
                            cover.BringToFront();
                            bool detected = false;
                            try { layout.CheckHitTargets(strip.Host.Handle, slot); }
                            catch (InvalidOperationException error) { detected = error.Message.Contains("navigation"); }
                            Check(detected, "The hit test accepted a control covering the left of the navigation row.");
                        }
                        layout.CheckHitTargets(strip.Host.Handle, slot);
                        Console.WriteLine("PASS detected a partially covered navigation row and its recovery.");
                        string[] ids = { "a/1", "a/2", "b/1" };
                        foreach (var id in new[] { "a/1", "b/1", "a/2" }) { source.Navigate(id); strip.ClickKeepCurrent(); }
                        strip.ClickKeepCurrent();
                        strip.ClickTab("b/1");
                        Check(strip.TabCount == 3, "Duplicate add created another tab.");
                        AppearanceTests.Controlled(strip, layout, slot);
                        var previousBook = source.BookB;
                        source.BookB = new BookmarkNotebook("b", "Atlas", Color.Orchid);
                        foreach (var tab in strip.Items.OfType<PageTabButton>()) tab.NextColorCheck = DateTime.MinValue;
                        strip.RefreshActive();
                        var renamed = strip.Items.OfType<PageTabButton>().Select(t => t.Group).Distinct().ToArray();
                        Check(renamed.Length == 2 && renamed.All(label => label.Text == "Atlas") &&
                            renamed[0].Notebook.Id != renamed[1].Notebook.Id && renamed[1].Notebook.Color == Color.Orchid,
                            "Renaming or recoloring a notebook merged distinct notebooks with the same name.");
                        var beforeRename = strip.Items.OfType<PageTabButton>().ToArray();
                        source.BookB = new BookmarkNotebook("b", "Workshop projects and reference material", previousBook.Color);
                        foreach (var tab in strip.Items.OfType<PageTabButton>()) tab.NextColorCheck = DateTime.MinValue;
                        strip.RefreshActive();
                        var singlePageCaption = renamed[1];
                        int requiredNameWidth = TextRenderer.MeasureText(source.BookB.Name, singlePageCaption.Font, Size.Empty,
                            TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding).Width;
                        Check(requiredNameWidth <= singlePageCaption.Width - singlePageCaption.Padding.Horizontal &&
                            singlePageCaption.AccessibleName == source.BookB.Name && singlePageCaption.Visible &&
                            beforeRename.SequenceEqual(strip.Items.OfType<PageTabButton>()),
                            "Renaming a notebook must fit its full name while preserving tab order and its accessible label.");
                        source.BookB = previousBook;
                        foreach (var tab in strip.Items.OfType<PageTabButton>()) tab.NextColorCheck = DateTime.MinValue;
                        strip.RefreshActive();
                        expected = CheckDocking(frame, document, layout, strip);
                        Check(source.NotesCreated == 0, "Keeping an existing page created a Quick Note.");
                        strip.ClickNewQuickNote();
                        Check(strip.HasTabFocus(source.Current), "The first Quick Note tab did not receive keyboard focus.");
                        var note = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
                        Check(note.Text == "Untitled", "New Quick Note did not adopt OneNote's initial title.");
                        source.Renamed[source.Current] = "Trip plans / Personal";
                        WaitForLabel(strip, note, "Trip plans");
                        strip.ClickNewQuickNote();
                        Check(source.NotesCreated == 2 && strip.TabCount == 5 && source.Current == "personal/quick/2" &&
                            strip.IsSelected(source.Current) && strip.HasTabFocus(source.Current), "Each click should create, open and focus a distinct Quick Note tab.");
                        source.LocationUnavailable = true;
                        strip.ClickNewQuickNote();
                        Check(source.NotesCreated == 2 && strip.TabCount == 5 && source.Current == "personal/quick/2",
                            "Missing Quick Notes destination changed tabs or created a page elsewhere.");
                        source.LocationUnavailable = false;
                        source.FailNextNavigation = true;
                        strip.ClickNewQuickNote();
                        strip.ClickTab("personal/quick/3");
                        Check(source.NotesCreated == 3 && strip.TabCount == 6 && strip.IsSelected("personal/quick/3"),
                            "Retrying a created Quick Note lost the page or created a duplicate.");
                        source.DelayNextNavigation = true;
                        strip.ClickNewQuickNote();
                        Check(strip.IsSelected("personal/quick/3") && !strip.HasTabFocus(source.PendingPage),
                            "Focus moved to the new tab before its page opened.");
                        source.Navigate(source.PendingPage); strip.RefreshActive();
                        Check(strip.IsSelected(source.Current) && strip.HasTabFocus(source.Current), "Delayed navigation lost new-tab focus.");
                        Console.WriteLine("PASS New Quick Note creates distinct pages from another notebook and focuses each new tab; missing destination and navigation retry preserve the working set.");
                        Check(NotebookPages.ReadSectionColor(XElement.Parse("<Section color='#138bc4'/>")).ToArgb() == Color.FromArgb(19,139,196).ToArgb() &&
                            NotebookPages.ReadSectionColor(XElement.Parse("<Section color='automatic'/>")).IsEmpty &&
                            NotebookPages.ReadSectionColor(XElement.Parse("<Section/>")).IsEmpty, "Section color parsing failed.");
                        foreach (var id in ids)
                        {
                            strip.ClickTab(id);
                            Check(source.Current == id && strip.IsSelected(id), "Tab click did not navigate.");
                            Check(strip.Items.OfType<PageTabButton>().Single(t => t.Checked).SectionColor == source.SectionColor(id),
                                "The active tab kept the previous section color.");
                        }
                        var selected = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
                        var inactive = strip.Items.OfType<PageTabButton>().First(t => !t.Checked && ((SavedTab)t.Tag).Page.Id.StartsWith("personal/"));
                        source.BookBColor = Color.Empty;
                        var colorWait = System.Diagnostics.Stopwatch.StartNew();
                        while ((!selected.SectionColor.IsEmpty || !inactive.SectionColor.IsEmpty) && colorWait.ElapsedMilliseconds < 5000)
                        {
                            Thread.Sleep(50);
                            strip.RefreshActive();
                        }
                        var renderer = (TabRenderer)strip.Renderer;
                        Check(selected.Checked && selected.SectionColor.IsEmpty && inactive.SectionColor.IsEmpty &&
                            renderer.MarkerFor(selected) == (SystemInformation.HighContrast ? SystemColors.HighlightText : renderer.ActiveMarker),
                            "Changing the current section to automatic color did not restore the theme accent.");
                        Console.WriteLine("PASS active and inactive tabs follow section recoloring across notebooks without navigation.");
                        using (var editor = new TextBox { Location = new Point(6, navigation.Bottom + 6) })
                        {
                            document.Controls.Add(editor);
                            editor.Focus();
                            strip.ClickTab(ids[0]);
                            editor.Focus();
                            strip.FocusPageTabs(editor.Handle);
                            Check(strip.Focused, "Keyboard entry did not focus the strip.");
                            PressStripKey(strip, Keys.Right);
                            PressStripKey(strip, Keys.Enter);
                            Check(source.Current == ids[1] && editor.Focused, "Enter did not select the next page and restore editor focus.");
                            strip.FocusPageTabs(editor.Handle);
                            PressStripKey(strip, Keys.Left);
                            PressStripKey(strip, Keys.Escape);
                            Check(source.Current == ids[1] && editor.Focused, "Escape did not return without navigating.");
                            Console.WriteLine("PASS controlled keyboard entry, arrow selection, Enter and Escape return to editor.");
                        }
                        var moving = strip.Items.OfType<PageTabButton>().Single(b => b.Checked);
                        var original = strip.Items.OfType<PageTabButton>().First();
                        string movingKey = ((SavedTab)moving.Tag).Key;
                        string movingPage = ((SavedTab)moving.Tag).Page.Id;
                        source.Navigate("a/1"); strip.RefreshActive();
                        Check(original.Checked && !moving.Checked && ((SavedTab)moving.Tag).Page.Id == movingPage &&
                            strip.Items.OfType<PageTabButton>().Count(t => ((SavedTab)t.Tag).Page.Id == "a/1") == 1,
                            "Native navigation to an open page must activate its existing tab and preserve the source.");
                        moving.PerformClick();
                        source.Navigate("other"); strip.RefreshActive();
                        Check(moving.Checked && ((SavedTab)moving.Tag).Key == movingKey && ((SavedTab)moving.Tag).Page.Id == "other" &&
                            moving.Group.Notebook.Id == "b" && original.Group.Notebook.Id == "a" &&
                            ((SavedTab)original.Tag).Page.Id == "a/1", "Native navigation did not move the same tab to its destination notebook.");
                        Console.WriteLine("PASS native navigation regroups the active tab by notebook and preserves its identity and independent selection.");
                        var section = XElement.Parse("<Section xmlns='urn:test'><Page ID='a/1' name='Dashboard' isCurrentlyViewed='true'/>" +
                            "<Page ID='b/1' name='Dashboard' selected='all'/></Section>");
                        string target = PageMenuCommand.SelectedPage(section, "a/1");
                        Check(target == "b/1", "The context menu chose the displayed page over the selected page.");
                        section.Elements().First().SetAttributeValue("selected", "partial");
                        Check(PageMenuCommand.SelectedPage(section, "a/1") == target, "A text selection hid the selected page title.");
                        section.Elements().First().SetAttributeValue("selected", "all");
                        Check(PageMenuCommand.SelectedPage(section, "a/1") == null && PageMenuCommand.SelectedPage(new XElement("Section"), "a/1") == null,
                            "An ambiguous or empty selection was accepted.");
                        section.Elements().First().Attribute("selected").Remove();
                        section.Elements().Last().SetAttributeValue("selected", "partial");
                        Check(PageMenuCommand.SelectedPage(section, "a/1") == target, "A single partial page selection was ignored.");
                        section.Elements().Last().Attribute("selected").Remove();
                        Check(PageMenuCommand.SelectedPage(section, "a/1") == "a/1" && PageMenuCommand.SelectedPage(section, "b/1") == null,
                            "The unmarked selection did not match the viewed page in the invoking window.");
                        int count = strip.TabCount, notes = source.NotesCreated;
                        var targetTab = strip.Items.OfType<PageTabButton>().Single(t => ((SavedTab)t.Tag).Page.Id == target);
                        var targetKey = ((SavedTab)targetTab.Tag).Key;
                        AppearanceTests.TogglePin(strip, moving, true);
                        source.ListSelection = target;
                        source.RejectNextMenuNavigation = true;
                        Check(PageMenuCommand.Request(document.Handle, true), "The page-list command could not reach its editor's strip.");
                        Application.DoEvents();
                        Check(strip.TabCount == count, "OneNote's busy response created a tab before navigation.");
                        source.ListSelection = "a/1";
                        Check(strip.ProcessMenuRequest(), "The page-list command was lost while OneNote was busy.");
                        Check(strip.TabCount == count && strip.ActiveTabKey == targetKey && targetTab.Checked &&
                            ((SavedTab)moving.Tag).Pinned && ((SavedTab)moving.Tag).Page.Id == "other", "Opening from the native page list replaced the source tab.");
                        Check(PageMenuCommand.Request(frame.Handle, false), "Could not open the displayed page from its text menu.");
                        Application.DoEvents();
                        Check(strip.TabCount == count && strip.ActiveTabKey == targetKey && strip.HasTabFocus(target) &&
                            !((SavedTab)targetTab.Tag).Pinned && source.NotesCreated == notes,
                            "Reopening the displayed page must reuse and focus its existing tab.");
                        source.FailNextNavigation = true;
                        strip.OpenPageInNewTab("a/1");
                        Check(strip.TabCount == count && strip.ActiveTabKey == targetKey, "Failed navigation changed the working set or selection.");
                        source.ListSelection = null;
                        Check(PageMenuCommand.Request(frame.Handle, true), "The receiver rejected a page-list request.");
                        Application.DoEvents();
                        Check(strip.TabCount == count && strip.ActiveTabKey == targetKey, "An ambiguous selection opened a tab.");
                        using (var other = new Form())
                            Check(!PageMenuCommand.Request(other.Handle, true), "A second editor delivered its click to the wrong strip.");
                        Console.WriteLine("PASS page-list and page-body commands focus the existing tab and preserve the pinned source.");
                        var originalActive = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
                        strip.Host.Width = 1600;
                        var sourceTab = (SavedTab)moving.Tag;
                        strip.RemoveBookmark(sourceTab.Page);
                        ClickInlineTarget(moving, moving.BookmarkBounds, false);
                        ClickInlineTarget(moving, moving.PinBounds, false);
                        Check(!moving.Bookmarked && ((SavedTab)moving.Tag).Pinned, "Dragging off a page action must cancel it.");
                        ClickInlineTarget(moving, moving.BookmarkBounds);
                        var bookmarks = strip.Items.OfType<BookmarkButton>().Single();
                        bookmarks.ShowDropDown();
                        Check(moving.Bookmarked && bookmarks.DropDownItems.OfType<PageMenuRow>().Count(r => r.Text == moving.Text) == 1,
                            "Clicking an inactive tab's bookmark must save that page and update its icon.");
                        bookmarks.HideDropDown();
                        ClickInlineTarget(moving, moving.BookmarkBounds);
                        Check(!moving.Bookmarked && strip.ActiveTabKey == targetKey && source.Current == target &&
                            strip.TabCount == count, "A bookmark toggle changed the tab, selection or editor page.");
                        CheckPageMenuPreselection(strip, source, moving, frame.Handle);
                        CheckPageMenuPin(strip, source, moving, frame.Handle);
                        // Exercise the close glyph on a visible inactive pin before narrowing to test overflow.
                        strip.Host.Width = 1600;
                        originalActive.PerformClick();
                        CheckCloseIcons(strip, source);
                        if (failure != null) throw failure;
                    }
                    layout.Dispose();
                    Check(layout.DocumentBounds == expected, "Normal close did not restore the document.");
                }
                Console.WriteLine("PASS controlled window: child attachment, 3 layout changes, no cumulative movement, restore, three tabs, duplicate titles, duplicate add and external page changes.");
            }
            finally { frame.Close(); }
        }
    }

    private static void CheckPageMenuPreselection(PageStrip strip, TestPages source, PageTabButton original, IntPtr frame)
    {
        int count = strip.TabCount;
        var slot = (SavedTab)original.Tag;
        string target = "b/preselect";
        foreach (bool lateInput in new[] { false, true })
        {
            original.PerformClick();
            int pressed = Environment.TickCount;
            if (!lateInput) strip.MarkPageMenuGesture(pressed);
            // OneNote has already navigated, and ordinary polling has already changed the source tab.
            source.Navigate(target);
            strip.RefreshActive();
            Check(((SavedTab)original.Tag).Page.Id == target, "Fixture did not reproduce early native navigation.");
            if (lateInput) strip.MarkPageMenuGesture(pressed);
            source.ListSelection = target;
            Check(PageMenuCommand.Request(frame, true), "Could not dispatch the delayed page-menu click.");
            Application.DoEvents();
            var opened = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
            var restored = (SavedTab)original.Tag;
            Check(strip.TabCount == count + 1 && original != opened && restored.Key == slot.Key &&
                restored.Page.Id == slot.Page.Id && restored.Pinned == slot.Pinned && strip.HasTabFocus(target) &&
                !((SavedTab)opened.Tag).Pinned, "The native page selection replaced the source tab before the command arrived.");
            original.PerformClick();
            Check(source.Current == slot.Page.Id, "The original tab did not navigate back to its original page.");
            strip.CloseTab((SavedTab)opened.Tag);
        }
        source.Navigate(target);
        strip.RefreshActive();
        // An ordinary left-click has already moved this slot to the target.
        strip.MarkPageMenuGesture(unchecked(Environment.TickCount + 1));
        Check(PageMenuCommand.Request(frame, true), "Could not dispatch a same-page menu click.");
        Application.DoEvents();
        Check(strip.TabCount == count && original.Checked && ((SavedTab)original.Tag).Page.Id == target &&
            ((SavedTab)original.Tag).Pinned == slot.Pinned, "The menu duplicated or changed the page opened by the previous left-click.");
        source.Navigate(slot.Page.Id);
        strip.RefreshActive();
        var section = XElement.Parse("<Section><Page ID='a'/><Page ID='b'/></Section>");
        Check(NotebookPages.MenuSelection(section, "b", "a") == "b" && NotebookPages.MenuSelection(section, "b", "b") == null,
            "An unmarked hierarchy failed to distinguish a right-click navigation from an unknown selection.");
        foreach (var row in section.Elements()) row.SetAttributeValue("selected", "all");
        Check(NotebookPages.MenuSelection(section, "b", "a") == null, "Multiple selected pages were treated as a single click.");
        Console.WriteLine("PASS page-menu preselection, late input delivery, return to source, pin preservation and ordinary left-click navigation.");
    }

    private static void CheckPageMenuPin(PageStrip strip, TestPages pages, PageTabButton original, IntPtr frame)
    {
        int count = strip.TabCount;
        var source = (SavedTab)original.Tag;
        pages.ListSelection = "b/existing";
        Check(PageMenuCommand.Request(frame, true), "Could not open the page used to test pinning an inactive tab.");
        Application.DoEvents();
        var existing = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
        string existingKey = ((SavedTab)existing.Tag).Key;
        original.PerformClick();
        // OneNote can show the right-clicked page before it dispatches the menu action.
        strip.MarkPageMenuGesture(Environment.TickCount);
        pages.Navigate(pages.ListSelection);
        strip.RefreshActive();
        Check(existing.Checked && ((SavedTab)original.Tag).Page.Id == source.Page.Id,
            "Early native navigation must select the existing destination and preserve the source tab.");
        RequestPagePin(frame, true);
        Check(strip.TabCount == count + 1 && strip.ActiveTabKey == existingKey && ((SavedTab)existing.Tag).Pinned &&
            existing.Group.Pinned && ((SavedTab)original.Tag).Page.Id == source.Page.Id && ((SavedTab)original.Tag).Pinned == source.Pinned,
            "Pinning an inactive page failed to reuse its tab or overwrote the source tab.");

        pages.ListSelection = "b/new-reference";
        pages.RejectNextMenuNavigation = true;
        RequestPagePin(frame, true);
        Check(strip.TabCount == count + 1, "A busy editor acquired a pin before navigation succeeded.");
        pages.ListSelection = source.Page.Id;
        Check(strip.ProcessMenuRequest(), "The native Pin tab request was lost while OneNote was busy.");
        var created = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
        var pinned = (SavedTab)created.Tag;
        Check(strip.TabCount == count + 2 && pinned.Page.Id == "b/new-reference" && pinned.Pinned && created.Group.Pinned,
            "Pinning an unopened page failed to create one pinned tab for the original selection.");
        RequestPagePin(frame, false);
        Check(strip.TabCount == count + 2 && strip.ActiveTabKey == pinned.Key && ((SavedTab)created.Tag).Pinned,
            "Repeating Pin tab from the page body duplicated or unpinned the reference.");

        pages.ListSelection = null;
        RequestPagePin(frame, true);
        Check(strip.TabCount == count + 2 && strip.ActiveTabKey == pinned.Key,
            "Pin tab changed the working set for an ambiguous page-list selection.");
        strip.CloseTab((SavedTab)created.Tag);
        strip.CloseTab((SavedTab)existing.Tag);
        original.PerformClick();
        Console.WriteLine("PASS native Pin tab preserves the source, reuses an existing tab, creates a pinned tab on retry and keeps repeated pins idempotent.");
    }

    private static void RequestPagePin(IntPtr frame, bool pageList)
    {
        Check(PageMenuCommand.Request(frame, pageList, true), "The native Pin tab command could not reach its editor.");
        Application.DoEvents();
    }

    internal static ToolStripMenuItem ClickPicker(PageStrip strip)
    {
        var bookmarks = strip.Items.OfType<BookmarkButton>().Single();
        if (!bookmarks.DropDown.Visible) LeftClickItem(bookmarks, false);
        var picker = bookmarks.DropDownItems[0] as ToolStripMenuItem;
        Check(picker != null && picker.Name == "NewTab" && bookmarks.DropDown.Visible,
            "The bookmarks menu must start with the new-tab picker.");
        LeftClickItem(picker, false);
        Check(picker.DropDown.Visible, "Left-clicking + in Bookmarks did not display the page picker.");
        return picker;
    }
    internal static void LeftClickItem(ToolStripItem item, bool processEvents = true, Point? point = null)
    {
        var bounds = item.Bounds;
        var tab = item as PageTabButton;
        int titleX = tab == null ? bounds.Width / 2 : (tab.BookmarkBounds.Right + tab.CloseBounds.Left) / 2;
        var tools = item as MenuToolsRow;
        if (tools != null) { var plus = tools.ToolBounds("NewTab"); titleX = plus.Left + plus.Width / 2; }
        var target = point ?? new Point(bounds.Left + titleX, bounds.Top + bounds.Height / 2);
        var coordinates = (IntPtr)((target.Y << 16) | target.X);
        var handle = item.GetCurrentParent().Handle;
        SendMessage(handle, 0x0201, (IntPtr)1, coordinates);
        SendMessage(handle, 0x0202, IntPtr.Zero, coordinates);
        if (processEvents) Application.DoEvents();
    }

    internal static void ClickCaption(NotebookTabLabel label, bool right = false, Point? location = null)
    {
        Point target = location ?? new Point(label.Width / 2, label.Height / 2);
        var center = label.PointToScreen(target);
        var screenPoint = (IntPtr)((center.Y << 16) | (center.X & 0xffff));
        Check(SendMessage(label.Handle, 0x0084, IntPtr.Zero, screenPoint) == (IntPtr)1,
            "Windows must recognize the " + label.Text + " label as a mouse target.");
        var point = (IntPtr)((target.Y << 16) | (target.X & 0xffff));
        SendMessage(label.Handle, right ? 0x0204 : 0x0201, (IntPtr)(right ? 2 : 1), point);
        SendMessage(label.Handle, right ? 0x0205 : 0x0202, IntPtr.Zero, point);
    }

    internal static void ClickNotebookPin(NotebookTabLabel label)
    {
        var pin = label.Pin;
        Check(pin != null && pin.Visible, "Missing notebook pin on " + label.Text);
        bool before = pin.Checked;
        ClickCaptionButton(label, pin);
        Check(before != pin.Checked, "The pin action did not change " + label.Text + ".");
    }

    internal static void ClickDisclosure(PageStrip strip, NotebookTabLabel group)
    {
        bool collapsed = group.Collapsed;
        string active = strip.ActiveTabKey;
        var list = group.ListButton;
        ToolStripItem item = collapsed ? (ToolStripItem)list : group.CollapseButton;
        var hit = collapsed ? list.ExpandBounds : new Rectangle(Point.Empty, item.Size);
        Check(!hit.IsEmpty && (collapsed || item.Bounds.Right == group.CollapseButton.Front.Bounds.Left),
            "The disclosure must have a separate target beside the visible page in " + group.Text);
        var center = new Point(item.Bounds.Left + hit.Left + hit.Width / 2, item.Bounds.Top + hit.Top + hit.Height / 2);
        Check(strip.GetItemAt(center) == item, "The arrow was obscured by another strip control.");
        LeftClickItem(item, false, center);
        Check(group.Collapsed != collapsed && strip.ActiveTabKey == active,
            "Clicking an inline disclosure should change only the group's presentation.");
    }

    internal static void ClickCaptionButton(NotebookTabLabel label, NotebookCaptionButton button)
    {
        var center = new Point(button.Width / 2, button.Height / 2);
        var grid = label.Buttons;
        var screen = button.PointToScreen(center);
        Check(grid.Parent.GetChildAtPoint(grid.Parent.PointToClient(screen)) == grid &&
            grid.GetChildAtPoint(grid.PointToClient(screen)) == button, "A group button lost its own hit target.");
        var packed = (IntPtr)((center.Y << 16) | (center.X & 0xffff));
        SendMessage(button.Handle, 0x0201, (IntPtr)1, packed);
        SendMessage(button.Handle, 0x0202, IntPtr.Zero, packed);
    }

    internal static ToolStripMenuItem OpenGroupEffects(Control source)
    {
        // Dispatch the native context-menu request, even on an offscreen test frame.
        var location = source.PointToScreen(new Point(source.Width / 2, source.Height / 2));
        SendMessage(source.Handle, 0x007B, source.Handle, (IntPtr)((location.Y << 16) | (location.X & 0xffff)));
        var popup = source.ContextMenuStrip;
        Check(popup != null && popup.Visible && popup.SourceControl == source, "The group controls did not open their context menu.");
        return popup.Items.OfType<ToolStripMenuItem>().Single(i => i.Text == "Effects");
    }

    internal static void RightClick(Control source, Point point)
    {
        var packed = (IntPtr)((point.Y << 16) | (point.X & 0xffff));
        SendMessage(source.Handle, 0x0204, (IntPtr)2, packed);
        SendMessage(source.Handle, 0x0205, IntPtr.Zero, packed);
    }

    internal static void CheckGroupMenuTargets(PageStrip strip, PageTabButton tab)
    {
        var group = tab.Group;
        var band = new Point(group.Right - 1, strip.Height / 2);
        Check(strip.GetItemAt(band) == null && group.EffectBounds.Contains(band), "Expected an exposed group band beside the last tab.");
        var groupMenu = group.ContextMenuStrip;
        var active = strip.ActiveTabKey;
        foreach (var point in new[] { band, new Point(tab.Bounds.Left + tab.Width / 2, tab.Bounds.Top + tab.Height / 2) })
        {
            RightClick(strip, point);
            if (point == band)
            {
                Check(groupMenu.Visible && groupMenu.SourceControl == group &&
                    groupMenu.Items.Cast<ToolStripItem>().Any(i => i.Text == "Effects"), "The exposed band must open its group's effect menu.");
                groupMenu.Close();
            }
            else
            {
                Check(!groupMenu.Visible && strip.TabSectionMenu.Visible && strip.TabSectionMenu.Items.Count > 0,
                    "Right-clicking a tab must open its section picker.");
                strip.TabSectionMenu.Close();
            }
        }
        Check(strip.ActiveTabKey == active, "Right-clicking a tab or group must keep the current page.");
    }

    private static void PickGroupEffect(Control source, string effect)
    {
        var command = OpenGroupEffects(source);
        command.ShowDropDown();
        var choice = command.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == effect);
        Check(!choice.Checked && command.DropDownItems.OfType<ToolStripMenuItem>().Count(i => i.Checked) == 1,
            "The effect menu must identify the current choice.");
        LeftClickItem(choice);
    }

    private static void CheckToolsPickerLocation(PageStrip strip)
    {
        var button = strip.Items.OfType<BookmarkButton>().Single();
        var origin = strip.Host.Location;
        var at = strip.PointToScreen(button.Bounds.Location);
        var work = Screen.PrimaryScreen.WorkingArea;
        try
        {
            // The host stays clipped by its offscreen frame. Put the popup anchor away from screen edges.
            strip.Host.Location = new Point(origin.X + work.Left + work.Width / 3 - at.X,
                origin.Y + work.Top + work.Height / 2 - at.Y);
            var picker = ClickPicker(strip);
            var bounds = strip.RectangleToScreen(button.Bounds);
            var band = strip.Host.RectangleToScreen(strip.Host.DisplayRectangle);
            var menu = button.DropDown;
            Check(menu.Left == bounds.Left && (strip.AtBottom ? menu.Bottom == band.Top : menu.Top == band.Bottom) &&
                picker.DropDown.Visible && work.Contains(picker.DropDown.Bounds),
                "Bookmarks or its nested picker opened away from its button or outside the desktop at this dock edge.");
        }
        finally { button.HideDropDown(); strip.Host.Location = origin; }
    }

    internal static void CheckCloseNotebookGroups(SessionStore store)
    {
        var pages = new TestPages();
        pages.Navigate("personal/1");
        string[] unrelated = { "personal/1", "personal/2", "personal/3", "personal/4" };
        store.Change(s => {
            s.ShowEmptyPage = false; // Exercise the keep-last-tab preference.
            foreach (string id in new[] { "a/1", "b/1", "a/2", "a/pin", "b/pin" }.Concat(unrelated))
            {
                var page = new SavedPage(id, pages.Caption(id), "", pages.PageLocations(new[] { id })[id]);
                s.Tabs.Add(new SavedTab(id, page, id.EndsWith("/pin")));
                if (id == "a/1") s.Bookmarks.Add(page);
                if (id == "b/1") s.Floaties.Add(page);
            }
            return s.Combine("id:a", "id:b", "b/1");
        });
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000,-16000), ClientSize = new Size(1400, 300) })
        using (var strip = new PageStrip(frame.Handle, pages, delegate {}, e => { throw e; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, 1400, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed(pages.Current);
            int navigations = 0;
            pages.DuringNavigation = delegate { navigations++; };
            var combined = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(g => g.IsCombined);
            Check(combined.Visible && combined.Collapsed && strip.Items.OfType<PageTabButton>().Count(t => t.Group == combined && t.Available) == 1,
                "The close-group fixture must show just one page in the combined notebook group.");
            Check(combined.CloseGroup.AccessibleRole == AccessibleRole.PushButton && combined.CloseGroup.AccessibleName.Contains(combined.Text),
                "The close button must identify the notebook group it will close.");
            pages.DelayNextNavigation = true;
            strip.ClickTab("b/1");
            Check(pages.PendingPage == "b/1" && pages.Current == "personal/1", "The destination must still be loading when its group closes.");
            ClickCaptionButton(combined, combined.CloseGroup);
            var survivors = store.Read().Tabs;
            Check(survivors.Select(t => t.Key).SequenceEqual(new[] { "a/pin", "b/pin" }.Concat(unrelated)) && survivors.Take(2).All(t => t.Pinned) &&
                strip.TabCount == survivors.Count && strip.ActiveTabKey == pages.Current && navigations == 0,
                "Closing an inactive combined group must remove its hidden members and preserve the active page, pin, and tab order.");
            pages.Navigate(pages.PendingPage);
            strip.RefreshActive();
            Check(strip.ActiveTabKey == "personal/1" && pages.Current == "personal/1" &&
                store.Read().Tabs.Select(t => t.Page.Id).SequenceEqual(survivors.Select(t => t.Page.Id)),
                "A late OneNote navigation to a closed group displaced the surviving active page.");
            strip.ClickTab("personal/1");
            navigations = 0;

            var pinned = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(g => g.Pinned);
            Check(pinned.Pin.Checked && !pinned.Pin.Enabled && pinned.CloseGroup.Visible, "Pinned needs a fixed pin and an active group close.");
            ClickDisclosure(strip, pinned);
            ClickCaptionButton(pinned, pinned.CloseGroup);
            Check(store.Read().Tabs.Select(t => t.Key).SequenceEqual(unrelated) && strip.IsSelected("personal/1") && navigations == 0,
                "Closing Pinned must remove all its tabs across notebooks, including collapsed pages, without moving an unrelated active page.");
            strip.Host.Width = 390;
            var personal = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(g => g.GroupKey == "id:personal");
            Check(personal.Visible && !personal.Collapsed && strip.MoreTabs.Available &&
                strip.Items.OfType<PageTabButton>().Any(t => t.Group == personal && !t.Available),
                "The last group must have an accessible toolbox and a page in overflow.");
            ClickCaptionButton(personal, personal.CloseGroup);
            strip.RefreshActive();
            var closed = store.Read();
            Check(closed.Tabs.Count == 1 && strip.TabCount == 1 && strip.IsSelected("personal/1") &&
                !closed.Tabs[0].Pinned && closed.Tabs[0].Key != "personal/1" &&
                pages.Current == "personal/1" && navigations == 0, "Closing the last group left an overflow tab or changed the editor page.");
            var only = strip.Items.OfType<PageTabButton>().Single();
            Check(!only.Group.CloseGroup.Visible && only.CloseBounds.IsEmpty, "The sole ordinary tab and its group must hide their X controls.");
            Check(closed.Bookmarks.Single().Id == "a/1" && closed.Floaties.Single().Id == "b/1",
                "Closing a notebook group removed a bookmark or Floatie saved from the group.");
            strip.SaveBookmark(closed.Tabs[0].Page);
            AppearanceTests.TogglePin(strip, only, true);
            pinned = only.Group;
            Check(pinned.CloseGroup.Visible && pinned.Pin.Checked && !pinned.Pin.Enabled && !only.CanClose &&
                !only.CloseBounds.IsEmpty && only.ActionAt(new Point(only.CloseBounds.Left + 1, only.Height / 2)) == TabAction.DisabledClose,
                "Only the group close should be available on the last pinned tab.");
            ClickInlineTarget(only, only.CloseBounds);
            Check(only.Group == pinned && only.Pinned && navigations == 0, "The disabled page X acted on its pinned tab.");
            ClickCaptionButton(pinned, pinned.CloseGroup);
            var replacement = strip.Items.OfType<PageTabButton>().Single();
            Check(replacement.Checked && !replacement.Pinned && replacement.Bookmarked && replacement.CloseBounds.IsEmpty &&
                ((SavedTab)replacement.Tag).Key != closed.Tabs[0].Key && replacement.Group.GroupKey == "id:personal" &&
                !strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Any(g => g.Pinned) && navigations == 0,
                "Closing the last pinned group should give the visible page a fresh standard tab and keep its bookmark.");
        }
    }

    internal static void CheckCollapsedNotebook(SessionStore store, bool reopen)
    {
        var pages = new TestPages();
        pages.Navigate(reopen ? "b/1" : "a/1");
        pages.Renamed["a/overview"] = pages.Caption("a/1");
        string[] keys = { "a/1", "a/overview", "a/2", "b/1", "pinned" };
        if (!reopen)
            store.Change(s => {
                foreach (string key in keys)
                {
                    string id = key == "pinned" ? "a/pin" : key;
                    s.Tabs.Add(new SavedTab(key, new SavedPage(id, pages.Caption(id), "", pages.PageLocations(new[] { id })[id]), key == "pinned"));
                }
                return true;
            });
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000,-16000), ClientSize = new Size(1200, 300) })
        using (var strip = new PageStrip(frame.Handle, pages, delegate {}, e => { throw e; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, 1200, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed(pages.Current);
            Func<string, NotebookTabLabel> label = name => strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Text == name);
            var atlas = label("Atlas");
            if (!reopen)
            {
                Check(label("Tools").Buttons == null && atlas.Animation == null, "Groups must start without decoration.");
                var pinned = label("Pinned");
                Check(AppearanceTests.HasToolboxHitTargets(pinned) && AppearanceTests.HasToolboxHitTargets(atlas),
                    "Pinned and ordinary notebook groups must share the same toolbox geometry.");
                PickGroupEffect(pinned, "Flames");
                Check(atlas.Animation == null && pinned.Animation != null, "A right-click in Pinned changed another group's effect.");
                PickGroupEffect(label("Pinned"), "None");
                PickGroupEffect(atlas, "Snowfall");
                PickGroupEffect(label("Workshop"), "Falling Leaves");
                PickGroupEffect(label("Pinned"), "Lava Lamp");
                var chrome = new HostChrome { Dpi = 96, Surface = Color.FromArgb(34,34,34), AllowAnimation = false };
                strip.ApplyAppearance(chrome);
                int still = atlas.Animation.Frame;
                System.Threading.Thread.Sleep(180);
                Application.DoEvents();
                Check(atlas.Animation.Frame == still, "Reduced motion must keep a stationary effect.");
                chrome.AllowAnimation = true;
                strip.ApplyAppearance(chrome);
                System.Threading.Thread.Sleep(180);
                Application.DoEvents();
                Check(atlas.Animation.Frame != still, "A visible group's decoration did not animate.");
                chrome.HighContrast = true;
                strip.ApplyAppearance(chrome);
                Check(atlas.Animation == null && label("Pinned").Animation == null && label("Workshop").Animation == null,
                    "High contrast must suppress all decorative effects.");
                chrome.HighContrast = false;
                strip.ApplyAppearance(chrome);
            }
            Check(atlas.Animation.Kind == GroupEffect.Snowfall && label("Workshop").Animation.Kind == GroupEffect.FallingLeaves &&
                label("Pinned").Animation.Kind == GroupEffect.LavaLamp,
                "The notebook effect must persist independently of its neighbors.");
            if (!reopen)
            {
                var single = strip.Items.OfType<PageTabButton>().Single(t => t.Group == label("Workshop"));
                Check(single.Group.CollapseButton == null && single.Group.ListButton == null, "A one-page notebook acquired a disclosure.");
                ClickInlineTarget(atlas.CollapseButton, new Rectangle(Point.Empty, atlas.CollapseButton.Size), false);
                Check(!atlas.Collapsed && strip.ActiveTabKey == "a/1", "Dragging off the arrow should cancel the collapse.");
                ClickDisclosure(strip, atlas);
            }
            Func<PageTabButton> face = () => strip.Items.OfType<PageTabButton>().Single(t => t.Group == atlas && t.Available);
            string expected = reopen ? "a/overview" : "a/1";
            var visible = strip.Items.OfType<PageTabButton>().Where(t => t.Available).Select(t => ((SavedTab)t.Tag).Key);
            Check(atlas.Collapsed && atlas.ListButton.Available && atlas.Visible && !strip.MoreTabs.Available &&
                face().Bounds.Right == atlas.ListButton.Bounds.Left &&
                label("Tools").Buttons == null && strip.ActiveTabKey == pages.Current &&
                store.Read().LabelAlignment == ContentAlignment.MiddleLeft, "Collapsing changed a tab, misplaced the list, or affected another group.");
            Check(((SavedTab)face().Tag).Key == expected && visible.SequenceEqual(reopen ? new[] {"pinned", "b/1", expected} :
                new[] {"pinned", expected, "b/1"}), "Expected notebook representative " + expected + " among visible tabs: " + String.Join(", ", visible));
            if (reopen)
            {
                strip.CloseTab((SavedTab)face().Tag);
                Check(((SavedTab)face().Tag).Key == "a/1" && atlas.ListButton.Available && strip.ActiveTabKey == "b/1",
                    "Closing the remembered tab must promote a remaining notebook tab without switching pages.");
                // Disclosure remains available with captions hidden.
                Option(strip, "Tab layout", "Show notebook labels").PerformClick();
                Check(!atlas.Visible && !atlas.Buttons.Visible && atlas.ListButton.Available,
                    "Hidden labels must release the button grid and keep the collapsed pages accessible.");
                atlas.ListButton.ShowDropDown();
                AppearanceTests.CheckPreviewPages(atlas);
                var effectMenu = atlas.ListButton.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == "Effects");
                effectMenu.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == "None").PerformClick();
                Check(atlas.Animation == null && store.Read().GroupEffects.Count == 2, "Hidden labels must still allow removing only this group's effect.");
                atlas.ListButton.HideDropDown();
                ClickDisclosure(strip, atlas);
                Check(atlas.ListButton == null && !store.Read().CollapsedGroups.Any(), "The inline arrow could not expand a notebook with hidden labels.");
                Console.WriteLine("PASS reopened collapsed notebook, hidden captions and expansion from the preview arrow.");
                return;
            }
            var listButton = atlas.ListButton;
            Check(listButton.Previews.Length == 2, "The three-page stack should show two preview tiles.");
            var expand = listButton.ExpandBounds;
            int y = listButton.Bounds.Top + listButton.Height / 2;
            int downX = listButton.Bounds.Left + expand.Left + expand.Width / 2, upX = listButton.IconBounds.Left + listButton.IconWidth / 2;
            SendMessage(strip.Handle, 0x0201, (IntPtr)1, (IntPtr)((y << 16) | downX));
            SendMessage(strip.Handle, 0x0202, IntPtr.Zero, (IntPtr)((y << 16) | upX));
            Check(atlas.Collapsed && !listButton.DropDown.Visible && strip.ActiveTabKey == expected,
                "Releasing on the list icon after pressing the expand arrow should cancel both actions.");
            LeftClickItem(listButton, false, new Point(listButton.Bounds.Left + listButton.IconWidth / 2, listButton.Bounds.Top + listButton.Height / 2));
            Check(listButton.DropDown.Visible && atlas.Collapsed, "The preview before the expand arrow should open the tab list.");
            AppearanceTests.CheckPreviewPages(atlas);
            var rows = atlas.ListButton.DropDownItems.OfType<PageMenuRow>().ToArray();
            Check(rows.Select(r => (string)r.Tag).SequenceEqual(keys.Take(3)) && rows[0].Text == rows[1].Text &&
                rows.Single(r => r.Checked).Font.Bold && (string)rows.Single(r => r.Checked).Tag == "a/1",
                "The list lost one of two identically titled pages, the selected tab, or the original order.");
            rows[1].PerformClick();
            atlas.ListButton.HideDropDown();
            Check(strip.ActiveTabKey == "a/overview" && pages.Current == "a/overview" && atlas.Collapsed &&
                ((SavedTab)face().Tag).Key == "a/overview" && face().Checked,
                "The chosen tab must replace the visible page tab in the collapsed group.");
            strip.FocusPageTabs(IntPtr.Zero);
            Check(face().Selected, "Keyboard focus skipped the visible page tab.");
            ClickNotebookPin(atlas);
            Check(atlas.Pin.Checked && atlas.Collapsed, "Pinning expanded the notebook.");
            strip.ClickTab("b/1");
            Check(((SavedTab)face().Tag).Key == "a/overview" && !face().Checked,
                "Switching notebooks lost the collapsed group's last selected page tab.");
            strip.Host.Width = 230;
            strip.MoreTabs.ShowDropDown();
            Check(!atlas.ListButton.Available && strip.MoreTabs.DropDownItems.OfType<PageTabButton>()
                .Count(t => keys.Take(3).Contains(((SavedTab)t.Tag).Key)) == 3, "Overflow lost a collapsed tab.");
            strip.MoreTabs.HideDropDown();
            strip.Host.Width = 1200;
            ClickDisclosure(strip, atlas);
            Check(!atlas.Collapsed && atlas.ListButton == null && atlas.Pin.Checked && strip.ActiveTabKey == "b/1" &&
                strip.Items.OfType<PageTabButton>().Where(t => t.Group == atlas && t.Available).Select(t => ((SavedTab)t.Tag).Key)
                    .SequenceEqual(keys.Take(3)), "Expanding changed the pin, page, or tab order.");
            ClickDisclosure(strip, atlas);
            DragCaption(atlas, label("Workshop"), true);
            var combined = label("Workshop / Atlas");
            Check(combined.Collapsed && combined.ListButton.Available && combined.Pin.Checked, "Combined group lost its list or pin.");
            Check(AppearanceTests.HasToolboxHitTargets(combined) &&
                combined.Animation.Kind == GroupEffect.FallingLeaves, "The combined group must keep its destination effect and pin.");
            var combinedKey = combined.GroupKey;
            ClickDisclosure(strip, combined);
            Check(combined.ListButton == null && strip.Items.OfType<PageTabButton>().Count(t => t.Group == combined && t.Available) == 4 &&
                store.Read().CombinedGroups.Single().Key == combinedKey, "Expanding split the combined group or lost member tabs.");
            ClickDisclosure(strip, combined);
            PickGroupEffect(combined, "None");
            combined.ListButton.ShowDropDown();
            var atlasHeader = combined.ListButton.DropDownItems.OfType<BookmarkHeader>().Single(h => h.Text == "Atlas");
            ClickInlineTarget(atlasHeader, atlasHeader.DetachBounds);
            Application.DoEvents();
            Check(label("Atlas").Collapsed && !label("Workshop").Collapsed, "Separating notebooks lost their independent collapse settings.");
            Check(label("Atlas").Animation.Kind == GroupEffect.Snowfall && label("Workshop").Animation.Kind == GroupEffect.FallingLeaves,
                "Separating notebooks must restore each notebook's own effect.");
            Console.WriteLine("PASS notebook disclosure, shared page list, identically titled pages, focus, overflow, pins, combine and separate.");
        }
    }

    internal static void CheckCollapsedPins(SessionStore store, bool reopen)
    {
        var pages = new TestPages();
        string[] ids = { "a/1", "a/2", "b/1", "b/2" };
        pages.Navigate(reopen ? "a/2" : "a/1");
        if (!reopen) store.Change(s => {
            foreach (var id in ids)
                s.Tabs.Add(new SavedTab(id, new SavedPage(id, pages.Caption(id), "", pages.PageLocations(new[] { id })[id]), id != "a/2"));
            return true;
        });
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000,-16000), ClientSize = new Size(1100, 300) })
        using (var strip = new PageStrip(frame.Handle, pages, delegate {}, e => { throw e; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, 1100, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed(pages.Current);
            var pinned = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Pinned);
            if (!reopen)
            {
                Option(strip, "Appearance", "RoboCop").PerformClick();
                Check(pinned.Animation == null, "Choosing the RoboCop theme must leave group effects off.");
                PickGroupEffect(pinned, "RoboCop Visor");
                ClickDisclosure(strip, pinned);
            }
            var saved = store.Read();
            Check(saved.Theme.Id == "robocop" && saved.EffectFor(WorkingSet.PinnedGroupKey) == GroupEffect.RoboCopVisor &&
                saved.GroupEffects.Count == 1, "The RoboCop theme and the Pinned group's visor must persist independently.");
            Func<PageTabButton> face = () => strip.Items.OfType<PageTabButton>().Single(t => t.Group == pinned && t.Available);
            Check(pinned.Pin.Checked && !pinned.Pin.Enabled && pinned.Collapsed && pinned.ListButton.Available &&
                ((SavedTab)face().Tag).Key == (reopen ? "b/2" : "a/1") && face().Bounds.Right == pinned.ListButton.Bounds.Left,
                "Pinned lost its selected page or separate list.");
            AppearanceTests.CheckListButtonFill(pinned, pinned.GroupFill);
            pinned.ListButton.ShowDropDown();
            AppearanceTests.CheckPreviewPages(pinned);
            var rows = pinned.ListButton.DropDownItems.OfType<PageMenuRow>().ToArray();
            Check(rows.Select(t => (string)t.Tag).SequenceEqual(new[]{"a/1","b/1","b/2"}) &&
                pinned.ListButton.DropDownItems.OfType<BookmarkHeader>().Single().Text == "Pinned", "Pinned menu mixed notebook groups or lost page order.");
            if (reopen)
            {
                pinned.ListButton.HideDropDown();
                ClickDisclosure(strip, pinned);
                Check(pinned.ListButton == null && strip.Items.OfType<PageTabButton>().Count(t => t.Group == pinned && t.Available) == 3,
                    "Expanding Pinned from its preview lost a page.");
            }
            else
            {
                rows.Last().PerformClick();
                pinned.ListButton.HideDropDown();
                strip.ClickTab("a/2");
                Check(((SavedTab)face().Tag).Key == "b/2", "Leaving Pinned changed the remembered page.");
                Option(strip, "Tab layout", "Group tabs by notebook").PerformClick();
                ClickDisclosure(strip, pinned);
                ClickDisclosure(strip, pinned);
                Check(!pinned.Visible && pinned.ListButton.Available && ((SavedTab)face().Tag).Key == "b/2",
                    "Pinned collapse requires visible notebook labels.");
                Option(strip, "Tab layout", "Group tabs by notebook").PerformClick();
            }
            Console.WriteLine("PASS Pinned stack, multi-notebook list, selection, saved order and hidden labels.");
        }
    }

    internal static void SendCaptionDrag(NotebookTabLabel source, int message, Point screen)
    {
        var point = source.PointToClient(screen);
        var coordinates = (IntPtr)((point.Y << 16) | (point.X & 0xffff));
        SendMessage(source.Handle, message, message == 0x0202 ? IntPtr.Zero : (IntPtr)1, coordinates);
    }

    private static void DragCaption(NotebookTabLabel from, NotebookTabLabel to, bool hold)
    {
        var start = from.PointToScreen(new Point(from.Width / 2, from.Height / 2));
        var finish = to.PointToScreen(new Point(to.Width / 2, to.Height / 2));
        SendCaptionDrag(from, 0x0201, start);
        SendCaptionDrag(from, 0x0200, finish);
        if (hold)
        {
            Thread.Sleep(GroupDrag.HoldMilliseconds + 30);
            SendCaptionDrag(from, 0x0200, finish);
            Check(to.DropReady, "Holding over the destination did not arm the group drop.");
        }
        SendCaptionDrag(from, 0x0202, finish);
    }

    internal static void CheckGroupOrder(SessionStore store)
    {
        var pages = new TestPages();
        pages.Navigate("b/1");
        Func<string, SavedTab> tab = id => new SavedTab(id, new SavedPage(id, pages.Caption(id), "", pages.PageLocations(new[] { id })[id]));
        store.Change(s => {
            foreach (var id in new[] { "b/1", "a/1", "personal/quick/1", "a/2" }) s.Tabs.Add(tab(id));
            return true;
        });
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000,-16000), ClientSize = new Size(1400, 300) })
        using (var strip = new PageStrip(frame.Handle, pages, delegate {}, e => { throw e; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, 1400, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed(pages.Current);
            Func<NotebookTabLabel[]> groups = () => strip.Host.Captions.Controls.OfType<NotebookTabLabel>()
                .Where(l => l.Visible && l.Notebook != null).OrderBy(l => l.EffectBounds.Left).ToArray();
            Func<string> names = () => String.Join("/", groups().Select(l => l.Text));
            var sort = Option(strip, "Tab layout", "Sort notebook groups alphabetically");
            Check(!sort.Checked && names() == "Workshop/Atlas/Personal", "Notebooks did not start in opening order.");
            sort.PerformClick();
            Check(sort.Checked && store.Read().AlphabeticalGroups && names() == "Atlas/Personal/Workshop", "The alphabetical layout option did not sort or save.");
            sort.PerformClick();
            Check(names() == "Workshop/Atlas/Personal", "Switching off alphabetical sorting lost the saved order.");
            var active = strip.ActiveTabKey;
            var slots = store.Read().Tabs.Select(t => t.Key).ToArray();
            bool animateGap = true;
            strip.ApplyAppearance(new HostChrome { Dpi = 96, Surface = Color.White, AllowAnimation = true });
            Action<NotebookTabLabel, NotebookTabLabel, bool, bool> drag = (source, target, after, cancel) => {
                var grab = source.PointToScreen(new Point(source.Width / 2, source.Height / 2));
                var bounds = target.EffectBounds;
                var before = groups().ToDictionary(g => g, g => g.EffectBounds);
                var adjacent = after ? before.Keys.FirstOrDefault(g => g.OrderIndex == target.OrderIndex + 1)
                    : before.Keys.FirstOrDefault(g => g.OrderIndex == target.OrderIndex - 1);
                var seam = strip.PointToScreen(new Point(after ? bounds.Right : bounds.Left, bounds.Top + bounds.Height / 2));
                SendCaptionDrag(source, 0x0201, grab);
                SendCaptionDrag(source, 0x0200, seam);
                Check(strip.InsertionGap.Width > 0 && groups().Any(g => g.DropReady), "The opening gap must accept a drop immediately.");
                int inset = HostChrome.Px(6, target.Dpi);
                int initialInset = bounds.Width - target.EffectBounds.Width;
                if (animateGap)
                {
                    Check(initialInset > 0 && initialInset < inset, "Animated insertion should begin with a partial gap.");
                    using (new AppearanceTests.StationaryPointer(source))
                    {
                        var timer = System.Diagnostics.Stopwatch.StartNew();
                        while (bounds.Width - target.EffectBounds.Width < inset && timer.ElapsedMilliseconds < 2000)
                        {
                            Application.DoEvents();
                            Thread.Sleep(5);
                        }
                    }
                }
                else Check(initialInset == inset, "Reduced motion should open the full gap on the first frame.");
                foreach (var pair in before)
                {
                    int left = pair.Value.Left, right = pair.Value.Right;
                    if (pair.Key == target) { if (after) right -= inset; else left += inset; }
                    if (pair.Key == adjacent) { if (after) left += inset; else right -= inset; }
                    Check(pair.Key.EffectBounds.Left == left && pair.Key.EffectBounds.Right == right,
                        "Wrong insertion edges for " + pair.Key.Text + ": expected " + left + ".." + right + ", got " + pair.Key.EffectBounds);
                }
                var gap = strip.InsertionGap;
                Check(strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Where(g => before.ContainsKey(g)).All(g =>
                    g.Bounds.Width == g.EffectBounds.Width && g.Buttons.Left == strip.Left + g.EffectBounds.Left),
                    "The group captions and toolboxes did not follow their inset edges.");
                if (adjacent != null)
                {
                    var resting = before[adjacent];
                    var cross = strip.PointToScreen(new Point(after ? resting.Left + 1 : resting.Right - 1, bounds.Top + bounds.Height / 2));
                    SendCaptionDrag(source, 0x0200, cross);
                    Check(strip.InsertionGap == gap, "Crossing the middle of an open gap restarted its animation.");
                }
                using (var surface = new Bitmap(strip.Width, strip.Host.Height))
                using (var graphics = Graphics.FromImage(surface))
                {
                    strip.PaintInsertionMarker(graphics, new Point(strip.Left, strip.Top + gap.Top));
                    Check(surface.GetPixel(gap.Left + gap.Width / 2, gap.Height / 2).A == 255 &&
                        surface.GetPixel(gap.Left, gap.Height / 2).A == 0, "The accent should mark the center of the open gap.");
                }
                if (cancel)
                {
                    var inside = strip.PointToScreen(new Point(bounds.Left + bounds.Width / 2, bounds.Top + bounds.Height / 2));
                    SendCaptionDrag(source, 0x0200, inside);
                    Check(strip.InsertionGap.IsEmpty && !target.DropReady && target.DropFrame != null &&
                        before.All(pair => pair.Key.EffectBounds == pair.Value), "Moving into a group should close the gap and start a fresh combine dwell.");
                    source.Capture = false;
                }
                else SendCaptionDrag(source, 0x0202, seam);
                Check(strip.InsertionGap.IsEmpty && (!cancel || before.All(pair => pair.Key.EffectBounds == pair.Value)),
                    "The preview did not restore the resting edges after cancellation or drop.");
            };
            drag(groups()[2], groups()[0], true, true);
            animateGap = false;
            strip.ApplyAppearance(new HostChrome { Dpi = 144, Surface = Color.White, AllowAnimation = false });
            drag(groups()[0], groups()[2], false, true);
            strip.ApplyAppearance(new HostChrome { Dpi = 96, Surface = Color.White, AllowAnimation = true });
            animateGap = true;
            drag(groups()[2], groups()[0], false, true);
            Check(names() == "Workshop/Atlas/Personal", "Canceling the drag moved the group.");
            drag(groups()[2], groups()[0], false, false);
            Check(names() == "Personal/Workshop/Atlas", "Dropping on the leading edge did not move the whole group.");
            drag(groups()[0], groups()[2], true, false);
            Check(names() == "Workshop/Atlas/Personal", "Dropping on the trailing edge did not move the whole group.");
            sort.PerformClick();
            drag(groups()[2], groups()[0], false, false);
            Check(!sort.Checked && names() == "Workshop/Atlas/Personal" && store.Read().CombinedGroups.Count == 0 &&
                slots.SequenceEqual(store.Read().Tabs.Select(t => t.Key)) && strip.ActiveTabKey == active && pages.Current == "b/1",
                "Dragging an alphabetized group changed its tabs, active page or neighbors.");
        }
        var state = store.Change(s => s.Tabs.RemoveAll(t => t.Key == "a/1") > 0);
        Check(String.Join("/", state.NotebookGroupOrder) == "id:b/id:a/id:personal", "Closing the first page shifted a surviving group.");
        store.Change(s => s.Tabs.RemoveAll(t => t.Key == "a/2") > 0);
        store.Change(s => { s.Tabs.Add(tab("a/1")); return true; });
        Check(String.Join("/", store.Read().NotebookGroupOrder) == "id:b/id:personal/id:a", "Reopening a closed notebook did not append its group.");
        store.Change(s => s.SetNotebookPinned("id:b", true));
        store.Change(s => s.SetNotebookPinned("id:a", true));
        state = store.Change(s => s.MoveGroup("id:a", "id:b", false));
        Check(String.Join("/", state.PinnedNotebookKeys) == "id:a/id:b" && !state.MoveGroup("id:personal", "id:b", false),
            "Reordering pinned notebooks lost the pinned boundary.");
        state = store.Change(s => s.Combine("id:a", "id:b", null));
        var combined = state.CombinedGroups.Single().Key;
        Check(state.NotebookGroupOrder.SequenceEqual(new[] { "id:personal", combined }), "A combination lost its destination position.");
        store.Change(s => s.SetNotebookPinned(combined, false));
        store.Change(s => s.MoveGroup(combined, "id:personal", false));
        state = store.Change(s => s.Separate(combined));
        Check(String.Join("/", state.NotebookGroupOrder) == "id:a/id:b/id:personal", "Detached notebooks lost their group's moved position.");
        Console.WriteLine("PASS notebook opening order, two-sided animated insertion gaps, stationary and reduced-motion drops, saved positions, pinned and combined groups.");
    }

    internal static void CheckCombinedGroups(SessionStore store, bool reopen)
    {
        var pages = new TestPages();
        string[] ids = { "a/1", "a/2", "b/1", "personal/quick/1" };
        string outside = ids[3];
        pages.Navigate(reopen ? outside : ids[1]);
        if (!reopen)
            store.Change(s => {
                foreach (string id in ids)
                    s.Tabs.Add(new SavedTab(id, new SavedPage(id, pages.Caption(id), "", pages.PageLocations(new[] { id })[id])));
                return true;
            });
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000,-16000), ClientSize = new Size(1300, 300) })
        using (var strip = new PageStrip(frame.Handle, pages, delegate {}, e => { throw e; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, 1300, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed(pages.Current);
            Func<string, NotebookTabLabel> label = name => strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Text == name);
            Func<NotebookTabLabel, PageTabButton> face = group => strip.Items.OfType<PageTabButton>().Single(t => t.Group == group && t.Available);
            if (!reopen)
            {
                DragCaption(label("Workshop"), label("Atlas"), false);
                Check(store.Read().CombinedGroups.Count == 0, "Quick drag combined notebooks.");
                DragCaption(label("Workshop"), label("Atlas"), true);
            }
            var combined = label("Atlas / Workshop");
            if (reopen)
            {
                Check(!combined.Collapsed && combined.ListButton == null &&
                    strip.Items.OfType<PageTabButton>().Count(t => t.Group == combined && t.Available) == 3,
                    "Restart lost the expanded presentation of the combined group.");
                AppearanceTests.CheckCaptionArrows(combined);
                ClickDisclosure(strip, combined);
            }
            Check(!Option(strip, "Appearance").DropDownItems.OfType<ToolStripMenuItem>().Any(i => i.Text == "Blend combined group colors"),
                "A combined group's gradient should be controlled from its own color area.");
            OpenGroupEffects(combined);
            var blend = combined.ContextMenuStrip.Items.OfType<ToolStripMenuItem>().Single(i => i.Text == "Blend combined group colors");
            Check(blend.Enabled && blend.Checked == !reopen, "The gradient default or saved preference was lost.");
            bool initialBlend = blend.Checked;
            var angleChoice = combined.ContextMenuStrip.Items.OfType<ToolStripMenuItem>().Single(i => i.Text == "Angle gradient");
            Check(angleChoice.Enabled == initialBlend && angleChoice.Checked == !reopen, "A combined group lost its independent angle setting.");
            if (angleChoice.Enabled) angleChoice.PerformClick();
            combined.ContextMenuStrip.Close();
            CheckBandColors(combined, initialBlend);
            CheckCombinedDropColors(strip, combined, label("Personal"));
            OpenGroupEffects(combined);
            combined.ContextMenuStrip.Items.OfType<ToolStripMenuItem>().Single(i => i.Text == "Blend combined group colors").PerformClick();
            combined.ContextMenuStrip.Close();
            CheckBandColors(combined, !initialBlend);
            CheckCombinedDropColors(strip, combined, label("Personal"));
            Check(combined.Visible && combined.ListButton.Available && combined.ListButton.Bounds.Left == face(combined).Bounds.Right &&
                combined.ListButton.Bounds.Right <= combined.Right && !strip.MoreTabs.Available &&
                combined.BandColors.Length == 2 && combined.BandColors[0] != combined.BandColors[1] &&
                store.Read().LabelAlignment == ContentAlignment.MiddleLeft, "Incorrect combined band, list placement, overflow or alignment.");
            if (reopen)
            {
                Check(combined.Pin.Checked && ((SavedTab)face(combined).Tag).Key == "b/1", "Restart lost the combined pin or last displayed tab.");
                DragCaption(label("Personal"), combined, true);
                combined = label("Atlas / Workshop / Personal");
                CheckBandColors(combined, true);
                Check(combined.Pin.Checked && ((SavedTab)face(combined).Tag).Key == outside, "Adding a third notebook lost the pin or active tab.");
                strip.ClickTab("b/1");
                string combination = combined.GroupKey;
                var menu = combined.ListButton.DropDown;
                combined.ListButton.ShowDropDown();
                var member = menu.Items.OfType<BookmarkHeader>().Single(h => h.Text == "Workshop");
                var title = new Point(member.Bounds.Left + member.DetachBounds.Left - 4, member.Bounds.Top + member.Height / 2);
                LeftClickItem(member, false, title);
                ClickInlineTarget(member, member.DetachBounds, false);
                Check(menu.Visible && store.Read().CombinedGroups.Single().Books.Count == 3 && pages.Current == "b/1",
                    "The notebook name or a canceled icon press detached a member, dismissed the list, or changed pages.");
                combined.ListButton.HideDropDown();
                AppearanceTests.CheckCaptionArrows(combined);
                var alignment = combined.TextAlign;
                foreach (var browseButton in combined.Controls.OfType<GroupNotebookButton>())
                {
                    pages.PickerReads.Clear();
                    FloatieTests.Click(browseButton, processEvents: false);
                    Check(strip.TabSectionMenu.Visible && pages.PickerReads.SequenceEqual(new[] { browseButton.Book.Id }) &&
                        combined.TextAlign == alignment && store.Read().CombinedGroups.Single().Books.Count == 3,
                        "A combined notebook button browsed another member, cycled alignment or detached its notebook.");
                    strip.TabSectionMenu.Close();
                }
                Rectangle browseBox, nameBox, detachBox;
                combined.MemberCaption(0, out browseBox, out nameBox, out detachBox);
                ClickCaption(combined, location: new Point(nameBox.Left + nameBox.Width / 2, combined.Height / 2));
                Check(combined.TextAlign != alignment && store.Read().CombinedGroups.Single().Books.Count == 3,
                    "Clicking a combined notebook's name must still cycle alignment.");
                int workshop = Array.FindIndex(combined.Books, book => book.Id == "b");
                var arrow = combined.DetachBounds(workshop);
                var middle = new Point(arrow.Left + arrow.Width / 2, arrow.Top + arrow.Height / 2);
                var start = combined.PointToScreen(middle);
                var end = combined.PointToScreen(new Point(combined.Padding.Left + 1, combined.Height / 2));
                alignment = combined.TextAlign;
                SendCaptionDrag(combined, 0x0201, start);
                SendCaptionDrag(combined, 0x0200, end);
                SendCaptionDrag(combined, 0x0202, end);
                Check(combined.TextAlign == alignment && store.Read().CombinedGroups.Single().Books.Count == 3,
                    "Dragging away from a strip detach arrow should cancel the click.");
                ClickCaption(combined, location: middle);
                Application.DoEvents();
                var afterDetach = store.Read();
                var remainder = afterDetach.CombinedGroups.Single();
                combined = label("Atlas / Personal");
                Check(remainder.Key == combination && remainder.Books.SequenceEqual(new[] { "id:a", "id:personal" }) &&
                    ids.SequenceEqual(afterDetach.Tabs.Select(t => t.Key)) && combined.Collapsed && combined.Pin.Checked &&
                    label("Workshop").Pin.Checked && strip.ActiveTabKey == "b/1" && pages.Current == "b/1" &&
                    ((SavedTab)face(combined).Tag).Page.Notebook.Id != "b" && !afterDetach.SeparateNotebook(combination, "id:b"),
                    "Detaching the middle notebook changed unrelated tabs, the active page, order, pins, or surviving combination.");
                AppearanceTests.CheckCaptionArrows(combined);

                // Pinning Personal's only page leaves two visible notebooks in a saved three-notebook combination.
                DragCaption(label("Workshop"), combined, true);
                var personalPage = strip.Items.OfType<PageTabButton>().Single(t => ((SavedTab)t.Tag).Key == outside);
                AppearanceTests.TogglePin(strip, personalPage, true);
                combined = label("Atlas / Workshop");
                combined.ListButton.ShowDropDown();
                member = combined.ListButton.DropDownItems.OfType<BookmarkHeader>().Single(h => h.Text == "Workshop");
                ClickInlineTarget(member, member.DetachBounds);
                Application.DoEvents();
                var lone = label("Atlas");
                var saved = store.Read();
                Check(saved.GroupFor("id:a").Books.SequenceEqual(new[] { "id:a", "id:personal" }) &&
                    lone.Books.Length == 1 && lone.DetachBounds(0).IsEmpty && label("Workshop").DetachBounds(0).IsEmpty &&
                    strip.ActiveTabKey == "b/1" && pages.Current == "b/1" && !saved.SeparateNotebook(lone.GroupKey, "id:a"),
                    "A lone visible notebook kept a detach action, lost its saved partner, or changed the active tab.");
                lone.ListButton.ShowDropDown();
                AppearanceTests.CheckPreviewPages(lone);
                lone.ListButton.HideDropDown();
                AppearanceTests.TogglePin(strip, personalPage, false);
                combined = label("Atlas / Personal");
                AppearanceTests.CheckCaptionArrows(combined);
                combined.ListButton.ShowDropDown();
                var lastMenu = combined.ListButton.DropDown;
                AppearanceTests.TogglePin(strip, personalPage, true);
                var remainingHeader = lastMenu.Items.OfType<BookmarkHeader>().Single();
                Check(lastMenu.Visible && remainingHeader.Text == "Atlas" && remainingHeader.DetachBounds.IsEmpty &&
                    !remainingHeader.CanSelect, "An open tab list kept a detach button after its other notebook moved to Pinned.");
                AppearanceTests.TogglePin(strip, personalPage, false);
                var lastMember = lastMenu.Items.OfType<BookmarkHeader>().Single(h => h.Text == "Personal");
                lastMember.Select();
                var enter = Message.Create(lastMenu.Handle, 0x0100, (IntPtr)Keys.Enter, IntPtr.Zero);
                Check(lastMenu.PreProcessMessage(ref enter), "The selected notebook's detach action did not handle Enter.");
                Application.DoEvents();
                Check(store.Read().CombinedGroups.Count == 0 && ids.SequenceEqual(store.Read().Tabs.Select(t => t.Key)) &&
                    label("Atlas").Visible && label("Personal").Visible && label("Workshop").Visible &&
                    label("Atlas").DetachBounds(0).IsEmpty && label("Personal").DetachBounds(0).IsEmpty &&
                    pages.Current == "b/1", "Detaching from a pair lost a notebook, an open tab, or the active page.");
                strip.ClickTab(outside);
                DragCaption(label("Atlas"), label("Workshop"), true);
                Option(strip, "Tab layout", "Show notebook labels").PerformClick();
                var restored = label("Workshop / Atlas");
                Check(restored.ListButton.Available && !restored.Visible && ((SavedTab)face(restored).Tag).Key != outside,
                    "Hiding labels on a combined group failed to keep the list accessible.");
                restored.ListButton.ShowDropDown();
                var fallbackStyles = restored.ListButton.DropDownItems.OfType<ToolStripMenuItem>().ToArray();
                Check(fallbackStyles.Single(i => i.Text == "Blend combined group colors").Checked == store.Read().GradientFor(restored.GroupKey) &&
                    fallbackStyles.Any(i => i.Text == "Patterns") && fallbackStyles.Any(i => i.Text == "Effects"),
                    "With captions hidden the list must still offer this group's blend, pattern and effect settings.");
                restored.ListButton.DropDownItems.OfType<ToolStripMenuItem>().Single(i => (string)i.Tag == "a/1").PerformClick();
                restored.ListButton.HideDropDown();
                strip.OpenSaved(store.Read().Tabs.First(t => t.Key == "a/1").Page, newTab: true);
                restored.ListButton.ShowDropDown();
                Check(strip.ActiveTabKey == "a/1" && restored.ListButton.DropDownItems.OfType<ToolStripMenuItem>().Count(i => i.Tag is string) == 3,
                    "Reopening an existing page added another tab to the combined group.");
                AppearanceTests.CheckPreviewPages(restored);
                restored.ListButton.DropDownItems.OfType<ToolStripMenuItem>().Single(i => (string)i.Tag == "a/1").PerformClick();
                restored.ListButton.HideDropDown();
                Check(strip.ActiveTabKey == "a/1", "Selecting the visible group row changed its tab identity.");
                Option(strip, "Tab layout", "Show notebook labels").PerformClick();
                PickWorkshopPage(ClickPicker(strip), "b/1");
                Check(store.Read().CombinedGroups.Single().Key == restored.GroupKey && face(restored).Checked &&
                    strip.ActiveTabKey == "b/1" && store.Read().Tabs.Select(t => t.Key).SequenceEqual(ids),
                    "Picking a page already open in a combined group must retain its tab, order and membership.");
                strip.ClickTab(outside);
                ClickPicker(strip).HideDropDown();
                var before = store.Read();
                Check(before.GroupFor("id:personal") == null && before.CombinedGroups.Single().Key == restored.GroupKey &&
                    strip.ActiveTabKey == outside && pages.Current == outside, "Canceling the bookmark picker changed the active group.");
                string previous = strip.ActiveTabKey;
                pages.FailNextNavigation = true;
                PickWorkshopPage(ClickPicker(strip), "b/grand");
                Check(store.Read().GroupFor("id:personal") == null && strip.TabCount == before.Tabs.Count &&
                    strip.ActiveTabKey == previous && pages.Current == outside,
                    "A failed Tools page pick saved a tab or merged the active group.");
                PickWorkshopPage(ClickPicker(strip), "b/grand");
                var after = store.Read();
                var destination = after.CombinedGroups.Single();
                Check(destination.Key == restored.GroupKey && destination.Books.SequenceEqual(new[] { "id:b", "id:a" }) &&
                    destination.SelectedTab == strip.ActiveTabKey && destination.SelectedTab != previous &&
                    after.Tabs.Count == before.Tabs.Count + 1 && after.Tabs.Take(before.Tabs.Count).Select(t => t.Key)
                        .SequenceEqual(before.Tabs.Select(t => t.Key)) && after.GroupFor("id:personal") == null &&
                    ((SavedTab)face(restored).Tag).Key == strip.ActiveTabKey && face(restored).Checked && label("Personal").Visible,
                    "Picking a member notebook from an unrelated source must activate a new tab in the existing combined group.");
                Console.WriteLine("PASS restored combinations, unique-page picker routing, canceled and failed picks and hidden labels.");
                CheckGroupListClose(strip, pages, restored);
                return;
            }
            Check(strip.ActiveTabKey == "a/2" && ((SavedTab)face(combined).Tag).Key == "a/2", "Merging changed the active page.");
            var renderer = (TabRenderer)strip.Renderer;
            if (!renderer.HighContrast)
            {
                // Workshop is the second hidden page. Recolor it without opening the menu.
                var hiddenPage = strip.Items.OfType<PageTabButton>().Single(t => ((SavedTab)t.Tag).Key == "b/1");
                var marker = new Point(combined.ListButton.IconBounds.Left - combined.ListButton.IconWidth / 2,
                    combined.ListButton.Bounds.Top + HostChrome.Px(1, renderer.Dpi));
                using (var image = new Bitmap(strip.Width, strip.Height))
                {
                    strip.DrawToBitmap(image, strip.ClientRectangle);
                    var before = image.GetPixel(marker.X, marker.Y);
                    var original = pages.BookBColor;
                    pages.BookBColor = Color.MediumVioletRed;
                    hiddenPage.NextColorCheck = DateTime.MinValue;
                    strip.RefreshActive();
                    strip.RefreshActive(); // Four saved pages can need two batches of section lookups.
                    strip.DrawToBitmap(image, strip.ClientRectangle);
                    var after = image.GetPixel(marker.X, marker.Y);
                    Check(before != after && after.ToArgb() == renderer.SectionFill(pages.BookBColor, hiddenPage.SectionName).ToArgb() &&
                        pages.Current == "a/2" && !hiddenPage.Available && !combined.ListButton.DropDown.Visible,
                        "A hidden page's changed section color must update its preview while the current page stays open.");
                    pages.BookBColor = original;
                    hiddenPage.NextColorCheck = DateTime.MinValue;
                    strip.RefreshActive();
                }
            }
            strip.FocusPageTabs(IntPtr.Zero);
            combined.ListButton.Select();
            PressStripKey(strip, Keys.Enter);
            var list = combined.ListButton.DropDownItems;
            Check(combined.ListButton.DropDown.Visible && list.OfType<PageMenuRow>().Single(r => r.Selected).Checked,
                "Entering the tab list with the keyboard must focus the active page.");
            AppearanceTests.CheckPreviewPages(combined);
            Check(list.OfType<BookmarkHeader>().Select(i => i.Text).SequenceEqual(new[]{"Atlas","Workshop"}) &&
                list.OfType<ToolStripMenuItem>().Where(i => i.Tag is string).Select(i => (string)i.Tag).SequenceEqual(ids.Take(3)),
                "Combined menu lost notebook headings, order or tab identities.");
            list.OfType<ToolStripMenuItem>().Single(i => (string)i.Tag == "b/1").PerformClick();
            combined.ListButton.HideDropDown();
            Check(pages.Current == "b/1" && strip.ActiveTabKey == "b/1" && ((SavedTab)face(combined).Tag).Key == "b/1", "List selection failed to switch pages.");
            ClickNotebookPin(combined);
            strip.ClickTab(outside);
            Check(((SavedTab)face(combined).Tag).Key == "b/1", "Leaving the combined group lost its selected tab.");
            bool reclaimedPreview = false;
            for (int width = 900; width > 250 && !reclaimedPreview; width -= 10)
            {
                strip.Host.Width = width;
                reclaimedPreview = combined.ListButton.Available && !strip.MoreTabs.Available &&
                    combined.ListButton.Width < 3 * combined.ListButton.IconBounds.Width;
            }
            Check(reclaimedPreview && strip.ActiveTabKey == outside,
                "A narrowing strip should give up decorative previews while the visible pages and list icon still fit.");
            AppearanceTests.CheckCaptionArrows(combined);
            strip.Host.Width = 250;
            strip.MoreTabs.ShowDropDown();
            Check(!combined.ListButton.Available && strip.MoreTabs.DropDownItems.OfType<PageTabButton>()
                .Select(i => ((SavedTab)i.Tag).Key).Intersect(ids.Take(3)).Count() == 3, "Overflow lost combined pages.");
            strip.MoreTabs.HideDropDown();
            strip.Host.Width = 1300;
            Check(combined.ListButton.Width == 3 * combined.ListButton.IconBounds.Width,
                "Widening the strip must restore both previews without changing the selected page.");
            var grouping = Option(strip, "Tab layout", "Group tabs by notebook");
            grouping.PerformClick();
            Check(!store.Read().GradientFor(combined.GroupKey) && strip.Items.OfType<PageTabButton>().Count(t => t.Available) == 4,
                "Turning grouping off should preserve this combination's gradient preference and expand every page.");
            grouping.PerformClick();
            Check(label("Atlas / Workshop").ListButton.Available, "Re-enabling notebook groups lost the combination.");
            ClickDisclosure(strip, label("Atlas / Workshop"));
            foreach (uint dpi in new uint[] { 96, 120, 144, 192 })
            {
                // This fixture inspects every open member's caption. At high DPI
                // the same physical width can legitimately send a whole member to overflow.
                strip.Host.Width = HostChrome.Px(1300, dpi);
                strip.Host.Height = HostChrome.StripHeight(dpi, true, strip.AtBottom);
                foreach (Color surface in new[] { Color.White, Color.FromArgb(31, 31, 31), SystemColors.Window })
                {
                    strip.ApplyAppearance(new HostChrome { Dpi = dpi, Surface = surface, HighContrast = surface.IsSystemColor });
                    AppearanceTests.CheckCaptionArrows(label("Atlas / Workshop"));
                    AppearanceTests.CheckExpandedMemberBands(strip, label("Atlas / Workshop"));
                }
            }
            Console.WriteLine("PASS delayed drag, cancellation, compact notebook colors, list selection, pin, overflow and grouping toggle.");
        }
    }

    private static void CheckGroupListClose(PageStrip strip, TestPages pages, NotebookTabLabel group)
    {
        var button = group.ListButton;
        var menu = button.DropDown;
        Func<string, PageMenuRow> row = key => menu.Items.OfType<PageMenuRow>().Single(r => (string)r.Tag == key);
        button.ShowDropDown();
        int count = menu.Items.OfType<PageMenuRow>().Count();
        int outside = strip.TabCount - count;
        LeftClickItem(row("a/1"));
        Check(!menu.Visible && strip.ActiveTabKey == "a/1" && pages.Current == "a/1" && strip.TabCount == count + outside,
            "Clicking a group menu title must activate just that tab and dismiss the list.");

        button.ShowDropDown();
        int navigations = 0;
        pages.DuringNavigation = delegate { navigations++; };
        var other = row("b/1");
        Check(!other.Pinned && !other.Bookmarked && !other.PinBounds.IsEmpty && !other.BookmarkBounds.IsEmpty,
            "The collapsed list lost an inactive tab's pin and bookmark controls.");
        ClickInlineTarget(other, other.BookmarkBounds, false);
        ClickInlineTarget(other, other.PinBounds, false);
        Check(!other.Bookmarked && !other.Pinned && strip.ActiveTabKey == "a/1" && navigations == 0 && menu.Visible,
            "Releasing outside a group row action changed the tab or activated the row.");
        ClickInlineTarget(other, other.BookmarkBounds);
        Application.DoEvents();
        other = row("b/1");
        Check(other.Bookmarked && !row("a/1").Bookmarked && menu.Visible, "A bookmark toggle failed to target the exact same-title group row.");
        ClickInlineTarget(other, other.PinBounds);
        Application.DoEvents();
        var pinned = strip.Items.OfType<PageTabButton>().Single(t => ((SavedTab)t.Tag).Key == "b/1");
        Check(menu.Visible && !menu.Items.OfType<PageMenuRow>().Any(r => (string)r.Tag == "b/1") &&
            pinned.Group.Pinned && pinned.Bookmarked && strip.TabCount == count + outside &&
            strip.ActiveTabKey == "a/1" && navigations == 0,
            "Pinning an inactive group row must move only that tab to Pinned and preserve its bookmark and the editor.");
        button.HideDropDown();
        AppearanceTests.TogglePin(strip, pinned, false);
        button.ShowDropDown();
        other = row("b/1");
        Check(other.Bookmarked && !other.Pinned, "Returning a pinned tab to its group lost its bookmark.");
        ClickInlineTarget(other, other.BookmarkBounds);
        Application.DoEvents();
        other = row("b/1");
        Check(!other.Bookmarked && !pinned.Bookmarked && menu.Visible, "The list did not propagate removal of a bookmark to its tab.");
        ClickInlineTarget(other, other.CloseBounds, false);
        Check(menu.Visible && strip.TabCount == count + outside && strip.ActiveTabKey == "a/1" && navigations == 0,
            "Releasing outside the group row X must cancel the close without opening the row.");
        foreach (string key in new[] { "b/1", "a/1" })
        {
            var target = row(key);
            ClickInlineTarget(target, target.CloseBounds);
            Application.DoEvents();
            count--;
            Check(menu.Visible && menu.Items.OfType<PageMenuRow>().Count() == count && strip.TabCount == count + outside &&
                !menu.Items.OfType<PageMenuRow>().Any(r => (string)r.Tag == key) &&
                (key == "b/1" ? strip.ActiveTabKey == "a/1" && navigations == 0 :
                    strip.IsSelected(pages.Current) && pages.Current != "a/1" && navigations == 1),
                "A group row X should close its exact tab and switch the editor only for the active tab.");
        }
        while (count > 0)
        {
            var target = menu.Items.OfType<PageMenuRow>().First();
            if (count == 1) ClickInlineTarget(target, target.CloseBounds);
            else
            {
                target.Select();
                var key = Message.Create(menu.Handle, 0x0100, (IntPtr)Keys.Delete, IntPtr.Zero);
                Check(menu.PreProcessMessage(ref key), "The group menu did not handle Delete on its selected tab.");
            }
            Application.DoEvents();
            count--;
            Check(strip.TabCount == count + outside && menu.Visible == (count > 0), "An open group list should stay open until its final tab closes.");
        }
        Check(strip.TabCount == outside && (outside == 0 || strip.IsSelected(pages.Current)),
            "Closing the last group tab lost an unrelated tab or left the editor out of sync.");
        Console.WriteLine("PASS group-list activation, individual close buttons for same-title pages, keyboard and last-tab dismissal.");
    }

    private static void CheckCombinedDropColors(PageStrip strip, NotebookTabLabel source, NotebookTabLabel target)
    {
        if (((TabRenderer)strip.Renderer).HighContrast) return;
        using (var frame = new Bitmap(target.EffectBounds.Width, target.EffectBounds.Height))
        using (var g = Graphics.FromImage(frame))
        {
            new GroupDropFrame(strip, target, source) { Opacity = 255 }.Paint(g, Point.Empty);
            int pad = TabRenderer.CornerRadius(target.Dpi);
            var colors = Enumerable.Range(pad, frame.Width - 2 * pad).Select(x => frame.GetPixel(x, 1).ToArgb()).ToArray();
            int first = Array.IndexOf(colors, source.BandColors.First().ToArgb());
            int last = Array.LastIndexOf(colors, source.BandColors.Last().ToArgb());
            Check(first >= 0 && last > first && (colors.Skip(first).Take(last - first + 1).Distinct().Count() > 3) == source.Gradient,
                "The destination frame lost the incoming notebooks' colors, order or blend setting.");
        }
    }

    private static void CheckBandColors(NotebookTabLabel group, bool blended)
    {
        using (var image = new Bitmap(group.Width, group.Height))
        using (var g = Graphics.FromImage(image))
        {
            group.PaintSegments(g, 0, group.Height);
            var pixels = Enumerable.Range(0, group.Width).Select(x => image.GetPixel(x, group.Height / 2).ToArgb()).ToArray();
            var covers = group.BandColors.Select(c => c.ToArgb()).ToArray();
            AppearanceTests.CheckListButtonFill(group, group.BandColors.Last());
            var left = group.BandColors[0];
            var expected = Color.FromArgb(left.R * 84 / 100, left.G * 84 / 100, left.B * 84 / 100);
            using (var tile = new Bitmap(group.Buttons.Width, group.Buttons.Height))
            {
                group.Buttons.DrawToBitmap(tile, group.Buttons.ClientRectangle);
                int seam = Math.Max(group.CloseGroup.Top, group.Pin.Top);
                Check(tile.GetPixel(1, seam - 1).ToArgb() == expected.ToArgb() &&
                    tile.GetPixel(1, seam).ToArgb() == expected.ToArgb(),
                    "Combined group buttons must use a solid shade of their leftmost notebook, including with gradients enabled.");
            }
            int previous = -1;
            foreach (int color in covers)
            {
                int index = Array.IndexOf(pixels, color, previous + 1);
                Check(index > previous, "A combined notebook lost its exact cover color or position.");
                if (previous >= 0)
                {
                    int shades = pixels.Skip(previous).Take(index - previous).Distinct().Count();
                    Check((shades > 2) == blended, "Expected gradient " + blended + ", caption setting " + group.Gradient +
                        ", found " + shades + " shades between x=" + previous + " and " + index + ".");
                }
                previous = index;
            }
        }
    }

    internal static void CheckNotebookPins(SessionStore store, bool reopen)
    {
        var pages = new TestPages();
        pages.Navigate("a/1");
        string[] ids = { "b/1", "a/1", "b/2", "personal/quick/1", "b/3" };
        if (!reopen)
            store.Change(s => {
                foreach (var id in ids)
                    s.Tabs.Add(new SavedTab(id, new SavedPage(id, pages.Caption(id), "", pages.PageLocations(new[] { id })[id]), id == ids[0]));
                return true;
            });
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000,-16000), ClientSize = new Size(1500, 300) })
        using (var strip = new PageStrip(frame.Handle, pages, delegate {}, e => { throw e; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, 1500, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed("a/1");
            Func<string, NotebookTabLabel> label = name => strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Text == name);
            Action<string> checkOrder = expected => {
                string actual = String.Join("|", strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Where(l => l.Visible)
                    .OrderBy(l => l.Left).Select(l => l.Text));
                Check(actual == expected, "Notebook group order was " + actual + ", expected " + expected);
                Check(label("Tools").Pin == null && label("Pinned").Pin.Checked && strip.ActiveTabKey == "a/1" && pages.Current == "a/1" &&
                    store.Read().Tabs.Where(t => t.Pinned).Single().Key == "b/1" && ids.SequenceEqual(store.Read().Tabs.Select(t => t.Key)) &&
                    strip.Items.OfType<PageTabButton>().Where(t => t.Group.Text == "Workshop").Select(t => ((SavedTab)t.Tag).Key).SequenceEqual(new[]{"b/2","b/3"}),
                    "Group pinning changed a tab pin, active page, or saved tab order.");
            };
            if (reopen)
            {
                checkOrder("Tools|Pinned|Workshop|Personal|Atlas");
                Check(label("Workshop").Pin.Checked && label("Personal").Pin.Checked && !label("Atlas").Pin.Checked,
                    "Notebook pin icons did not reflect the persisted pins.");
                var personal = store.Read().Tabs.Single(t => t.Page.Id == "personal/quick/1");
                strip.CloseTab(personal);
                Check(!strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Any(l => l.Text == "Personal") &&
                    store.Read().PinnedNotebookKeys.SequenceEqual(new[]{"id:b","id:personal"}),
                    "An empty notebook group must disappear and retain its pin.");
                strip.OpenSaved(personal.Page, newTab: true);
                Check(label("Personal").Pin.Checked && label("Workshop").Right <= label("Personal").Left &&
                    label("Personal").Right <= label("Atlas").Left, "A returning notebook lost its place among pinned groups.");
                Console.WriteLine("PASS notebook pin order after restart, closing the last tab and reopening the notebook group.");
                return;
            }
            checkOrder("Tools|Pinned|Atlas|Workshop|Personal");
            ClickNotebookPin(label("Personal"));
            ClickNotebookPin(label("Workshop"));
            checkOrder("Tools|Pinned|Personal|Workshop|Atlas");
            ClickNotebookPin(label("Personal"));
            checkOrder("Tools|Pinned|Workshop|Atlas|Personal");
            Check(!label("Personal").Pin.Checked && label("Workshop").Pin.Checked && store.Read().LabelAlignment == ContentAlignment.MiddleLeft,
                "Clicking the pin changed label alignment or failed to update its state.");
            var showLabels = Option(strip, "Tab layout", "Show notebook labels");
            var grouping = Option(strip, "Tab layout", "Group tabs by notebook");
            showLabels.PerformClick();
            showLabels.PerformClick();
            ClickNotebookPin(label("Personal"));
            grouping.PerformClick();
            grouping.PerformClick();
            checkOrder("Tools|Pinned|Workshop|Personal|Atlas");
            ClickCaption(label("Workshop"));
            Check(label("Workshop").Pin.Checked && store.Read().LabelAlignment == ContentAlignment.MiddleCenter,
                "Clicking the notebook name must still align captions independently of its pin.");
            strip.Host.Width = 310;
            strip.MoreTabs.ShowDropDown();
            var hidden = strip.Items.OfType<PageTabButton>().Where(t => !t.Available).Select(t => t.Group.Text).Distinct();
            Check(strip.MoreTabs.DropDownItems.OfType<BookmarkHeader>().Select(h => h.Text).SequenceEqual(hidden),
                "The overflow menu lost the pinned group order.");
            strip.MoreTabs.HideDropDown();
            Console.WriteLine("PASS click to pin and unpin multiple notebooks, independent tab pins, hidden labels, alignment and overflow.");
        }
    }

    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern int GetMessagePos();
    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern IntPtr SetActiveWindow(IntPtr window);
    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern IntPtr GetActiveWindow();

    private static void CheckActivationClicks(Form frame, PageStrip strip)
    {
        using (var other = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = frame.Location })
        {
            other.Show();
            foreach (var button in strip.Items.OfType<ToolStripDropDownButton>().Where(b => b.Available && b.Placement == ToolStripItemPlacement.Main))
            {
                SetActiveWindow(other.Handle);
                Check(GetActiveWindow() == other.Handle, "The second test window must be active before the click (" +
                    button.AccessibleName + ", got " + GetActiveWindow() + ", expected " + other.Handle + ").");
                var bounds = button.Bounds;
                var center = strip.PointToScreen(new Point(bounds.Left + bounds.Width / 2, bounds.Top + bounds.Height / 2));
                var mouse = new Point(GetMessagePos());
                var origin = strip.Host.Location;
                // ToolStrip hit-tests the last queued mouse position. Move its clipped child inside
                // our offscreen frame so the activation probe never needs to move the user's mouse.
                IntPtr result;
                try
                {
                    strip.Host.Location = new Point(origin.X + mouse.X - center.X, origin.Y + mouse.Y - center.Y);
                    result = SendMessage(strip.Handle, 0x0021, frame.Handle, (IntPtr)((0x0201 << 16) | 1));
                }
                finally { strip.Host.Location = origin; }
                Check(result == (IntPtr)1, button.AccessibleName + " must activate and keep the first click (reply " + result + ").");
                frame.Activate();
                LeftClickItem(button);
                Check(button.DropDown.Visible, button.AccessibleName + " did not open on the activation click.");
                button.HideDropDown();
            }
        }
        Console.WriteLine("PASS first click from a second active window opens bookmarks, options and the page picker.");
    }
    private static ToolStripMenuItem PickerItem(ToolStripDropDownItem parent, string id)
    {
        return parent.DropDownItems.OfType<ToolStripMenuItem>().Single(item => (string)item.Tag == id);
    }
    private static ToolStripMenuItem ExpandPickerItem(ToolStripDropDownItem parent, string id)
    {
        var item = PickerItem(parent, id);
        item.ShowDropDown();
        return item;
    }
    internal static void PickWorkshopPage(ToolStripDropDownItem picker, string pageId)
    {
        PickWorkshopPage(picker.DropDownItems, pageId);
    }
    internal static void PickWorkshopPage(ToolStripItemCollection items, string pageId)
    {
        var notebook = items.OfType<ToolStripMenuItem>().Single(item => (string)item.Tag == "b");
        notebook.ShowDropDown();
        var section = ExpandPickerItem(ExpandPickerItem(notebook, "g"), "bs");
        LeftClickItem(PickerItem(section, pageId));
    }
    internal static void CheckTabOverflow(SessionStore store)
    {
        var source = new TestPages();
        source.Navigate("a/12");
        store.Change(set => {
            for (int i = 0; i < 16; i++)
            {
                string id = (i % 2 == 0 ? "a/" : "b/") + i;
                string title = i % 4 == 0 ? "Project review and planning notes" : "Project review and planning notes " + i;
                source.Renamed[id] = title + (i % 2 == 0 ? " / Atlas" : " / Workshop");
                set.Tabs.Add(new SavedTab("slot" + i, new SavedPage(id, source.Caption(id), "", source.PageLocations(new[] { id })[id]), i < 3));
            }
            return true;
        });
        var order = store.Read().Tabs.Select(t => t.Key).ToArray();
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new Point(-16000,-16000) })
        using (var strip = new PageStrip(frame.Handle, source, delegate {}, e => { throw e; }, store))
        {
            frame.ClientSize = new Size(1200, 450);
            frame.Show();
            strip.Attach(new Rectangle(0, 0, 840, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed("slot12");
            var tabs = strip.Items.OfType<PageTabButton>().ToArray();
            var bookmarks = strip.Items.OfType<BookmarkButton>().Single();
            foreach (int width in new[] {840, 430, 670, 840})
            {
                strip.Host.Width = width;
                var hidden = tabs.Where(t => !t.Available).ToArray();
                var more = strip.MoreTabs;
                Check(more.Available && more.Text == hidden.Length + " more" && strip.MenuTabBounds.Contains(bookmarks.Bounds) &&
                    more.Bounds.Right <= strip.Right && tabs.Where(t => t.Available).All(t =>
                        t.Bounds.Left >= strip.MenuTabBounds.Right && t.Bounds.Right <= more.Bounds.Left),
                    "The overflow count, button order or space reserved for tabs was wrong at width " + width + ".");
                Check(tabs.Single(t => t.Checked).Available && (!hidden.Any(t => ((SavedTab)t.Tag).Pinned) ||
                    tabs.Where(t => t.Available && !t.Checked).All(t => ((SavedTab)t.Tag).Pinned)),
                    "A lower-priority tab displaced the active tab or a pin at width " + width + ". Visible: " +
                    String.Join(", ", tabs.Where(t => t.Available).Select(t => ((SavedTab)t.Tag).Key + "@" + t.Width)));
            }
            frame.Activate();
            SetActiveWindow(frame.Handle);
            Application.DoEvents();
            ToolStripDropDownCloseReason? reason = null;
            strip.MoreTabs.DropDown.Closed += (sender, e) => reason = e.CloseReason;
            LeftClickItem(strip.MoreTabs);
            var rows = strip.MoreTabs.DropDownItems.OfType<PageTabButton>().ToArray();
            var missing = tabs.Where(t => !t.Available).ToArray();
            Check(strip.MoreTabs.DropDown.Visible && rows.Select(t => ((SavedTab)t.Tag).Key).SequenceEqual(missing.Select(t => ((SavedTab)t.Tag).Key)) &&
                strip.MoreTabs.DropDownItems.OfType<BookmarkHeader>().Select(h => h.Text).SequenceEqual(missing.Select(t => t.Group.Text).Distinct()),
                "The overflow menu lost a tab, duplicated one, or grouped it incorrectly. Open=" + strip.MoreTabs.DropDown.Visible +
                " closed=" + reason + " rows=" + String.Join(",", rows.Select(t => ((SavedTab)t.Tag).Key)) + " expected=" +
                String.Join(",", missing.Select(t => ((SavedTab)t.Tag).Key)) + " headers=" +
                String.Join(",", strip.MoreTabs.DropDownItems.OfType<BookmarkHeader>().Select(h => h.Text)));
            var activePage = ((SavedTab)tabs.Single(t => t.Checked).Tag).Page;
            var row = rows.First(t => ((SavedTab)t.Tag).Page.BookmarkTitle == activePage.BookmarkTitle &&
                ((SavedTab)t.Tag).Page.Id != activePage.Id);
            var target = (SavedTab)row.Tag;
            Check(row.Text == target.Page.BookmarkTitle && row.CloseBounds.Left - row.Padding.Left >=
                TextRenderer.MeasureText(row.Text, row.Font, Size.Empty, TextFormatFlags.NoPadding).Width,
                "A full page title was clipped in the overflow menu.");
            LeftClickItem(row);
            strip.RefreshActive();
            Check(strip.ActiveTabKey == target.Key && tabs.Single(t => t.Checked).Available && source.Current == target.Page.Id &&
                !strip.MoreTabs.DropDown.Visible, "Selecting a hidden page with the active page's title did not reveal its own tab.");
            strip.MoreTabs.ShowDropDown();
            row = strip.MoreTabs.DropDownItems.OfType<PageTabButton>().First(t => ((SavedTab)t.Tag).Page.Id != source.Current);
            target = (SavedTab)row.Tag;
            LeftClickItem(row);
            Check(strip.ActiveTabKey == target.Key && source.Current == target.Page.Id && tabs.Single(t => t.Checked).Available,
                "Choosing a hidden page did not navigate to it and reveal its tab.");
            strip.MoreTabs.ShowDropDown();
            strip.Host.Width = 4000;
            Check(!strip.MoreTabs.Available && !strip.MoreTabs.DropDown.Visible &&
                tabs.All(t => t.Available && t.Placement == ToolStripItemPlacement.Main) &&
                order.SequenceEqual(store.Read().Tabs.Select(t => t.Key)) && tabs.SequenceEqual(strip.Items.OfType<PageTabButton>()),
                "Widening the strip did not restore all tabs in their original order.");
        }
        Console.WriteLine("PASS counted overflow, readable full titles, pinned priority, selecting same-titled pages and resize recovery.");
        CheckFullNotebookNames();
    }
    private static void CheckFullNotebookNames()
    {
        const string name = "Engineering & Design Project Reference Notebook";
        var source = new TestPages { BookB = new BookmarkNotebook("b", name, Color.CadetBlue) };
        var store = new SessionStore(null);
        source.Navigate("b/1");
        store.Change(s => {
            foreach (string id in new[] { "b/1", "a/1" })
            {
                source.Renamed[id] = "X / " + (id == "a/1" ? "Atlas" : name);
                s.Tabs.Add(new SavedTab(id, new SavedPage(id, source.Caption(id), "", source.PageLocations(new[] { id })[id])));
            }
            return true;
        });
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(2200, 300) })
        using (var strip = new PageStrip(frame.Handle, source, delegate {}, e => { throw e; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, 2100, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed("b/1");
            var tab = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
            foreach (uint dpi in new uint[] { 96, 144, 192 })
            {
                strip.ApplyAppearance(new HostChrome { Dpi = dpi, Surface = Color.White });
                int measured = TextRenderer.MeasureText(name, tab.Group.Font, Size.Empty,
                    TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding).Width;
                Check(tab.Group.Visible && tab.Group.Width - tab.Group.Padding.Horizontal >= measured,
                    "A single short page clipped its long notebook name at " + dpi + " DPI: name " + measured +
                    ", group " + tab.Group.Bounds + ", insets " + tab.Group.Padding + ", page " + tab.Bounds + ", limit " + tab.WidthLimit + ".");
                strip.Host.Width = measured;
                Check(!tab.Group.Visible && strip.MoreTabs.Available && strip.ActiveTabKey == "b/1",
                    "A notebook that cannot fit its full caption must remain accessible in overflow.");
                strip.Host.Width = 2100;
            }
            DragCaption(tab.Group, strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(label => label.Text == "Atlas"), true);
            foreach (bool collapsed in new[] { true, false })
            {
                var group = tab.Group;
                Check(group.Visible && group.Collapsed == collapsed, "Long-name combined group is missing.");
                for (int i = 0; i < group.Books.Length; i++)
                {
                    int segmentStart = collapsed ? group.Padding.Left + (group.Width - group.Padding.Horizontal) * i / group.Books.Length :
                        i == 0 && group.TextAlign == ContentAlignment.MiddleLeft ? group.Padding.Left :
                        strip.Items.OfType<PageTabButton>().First(t => t.Group == group && t.Available &&
                            ((SavedTab)t.Tag).Page.Notebook.Id == group.Books[i].Id).Bounds.Left - group.Left;
                    int measured = TextRenderer.MeasureText(group.Books[i].Name, group.Font, Size.Empty,
                        TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding).Width;
                    Check(group.DetachBounds(i).Left - segmentStart >= measured,
                        "A combined notebook name was clipped before its detach icon.");
                }
                if (collapsed) ClickDisclosure(strip, group);
            }
            // The active long-name notebook remains visible when its neighbor overflows.
            bool sawSingleMember = false;
            for (int width = tab.Group.Right; width > 230 && !sawSingleMember; width -= 16)
            {
                strip.Host.Width = width;
                sawSingleMember = tab.Available && strip.Items.OfType<PageTabButton>().Count(t => t.Available) == 1;
            }
            Check(sawSingleMember, "Expected a width with just one visible member of the expanded combination.");
            AppearanceTests.CheckExpandedMemberBands(strip, tab.Group);
        }
        Console.WriteLine("PASS full-length notebook captions with short tabs, narrow windows, and collapsed or expanded combinations.");
    }
    private static void CheckPagePicker()
    {
        var source = new TestPages();
        var store = new SessionStore(null);
        source.Navigate("a/1");
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000,-16000), ClientSize = new Size(700, 300) })
        using (var strip = new PageStrip(frame.Handle, source, delegate {}, e => { throw e; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, 700, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed();
            var original = strip.Items.OfType<PageTabButton>().Single();
            var bookmarks = strip.Items.OfType<BookmarkButton>().Single();
            strip.FocusPageTabs(IntPtr.Zero);
            for (int i = 0; i < strip.Items.Count && !bookmarks.Selected; i++) PressStripKey(strip, Keys.Left);
            Check(bookmarks.Selected, "The Bookmarks button must be reachable from the page tabs with the keyboard.");
            PressStripKey(strip, Keys.Enter);
            var picker = (ToolStripMenuItem)bookmarks.DropDownItems[0];
            Check(bookmarks.DropDown.Visible && picker.Name == "NewTab", "Enter did not reveal the bookmarks picker command.");
            picker.Select();
            var right = Message.Create(bookmarks.DropDown.Handle, 0x0100, (IntPtr)Keys.Right, IntPtr.Zero);
            bookmarks.DropDown.PreProcessMessage(ref right);
            Check(picker.DropDown.Visible && source.PickerReads.SequenceEqual(new[] { "" }) && PickerItem(picker, "b").Text == "Workshop",
                "Opening the bookmark picker with the keyboard should list each notebook by its displayed name.");
            var book = ExpandPickerItem(picker, "b");
            Check(book.DropDownItems.Count == 1, "The recycle bin appeared in the picker.");
            var group = ExpandPickerItem(book, "g");
            Check(group.AccessibleName == "Plans & specs", "A section group name was altered.");
            var empty = ExpandPickerItem(group, "empty");
            Check(empty.DropDownItems.Count == 1 && empty.DropDownItems[0].Enabled && empty.DropDownItems[0].Text == "New page",
                "An empty section must offer only page creation.");
            empty.HideDropDown();
            source.PickerUnavailable = true;
            var section = ExpandPickerItem(group, "bs");
            Check(!section.DropDownItems[0].Enabled, "An unavailable section was selectable.");
            source.PickerUnavailable = false;
            section.HideDropDown();
            bookmarks.HideDropDown();
            Check(strip.TabCount == 1 && original.Checked && source.Current == "a/1" && source.NotesCreated == 0,
                "Browsing or canceling the picker changed the working set.");
            AppearanceTests.TogglePin(strip, original, true);
            PickWorkshopPage(ClickPicker(strip), "b/1");
            var picked = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
            Check(strip.TabCount == 2 && picked.Group.Notebook.Id == "b" && original.Group.Pinned &&
                !((SavedTab)picked.Tag).Pinned && store.Read().CombinedGroups.Count == 0,
                "Picking from a pinned tab must open an independent tab in its own notebook.");
            strip.CloseTab((SavedTab)picked.Tag);
            AppearanceTests.TogglePin(strip, original, false);
            strip.ClickTab("a/1");
            source.DuringNavigation = strip.RefreshActive;
            NotebookTabLabel workshop = null;
            foreach (int expected in new[] { 2, 3 })
            {
                strip.ClickTab("a/1");
                picker = ClickPicker(strip);
                section = ExpandPickerItem(ExpandPickerItem(ExpandPickerItem(picker, "b"), "g"), "bs");
                var rows = section.DropDownItems.OfType<PickerRow>().ToArray();
                Check(rows.Select(row => row.PageDepth).SequenceEqual(new[] { 0, 1, 2, 1, 0, 1 }) &&
                    rows.All(row => !row.HasDropDownItems) && rows[2].AccessibleDescription.StartsWith("Dashboard / Notes / Details", StringComparison.Ordinal) &&
                    rows[3].ToolTipText == "Dashboard / Details" && rows[5].ToolTipText == "Next / Notes",
                    "Page nesting, accessible ancestry, or selection of a parent with subpages was lost.");
                string targetId = expected == 2 ? "b/1" : "b/grand";
                var target = PickerItem(section, targetId);
                if (expected == 2) LeftClickItem(target);
                else
                {
                    target.Select();
                    var enter = Message.Create(section.DropDown.Handle, 0x0100, (IntPtr)Keys.Enter, IntPtr.Zero);
                    Check(section.DropDown.PreProcessMessage(ref enter), "Enter did not select the highlighted subpage.");
                }
                Check(!picker.DropDown.Visible && strip.TabCount == expected && source.Current == targetId && strip.HasTabFocus(targetId) &&
                    ((SavedTab)original.Tag).Page.Id == "a/1" && source.NotesCreated == 0,
                    "Picking an existing page must open a separate focused tab without changing the source tab.");
                var selected = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
                Check(store.Read().CombinedGroups.Count == 0 && selected.Group.Notebook.Id == "b" && original.Group != selected.Group &&
                    (workshop == null || workshop == selected.Group) && strip.Items.OfType<PageTabButton>().Count(t => t.Group == selected.Group) == expected - 1 &&
                    ((SavedTab)selected.Tag).Key == strip.ActiveTabKey && selected.Available,
                    "New tab must create or reuse the picked notebook's own group and activate the new page. Expected " + expected +
                    ", active " + selected.Group.GroupKey + ", source " + original.Group.GroupKey + ", previous " +
                    (workshop == null ? "(new)" : workshop.GroupKey) + ", members " + strip.Items.OfType<PageTabButton>().Count(t => t.Group == selected.Group) +
                    ", combinations " + store.Read().CombinedGroups.Count + ", visible " + selected.Available + ".");
                workshop = selected.Group;
            }
            source.DuringNavigation = null;
            strip.ClickTab("a/1");
            Check(source.Current == "a/1", "The original picker tab did not return to its page.");
            LeftClickItem(ClickPicker(strip).DropDownItems.Cast<ToolStripItem>().Single(i => i.Text == "Keep current page in a tab"));
            Check(strip.TabCount == 3 && source.Current == "a/1" && source.NotesCreated == 0,
                "Keeping the current page from the picker changed its existing tab.");
            LeftClickItem(ClickPicker(strip).DropDownItems.Cast<ToolStripItem>().Single(i => i.Text == "New Quick Note"));
            Check(strip.TabCount == 4 && source.NotesCreated == 1 && strip.HasTabFocus(source.Current),
                "Selecting New Quick Note from the bookmark picker did not create and focus exactly one new note.");
            Console.WriteLine("PASS picker navigation, both levels of subpages, duplicate titles, selecting parents and opening a subpage with Enter.");
            CheckMenuTools(strip, store, source);
            CheckTools(strip, source);
            CheckToolVisibility(strip);
            CheckActivationClicks(frame, strip);
            string longTitle = "Gallery & workshop planning notes for the autumn exhibition";
            source.ExtraNotebooks = Enumerable.Range(1, 60).Select(i => new XElement("Notebook",
                new XAttribute("ID", "extra" + i), new XAttribute("name", i == 1 ? longTitle : "Notebook " + i),
                new XAttribute("color", "#318A75"))).ToArray();
            AppearanceTests.CheckNotebookPicker(strip, longTitle);
        }
    }

    private static void CheckMenuTools(PageStrip strip, SessionStore store, TestPages source)
    {
        int originalWidth = strip.Host.Width;
        strip.Host.Width = 1400;
        var launcher = strip.Items.OfType<BookmarkButton>().Single();
        var gear = strip.Items["Settings"];
        var note = strip.Items["NewNote"];
        var caption = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Text == "Tools");
        var menu = (PageActionMenu)launcher.DropDown;
        var row = (MenuToolsRow)menu.Items[0];
        var page = new SavedPage("a/1", "Dashboard", "");
        strip.SaveBookmark(page);
        Action open = delegate { launcher.HideDropDown(); launcher.ShowDropDown(); };
        Action<string> restore = id => {
            var cell = row.ToolBounds(id);
            RightClickMenuItem(row, new Point(cell.Left + cell.Width / 2, cell.Top + cell.Height / 2));
            Check(menu.BookmarkContextMenu.Visible, "Missing tool placement menu for " + id);
            LeftClickItem(menu.BookmarkContextMenu.Items.Cast<ToolStripItem>().Single(i => i.Text == "Move back to toolstrip"));
        };
        Action<ToolStripItem> move = item => {
            launcher.HideDropDown();
            RightClickMenuItem(item);
            Check(caption.ContextMenuStrip.Visible && caption.ContextMenuStrip.Items.Count == 1 &&
                caption.ContextMenuStrip.Items[0].Text == "Move to MoreTabs menu", "A tool icon exposed group commands.");
            LeftClickItem(caption.ContextMenuStrip.Items[0]);
        };
        open();
        var plus = row.ToolBounds("NewTab");
        var settings = row.ToolBounds("Settings");
        Check(!note.Available && !strip.MoveButton.Available && !strip.Items["Killswitch"].Available &&
            new[] { "NewNote", "Dock", "Killswitch" }.All(id => !row.ToolBounds(id).IsEmpty) &&
            launcher.Width == strip.Items[WorkingSet.PagePickerToolId].Width,
            "The compact defaults must put New note, Dock and Killswitch in the menu and use equal launcher cells.");
        foreach (string id in new[] { "NewNote", "Dock", "Killswitch" }) { open(); restore(id); }
        open();
        plus = row.ToolBounds("NewTab");
        settings = row.ToolBounds("Settings");
        var heading = menu.Items.OfType<BookmarkHeader>().First();
        var face = PageMenuRow.FaceBounds(heading, ((TabRenderer)menu.Renderer).Dpi);
        Check(!gear.Available && settings.Right == plus.Left && row.HeaderBounds.Left == face.Left && row.ToolsPillBounds.Right == face.Right &&
            row.ToolsPillBounds.Height == face.Height && row.ToolsPillBounds.Left == settings.Left && row.Text == "",
            "The trial gear and + must share a right-aligned pill exactly as tall as the notebook face.");
        foreach (int x in new[] { row.LogoBounds.Left + row.LogoBounds.Width / 2, (row.LogoBounds.Right + settings.Left) / 2 })
        {
            LeftClickItem(row, false, new Point(row.Bounds.Left + x, row.Bounds.Top + row.Height / 2));
            Check(menu.Visible && !row.DropDown.Visible, "Clicking the logo or header background opened the page picker.");
        }
        var accessible = row.AccessibilityObject;
        Check(accessible.GetChildCount() == 2 && accessible.GetChild(0).Name == "Settings" && accessible.GetChild(1).Name == BookmarkPicker.CommandName,
            "Each icon in the menu toolstrip must have an accessible name.");
        // The same header owns a second, independently sized notebook picker.
        var previousBooks = source.ExtraNotebooks;
        source.ExtraNotebooks = Enumerable.Range(1, 75).Select(n => new XElement("Notebook",
            new XAttribute("ID", "placement-" + n), new XAttribute("name", "Notebook " + n))).ToArray();
        try
        {
            row.OpenPicker(false);
            Check(row.DropDown.Visible && row.DropDown.Height > ((StripMenuButton)gear).DropDown.GetPreferredSize(Size.Empty).Height,
                "Settings placement needs a previously opened, taller notebook picker.");
            row.HideDropDown();
        }
        finally { source.ExtraNotebooks = previousBooks; }
        ClickInlineTarget(row, settings);
        Application.DoEvents();
        var options = (StripMenuButton)gear;
        Check(options.DropDown.Visible && menu.Visible && options.DropDown.OwnerItem == row,
            "The gear must open Settings as a child of the visible MoreTabs menu.");
        CheckSettingsPath(menu, row, options.DropDown);
        PickerCreationTests.CheckOutline(options.DropDown);
        var category = (ToolStripMenuItem)options.DropDownItems[0];
        category.ShowDropDown();
        Check(menu.Visible && options.DropDown.Visible && category.DropDown.Visible, "Opening a category dismissed the parent menu.");
        PickerCreationTests.CheckOutline(category.DropDown);
        var list = category.DropDown as ThemeMenu;
        var choices = category.DropDownItems.OfType<ThemeMenuItem>().Where(item => item.Tag is ThemeDefinition).ToArray();
        Check(list != null && choices.Length >= 6 && choices.Count(i => i.Checked) == 1 &&
            choices.All(i => i.Height >= list.TitleFont.Height + list.DetailFont.Height && i.Margin == Padding.Empty) &&
            category.DropDownItems.OfType<NotebookGroupLabel>().Count(label => label.Available) == (choices.Length > 6 ? 3 : 2),
            "Appearance needs two-line rows, a single active theme and picker section bands.");
        if (list.MaximumOffset > 0)
        {
            var install = PrototypeTests.Option(strip, "Appearance", "Install theme...");
            SendMessage(list.Handle, 0x0115, (IntPtr)7, list.ScrollBarHandle);
            Check(install.Bounds.Bottom <= list.ClientRectangle.Bottom, "Last theme command was clipped.");
            SendMessage(list.Handle, 0x0115, (IntPtr)6, list.ScrollBarHandle);
        }
        LeftClickItem(category.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == "Notebook Colors"));
        Check(!menu.Visible && !options.DropDown.Visible, "Choosing a Settings option must dismiss the menu chain.");
        open();
        row.Select();
        foreach (Keys key in new[] { Keys.Left, Keys.Enter })
        {
            var message = Message.Create(menu.Handle, 0x0100, (IntPtr)key, IntPtr.Zero);
            menu.PreProcessMessage(ref message);
        }
        Application.DoEvents();
        Check(options.DropDown.Visible && menu.Visible, "The menu gear must be reachable with Left and Enter.");
        var escape = Message.Create(options.DropDown.Handle, 0x0100, (IntPtr)Keys.Escape, IntPtr.Zero);
        options.DropDown.PreProcessMessage(ref escape);
        Application.DoEvents();
        Check(!options.DropDown.Visible && menu.Visible, "Escape from Settings must return to the MoreTabs menu.");
        int trialWidth = strip.MenuTabBounds.Width;
        int trialCaption = caption.Width;
        move(note);
        open();
        Check(!note.Available && store.Read().MenuTools.Contains(note.Name) && strip.MenuTabBounds.Width < trialWidth &&
            caption.Width < trialCaption && row.ToolBounds(note.Name).Right == row.ToolBounds("Settings").Left,
            "Moving New note did not shrink the Tools band and add exactly one menu cell.");
        int count = source.NotesCreated;
        ClickInlineTarget(row, row.ToolBounds(note.Name));
        Application.DoEvents();
        Check(source.NotesCreated == count + 1, "Menu New note did not create exactly one note.");
        open();
        restore(note.Name);
        var killswitch = (ToolButton)strip.Items["Killswitch"];
        move(killswitch);
        open();
        Check(!killswitch.Available && !row.ToolBounds("Killswitch").IsEmpty, "Moving Killswitch did not expose its menu cell.");
        ClickInlineTarget(row, row.ToolBounds("Killswitch"));
        Application.DoEvents();
        Check(store.Read().Killswitch && killswitch.Checked, "Activating Killswitch from the tools pill was ineffective.");
        open();
        restore("Killswitch");
        Check(killswitch.Available && killswitch.Checked, "Moving Killswitch lost its checked state.");
        killswitch.PerformClick();
        Application.DoEvents();
        Check(!store.Read().Killswitch, "The toolstrip did not restore the saved decorations.");
        foreach (string id in new[] { "Back", "Forward", "Home", "NewNote" }) move(strip.Items[id]);
        RightClickMenuItem(launcher);
        Check(!caption.ContextMenuStrip.Visible && launcher.Placement == ToolStripItemPlacement.Main &&
            !store.Change(s => s.PlaceTool(launcher.Name, true)).MenuTools.Contains(launcher.Name),
            "The permanent menu button exposed a move command or lost its place.");
        var picker = strip.Items[WorkingSet.PagePickerToolId];
        RightClickMenuItem(picker);
        Check(!caption.ContextMenuStrip.Visible && picker.Placement == ToolStripItemPlacement.Main &&
            picker.Bounds.Left == launcher.Bounds.Right && !store.Change(s => s.PlaceTool(picker.Name, true)).MenuTools.Contains(picker.Name),
            "The permanent page picker exposed a move command or lost its place.");
        open();
        Check(row.ToolBounds(launcher.Name).IsEmpty && store.Read().MenuTools.Count == 5 &&
            !row.LogoBounds.IsEmpty && row.LogoBounds.Right < row.ToolsPillBounds.Left,
            "Moving the optional tools lost the logo or duplicated the launcher in the pill.");
        foreach (string id in new[] { "NewNote", "Home", "Forward", "Back" }) { open(); restore(id); }
        open();
        restore("Settings");
        open();
        Check(gear.Available && note.Available && store.Read().MenuTools.Count == 0 && row.ToolsPillBounds == row.ToolBounds("NewTab") && row.HeaderBounds.Left == face.Left &&
            strip.MenuTabBounds.Width > trialWidth, "Returning the tools did not restore their widths and the one-button pill.");
        launcher.HideDropDown();
        strip.RemoveBookmark(page);
        strip.Host.Width = originalWidth;
        Console.WriteLine("PASS menu tool placement, notebook-height pill, Settings, New note, hit targets and both strip widths.");
    }

    private static void CheckToolVisibility(PageStrip strip)
    {
        var gear = strip.Items.OfType<StripMenuButton>().Single(item => item.AccessibleName == "MoreTabs options");
        var menu = Option(strip, "Toolbar buttons");
        var toggles = menu.DropDownItems.OfType<ToolStripMenuItem>().ToArray();
        Check(toggles.Select(i => i.Name).SequenceEqual(new[] { "Floaties", "Back", "Forward", "Home", "NewNote", "Dock", "Killswitch",
#if MORETABS_DEVELOPMENT
                "ExitPrototype"
#endif
            }) && toggles[0].Text == "Add Floatie" &&
            toggles.All(i => i.Checked), "Settings must offer each optional Tools button, all initially visible.");
        int fullWidth = strip.MenuTabBounds.Width;
        string key = strip.ActiveTabKey;
        foreach (var toggle in toggles.Reverse())
        {
            LeftClickItem(gear);
            menu.ShowDropDown();
            LeftClickItem(toggle);
            var visible = strip.Items.Cast<ToolStripItem>().TakeWhile(i => !(i is ToolStripSeparator)).Where(i => i.Available).ToArray();
            bool hidden = toggle.Text == "Add Floatie" ?
                !strip.Host.Captions.Controls.OfType<NotebookTabLabel>().SelectMany(l => l.Controls.OfType<FloatiePicker>()).Single().Visible :
                !((ToolStripItem)toggle.Tag).Available;
            Check(!toggle.Checked && hidden &&
                strip.MenuTabBounds == Rectangle.Union(visible.First().Bounds, visible.Last().Bounds) &&
                gear.Placement == ToolStripItemPlacement.Main, "Hiding " + toggle.Text + " left an incorrect Tools outline or checkmark.");
        }
        var bookmarks = strip.Items.OfType<BookmarkButton>().Single();
        Check(strip.MenuTabBounds.Contains(gear.Bounds) && strip.MenuTabBounds.Width < fullWidth &&
            bookmarks.Available && strip.ActiveTabKey == key,
            "Settings must remain visible when every optional tool is hidden.");
        var caption = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Text == "Tools");
        int textWidth = TextRenderer.MeasureText(caption.Text, caption.Font, Size.Empty, TextFormatFlags.SingleLine | TextFormatFlags.NoPadding).Width;
        Check(caption.Visible && caption.Width - caption.Padding.Horizontal >= textWidth,
            "The complete Tools label must fit when only its fixed buttons are visible.");
        int width = strip.Host.Width;
        strip.Host.Width = 170;
        LeftClickItem(gear);
        menu.ShowDropDown();
        LeftClickItem(toggles.Single(i => i.Text == "Back"));
        strip.OverflowButton.ShowDropDown();
        var overflow = strip.Items.OfType<ToolButton>().Where(t => t.Available && t.GetCurrentParent() == strip.OverflowButton.DropDown).ToArray();
        Check(overflow.All(t => t.Name == "Back") && bookmarks.Placement == ToolStripItemPlacement.Main && gear.Placement == ToolStripItemPlacement.Main,
            "The Tools overflow lost Settings or exposed a hidden tool.");
        strip.OverflowButton.HideDropDown();
        strip.Host.Width = width;
        foreach (var toggle in toggles.Where(i => !i.Checked)) toggle.PerformClick();
        Check(toggles.All(i => i.Checked) && strip.MenuTabBounds.Width == fullWidth && strip.ActiveTabKey == key,
            "Restoring the tools lost a button or changed the active tab.");
        Console.WriteLine("PASS individual Tools checkboxes, permanent MoreTabs launcher, tool overflow and recovery.");
    }

    private static void CheckTools(PageStrip strip, TestPages source)
    {
        var tools = strip.Items.OfType<ToolButton>().ToArray();
        Check(tools.Select(t => t.Name).SequenceEqual(new[] { "Back", "Forward", "Home", "NewNote", "Dock", "Killswitch",
#if MORETABS_DEVELOPMENT
                "ExitPrototype"
#endif
            }),
            "The Tools commands must follow bookmarks and settings.");
        var gear = strip.Items.OfType<StripMenuButton>().Single(item => item.AccessibleName == "MoreTabs options");
        var destinations = Option(strip, "Page destinations");
        var homePicker = destinations.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text.StartsWith("Home page"));
        var sectionPicker = destinations.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text.StartsWith("New note location"));
        var home = tools[2];
        var note = tools[3];
        string before = source.Current;
        var beforeTab = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
        var homeTab = strip.Items.OfType<PageTabButton>().Single(t => ((SavedTab)t.Tag).Page.Id == "b/grand");
        var atlasTab = strip.Items.OfType<PageTabButton>().Single(t => ((SavedTab)t.Tag).Page.Id == "a/1");
        int count = strip.TabCount, notes = source.NotesCreated;
        LeftClickItem(home);
        Check(homePicker.DropDown.Visible && source.Current == before, "First Home click must open the settings picker.");
        Check(PickerItem(homePicker, "b") is PickerRow, "Home must use the same notebook list as +.");
        var section = ExpandPickerItem(ExpandPickerItem(ExpandPickerItem(homePicker, "b"), "g"), "bs");
        Check(section is PickerRow && section.DropDown.Renderer == homePicker.DropDown.Renderer &&
            section.DropDown.Width <= HostChrome.Px(420, ((TabRenderer)section.DropDown.Renderer).Dpi) &&
            ((PickerRow)PickerItem(section, "b/grand")).PageDepth == 2,
            "Home must share the section and subpage layout with +.");
        LeftClickItem(PickerItem(section, "b/grand"));
        Check(source.Current == "b/grand" && homeTab.Checked && ((SavedTab)beforeTab.Tag).Page.Id == before && strip.TabCount == count,
            "Setting an already open page as Home must activate its existing tab and preserve the previous page.");
        LeftClickItem(gear);
        destinations.ShowDropDown();
        homePicker.ShowDropDown();
        section = ExpandPickerItem(ExpandPickerItem(homePicker, "a"), "as");
        LeftClickItem(PickerItem(section, "a/1"));
        Check(source.Current == "b/grand", "Configuring Home in Settings unexpectedly navigated.");
        LeftClickItem(home);
        Check(source.Current == "a/1" && atlasTab.Checked && strip.TabCount == count, "Home did not reuse its newly configured page's tab.");
        LeftClickItem(note);
        Check(source.LastNoteSection == null && source.NotesCreated == notes + 1 && strip.HasTabFocus(source.Current),
            "New note must default to Quick Notes and focus its new tab. Created " + (source.NotesCreated - notes) +
            ", section " + (source.LastNoteSection ?? "(default)") + ", active " + strip.IsSelected(source.Current) +
            ", focus " + strip.ContainsFocus + ", selected item " + String.Join(", ", strip.Items.Cast<ToolStripItem>().Where(i => i.Selected).Select(i => i.AccessibleName)) + ".");
        LeftClickItem(gear);
        destinations.ShowDropDown();
        sectionPicker.ShowDropDown();
        Check(PickerItem(sectionPicker, "b") is PickerRow, "New note location must use the same notebook list as +.");
        var group = ExpandPickerItem(ExpandPickerItem(sectionPicker, "b"), "g");
        var target = PickerItem(group, "bs");
        Check(target is PickerRow && !target.HasDropDownItems && group.DropDown.Renderer == sectionPicker.DropDown.Renderer &&
            group.DropDown.Width == sectionPicker.DropDown.Width && target.Height == group.Height,
            "The new note destination picker must show the shared section row and stop at that section.");
        LeftClickItem(target);
        Check(source.NotesCreated == notes + 1 && sectionPicker.Text.Contains("Workshop / Plans && specs / Sketches"),
            "Choosing a section must only change the destination setting.");
        LeftClickItem(note);
        Check(source.LastNoteSection == "bs" && source.NotesCreated == notes + 2 && strip.TabCount == count + 2 &&
            strip.HasTabFocus(source.Current), "New note did not use the selected section and focus its own tab.");
        source.LocationUnavailable = true;
        LeftClickItem(note);
        source.LocationUnavailable = false;
        Check(source.NotesCreated == notes + 2 && strip.TabCount == count + 2,
            "An unavailable chosen section must not create a page or tab elsewhere.");
        LeftClickItem(ClickPicker(strip).DropDownItems.Cast<ToolStripItem>().Single(i => i.Text == "New Quick Note"));
        Check(source.LastNoteSection == null && source.NotesCreated == notes + 3, "The explicit Quick Note command lost its destination.");
        LeftClickItem(gear);
        destinations.ShowDropDown();
        sectionPicker.ShowDropDown();
        LeftClickItem(sectionPicker.DropDownItems.OfType<ToolStripMenuItem>().Single(i => i.Text == "Use default Quick Notes"));
        LeftClickItem(note);
        Check(source.LastNoteSection == null && source.NotesCreated == notes + 4, "Resetting the destination must restore Quick Notes.");
        Console.WriteLine("PASS Tools, first-use Home, configured Home, section-only note picker, creation, failure and reset.");
    }

    private static void CheckVerticalTabs()
    {
        foreach (var surface in new[] { Color.FromArgb(250,250,250), Color.FromArgb(42,38,36), Color.FromArgb(0x52,0x4f,0x4c) })
        {
            int rgb = ColorTranslator.ToWin32(surface);
            Color measured;
            Check(HostChrome.NavigationSurface(new List<int> { rgb, rgb, 0x3254ab, rgb, 0x1146ff }, out measured) &&
                measured.ToArgb() == surface.ToArgb(), "Navigation background lost its Office theme or picked an icon.");
        }
        Color unknown;
        Check(!HostChrome.NavigationSurface(new List<int>(), out unknown) &&
            !HostChrome.NavigationSurface(new List<int> { 0xffffff, 0xff0000, 0x00ff00, 0x0000ff, 0x000000 }, out unknown),
            "An obscured or ambiguous navigation header produced a theme.");
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(800, 500) })
        using (var ribbon = new Panel { Bounds = new Rectangle(0, 0, 800, 80) })
        using (var body = new Panel { Bounds = new Rectangle(0, 80, 800, 420) })
        using (var row = new Panel { Dock = DockStyle.Top, Height = 36 })
        using (var books = new Panel { Bounds = new Rectangle(0, 36, 124, 384) })
        using (var pages = new Panel { Bounds = new Rectangle(124, 12, 120, 408) })
        using (var editor = new Panel { Bounds = new Rectangle(244, 12, 556, 408) })
        {
            frame.Controls.AddRange(new Control[] { ribbon, body });
            body.Controls.AddRange(new Control[] { books, pages, editor, row });
            row.SendToBack();
            frame.Show();
            var original = body.Bounds;
            using (var layout = new NativeLayout(frame.Handle, body.Handle, ribbon.Handle, row.Handle, editor.Handle))
            using (var strip = new PageStrip(frame.Handle, null, delegate {}, e => { throw e; }))
            {
                foreach (bool bottom in new[] { false, true })
                {
                    Rectangle slot = layout.Reserve(false, bottom);
                    strip.Attach(slot, layout);
                    layout.CheckHitTargets(strip.Host.Handle, slot);
                    Check(layout.NavigationHeader == row.Handle, "Vertical tabs lost the notebook header behind the overlapping panes.");
                    Check(layout.VerticalTabs && layout.StillReserved(slot) && slot.Width == original.Width &&
                        body.Height + slot.Height == original.Height && (bottom ? body.Bottom == slot.Top : body.Top == slot.Bottom),
                        "Vertical layout failed to reserve the strip outside the editor and notebook panes.");
                    foreach (var pane in new[] { books, pages, editor })
                        Check(body.GetChildAtPoint(new Point(pane.Left + pane.Width / 2, 70)) == pane,
                            "A vertical notebook pane or the page editor lost its click target.");
                }
                var vertical = editor.Bounds;
                row.Dock = DockStyle.None;
                row.Bounds = new Rectangle(218, 0, body.Width - 218, 36);
                books.Bounds = new Rectangle(0, 0, 218, body.Height);
                pages.Hide();
                editor.Bounds = new Rectangle(218, row.Bottom, row.Width, body.Height - row.Height);
                strip.Attach(layout.Reserve(), layout);
                layout.CheckHitTargets(strip.Host.Handle, strip.Host.StripBounds);
                Check(!layout.VerticalTabs && layout.NavigationHeader == row.Handle && layout.PinnedNavigationPane == books.Handle &&
                    layout.LandmarkBounds.Left == 218,
                    "A horizontal tab row beside a pinned notebook pane was misidentified as a vertical editor.");
                using (var blocker = new Panel { Bounds = row.Bounds })
                {
                    body.Controls.Add(blocker);
                    blocker.BringToFront();
                    Check(layout.Reserve(true).IsEmpty, "An unrelated pane covering the shortened tab row was accepted as navigation.");
                }
                row.Dock = DockStyle.Top;
                books.Bounds = new Rectangle(0, 36, 124, 384);
                pages.Show();
                editor.Top = row.Height;
                row.BringToFront();
                strip.Attach(layout.Reserve(), layout);
                Check(!layout.VerticalTabs && layout.AtBottom && layout.NavigationHeader == row.Handle,
                    "Switching to horizontal tabs lost the dock or the native navigation row.");
                // This fixture is off-screen. Seed the last horizontal reading before hiding its header.
                var chrome = layout.Appearance();
                CheckAppearanceNotification(layout);
                var previousColor = chrome.HighContrast ? SystemColors.Window : Color.FromArgb(0x52, 0x4f, 0x4c);
                chrome.Surface = previousColor;
                chrome.Measured = true;
                row.Hide();
                books.Hide();
                pages.Hide();
                editor.Bounds = new Rectangle(0, 0, body.Width, body.Height);
                strip.Attach(layout.Reserve(false, false), layout);
                Check(layout.VerticalTabs && layout.StillReserved(strip.Host.Bounds), "A collapsed sidebar or hidden row prevented attachment.");
                Check(layout.NavigationHeader == IntPtr.Zero && strip.BackColor.ToArgb() == previousColor.ToArgb(),
                    "With its header hidden, the vertical strip lost the last navigation color.");
                using (var cover = new Panel { Dock = DockStyle.Fill })
                {
                    body.Controls.Add(cover);
                    cover.BringToFront();
                    Check(layout.Reserve(true).IsEmpty, "A covered vertical editor was accepted.");
                }
                strip.PauseForDialog();
                layout.ReleaseForDialog();
                Check(body.Bounds == original, "Pausing vertical tabs left a gap.");
                row.Show();
                row.SendToBack();
                books.Show();
                pages.Show();
                editor.Bounds = vertical;
                strip.Attach(layout.Reserve(), layout);
                Check(layout.VerticalTabs, "The vertical layout did not resume after releasing the strip.");
            }
            Check(body.Bounds == original, "Closing vertical tabs did not restore the document.");
        }
        Console.WriteLine("PASS vertical tabs with overlapping navigation, expanded and collapsed panes, both docks, orientation changes and cleanup.");
    }

    private static void CheckAppearanceNotification(NativeLayout layout)
    {
        // The synthetic navigation window is offscreen. A new reading returns to the fallback surface.
        var chrome = layout.Appearance(true);
        Color fallback = chrome.Surface;
        Color sentinel = Color.FromArgb(fallback.R ^ 255, fallback.G ^ 255, fallback.B ^ 255);
        using (var activity = new NativeEditorActivity(layout, delegate {}, delegate {}))
        {
            Check(NativeLayout.GetParent(activity.Handle) == IntPtr.Zero,
                "The appearance receiver must be a top-level window to receive the system theme broadcast.");
            foreach (int message in new[] { 0x031A, 0x001A }) // WM_THEMECHANGED, WM_SETTINGCHANGE
            {
                chrome.Measured = false;
                chrome.Surface = sentinel;
                Check(layout.Appearance().Surface.ToArgb() == sentinel.ToArgb(), "The pre-notification measurement was not cached.");
                SendMessage(activity.Handle, message, IntPtr.Zero, IntPtr.Zero);
                Check(layout.Appearance().Surface.ToArgb() == fallback.ToArgb(), "A Windows appearance notification did not expire the cached measurement.");
            }
        }
    }

    [System.Runtime.InteropServices.DllImport("user32.dll")]
    internal static extern IntPtr SendMessage(IntPtr window, int message, IntPtr wParam, IntPtr lParam);

    internal static void RightClickMenuItem(ToolStripItem item, Point? localPoint = null)
    {
        var menu = item.Owner;
        var hit = localPoint ?? new Point(item.Width / 2, item.Height / 2);
        int x = item.Bounds.Left + hit.X, y = item.Bounds.Top + hit.Y;
        Check(menu.GetItemAt(x, y) == item, "The mouse must hit the intended menu row.");
        var point = (IntPtr)((y << 16) | x);
        SendMessage(menu.Handle, 0x0200, IntPtr.Zero, point);
        SendMessage(menu.Handle, 0x0204, (IntPtr)2, point);
        SendMessage(menu.Handle, 0x0205, IntPtr.Zero, point);
    }

    private static void CheckSettingsPath(PageActionMenu menu, MenuToolsRow row, ToolStripDropDown settings)
    {
        var original = menu.Location;
        var work = Screen.FromControl(menu).WorkingArea;
        foreach (var origin in new[] { work.Location, new Point(work.Right - menu.Width, work.Bottom - menu.Height) })
        {
            var escape = Message.Create(settings.Handle, 0x0100, (IntPtr)Keys.Escape, IntPtr.Zero);
            settings.PreProcessMessage(ref escape);
            menu.Location = origin;
            var cell = row.ToolBounds("Settings");
            ClickInlineTarget(row, cell);
            Application.DoEvents();
            var gear = menu.PointToScreen(new Point(row.Bounds.Left + cell.Left + cell.Width / 2,
                row.Bounds.Top + cell.Top + cell.Height / 2));
            bool right = settings.Left == menu.Right - 1;
            Check((right || settings.Right == menu.Left + 1) && gear.Y >= settings.Top && gear.Y < settings.Bottom &&
                work.Contains(settings.Bounds), "Settings must meet the gear row on the available side of the menu: " +
                settings.Bounds + " beside " + menu.Bounds + " at " + gear + ".");
            int end = right ? settings.Left + 8 : settings.Right - 8;
            for (int step = 0; step <= 16; step++)
            {
                var point = new Point(gear.X + (end - gear.X) * step / 16, gear.Y);
                var target = settings.Bounds.Contains(point) ? settings : (ToolStripDropDown)menu;
                var hit = NativeLayout.RootOf(NativeEditorActivity.WindowFromPoint(point));
                Check(hit == menu.Handle || hit == settings.Handle, "The path from the gear to Settings crossed another window.");
                var local = target.PointToClient(point);
                SendMessage(target.Handle, 0x0200, IntPtr.Zero, (IntPtr)((local.Y << 16) | (local.X & 0xffff)));
                Application.DoEvents();
            }
            Check(menu.Visible && settings.Visible, "Crossing from the gear into Settings dismissed a menu.");
        }
        menu.Location = original;
        Console.WriteLine("PASS Settings stays beside the gear and reachable by mouse at opposite screen edges.");
    }

    internal static void ClickPlacedTool(PageStrip strip, ToolStripItem tool)
    {
        if (tool.Available) { tool.PerformClick(); return; }
        var launcher = strip.Items.OfType<BookmarkButton>().Single();
        launcher.ShowDropDown();
        var row = (MenuToolsRow)launcher.DropDown.Items[0];
        ClickInlineTarget(row, row.ToolBounds(tool.Name));
    }

    internal static void ClickInlineTarget(ToolStripItem tab, Rectangle hit, bool releaseOnIcon = true)
    {
        var parent = tab.GetCurrentParent();
        int x = tab.Bounds.Left + hit.Left + hit.Width / 2;
        int y = tab.Bounds.Top + hit.Top + hit.Height / 2;
        Check(!hit.IsEmpty && parent.GetItemAt(x, y) == tab, "The inline control does not hit the intended item.");
        SendMessage(parent.Handle, 0x0201, (IntPtr)1, (IntPtr)((y << 16) | x));
        if (!releaseOnIcon) x = hit.Left > 0 ? tab.Bounds.Left + hit.Left - 1 : tab.Bounds.Left + hit.Right;
        SendMessage(parent.Handle, 0x0202, IntPtr.Zero, (IntPtr)((y << 16) | x));
    }

    private static void CheckCloseNavigation()
    {
        var store = new SessionStore(null);
        store.Change(s => { string key; return s.KeepTab(new SavedPage("unvisited", "Restored tab", ""), out key); });
        var pages = new TestPages();
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual, Location = new Point(-16000, -16000) })
        using (var strip = new PageStrip(frame.Handle, pages, delegate {}, e => { throw e; }, store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0, 0, 1100, HostChrome.StripHeight(96)));
            strip.RestoreOrSeed();
            Check(strip.TabCount == 1 && strip.ActiveTabKey == null, "A loading editor must not create a phantom page tab.");
            pages.Navigate("native/start");
            strip.RefreshActive();
            Check(strip.TabCount == 2 && strip.IsSelected("native/start"), "The editor's first confirmed page needs a selected tab.");
            Func<string, SavedTab> tab = id => store.Read().Tabs.Single(t => t.Page.Id == id);
            Action<string> open = id => strip.OpenSaved(new SavedPage(id, "Dashboard", ""), newTab: true);
            Action<string> expect = id => Check(pages.Current == id && strip.IsSelected(id), "Expected the editor and selected tab to return to " + id);
            pages.DuringNavigation = strip.RefreshActive;
            open("a/1"); open("a/2"); open("b/1"); open("a/3");
            strip.OpenSaved(tab("a/1").Page, tab("a/1"));
            strip.OpenSaved(tab("b/1").Page, tab("b/1"));
            strip.CloseTab(tab("a/2")); expect("b/1");
            strip.CloseTab(tab("b/1")); expect("a/1"); // The adjacent tab was a/3.
            strip.CloseTab(tab("a/1")); expect("a/3");
            strip.CloseTab(tab("a/3"));
            Check(strip.TabCount == 2 && strip.IsSelected("native/start") && pages.Current == "native/start",
                "A never-visited restored tab displaced the OneNote page the user came from.");
            strip.CloseTab(tab("unvisited"));
            open("a/3"); strip.CloseTab(tab("a/3"));
            Check(strip.TabCount == 1 && strip.IsSelected("native/start") && pages.Current == "native/start",
                "Closing the new tab should return to the ordinary tab for the initial page.");
            strip.CloseTab(tab("native/start"));
            Check(strip.TabCount == 1 && strip.IsSelected("native/start"), "A direct close removed the last open tab.");
            open("a/1"); open("a/2"); open("b/1");
            pages.DelayNextNavigation = true;
            strip.CloseTab(tab("b/1"));
            Check(pages.PendingPage == "a/2" && pages.Current == "b/1", "The previous tab should be loading.");
            strip.CloseTab(tab("a/2")); expect("a/1");
            pages.Navigate("a/2");
            strip.RefreshActive();
            expect("a/1");
            Check(strip.TabCount == 2 && store.Read().Tabs.Any(t => t.Page.Id == "a/1"), "A late page arrival corrupted the surviving tab.");
            open("a/2"); open("b/1");
            pages.FailNextNavigation = true;
            strip.CloseTab(tab("b/1")); expect("a/1");
            Check(strip.TabCount == 3, "An unavailable previous page should keep its tab for retry.");
            pages.Navigate("a/2"); strip.RefreshActive();
            expect("a/2");
            strip.CloseTab(tab("a/2")); expect("a/1");
        }
        Console.WriteLine("PASS closing tabs restores actual visit order, skips background closes, restores the native page and handles delayed OneNote navigation.");
    }

    private static void CheckCloseIcons(PageStrip strip, TestPages source)
    {
        int count = strip.TabCount;
        string selected = strip.ActiveTabKey, page = source.Current;
        var pinned = strip.Items.OfType<PageTabButton>().First(t => !t.Checked && ((SavedTab)t.Tag).Pinned && t.Available);
        ClickInlineTarget(pinned, pinned.CloseBounds, false);
        Check(strip.TabCount == count && strip.ActiveTabKey == selected, "Dragging off the close icon activated or closed its tab.");
        ClickInlineTarget(pinned, pinned.CloseBounds);
        Check(!strip.Items.Contains(pinned) && strip.TabCount == count - 1 && strip.ActiveTabKey == selected && source.Current == page,
            "Closing an inactive pin must preserve the selected tab and editor page.");

        strip.Host.Width = 245;
        strip.MoreTabs.ShowDropDown();
        var hidden = strip.MoreTabs.DropDownItems.OfType<PageTabButton>().First();
        string hiddenKey = ((SavedTab)hidden.Tag).Key;
        ClickInlineTarget(hidden, hidden.CloseBounds);
        Check(!strip.Items.OfType<PageTabButton>().Any(t => ((SavedTab)t.Tag).Key == hiddenKey) &&
            strip.TabCount == count - 2 && strip.ActiveTabKey == selected && source.Current == page,
            "Closing an overflow tab switched pages or failed to remove it.");
        strip.Host.Width = 850;
        var active = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
        ClickInlineTarget(active, active.CloseBounds);
        Check(!strip.Items.Contains(active) && strip.TabCount == count - 3 && source.Current != page && strip.IsSelected(source.Current),
            "Closing the active tab failed to display a surviving tab's page.");
        while (strip.TabCount > 1)
        {
            var remaining = strip.Items.OfType<PageTabButton>().First();
            strip.FocusPageTabs(IntPtr.Zero);
            remaining.Select();
            int before = strip.TabCount;
            PressStripKey(strip, Keys.Delete);
            Check(!strip.Items.Contains(remaining) && strip.TabCount == before - 1, "Delete did not close exactly the focused tab.");
        }
        var last = strip.Items.OfType<PageTabButton>().Single();
        Option(strip, "Tab layout", "Show start screen when all tabs are closed").PerformClick();
        strip.FocusPageTabs(IntPtr.Zero);
        last.Select();
        PressStripKey(strip, Keys.Delete);
        Check(last.Checked && !last.CanClose && strip.TabCount == 1 && strip.IsSelected(source.Current), "Delete must preserve the last active tab.");
        Console.WriteLine("PASS close icons on active, inactive, pinned and overflow tabs, cancel by dragging off, and keyboard close.");
    }

    [System.Runtime.InteropServices.DllImport("user32.dll")] private static extern void NotifyWinEvent(uint kind, IntPtr window, int obj, int child);
    [System.Runtime.InteropServices.DllImport("user32.dll")]
    private static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int width, int height, uint flags);
    internal static void CheckReattachedTabRow(PageStrip strip, NativeLayout layout)
    {
        var expected = strip.Bounds;
        var tab = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
        var center = new Point(tab.Bounds.Left + tab.Width / 2, tab.Bounds.Top + tab.Height / 2);
        Action<string> checkRow = delegate(string stage)
        {
            var hostPoint = new Point(expected.Left + center.X, expected.Top + center.Y);
            Check(expected.Contains(hostPoint) && NativeLayout.Bounds(strip.Handle, strip.Host.Handle) == expected &&
                strip.Host.GetChildAtPoint(hostPoint, GetChildAtPointSkip.Invisible | GetChildAtPointSkip.Disabled) == strip &&
                strip.GetItemAt(center) == tab, "Restored page tab lost its native hit target " + stage + ".");
            using (var row = new Bitmap(strip.Host.Width, strip.Host.Height))
            {
                strip.Host.DrawToBitmap(row, strip.Host.ClientRectangle);
                int stripeY = strip.AtBottom ? tab.Bounds.Bottom - 2 : tab.Bounds.Top + 1;
                Check(row.GetPixel(hostPoint.X, expected.Top + stripeY).ToArgb() == ((TabRenderer)strip.Renderer).MarkerFor(tab).ToArgb(),
                    "Restored page tab did not paint its section stripe " + stage + ".");
            }
        };
        checkRow("on the new frame");
        // Apply the native redraw and positioning operations used by the resize fixture to the
        // tab HWND itself. Sibling toolbox and caption HWNDs stay intact throughout this cycle.
        SendMessage(strip.Handle, 0x000B, IntPtr.Zero, IntPtr.Zero); // WM_SETREDRAW(FALSE)
        strip.Attach(layout.Reserve(true), layout);
        checkRow("after native redraw suppression");
        Check(SetWindowPos(strip.Handle, IntPtr.Zero, 0, 0, 0, 0, 0x0094), "Could not hide and zero the fixture tab row.");
        strip.Attach(layout.Reserve(true), layout);
        checkRow("after a native hide and resize");
        Console.WriteLine("PASS reopened editor restores visible, clickable page tabs after native child redraw and size changes.");
    }
    private static void CheckLiveResize(bool bottom)
    {
        using (var frame = new Form { ShowInTaskbar = false, StartPosition = FormStartPosition.Manual,
            Location = new Point(-16000, -16000), ClientSize = new Size(720, 440) })
        using (var ribbon = new Panel { Bounds = new Rectangle(8, 0, 704, 80) })
        using (var body = new Panel { Bounds = new Rectangle(0, 80, 720, 360) })
        using (var row = new Panel { Bounds = new Rectangle(0, 0, 720, 32) })
        using (var drag = new System.Windows.Forms.Timer { Interval = 325 })
        {
            frame.Controls.Add(ribbon);
            frame.Controls.Add(body);
            body.Controls.Add(row);
            frame.Show();
            var source = new TestPages();
            source.Navigate("a/1");
            using (var shadow = new RibbonShadowFixture(frame.Handle, new Rectangle(0, ribbon.Bottom, 720, 6)))
            using (var layout = new NativeLayout(frame.Handle, body.Handle, ribbon.Handle, row.Handle))
            using (var strip = new PageStrip(frame.Handle, source, delegate {}, e => { throw e; }))
            {
                strip.Attach(layout.Reserve(false, bottom), layout);
                strip.RestoreOrSeed();
                string active = strip.ActiveTabKey;
                bool hidden = false;
                strip.Host.VisibleChanged += delegate { if (!strip.Host.Visible) hidden = true; };
                Exception failure = null;
                var sizes = new[] { new Size(650, 440), new Size(650, 360), new Size(790, 475) };
                int step = 0;
                drag.Tick += delegate
                {
                    try
                    {
                        if (step > 0)
                        {
                            var slot = strip.Host.StripBounds;
                            Check(!hidden && strip.Host.Visible && strip.AtBottom == bottom && strip.ActiveTabKey == active &&
                                (bottom ? slot.Bottom == frame.ClientSize.Height && slot.Top == body.Bottom &&
                                    slot.Left == ribbon.Left && slot.Right == ribbon.Right :
                                    slot.Top == ribbon.Bottom && slot.Bottom == body.Top && slot.Width == body.Width),
                                "The strip disappeared, changed docks or lost its reservation during resize step " + step + ".");
                            if (body.Visible) layout.CheckHitTargets(strip.Host.Handle, slot);
                            if (bottom)
                            {
                                var tools = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(label => label.Text == "Tools");
                                Check(strip.Host.Left == 0 && strip.Host.Right == frame.ClientSize.Width &&
                                    NativeLayout.Bounds(tools.Handle, frame.Handle).Left == layout.RibbonFaceBounds.Left &&
                                    NativeLayout.Bounds(strip.Handle, frame.Handle).Right == layout.RibbonFaceBounds.Right,
                                    "Resize left a gutter unpainted or moved the controls off the ribbon edges.");
                            }
                        }
                        if (step == 0) NotifyWinEvent(10, frame.Handle, 0, 0);
                        if (step < sizes.Length)
                        {
                            frame.ClientSize = sizes[step];
                            ribbon.Width = frame.ClientSize.Width - 16;
                            body.Bounds = new Rectangle(0, ribbon.Bottom, frame.ClientSize.Width, frame.ClientSize.Height - ribbon.Bottom);
                            body.BringToFront();
                            body.Visible = step != 1;
                            // The navigation child can trail the new document width until after the mouse is released.
                            row.Width = body.Width - 30;
                            // Office can batch these operations on the foreign strip as well as its own children.
                            var prior = NativeLayout.Bounds(strip.Host.Handle, frame.Handle);
                            SendMessage(strip.Host.Handle, 0x000B, IntPtr.Zero, IntPtr.Zero);
                            if (!SetWindowPos(strip.Host.Handle, IntPtr.Zero, 0, 0, 0, 0, 0x0094) ||
                                NativeLayout.Bounds(strip.Host.Handle, frame.Handle) != prior || !strip.Host.Visible)
                                throw new InvalidOperationException("The native resize batch hid or zeroed the docked HWND.");
                        }
                        else if (step == sizes.Length)
                        {
                            row.Width = body.Width;
                            NotifyWinEvent(11, frame.Handle, 0, 0);
                            SendMessage(strip.Host.Handle, 0x000B, new IntPtr(1), IntPtr.Zero);
                        }
                        else
                        {
                            Check(layout.StillReserved(strip.Host.StripBounds), "The settled resize failed normal editor validation.");
                            drag.Stop();
                            Application.ExitThread();
                        }
                        step++;
                    }
                    catch (Exception e) { failure = e; drag.Stop(); Application.ExitThread(); }
                };
                drag.Start();
                Program.RunInteractive(layout, strip, null);
                if (failure != null) throw failure;
                Check(step == sizes.Length + 2, "The resident resize test ended early.");
            }
        }
        Console.WriteLine("PASS " + (bottom ? "bottom" : "top") + " strip continuously visible through horizontal, vertical and diagonal resize.");
    }

    private static Rectangle CheckDocking(Form frame, Panel document, NativeLayout layout, PageStrip strip)
    {
        string selected = strip.ActiveTabKey;
        var arrow = strip.MoveButton;
        var top = strip.Host.Bounds;
        using (var pane = new Panel { Bounds = Rectangle.FromLTRB(top.Right, top.Top, frame.ClientSize.Width, frame.ClientSize.Height) })
        {
            frame.Controls.Add(pane);
            ClickPlacedTool(strip, arrow);
            Application.DoEvents();
            Check(!strip.AtBottom && layout.StillReserved(top), "Bottom docking would have covered a pane beside the document.");
            pane.Hide();
            CheckToolsPickerLocation(strip);
            ClickPlacedTool(strip, arrow);
            Application.DoEvents();
            Check(strip.AtBottom && strip.Host.Right == layout.RibbonBounds.Right && layout.DocumentBounds.Right == top.Right,
                "A ribbon wider than the document lost its free right edge.");
            CheckToolsPickerLocation(strip);
            ClickPlacedTool(strip, arrow);
            Application.DoEvents();
            Check(strip.Host.Bounds == top, "Returning to the top changed the document-width strip.");
        }
        var full = Rectangle.FromLTRB(0, layout.RibbonBounds.Bottom, frame.ClientSize.Width, frame.ClientSize.Height);
        document.Bounds = full;
        strip.Attach(layout.Reserve(), layout);
        using (var footer = new Panel { Dock = DockStyle.Bottom, Height = 16 })
        using (var sibling = new Panel { Bounds = new Rectangle(50, full.Bottom - 16, 70, 16) })
        {
            document.Controls.Add(footer);
            frame.Controls.Add(sibling);
            sibling.BringToFront();
            ClickPlacedTool(strip, arrow);
            Application.DoEvents();
            Check(!strip.AtBottom && layout.StillReserved(strip.Host.Bounds), "Moving would have covered a frame control.");
            sibling.Hide();
            ClickPlacedTool(strip, arrow);
            Application.DoEvents();
            var bottom = strip.Host.StripBounds;
            Check(strip.AtBottom && arrow.ToolTipText == "Move tabs to top" && strip.DefaultDropDownDirection == ToolStripDropDownDirection.AboveRight &&
                layout.StillReserved(bottom) && bottom == layout.Reserve() && bottom.Bottom == frame.ClientSize.Height &&
                bottom.Width == frame.ClientSize.Width && NativeLayout.Bounds(footer.Handle, frame.Handle).Bottom == bottom.Top,
                "Bottom docking did not reserve a stable full-width slot below the native footer.");
            layout.CheckHitTargets(strip.Host.Handle, bottom);
            AppearanceTests.Controlled(strip, layout, bottom);
            // Exercise strip overflow after the user moves the compact defaults back onto the strip.
            var launcher = strip.Items.OfType<BookmarkButton>().Single();
            var menu = (PageActionMenu)launcher.DropDown;
            foreach (string id in new[] { "NewNote", "Dock", "Killswitch" })
            {
                launcher.ShowDropDown();
                var row = (MenuToolsRow)menu.Items[0];
                var hit = row.ToolBounds(id);
                RightClickMenuItem(row, new Point(hit.Left + hit.Width / 2, hit.Top + hit.Height / 2));
                LeftClickItem(menu.BookmarkContextMenu.Items.Cast<ToolStripItem>().Single(i => i.Text == "Move back to toolstrip"));
                launcher.HideDropDown();
            }
            // Leave room for one full caption while exercising compact overflow at this dock edge.
            var selectedGroup = strip.Items.OfType<PageTabButton>().Single(t => t.Checked).Group;
            strip.Host.Width = 245 + Math.Max(0, selectedGroup.MinimumTabSpan(layout.Dpi) - HostChrome.Px(48, layout.Dpi));
            Check(strip.MoreTabs.Available && (strip.MoreTabs.DropDownDirection == ToolStripDropDownDirection.AboveRight ||
                strip.MoreTabs.DropDownDirection == ToolStripDropDownDirection.AboveLeft) && strip.OverflowButton.Visible &&
                arrow.Placement == ToolStripItemPlacement.Overflow && strip.Right == strip.Host.DisplayRectangle.Right,
                "A narrow row must make the dock command available in overflow.");
            var visible = strip.Items.OfType<PageTabButton>().Where(t => t.Available && t.Placement == ToolStripItemPlacement.Main).ToArray();
            var toolsLabel = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Single(l => l.Text == "Tools" && l.Notebook == null);
            Check(toolsLabel.Visible && toolsLabel.Right == strip.MenuTabBounds.Right + 2 * HostChrome.Px(1, layout.Dpi) &&
                strip.Items.OfType<ToolButton>().All(t => t.Placement == ToolStripItemPlacement.Overflow),
                "A narrow window must keep the Tools caption aligned and its commands available in overflow.");
            var headers = strip.Host.Captions.Controls.OfType<NotebookTabLabel>().Where(l => l.Visible && l != toolsLabel).ToArray();
            AppearanceTests.CheckGroupDividers(strip, headers.Length);
            Check(visible.Any(t => t.Checked) && visible.All(t => headers.Contains(t.Group) && t.Group.Left <= t.Bounds.Left + TabRenderer.CornerRadius(t.Dpi) && t.Group.Right >= t.Bounds.Right) &&
                headers.All(h => visible.Any(t => t.Group == h)), "Overflow separated the active page from its notebook label: " +
                    String.Join(", ", strip.Items.Cast<ToolStripItem>().Where(i => i.Available).Select(i => i.Text + "@" + i.Bounds.Left + "+" + i.Width)) +
                    "; strip width " + strip.DisplayRectangle.Width + ", active " + strip.ActiveTabKey);
            foreach (var group in visible.GroupBy(t => t.Group))
            {
                int pad = group.Key.GroupFill.IsEmpty ? 0 : 2 * HostChrome.Px(1, layout.Dpi);
                Check((group.Key.CollapseButton == null ? group.First().Bounds.Left : group.Key.CollapseButton.Bounds.Left)
                        + strip.Left - group.Key.Buttons.Right == 2 * HostChrome.Px(1, layout.Dpi) &&
                    group.Key.Buttons.Left == strip.Left + group.Key.Left && group.Key.Right - group.Last().Bounds.Right == pad,
                    "A partially visible group must keep its padding around the tabs still on the strip.");
            }
            frame.ClientSize = new Size(frame.ClientSize.Width + 32, frame.ClientSize.Height + 48);
            full = Rectangle.FromLTRB(0, layout.RibbonBounds.Bottom, frame.ClientSize.Width, frame.ClientSize.Height);
            document.Bounds = full;
            var ribbon = Rectangle.FromLTRB(11, 0, full.Right - 23, full.Top);
            NativeLayout.Move(layout.Ribbon, ribbon);
            bottom = layout.Reserve();
            strip.Attach(bottom, layout);
            Check(layout.StillReserved(bottom) && bottom.Bottom == full.Bottom && bottom.Left == ribbon.Left && bottom.Right == ribbon.Right,
                "The bottom strip did not follow both inset ribbon edges after resize.");
            CheckBottomGutters(frame, layout, strip, bottom);
            ribbon.X += 4;
            NativeLayout.Move(layout.Ribbon, ribbon);
            Check(!layout.StillReserved(bottom), "A ribbon-only move left the old reservation valid.");
            bottom = layout.Reserve();
            strip.Attach(bottom, layout);
            layout.CheckHitTargets(strip.Host.Handle, bottom);
            Check(bottom.Left == ribbon.Left && bottom.Right == ribbon.Right && layout.DocumentBounds.Width == full.Width,
                "Following a shifted ribbon changed the document width.");
            strip.PauseForDialog();
            layout.ReleaseForDialog();
            Check(layout.DocumentBounds == full && !strip.Host.Visible, "Pausing left a bottom gap.");
            strip.Attach(layout.Reserve(), layout);
            Check(strip.AtBottom && layout.StillReserved(bottom), "Resuming did not restore bottom placement.");
            ClickPlacedTool(strip, arrow);
            Application.DoEvents();
            Check(!strip.AtBottom && arrow.ToolTipText == "Move tabs to bottom" && layout.StillReserved(strip.Host.Bounds) &&
                strip.Host.Top == full.Top && strip.Host.Left == full.Left && strip.Host.Right == full.Right &&
                layout.DocumentBounds.Bottom == full.Bottom && strip.ActiveTabKey == selected,
                "The up arrow did not restore top placement and the selected tab.");
            ClickPlacedTool(strip, arrow);
            Application.DoEvents();
            strip.PauseForDialog();
            layout.Dispose();
            Check(layout.DocumentBounds == full, "Closing MoreTabs at the bottom left a gap.");
            strip.Attach(layout.Reserve(false, false), layout);
        }
        Console.WriteLine("PASS ribbon-aligned bottom docking, inset and wider ribbons, occupied side pane, native footer, resize and top round trip.");
        return full;
    }

    private static void CheckBottomGutters(Form frame, NativeLayout layout, PageStrip strip, Rectangle slot)
    {
        var host = strip.Host;
        var tools = host.Captions.Controls.OfType<NotebookTabLabel>().Single(label => label.Text == "Tools");
        Check(host.Left == 0 && host.Right == frame.ClientSize.Width && host.Padding.Left > 0 &&
            host.Padding.Right > 0 && host.Padding.Left != host.Padding.Right, "Expected two unequal bottom gutters.");
        foreach (int x in new[] { 0, host.Width - 1 })
        {
            var point = host.PointToScreen(new Point(x, host.Height / 2));
            var screenPoint = (IntPtr)((point.Y << 16) | (point.X & 0xffff));
            Check(SendMessage(host.Handle, 0x0084, IntPtr.Zero, screenPoint) == (IntPtr)(-1),
                "A decorative gutter claimed a pointer hit.");
        }
        foreach (Color surface in new[] { Color.FromArgb(17, 12, 8), Color.FromArgb(82, 79, 76), Color.WhiteSmoke, SystemColors.Window })
        {
            strip.ApplyAppearance(new HostChrome { Dpi = layout.Dpi, Surface = surface, Inset = 25, HighContrast = surface.IsSystemColor });
            Check(NativeLayout.Bounds(tools.Handle, frame.Handle).Left == slot.Left &&
                NativeLayout.Bounds(strip.Handle, frame.Handle).Right == slot.Right, "A theme switch moved the bottom controls.");
            using (var image = new Bitmap(host.Width, host.Height))
            {
                host.DrawToBitmap(image, host.ClientRectangle);
                int rgb = image.GetPixel(image.Width / 2, 0).ToArgb();
                Check(rgb == surface.ToArgb(), "The bottom padding lost the current theme.");
                for (int y = 0; y < image.Height; y++)
                {
                    for (int x = 0; x < host.Padding.Left; x++)
                        Check(image.GetPixel(x, y).ToArgb() == rgb, "Left gutter does not match the strip.");
                    for (int x = image.Width - host.Padding.Right; x < image.Width; x++)
                        Check(image.GetPixel(x, y).ToArgb() == rgb, "Right gutter does not match the strip.");
                }
            }
        }
        using (var left = new Panel { Bounds = new Rectangle(0, slot.Top, 4, slot.Height) })
        using (var right = new Panel { Bounds = new Rectangle(frame.ClientSize.Width - 6, slot.Top, 6, slot.Height) })
        {
            NavigationBackdropTests.CheckBottomGutters(strip);
            frame.Controls.Add(left);
            frame.Controls.Add(right);
            strip.Attach(layout.Reserve(), layout);
            Check(host.Left == left.Right && host.Right == right.Left && host.StripBounds == slot &&
                frame.GetChildAtPoint(left.Location) == left && frame.GetChildAtPoint(right.Location) == right,
                "A native edge control was covered by a gutter.");
        }
        strip.Attach(layout.Reserve(), layout);
        Check(host.Left == 0 && host.Right == frame.ClientSize.Width && host.StripBounds == slot,
            "The gutter background did not reclaim space released by a native control.");
        Console.WriteLine("PASS both gutters match the bottom strip pixel for pixel across theme changes and leave native edge controls accessible.");
    }

    private static void CheckSelectionFails(List<IntPtr> matches, IntPtr current, IntPtr requested)
    {
        try { NotebookPages.SelectFrame(matches, current, requested); }
        catch (InvalidOperationException) { return; }
        throw new InvalidOperationException("An unmatched or ambiguous editor was accepted.");
    }

    private static void PressStripKey(PageStrip strip, Keys key)
    {
        const int wmKeyDown = 0x0100;
        var message = Message.Create(strip.Handle, wmKeyDown, (IntPtr)key, IntPtr.Zero);
        Check(strip.PreProcessMessage(ref message), "The strip did not handle " + key);
    }

    private static void WaitForPage(NotebookPages source, string id, string action = "tab navigation")
    {
        var timer = System.Diagnostics.Stopwatch.StartNew();
        while (source.Current != id)
        {
            if (timer.ElapsedMilliseconds > 10000) throw new TimeoutException("OneNote did not display the requested page during " + action + ".");
            Application.DoEvents(); Thread.Sleep(40);
        }
    }

    private static string CreatePage(One.Application app, string section, string name)
    {
        string id;
        app.CreateNewPage(section, out id, One.NewPageStyle.npsBlankPageWithTitle);
        RenameFixturePage(app, id, name);
        return id;
    }
    private static void RenameFixturePage(One.Application app, string id, string name)
    {
        string xml;
        app.GetPageContent(id, out xml, One.PageInfo.piBasic, One.XMLSchema.xs2013);
        var page = XElement.Parse(xml);
        XNamespace ns = page.Name.Namespace;
        var title = page.Element(ns + "Title");
        var value = title == null ? null : title.Descendants(ns + "T").FirstOrDefault();
        if (value == null) throw new InvalidOperationException("Missing title in the disposable page.");
        value.ReplaceNodes(new XCData(name));
        app.UpdatePageContent(page.ToString(), DateTime.MinValue, One.XMLSchema.xs2013, false);
    }
    private static void WaitForLabel(PageStrip strip, PageTabButton tab, string expected)
    {
        var clock = System.Diagnostics.Stopwatch.StartNew();
        do
        {
            strip.RefreshActive();
            if (tab.Checked && tab.Text == expected) return;
            Application.DoEvents(); Thread.Sleep(60);
        } while (clock.ElapsedMilliseconds < 10000);
        throw new TimeoutException("The active tab did not adopt the disposable page title.");
    }

    internal static void DisposableNotebooks(NotebookPages source, PageStrip strip, NativeLayout layout, Rectangle slot, bool handsOn, string directory)
    {
        string previous = source.Current;
        if (String.IsNullOrEmpty(previous)) throw new InvalidOperationException("Select a page that can be restored after the test.");
        Directory.CreateDirectory(directory);
        var books = new List<string>();
        string quickSection = null;
        var pages = new List<string>();
        try
        {
            foreach (string bookName in new[] { "MoreTabs A", "MoreTabs B" })
            {
                string book, section;
                source.App.OpenHierarchy(Path.Combine(directory, bookName), "", out book, One.CreateFileType.cftNotebook);
                books.Add(book);
                source.App.OpenHierarchy("Test.one", book, out section, One.CreateFileType.cftSection);
                if (books.Count == 2) quickSection = section;
                pages.Add(CreatePage(source.App, section, "Dashboard"));
                if (books.Count == 1) pages.Add(CreatePage(source.App, section, "Schedule"));
            }
            for (int i = 0; i < pages.Count; i++)
            {
                source.Navigate(pages[i]); WaitForPage(source, pages[i], "opening fixture page " + (i + 1));
                if (i == 0)
                {
                    var reference = new SavedPage(pages[1], "Schedule", "");
                    var xml = XElement.Parse(((IFloatiePages)source).ReadFloatie(reference));
                    XNamespace ns = xml.Name.Namespace;
                    Check((string)xml.Attribute("ID") == pages[1] && xml.Elements(ns + "Title").Descendants(ns + "T")
                        .Any(t => t.Value.Contains("Schedule")) && source.Current == pages[0],
                        "Reading a Floatie must return the other fixture page's title and keep the current editor page.");
                    if (!handsOn)
                    {
                        var settings = xml.Element(ns + "PageSettings");
                        if (settings == null) xml.AddFirst(settings = new XElement(ns + "PageSettings"));
                        settings.SetAttributeValue("color", "#35C75B");
                        source.App.UpdatePageContent(xml.ToString(), DateTime.MinValue, One.XMLSchema.xs2013, false);
                        Color? paper = FloatiePaperExport.Read((file, format) => {
                            Check(format == One.PublishFormat.pfOneNote, "Could not read native paper from OneNote's page export.");
                            source.App.Publish(reference.Id, file, format);
                        });
                        Check(paper.HasValue && paper.Value.ToArgb() == Color.FromArgb(0x35, 0xC7, 0x5B).ToArgb() &&
                            source.Current == pages[0], "The inactive fixture page lost its authored paper or changed the editor.");
                    }
                    using (var rendered = FloatieXpsExport.Open(path => source.PublishFloatie(reference, path), Color.White, Color.Black))
                        Check(rendered != null && rendered.Page.ContentSize.Width > 0 && rendered.Page.ContentSize.Height > 0 &&
                            source.Current == pages[0], "OneNote did not publish the inactive fixture page as a viewable fixed layout.");
                    Console.WriteLine("PASS live OneNote Floatie XML and fixed-layout exports from an inactive disposable page without navigation.");
                }
                Check(source.Window.CurrentNotebookId == books[i == 2 ? 1 : 0], "Notebook mismatch.");
                Check(layout.StillReserved(slot), "OneNote reclaimed the strip when navigating to a test page.");
                strip.ClickKeepCurrent();
            }
            Console.WriteLine("Kept three fixture pages across two test notebooks.");
            Check(strip.TabCount == 3, "Expected three tracked pages.");
            foreach (int i in new[] { 0, 2, 1, 2, 0 })
            {
                strip.ClickTab(pages[i]); WaitForPage(source, pages[i]); strip.RefreshActive();
                Check(strip.IsSelected(pages[i]) && source.Frame == layout.Frame, "Wrong page or OneNote window.");
                Check(strip.Items.OfType<PageTabButton>().Single(t => t.Checked).SectionColor == source.SectionColor(pages[i]),
                    "The tab has a different color from its disposable section.");
                Check(layout.StillReserved(slot), "OneNote reclaimed the strip after a tab click.");
                layout.CheckHitTargets(strip.Host.Handle, slot);
            }
            if (handsOn) ObserveHandsOn(source, strip, layout, pages);
            else
            {
                source.Window.Active = true;
                var activeKey = strip.ActiveTabKey;
                var history = strip.Items.OfType<ToolButton>().ToDictionary(b => b.AccessibleName);
                history["Back"].PerformClick();
                WaitForPage(source, pages[2], "Tools Back"); strip.RefreshActive();
                Check(strip.IsSelected(pages[2]) && strip.ActiveTabKey != activeKey && strip.TabCount == 3,
                    "Back did not select the existing tab for its destination.");
                history["Forward"].PerformClick();
                WaitForPage(source, pages[0], "Tools Forward"); strip.RefreshActive();
                Check(strip.ActiveTabKey == activeKey && strip.TabCount == 3 && source.Frame == layout.Frame,
                    "Forward did not restore the original tab in the same OneNote window.");
                Console.WriteLine("PASS Tools Back and Forward selected the existing destination tabs.");
                string fixtureSection;
                source.App.GetHierarchyParent(pages[0], out fixtureSection);
                BookmarkPickerTests.CheckActivePageTrash(strip, source, fixtureSection, pages[0]);
                AppearanceTests.Live(strip, layout, directory);
                var original = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
                var originalPage = ((SavedTab)original.Tag).Page.Id;
                var destination = strip.Items.OfType<PageTabButton>().Single(t => ((SavedTab)t.Tag).Page.Id == pages[2]);
                var picker = ClickPicker(strip);
                var sectionMenu = ExpandPickerItem(ExpandPickerItem(picker, books[1]), quickSection);
                PickerItem(sectionMenu, pages[2]).PerformClick();
                picker.HideDropDown();
                WaitForPage(source, pages[2], "opening an existing page from the picker");
                strip.RefreshActive();
                var picked = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
                Check(strip.TabCount == 3 && picked == destination && picked != original && strip.HasTabFocus(pages[2]) && source.Frame == layout.Frame,
                    "The picker did not activate the existing page tab in the fixture window.");
                original.PerformClick();
                WaitForPage(source, originalPage, "returning to the source tab after using the picker");
                var existing = new HashSet<string>(pages);
                source.Navigate(pages[0]); WaitForPage(source, pages[0], "selecting the starting notebook for Quick Notes");
                for (int i = 0; i < 2; i++)
                {
                    strip.ClickNewQuickNote();
                    Check(strip.TabCount == 4 + i, "Quick Note click " + (i + 1) + " did not add a new tab.");
                    string id = strip.Items.OfType<PageTabButton>().Select(t => ((SavedTab)t.Tag).Page.Id).Single(page => !existing.Contains(page));
                    WaitForPage(source, id, "opening Quick Note " + (i + 1)); strip.RefreshActive();
                    string parent;
                    source.App.GetHierarchyParent(id, out parent);
                    Check(existing.Add(id) && parent == quickSection && source.Window.CurrentNotebookId == books[1] &&
                        source.Frame == layout.Frame && strip.IsSelected(id) && strip.HasTabFocus(id) && strip.TabCount == 4 + i,
                        "New Quick Note did not open with its own focused tab in the disposable destination section.");
                }
                Console.WriteLine("PASS two New Quick Note selections created two pages in the disposable destination section and focused each new tab in this editor.");
                var note = strip.Items.OfType<PageTabButton>().Single(t => t.Checked);
                string tabKey = ((SavedTab)note.Tag).Key;
                string noteId = ((SavedTab)note.Tag).Page.Id;
                RenameFixturePage(source.App, noteId, "Quick Note title check");
                WaitForLabel(strip, note, "Quick Note title check");
                source.Navigate(pages[0]); WaitForPage(source, pages[0]); strip.RefreshActive();
                Check(original.Checked && !note.Checked && ((SavedTab)original.Tag).Page.Id == pages[0] &&
                    ((SavedTab)note.Tag).Key == tabKey && ((SavedTab)note.Tag).Page.Id == noteId && strip.TabCount == 5,
                    "Navigation to the open Dashboard must select its tab and preserve the renamed Quick Note.");
                source.Navigate(noteId); WaitForPage(source, noteId);
                WaitForLabel(strip, note, "Quick Note title check");
                Console.WriteLine("PASS Quick Note rename, navigation to an already-open tab and return to the original Quick Note.");
                string configured = source.ResolveQuickNotesSection(null), xml;
                source.App.GetHierarchy(configured, One.HierarchyScope.hsSelf, out xml, One.XMLSchema.xs2013);
                Check(XElement.Parse(xml).DescendantsAndSelf().Any(e => e.Name.LocalName == "Section" && (string)e.Attribute("ID") == configured),
                    "The configured Quick Notes location did not resolve to a section.");
                Console.WriteLine("PASS resolved the user's configured Quick Notes section without creating a personal page.");
                strip.Host.Hide();
                try { VerifySavedTabs(source, pages, layout, slot, Path.Combine(directory, "working-set.xml")); }
                finally { strip.Attach(slot, layout); }
            }
            source.Navigate(previous); WaitForPage(source, previous); strip.RefreshActive();
            foreach (var id in pages) Check(!strip.IsSelected(id), "A stale test tab remained active.");
            Check(strip.IsSelected(previous), "Returning to the original page should select its tab.");
            Console.WriteLine("PASS OneNote COM and tab clicks: three pages, two notebooks, same editor window and an active tab for the original page.");
        }
        finally
        {
            try { source.Navigate(previous); WaitForPage(source, previous, "restoring the preceding page"); }
            finally { foreach (var book in books) source.App.CloseNotebook(book, false); }
        }
    }

    private static void VerifySavedTabs(NotebookPages source, List<string> pages, NativeLayout layout, Rectangle slot, string path)
    {
        var store = new SessionStore(path);
        string targetBook;
        using (var first = new PageStrip(layout.Frame, source, delegate { }, e => { throw e; }, store))
        {
            first.Attach(slot, layout);
            foreach (var id in pages)
            {
                source.Navigate(id); WaitForPage(source, id); first.ClickKeepCurrent();
            }
            var saved = store.Read().Tabs[2];
            targetBook = source.Window.CurrentNotebookId;
            first.SaveBookmark(saved.Page);
            first.SaveBookmark(store.Read().Tabs[0].Page);
            first.CloseTab(saved);
        }
        source.Navigate(pages[0]); WaitForPage(source, pages[0]);
        using (var restored = new PageStrip(layout.Frame, source, delegate { }, e => { throw e; }, new SessionStore(path)))
        {
            restored.Attach(slot, layout);
            restored.RestoreOrSeed();
            Check(restored.TabCount == 2 && restored.IsSelected(pages[0]), "Reopening MoreTabs did not restore the two remaining tabs.");
            var star = restored.Items.OfType<BookmarkButton>().Single();
            star.ShowDropDown();
            var headings = star.DropDownItems.OfType<BookmarkHeader>().ToArray();
            Check(headings.Length == 2 && StringComparer.CurrentCultureIgnoreCase.Compare(headings[0].Text, headings[1].Text) <= 0,
                "The two disposable notebooks were not grouped alphabetically.");
            var target = headings.Single(h => h.Notebook.Id == targetBook);
            var bookmark = (PageMenuRow)star.DropDownItems[star.DropDownItems.IndexOf(target) + 1];
            Check(bookmark.SectionName == "Test" && bookmark.SectionColor.ToArgb() == source.SectionColor(pages[2]).ToArgb(),
                "The bookmark row does not describe the disposable page's host section.");
            bookmark.PerformClick();
            star.HideDropDown();
            WaitForPage(source, pages[2]); restored.RefreshActive();
            Check(restored.IsSelected(pages[2]) && restored.TabCount == 3 && source.Frame == layout.Frame,
                "Opening a saved bookmark did not restore its tab in the same editor.");
            layout.CheckHitTargets(restored.Host.Handle, slot);
        }
        Console.WriteLine("PASS disk restore in OneNote: two notebook headings in alphabetical order, reopened the bookmarked page under the second notebook in the same editor.");
    }

    private static void ObserveHandsOn(NotebookPages source, PageStrip strip, NativeLayout layout, List<string> pages)
    {
        Console.WriteLine("READY for hands-on input on Dashboard / MoreTabs A. Choose Close prototype when finished.");
        string[] labels = { "Dashboard A", "Schedule A", "Dashboard B" };
        int lastPage = -2;
        Rectangle lastSlot = Rectangle.Empty, lastBody = Rectangle.Empty;
        uint lastDpi = 0;
        Program.RunInteractive(layout, strip, delegate(Rectangle slot)
        {
            Rectangle body = layout.DocumentBounds;
            uint dpi = layout.Dpi;
            if (slot != lastSlot || body != lastBody || dpi != lastDpi)
            {
                layout.CheckHitTargets(strip.Host.Handle, slot);
                Console.WriteLine("Layout sampled: row {0}, document {1}, DPI {2}; all three rows reachable.", slot, body, dpi);
                lastSlot = slot; lastBody = body; lastDpi = dpi;
            }
            int index = pages.IndexOf(source.Current);
            if (index != lastPage)
            {
                Console.WriteLine(index < 0 ? "Page outside the three test pages." :
                    "Displayed " + labels[index] + ", tab highlighted: " + strip.IsSelected(pages[index]));
                lastPage = index;
            }
        });
        // Read only the disposable B page. Report presence of the marker, never the contents.
        string xml;
        source.App.GetPageContent(pages[2], out xml, One.PageInfo.piBasic, One.XMLSchema.xs2013);
        var page = XElement.Parse(xml);
        XNamespace ns = page.Name.Namespace;
        bool typed = page.Elements(ns + "Outline").Descendants(ns + "T").Any(node => node.Value.Contains("MoreTabs focus OK"));
        Console.WriteLine("Typing marker in Dashboard B page body: " + (typed ? "found" : "not observed"));
    }
}
