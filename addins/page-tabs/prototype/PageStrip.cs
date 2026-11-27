using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Xml.Linq;
using One = Microsoft.Office.Interop.OneNote;

internal interface IPages
{
    string Current { get; }
    string SelectedPage(string sourceId);
    IEnumerable<XElement> PickerChildren(string parentId);
    string Caption(string id);
    Dictionary<string, BookmarkLocation> PageLocations(IEnumerable<string> pageIds, bool refresh = false);
    string CreateNote(string sectionId);
    void Navigate(string id);
    string LinkFor(string id);
    void NavigateLink(string link);
}

internal interface IFloatiePages
{
    string ReadFloatie(SavedPage page);
    Color ReadFloatiePaper(SavedPage page, string lastModified, Color declared, Action<Color, string> save);
}

internal sealed class NotebookPages : IPages, IFloatiePages
{
    internal readonly One.Window Window;
    internal readonly One.Application App;
    private readonly string quickNotesPath;
    private readonly FloatiePaperResolver floatiePaper;
    private Dictionary<string, BookmarkLocation> sections;
    private DateTime nextHierarchyRead;
    internal NotebookPages(One.Application app, One.Window window, string quickNotesPath = null)
    {
        App = app;
        Window = window;
        this.quickNotesPath = quickNotesPath;
        floatiePaper = new FloatiePaperResolver(() => Current, () => NativePaper.Read(Frame),
            id => FloatiePaperExport.Read((path, format) => App.Publish(id, path, format)));
    }

    private static IntPtr HandleOf(One.Window window)
    {
        return window == null ? IntPtr.Zero : new IntPtr(unchecked((long)window.WindowHandle));
    }
    internal IntPtr Frame { get { return NativeLayout.RootOf(HandleOf(Window)); } }

    internal static NotebookPages Bind(List<NativeLayout> layouts, IntPtr requested, string quickNotesPath = null)
    {
        var app = new One.Application();
        var windows = app.Windows;
        IntPtr current = IntPtr.Zero;
        try { current = HandleOf(windows.CurrentWindow); }
        catch (COMException error) { Console.WriteLine("Current COM window unavailable (0x{0:X8}).", error.HResult); }
        var matches = new List<KeyValuePair<IntPtr, One.Window>>();
        Console.WriteLine("Current COM handle {0}, root {1}", current, NativeLayout.RootOf(current));
        uint count = windows.Count;
        for (uint i = 0; i < count; i++)
        {
            One.Window window = windows[i];
            IntPtr handle = HandleOf(window);
            IntPtr root = NativeLayout.RootOf(handle);
            Console.WriteLine("COM handle {0}, root {1}", handle, root);
            if (layouts.Exists(layout => layout.Frame == root))
                matches.Add(new KeyValuePair<IntPtr, One.Window>(root, window));
        }
        IntPtr frame = SelectFrame(matches.Select(pair => pair.Key).ToList(), NativeLayout.RootOf(current), requested);
        return new NotebookPages(app, matches.Single(pair => pair.Key == frame).Value, quickNotesPath);
    }

    internal static IntPtr SelectFrame(List<IntPtr> matchedFrames, IntPtr currentRoot, IntPtr requested)
    {
        if (matchedFrames.Count == 0)
            throw new InvalidOperationException("No COM window belongs to a measured editor. Compare the COM roots and measured frames above.");
        IntPtr selected = requested;
        if (selected == IntPtr.Zero)
        {
            if (matchedFrames.Contains(currentRoot)) selected = currentRoot;
            else if (matchedFrames.Count == 1) selected = matchedFrames[0];
            else throw new InvalidOperationException("Several COM windows matched and the current window did not identify one. Select a measured frame with -WindowHandle.");
        }
        if (matchedFrames.Count(frame => frame == selected) != 1)
            throw new InvalidOperationException("Frame " + selected + " has no unique COM window. Compare the COM roots and measured frames above.");
        return selected;
    }
    public string Current { get { return Window.CurrentPageId; } }
    public IEnumerable<XElement> PickerChildren(string parentId)
    {
        string xml;
        App.GetHierarchy(parentId, parentId.Length == 0 ? One.HierarchyScope.hsNotebooks : One.HierarchyScope.hsChildren,
            out xml, One.XMLSchema.xs2013);
        if (String.IsNullOrWhiteSpace(xml)) return Enumerable.Empty<XElement>();
        var root = XElement.Parse(xml);
        if (parentId.Length == 0) return root.DescendantsAndSelf(root.Name.Namespace + "Notebook");
        var parent = root.DescendantsAndSelf().FirstOrDefault(n => (string)n.Attribute("ID") == parentId);
        return parent == null ? Enumerable.Empty<XElement>() : parent.Elements();
    }
    public string SelectedPage(string sourceId)
    {
        string section = Window.CurrentSectionId, xml;
        if (String.IsNullOrEmpty(section)) return null;
        App.GetHierarchy(section, One.HierarchyScope.hsPages, out xml, One.XMLSchema.xs2013);
        if (String.IsNullOrWhiteSpace(xml)) return null;
        var root = XElement.Parse(xml);
        var node = root.DescendantsAndSelf(root.Name.Namespace + "Section").FirstOrDefault(s => (string)s.Attribute("ID") == section);
        string current = Current;
        return node != null && Window.CurrentSectionId == section ? MenuSelection(node, current, sourceId) : null;
    }
    internal static string MenuSelection(XElement section, string current, string sourceId)
    {
        string id = PageMenuCommand.SelectedPage(section, current);
        if (id != null || String.IsNullOrEmpty(sourceId) || current == sourceId) return id;
        var rows = section.Elements(section.Name.Namespace + "Page");
        // Some hierarchies omit selection flags after the menu closes. The invoking window
        // must have moved to a page in this section and there must be no conflicting selection.
        return rows.Any(p => (string)p.Attribute("ID") == current) &&
            !rows.Any(p => (string)p.Attribute("selected") == "all" || (string)p.Attribute("selected") == "partial" ||
                (string)p.Attribute("isCurrentlyViewed") == "true") ? current : null;
    }
    public string CreateNote(string sectionId)
    {
        string page;
        App.CreateNewPage(sectionId ?? ResolveQuickNotesSection(quickNotesPath), out page, One.NewPageStyle.npsBlankPageWithTitle);
        return page;
    }
    internal string ResolveQuickNotesSection(string path)
    {
        if (path == null) App.GetSpecialLocation(One.SpecialLocation.slUnfiledNotesSection, out path);
        if (String.IsNullOrWhiteSpace(path)) throw new InvalidOperationException("OneNote has no configured Quick Notes location.");
        string xml, section;
        App.GetHierarchy("", One.HierarchyScope.hsSections, out xml, One.XMLSchema.xs2013);
        var nodes = XElement.Parse(xml).DescendantsAndSelf();
        var open = nodes.FirstOrDefault(n => n.Name.LocalName == "Section" && SameLocation((string)n.Attribute("path"), path));
        if (open != null && !String.IsNullOrEmpty((string)open.Attribute("ID"))) return (string)open.Attribute("ID");
        // An already-open section can still lack a backing file while OneNote syncs it.
        // Ask for it relative to its known notebook or section group in that case.
        int split = Math.Max(path.LastIndexOf('/'), path.LastIndexOf('\\'));
        var parent = split <= 0 ? null : nodes.FirstOrDefault(n => (n.Name.LocalName == "Notebook" || n.Name.LocalName == "SectionGroup") &&
            SameLocation((string)n.Attribute("path"), path.Substring(0, split)));
        if (parent != null && !String.IsNullOrEmpty((string)parent.Attribute("ID")))
            App.OpenHierarchy(Uri.UnescapeDataString(path.Substring(split + 1)), (string)parent.Attribute("ID"), out section, One.CreateFileType.cftNone);
        else App.OpenHierarchy(path, "", out section, One.CreateFileType.cftNone);
        if (String.IsNullOrEmpty(section)) throw new InvalidOperationException("OneNote did not resolve the Quick Notes section.");
        return section;
    }
    private static bool SameLocation(string left, string right)
    {
        if (String.IsNullOrEmpty(left) || String.IsNullOrEmpty(right)) return false;
        left = left.TrimEnd('\\', '/');
        right = right.TrimEnd('\\', '/');
        if (String.Equals(left, right, StringComparison.Ordinal)) return true;
        Uri a, b;
        if (!Uri.TryCreate(left, UriKind.Absolute, out a) || !Uri.TryCreate(right, UriKind.Absolute, out b)) return false;
        if (a.IsFile && b.IsFile) return String.Equals(a.LocalPath, b.LocalPath, StringComparison.OrdinalIgnoreCase);
        return (a.Scheme == Uri.UriSchemeHttp || a.Scheme == Uri.UriSchemeHttps) && a.Equals(b) && a.Fragment == b.Fragment;
    }
    public void Navigate(string id) { Window.NavigateTo(id, null); }
    public void NavigateLink(string link) { Window.NavigateToUrl(link); }
    public string ReadFloatie(SavedPage page)
    {
        string xml;
        App.GetPageContent(page.Id, out xml, One.PageInfo.piBinaryData, One.XMLSchema.xs2013);
        return xml;
    }
    public Color ReadFloatiePaper(SavedPage page, string lastModified, Color declared, Action<Color, string> save)
    {
        return floatiePaper.Read(page, lastModified, declared, save);
    }

    internal void ObserveFloatiePaper(SavedPage reference, string liveId, Action<Color, string> save)
    {
        // The hierarchy provides the revision without reading or copying the page body.
        floatiePaper.Observe(reference, liveId, delegate {
            var page = HierarchyObject(liveId);
            return page == null ? null : (string)page.Attribute("lastModifiedTime");
        }, save);
    }
    public string LinkFor(string id)
    {
        string link;
        try { App.GetHyperlinkToObject(id, "", out link); return link; }
        catch (COMException) { return ""; }
    }
    private XElement HierarchyObject(string id)
    {
        string xml;
        App.GetHierarchy(id, One.HierarchyScope.hsSelf, out xml, One.XMLSchema.xs2013);
        var root = XDocument.Parse(xml).Root;
        return root.DescendantsAndSelf().FirstOrDefault(node => (string)node.Attribute("ID") == id);
    }
    internal string NameOf(string id)
    {
        var node = HierarchyObject(id);
        return node == null ? "" : (string)node.Attribute("name") ?? "";
    }
    public Color SectionColor(string pageId)
    {
        string section;
        App.GetHierarchyParent(pageId, out section);
        return String.IsNullOrEmpty(section) ? Color.Empty : ReadSectionColor(HierarchyObject(section));
    }
    internal static Color ReadSectionColor(XElement section)
    {
        if (section == null || section.Name.LocalName != "Section") return Color.Empty;
        return BookmarkNotebook.ReadColor((string)section.Attribute("color"));
    }
    public Dictionary<string, BookmarkLocation> PageLocations(IEnumerable<string> pageIds, bool refresh = false)
    {
        var result = new Dictionary<string, BookmarkLocation>();
        if (refresh || sections == null || DateTime.UtcNow >= nextHierarchyRead)
        {
            string xml;
            try { App.GetHierarchy("", One.HierarchyScope.hsSections, out xml, One.XMLSchema.xs2013); }
            catch (COMException) { return result; }
            sections = BookmarkLocation.IndexSections(XElement.Parse(xml));
            nextHierarchyRead = DateTime.UtcNow.AddSeconds(3);
        }
        foreach (string pageId in pageIds.Distinct())
        {
            string section;
            try { App.GetHierarchyParent(pageId, out section); }
            catch (COMException) { continue; } // A closed notebook can still be shown using its saved heading.
            BookmarkLocation owner;
            if (section != null && sections.TryGetValue(section, out owner)) result[pageId] = owner;
        }
        return result;
    }
    public string Caption(string id)
    {
        string title = NameOf(id), book = NameOf(Window.CurrentNotebookId);
        return (String.IsNullOrWhiteSpace(title) ? "Untitled" : title) +
            (String.IsNullOrWhiteSpace(book) ? "" : " / " + book);
    }
}

// An actual child of the OneNote frame. Only show it after the host makes room.
internal sealed class PageStrip : ToolStrip
{
    private readonly IntPtr frame;
    private readonly IPages pages;
    private sealed class MenuRequest
    {
        internal bool PageList;
        internal bool Pin;
        internal string PageId;
        internal SavedTab Source;
        internal readonly DateTime Deadline = DateTime.UtcNow.AddSeconds(3);
    }
    private readonly Queue<MenuRequest> menuRequests = new Queue<MenuRequest>();
    private bool openingMenuPage;
    private SavedTab menuSource, followedFrom;
    private SavedPage followedTo;
    private int followedAt;
    private readonly Dictionary<string, PageTabButton> buttons = new Dictionary<string, PageTabButton>();
    private readonly Dictionary<string, NotebookTabLabel> labels = new Dictionary<string, NotebookTabLabel>();
    private readonly GroupDrag groupDrag;
    internal bool DraggingGroup { get { return groupDrag.Dragging; } }
    private NotebookTabLabel dropTarget;
    private readonly ToolStripButton stop;
    private readonly PagePicker newTab;
    private readonly FloatieShelf floaties;
    private readonly ToolStripLabel emptyPinned = new ToolStripLabel { AutoSize = false,
        Overflow = ToolStripItemOverflow.Never, Available = false };
    private FloatieViewer floatieViewer;
    private DateTime nextPaperObservation;
    private StickyFloatiePicker stickyPicker;
    private readonly Func<List<SavedPage>> listSticky;
    private Func<Rectangle> floatieAnchor;
    private SavedPage floatingPage;
    private SavedPage dismissedAtIcon;
    private int dismissedAtTick;
    private System.Threading.CancellationTokenSource floatieRead;
    internal readonly StripMenuButton MoreTabs = new StripMenuButton {
        Alignment = ToolStripItemAlignment.Right, Available = false,
        DisplayStyle = ToolStripItemDisplayStyle.Text, Overflow = ToolStripItemOverflow.Never, AutoToolTip = false
    };
    private bool openingSavedPage;
    private readonly BookmarkButton bookmarks = new BookmarkButton();
    private readonly StripMenuButton options = new StripMenuButton {
        AccessibleName = "MoreTabs options", ToolTipText = "MoreTabs options", AutoToolTip = false,
        Text = "Settings", ShowDropDownArrow = false, DisplayStyle = ToolStripItemDisplayStyle.None, Overflow = ToolStripItemOverflow.Never
    };
    private readonly ToolButton back = new ToolButton("Back", ToolIcon.Back), forward = new ToolButton("Forward", ToolIcon.Forward);
    private readonly ToolButton home = new ToolButton("Home", ToolIcon.Home), newNote = new ToolButton("New note", ToolIcon.NewNote);
    private readonly SettingsCategory toolVisibility = new SettingsCategory("Toolbar buttons", SettingsIcon.Toolbar);
    private readonly SettingsCategory destinations = new SettingsCategory("Page destinations", SettingsIcon.Destinations);
    private readonly SettingsCategory layoutSettings = new SettingsCategory("Tab layout", SettingsIcon.Tabs);
    private readonly ToolStripItem[] toolGroup;
    private readonly ToolStripMenuItem chooseHome = new ToolStripMenuItem("Home page");
    private readonly ToolStripMenuItem chooseSection = new ToolStripMenuItem("New note location");
    private readonly ToolStripMenuItem useQuickNotes = new ToolStripMenuItem("Use default Quick Notes");
    private readonly NotebookTabLabel toolsLabel = new NotebookTabLabel { Text = "Tools", AccessibleName = "Tools" };
    private bool openHomeAfterPicking;
    internal int LeadingToolInset { get { return bookmarks.Padding.Left; } }
    internal Rectangle MenuTabBounds
    {
        get
        {
            var bounds = options.Bounds;
            foreach (var tool in toolGroup)
                if (tool.Available && tool.Placement == ToolStripItemPlacement.Main) bounds = Rectangle.Union(bounds, tool.Bounds);
            return bounds;
        }
    }
    private readonly SettingsCategory themeSettings = new SettingsCategory("Appearance", SettingsIcon.Appearance);
    private readonly ToolStripMenuItem enableThemes = new ToolStripMenuItem("Enable themes");
    private readonly ToolStripMenuItem showLabels = new ToolStripMenuItem("Show notebook labels");
    private readonly ToolStripMenuItem groupTabs = new ToolStripMenuItem("Group tabs by notebook");
    private readonly ToolStripMenuItem gradient = new ToolStripMenuItem("Blend combined group colors");
    private readonly ToolStripSeparator bookmarkDivider = new ToolStripSeparator();
    private readonly ContextMenuStrip tabMenu = new ContextMenuStrip();
    private readonly ContextMenuStrip groupMenu = new ContextMenuStrip();
    private readonly Dictionary<GroupEffect, GroupAnimation> animations = Enum.GetValues(typeof(GroupEffect)).Cast<GroupEffect>()
        .Where(effect => effect != GroupEffect.None).ToDictionary(effect => effect, effect => new GroupAnimation(effect));
    private readonly Timer effectTimer = new Timer { Interval = 80 };
    private readonly List<NotebookTabLabel> animatedGroups = new List<NotebookTabLabel>();
    private bool allowAnimation;
    private readonly ToolTip notice = new ToolTip();
    private readonly TabCloseInput stripClose, overflowClose;
    private TabRenderer appearance;
    private int topToolsInset;
    private readonly HostChrome defaultChrome = new HostChrome();
    private HostChrome currentChrome;
    internal readonly StripHost Host;
    private NativeLayout attachedLayout;
    internal bool AtBottom { get; private set; }
    private bool highContrast;
    private Font tabFont, selectedTabFont, captionFont;
    private readonly SessionStore store;
    private WorkingSet state;
    private string displayedRevision;
    private SavedPage displayedPage;
    private string activeKey;
    private SavedTab pendingTab;
    private bool focusPending;
    private DateTime nextRead;
    private DateTime nextCaptionCheck;
    private DateTime navigationDeadline;
    private readonly Action<Exception> onError;
    private const int FocusShortcut = 1;
    private bool shortcutRegistered, shortcutAttempted;
    private IntPtr returnFocus;
    internal PageStrip(IntPtr frame, IPages pages, Action close, Action<Exception> onError, SessionStore store = null,
        Func<List<SavedPage>> listSticky = null)
    {
        this.frame = frame;
        this.pages = pages;
        this.onError = onError;
        this.store = store ?? new SessionStore(null);
        this.listSticky = listSticky ?? StickyNotes.List;
        AutoSize = false;
        GripStyle = ToolStripGripStyle.Hidden;
        Dock = DockStyle.None;
        TabStop = true;
        SetStyle(ControlStyles.Selectable, true);
        AccessibleName = "MoreTabs page tabs";
        if (pages != null) Text = PageMenuCommand.ReceiverName;
        AccessibleDescription = "Ctrl+Alt+F6 focuses the page tabs. Use the arrow keys, Enter to open, Delete to close a tab, or Escape to return.";
        newTab = new PagePicker(pages, page => Perform(delegate { OpenSaved(page, newTab: true); }),
            delegate { Perform(delegate { CreateNote(null); }); }, delegate { Perform(AddCurrent); });
        floaties = new FloatieShelf(this, pages, notice, page => Perform(delegate {
            ApplyState(this.store.Change(s => WorkingSet.Keep(s.Floaties, page)));
            // Capture already-visible paper as soon as its reference is added.
            nextPaperObservation = DateTime.MinValue;
            RefreshActive();
        }), (page, anchor) => Perform(delegate { OpenFloatie(page, anchor); }), page => Perform(delegate {
            ApplyState(this.store.Change(s => s.Floaties.RemoveAll(page.Matches) > 0));
        }), ShowStickyPicker);
        var overflowMenu = (ToolStripDropDownMenu)MoreTabs.DropDown;
        overflowMenu.ShowImageMargin = overflowMenu.ShowCheckMargin = false;
        overflowMenu.ShowItemToolTips = true;
        MoreTabs.DropDownItems.Add("Open tabs");
        MoreTabs.DropDownOpening += delegate { Perform(BuildOverflowMenu); };
        OverflowButton.AccessibleName = OverflowButton.ToolTipText = "More commands";
        var bookmarkMenu = (BookmarkMenu)bookmarks.DropDown;
        bookmarkMenu.ShowImageMargin = bookmarkMenu.ShowCheckMargin = false;
        bookmarkMenu.ShowItemToolTips = true;
        bookmarkMenu.RemoveRequested += page => Perform(delegate { RemoveBookmark(page); });
        bookmarks.DropDownItems.Add("Bookmark current page");
        bookmarks.DropDownOpening += delegate { Perform(BuildBookmarksMenu); };
        toolGroup = new ToolStripItem[] { bookmarks, options, back, forward, home, newNote, newTab };
        BuildSettings();
        BindTool(back, delegate { NavigateHistory(false); });
        BindTool(forward, delegate { NavigateHistory(true); });
        BindTool(home, GoHome);
        BindTool(newNote, delegate { CreateNote(this.store.Read().NewNoteSectionId); });
        Items.AddRange(toolGroup);
        Items.AddRange(new ToolStripItem[] { bookmarkDivider, MoreTabs });
        Items.AddRange(new ToolStripItem[] { emptyPinned, floaties.Picker, floaties.Menu });
        stop = new ToolStripButton("Close prototype") { Overflow = ToolStripItemOverflow.Always };
        stop.Click += delegate { close(); };
        Items.Add(stop);
        Action<SavedTab> closePageTab = tab => Perform(delegate { CloseTab(tab); });
        stripClose = new TabCloseInput(this, closePageTab, (group, collapsed) => Perform(delegate { SetGroupCollapsed(group, collapsed); }));
        overflowClose = new TabCloseInput(MoreTabs.DropDown, closePageTab);
        Host = new StripHost(frame, this);
        Host.VisibleChanged += delegate { if (!Host.Visible) CloseFloaties(); };
        Host.EnabledChanged += delegate { if (!Host.Enabled) CloseFloaties(); };
        groupMenu.Opening += delegate(object sender, System.ComponentModel.CancelEventArgs args) {
            var control = groupMenu.SourceControl;
            var label = control as NotebookTabLabel;
            var grid = control as GroupButtonGrid ?? (control == null ? null : control.Parent as GroupButtonGrid);
            if (grid != null) label = grid.Group;
            ClearMenu(groupMenu.Items);
            args.Cancel = label == null || !Host.Enabled;
            if (!args.Cancel) groupMenu.Items.Add(EffectMenu(label.GroupKey));
        };
        effectTimer.Tick += delegate {
            if (NativeLayout.IsIconic(frame)) return;
            foreach (var animation in animations.Values) animation.Frame = (animation.Frame + 1) % GroupAnimation.FrameCount;
            foreach (var group in animatedGroups)
            {
                Invalidate(new Rectangle(group.EffectBounds.Left, 0, group.EffectBounds.Width, Height));
                if (group.Visible) group.Invalidate();
            }
        };
        VisibleChanged += delegate { UpdateEffectTimer(); };
        groupDrag = new GroupDrag(GroupAt, (target, source) =>
            Perform(delegate { ApplyState(this.store.Change(s => s.Combine(target, source, activeKey))); }), ShowDropFrame);
        AddCaption(toolsLabel);
        notice.SetToolTip(toolsLabel, toolsLabel.AccessibleDescription);
        Host.OpenPage += delegate(string id) { Perform(delegate { OpenPageInNewTab(id); }); };
        Host.MoveButton.Click += delegate { Perform(MoveStrip); };
        SetDirection(false);
        defaultChrome.Update(IntPtr.Zero, 96);
        ApplyAppearance(defaultChrome);
        ApplyState(this.store.Read());
    }
    private static string ThemeTitle(MoreTabsTheme theme)
    {
        return theme == MoreTabsTheme.NotebookColors ? "Notebook Colors" : theme.ToString();
    }
    private void BuildSettings()
    {
        var menu = (ToolStripDropDownMenu)options.DropDown;
        menu.ShowImageMargin = menu.ShowCheckMargin = false;
        options.DropDownItems.AddRange(new ToolStripItem[] { themeSettings, layoutSettings, toolVisibility, destinations });
        themeSettings.DropDownItems.AddRange(new ToolStripItem[] { enableThemes, new ToolStripSeparator() });
        foreach (MoreTabsTheme theme in Enum.GetValues(typeof(MoreTabsTheme)))
        {
            var choice = new ToolStripMenuItem(ThemeTitle(theme)) { Tag = theme };
            choice.Click += delegate { Perform(delegate { ChangeOption(choice); }); };
            themeSettings.DropDownItems.Add(choice);
        }
        themeSettings.DropDownItems.AddRange(new ToolStripItem[] { new ToolStripSeparator(), gradient });
        layoutSettings.DropDownItems.AddRange(new ToolStripItem[] { groupTabs, showLabels });
        options.DropDownOpening += delegate { openHomeAfterPicking = false; Perform(delegate { ApplyState(this.store.Read()); }); };
        foreach (var item in new[] { groupTabs, showLabels, enableThemes, gradient })
        {
            var setting = item;
            setting.Click += delegate { Perform(delegate { ChangeOption(setting); }); };
        }
        foreach (var tool in toolGroup.Where(t => t != options && t != newTab))
        {
            var toggle = new ToolStripMenuItem(tool.AccessibleName) { Tag = tool };
            toggle.Click += delegate { Perform(delegate { ChangeOption(toggle); }); };
            toolVisibility.DropDownItems.Add(toggle);
        }
        destinations.DropDownItems.AddRange(new ToolStripItem[] { chooseHome, chooseSection });
        useQuickNotes.Click += delegate { Perform(delegate { SaveNoteSection(null, null); }); };
        HierarchyPicker.Attach(chooseSection, pages, null, (id, name) => Perform(delegate { SaveNoteSection(id, name); }),
            new ToolStripSeparator(), useQuickNotes);
        HierarchyPicker.Attach(chooseHome, pages, page => Perform(delegate {
            ApplyState(this.store.Change(s => { s.HomePage = page; return true; }));
            if (openHomeAfterPicking) GoHome();
        }), null);
    }
    private void Perform(Action action)
    {
        if (Host != null && !Host.Enabled) return;
        try { action(); } catch (Exception e) { onError(e); }
    }
    private void AddCaption(NotebookTabLabel label)
    {
        if (label.Pin != null)
        {
            groupDrag.Attach(label);
            label.CloseGroup.Click += delegate { Perform(delegate { CloseNotebookGroup(label.GroupKey); }); };
            label.Pin.Click += delegate { Perform(delegate { SetNotebookPinned(label.GroupKey, !label.Pin.Checked); }); };
            label.DetachRequested += bookKey => Perform(delegate { SeparateNotebook(label.GroupKey, bookKey); });
            label.DetachHoverChanged += book => notice.SetToolTip(label, book == null ?
                label.Text + Environment.NewLine + label.AccessibleDescription : "Separate " + book.Name + " from group");
        }
        label.MouseClick += delegate(object sender, MouseEventArgs e) {
            if (e.Button == MouseButtons.Left && (label.Pin == null || !groupDrag.SuppressClick))
                Perform(delegate { ApplyState(store.Change(s => s.CycleLabelAlignment())); });
        };
        if (label.Buttons != null)
        {
            label.AccessibleDescription += " Right-click for group effects.";
            label.ContextMenuStrip = label.Buttons.ContextMenuStrip = groupMenu;
            foreach (Control button in label.Buttons.Controls) button.ContextMenuStrip = groupMenu;
            if (label.Floatie != null)
            {
                notice.SetToolTip(label.Floatie, "Add a page or Sticky Note as a Floatie");
                label.Floatie.Click += delegate { Perform(delegate { floaties.Picker.ShowFrom(label.Floatie, AtBottom); }); };
            }
        }
        Host.Captions.Controls.Add(label);
        if (label.Buttons != null)
        {
            Host.Controls.Add(label.Buttons);
            label.Buttons.BringToFront();
        }
    }
    private NotebookTabLabel GroupAt(Point screen)
    {
        if (!WantsCaptionRow || !Host.Visible || !Host.Enabled) return null;
        // The band spans the tab row, caption and toolbox, including the gaps between their controls.
        var point = PointToClient(screen);
        return labels.Values.FirstOrDefault(group => group.Visible && group.Pin != null && group.EffectBounds.Contains(point));
    }
    private void BindTool(ToolButton button, Action action)
    {
        // Finish the mouse-up and dismiss any overflow menu before changing focus or opening a picker.
        button.Click += delegate { BeginInvoke((Action)delegate { Perform(action); }); };
    }
    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            CloseFloaties();
            floaties.Dispose();
            groupDrag.Dispose();
            effectTimer.Dispose();
            foreach (var animation in animations.Values) animation.Dispose();
            groupMenu.Dispose();
            stripClose.Dispose();
            overflowClose.Dispose();
            tabMenu.Dispose();
            notice.Dispose();
            Host.Controls.Remove(this);
            Host.Dispose();
        }
        base.Dispose(disposing);
        if (disposing)
        {
            if (tabFont != null) tabFont.Dispose();
            if (selectedTabFont != null) selectedTabFont.Dispose();
            if (captionFont != null) captionFont.Dispose();
        }
    }

    internal void UpdateFocusShortcut()
    {
        if (GetForegroundWindow() != frame)
        {
            ReleaseFocusShortcut();
            return;
        }
        if (shortcutAttempted) return;
        shortcutAttempted = true;
        const uint ctrlAltNoRepeat = 0x4003;
        shortcutRegistered = RegisterHotKey(Handle, FocusShortcut, ctrlAltNoRepeat, (uint)Keys.F6);
        Console.WriteLine(shortcutRegistered ? "Ctrl+Alt+F6 ready for this editor." :
            "Ctrl+Alt+F6 unavailable; Windows error " + Marshal.GetLastWin32Error());
    }

    private void ReleaseFocusShortcut()
    {
        if (shortcutRegistered) UnregisterHotKey(Handle, FocusShortcut);
        shortcutRegistered = false;
        shortcutAttempted = false;
    }
    internal void PauseForDialog()
    {
        ReleaseFocusShortcut();
        Host.Hide();
    }
    internal void ShowReadOnlyRow(Rectangle row, Rectangle slot)
    {
        ReleaseFocusShortcut();
        Host.Enabled = false;
        Host.Place(row, slot);
        Host.Show();
        if (!attachedLayout.FileRowIsVisible(slot)) attachedLayout.ShowStripWithoutActivating();
        Host.RestoreTabRow();
    }
    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        if (pages != null) PageMenuCommand.AdvertisePin(Handle, true);
    }
    protected override void OnHandleDestroyed(EventArgs e)
    {
        if (pages != null && IsHandleCreated) PageMenuCommand.AdvertisePin(Handle, false);
        ReleaseFocusShortcut();
        base.OnHandleDestroyed(e);
    }
    protected override void WndProc(ref Message message)
    {
        bool pin = message.Msg == PageMenuCommand.PinFromMenu;
        if ((message.Msg == PageMenuCommand.OpenFromMenu || pin) && pages != null && message.LParam == IntPtr.Zero &&
            (message.WParam == IntPtr.Zero || message.WParam == (IntPtr)1))
        {
            bool pageList = message.WParam == (IntPtr)1;
            Perform(delegate { QueueMenuRequest(pageList, null, pin); });
            return;
        }
        const int wmHotkey = 0x0312;
        if (message.Msg == wmHotkey && message.WParam.ToInt32() == FocusShortcut)
        {
            if (GetForegroundWindow() == frame) Perform(delegate { FocusPageTabs(ForegroundFocus()); });
            return;
        }
        base.WndProc(ref message);
        // ToolStrip normally consumes the click that brings an inactive frame forward.
        const int wmMouseActivate = 0x0021, maActivateAndEat = 2, maActivate = 1;
        if (message.Msg == wmMouseActivate && message.Result == (IntPtr)maActivateAndEat)
            message.Result = (IntPtr)maActivate;
    }
    internal void FocusPageTabs(IntPtr previous)
    {
        var active = buttons.Values.FirstOrDefault(button => button.Checked);
        FocusTab(active == null ? (ToolStripItem)newTab : VisibleTabControl(active), previous);
    }
    private ToolStripItem VisibleTabControl(PageTabButton tab)
    {
        if (tab.Available) return tab;
        var list = tab.Group.ListButton;
        return list != null && list.Available ? (ToolStripItem)list : MoreTabs;
    }
    private bool FocusTab(ToolStripItem tab, IntPtr previous)
    {
        if (!ContainsFocus && previous != IntPtr.Zero && NativeLayout.RootOf(previous) == frame)
            returnFocus = previous;
        if (!Focus()) { Console.WriteLine("Could not focus the tab strip."); return false; }
        tab.Select();
        Console.WriteLine("Keyboard focus entered the tab strip.");
        return ContainsFocus && tab.Selected;
    }
    private void ReturnToEditor()
    {
        IntPtr target = returnFocus;
        returnFocus = IntPtr.Zero;
        // NavigateTo may already have given focus to the new page.
        if (!ContainsFocus && NativeLayout.RootOf(ForegroundFocus()) == frame) return;
        if (target == IntPtr.Zero || NativeLayout.RootOf(target) != frame) target = frame;
        SetFocus(target);
        Console.WriteLine(ContainsFocus ? "Keyboard focus is still on the strip." : "Keyboard focus left the strip.");
    }
    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        if (!ContainsFocus) return base.ProcessCmdKey(ref msg, keyData);
        var choices = Items.Cast<ToolStripItem>().Where(item => (item is ToolStripButton || item is ToolStripDropDownItem) &&
            item.Available && item.Enabled && item.Placement == ToolStripItemPlacement.Main).OrderBy(item => item.Bounds.Left).ToList();
        if (OverflowButton.Visible) choices.Add(OverflowButton);
        int index = choices.FindIndex(item => item.Selected);
        if (index >= 0 && (keyData == Keys.Apps || keyData == (Keys.Shift | Keys.F10)) && choices[index] is PageTabButton)
        {
            var tab = (PageTabButton)choices[index];
            var anchor = new Point(tab.Bounds.Left, AtBottom ? tab.Bounds.Top : tab.Bounds.Bottom);
            TabMenuFor((SavedTab)tab.Tag).Show(this, anchor,
                AtBottom ? ToolStripDropDownDirection.AboveRight : ToolStripDropDownDirection.BelowRight);
            return true;
        }
        if (keyData == Keys.Delete && index >= 0 && choices[index] is PageTabButton)
        {
            var tab = (SavedTab)choices[index].Tag;
            Perform(delegate { CloseTab(tab); FocusPageTabs(IntPtr.Zero); });
            return true;
        }
        if (choices.Count > 0 && (keyData == Keys.Left || keyData == Keys.Right))
        {
            int delta = keyData == Keys.Left ? -1 : 1;
            choices[(Math.Max(index, 0) + delta + choices.Count) % choices.Count].Select();
            return true;
        }
        if ((keyData == Keys.Enter || keyData == Keys.Space) && index >= 0)
        {
            var dropdown = choices[index] as ToolStripDropDownItem;
            if (dropdown != null)
            {
                dropdown.ShowDropDown();
                if (dropdown is GroupListButton)
                {
                    var rows = dropdown.DropDownItems.OfType<PageMenuRow>();
                    var selected = rows.FirstOrDefault(row => row.Checked) ?? rows.FirstOrDefault();
                    if (selected != null) selected.Select();
                }
            }
            else { choices[index].PerformClick(); if (!options.DropDown.Visible && choices[index] != newNote) ReturnToEditor(); }
            return true;
        }
        if (keyData == Keys.Escape || keyData == Keys.F6 || keyData == Keys.Tab || keyData == (Keys.Shift | Keys.Tab))
        {
            ReturnToEditor();
            return true;
        }
        return base.ProcessCmdKey(ref msg, keyData);
    }

    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [StructLayout(LayoutKind.Sequential)]
    private struct GuiThreadInfo
    {
        public uint Size, Flags;
        public IntPtr Active, Focus, Capture, MenuOwner, MoveSize, Caret;
        public int Left, Top, Right, Bottom;
    }
    private static IntPtr ForegroundFocus()
    {
        var info = new GuiThreadInfo { Size = (uint)Marshal.SizeOf(typeof(GuiThreadInfo)) };
        return GetGUIThreadInfo(0, ref info) ? info.Focus : IntPtr.Zero;
    }
    [DllImport("user32.dll")] private static extern bool GetGUIThreadInfo(uint threadId, ref GuiThreadInfo info);
    [DllImport("user32.dll")] private static extern short GetAsyncKeyState(int key);
    internal static bool NativeSizingLoop(uint thread)
    {
        var info = new GuiThreadInfo { Size = (uint)Marshal.SizeOf(typeof(GuiThreadInfo)) };
        return thread != 0 && GetGUIThreadInfo(thread, ref info) && (info.Flags & 2) != 0; // GUI_INMOVESIZE
    }
    internal static bool MenuInputActive(IntPtr frame, uint thread)
    {
        var info = new GuiThreadInfo { Size = (uint)Marshal.SizeOf(typeof(GuiThreadInfo)) };
        return (thread != 0 && GetGUIThreadInfo(thread, ref info) && (info.Flags & 0x1c) != 0) ||
            (GetForegroundWindow() == frame && GetAsyncKeyState(2) < 0);
    }
    [DllImport("user32.dll")] private static extern IntPtr SetFocus(IntPtr window);
    [DllImport("user32.dll", SetLastError=true)] private static extern bool RegisterHotKey(IntPtr window, int id, uint modifiers, uint key);
    [DllImport("user32.dll")] private static extern bool UnregisterHotKey(IntPtr window, int id);

    internal void Attach(Rectangle slot, NativeLayout layout = null)
    {
        attachedLayout = layout;
        var row = layout == null ? slot : layout.RowBounds;
        Host.Place(row, slot);
        if (layout != null)
        {
            layout.StripWindow = Host.Handle;
            layout.ShowCaptions = WantsCaptionRow;
            if (AtBottom != layout.AtBottom) SetDirection(layout.AtBottom);
            ApplyAppearance(layout.Appearance(!Host.Visible || !Host.Enabled));
        }
        if (NativeLayout.GetParent(Host.Handle) != frame || NativeLayout.Bounds(Host.Handle, frame) != row || Host.StripBounds != slot)
            throw new InvalidOperationException("The strip did not attach within the reserved row.");
        Host.Enabled = true;
        Host.Show();
        if (layout != null) layout.KeepStripVisible(slot);
        Host.RestoreTabRow();
    }
    internal void FollowResize(Rectangle slot, NativeLayout layout)
    {
        Host.Place(layout.RowBounds, slot);
        if (appearance.Dpi != layout.Dpi) ApplyAppearance(layout.Appearance());
        if (!Host.Visible) Host.Show();
        layout.KeepStripVisible(slot);
        Host.RestoreTabRow();
        ReanchorFloatie();
    }
    private void MoveStrip()
    {
        if (attachedLayout == null) return;
        bool previous = AtBottom;
        try
        {
            Rectangle slot = attachedLayout.Reserve(false, !previous);
            Attach(slot, attachedLayout);
            attachedLayout.CheckHitTargets(Host.Handle, slot);
        }
        catch (Exception error)
        {
            if (!(error is InvalidOperationException || error is System.ComponentModel.Win32Exception)) throw;
            // A preflight rejection leaves the existing row intact. Roll back if the host changed during the move.
            if (attachedLayout.AtBottom != previous) Attach(attachedLayout.Reserve(false, previous), attachedLayout);
            Console.WriteLine("Could not move the tab strip: " + error.Message);
            notice.Show(error.Message, Host.MoveButton, 0, 0, 4000);
        }
    }
    private void SetDirection(bool bottom)
    {
        if (AtBottom != bottom) CloseFloaties();
        AtBottom = bottom;
        Host.Captions.Dock = bottom ? DockStyle.Top : DockStyle.Bottom;
        Host.Captions.Invalidate(true);
        DefaultDropDownDirection = bottom ? ToolStripDropDownDirection.AboveRight : ToolStripDropDownDirection.BelowRight;
        Host.MoveButton.PointsUp = bottom;
        Host.MoveButton.Invalidate();
        Host.MoveButton.AccessibleName = bottom ? "Move tabs to top" : "Move tabs to bottom";
        notice.SetToolTip(Host.MoveButton, Host.MoveButton.AccessibleName);
        if (appearance != null)
        {
            Host.SetContentGap(HostChrome.ContentGap(appearance.Dpi, bottom));
            AlignTools();
            PerformLayout();
            Invalidate();
        }
    }
    internal void ExplainTopPlacement()
    {
        const string message = "Tabs moved to the top because OneNote is using the bottom edge.";
        Console.WriteLine(message);
        notice.Show(message, Host.MoveButton, 0, Host.Height, 4000);
    }
    internal void ApplyAppearance(HostChrome chrome)
    {
        currentChrome = chrome;
        Host.SetBackdrop(chrome.HighContrast ? null : chrome.Backdrop, chrome.NavigationBounds);
        groupDrag.AllowAnimation = chrome.AllowAnimation && !chrome.HighContrast;
        if (allowAnimation != chrome.AllowAnimation)
        {
            allowAnimation = chrome.AllowAnimation;
            UpdateEffectTimer();
        }
        var theme = state == null ? MoreTabsTheme.NotebookColors : state.EffectiveTheme;
        bool metrics = appearance == null || appearance.Dpi != chrome.Dpi;
        if (metrics || appearance.Surface.ToArgb() != chrome.Surface.ToArgb() || highContrast != chrome.HighContrast ||
            appearance.DarkSections != chrome.DarkSections || appearance.Theme != theme)
        {
            bool newPalette = metrics || appearance.HighContrast != chrome.HighContrast || appearance.Theme != theme ||
                appearance.DarkSections != chrome.DarkSections;
            if (newPalette) CloseFloaties();
            highContrast = chrome.HighContrast;
            appearance = new TabRenderer(chrome.Surface, chrome.Dpi, highContrast, chrome.DarkSections, theme);
            Renderer = appearance;
            floaties.Style(appearance, tabFont);
            foreach (var category in options.DropDownItems.OfType<SettingsCategory>()) category.DropDown.Renderer = appearance;
            groupMenu.Renderer = tabMenu.Renderer = bookmarks.DropDown.Renderer = options.DropDown.Renderer = MoreTabs.DropDown.Renderer = OverflowButton.DropDown.Renderer = appearance;
            newTab.DropDown.Renderer = chooseHome.DropDown.Renderer = chooseSection.DropDown.Renderer = appearance.NotebookMenu;
            BackColor = appearance.Surface;
            ForeColor = appearance.Ink;
            Host.Style(appearance);
            Host.SetContentGap(HostChrome.ContentGap(chrome.Dpi, AtBottom));
            foreach (var label in labels.Values) StyleCaption(label);
            toolsLabel.GroupFill = appearance.ToolsBand;
            toolsLabel.ForeColor = highContrast ? SystemColors.ControlText : appearance.NotebookInk(appearance.ToolsBand);
            toolsLabel.Invalidate();
            if (state != null) { RefreshOptions(); PerformLayout(); }
            Host.Invalidate(true);
        }
        // The top dock anchors the glyph to the notebook icon. The bottom dock anchors the Tools band to the ribbon.
        int iconPadding = Math.Min(HostChrome.Px(8, chrome.Dpi), Math.Max(0, chrome.Inset - TabMargin(chrome.Dpi).Horizontal));
        topToolsInset = chrome.Inset - iconPadding;
        AlignTools();
        if (bookmarks.Padding.Left != iconPadding) bookmarks.Padding = new Padding(iconPadding, 0, 0, 0);
        int bookmarkWidth = Math.Max(HostChrome.Px(24, chrome.Dpi), HostChrome.Px(17, chrome.Dpi) + 2 * iconPadding);
        if (bookmarks.TabWidth != bookmarkWidth) { bookmarks.TabWidth = bookmarkWidth; PerformLayout(); }
        if (metrics)
        {
            Font oldRegular = tabFont, oldSelected = selectedTabFont, oldCaption = captionFont;
            // Rebuild bookmark rows before releasing their old scaled fonts.
            bookmarks.HideDropDown();
            ClearMenu(bookmarks.DropDownItems);
            bookmarks.DropDownItems.Add("Bookmark current page");
            var menuFont = SystemFonts.MenuFont;
            tabFont = new Font(menuFont.FontFamily, menuFont.SizeInPoints * chrome.Dpi / 72f, FontStyle.Regular, GraphicsUnit.Pixel);
            selectedTabFont = new Font(tabFont, FontStyle.Bold);
            captionFont = HostChrome.CaptionFont(chrome.Dpi);
            Font = groupMenu.Font = tabMenu.Font = tabFont;
            floaties.Style(appearance, tabFont);
            newTab.DropDown.Font = chooseHome.DropDown.Font = chooseSection.DropDown.Font = tabFont;
            bookmarks.DropDown.Font = MoreTabs.DropDown.Font = tabFont;
            options.DropDown.Font = tabFont;
            foreach (var category in options.DropDownItems.OfType<SettingsCategory>())
            {
                category.SetFonts(selectedTabFont, captionFont, chrome.Dpi);
                category.DropDown.Font = tabFont;
            }
            options.DropDown.MinimumSize = new Size(themeSettings.Width + options.DropDown.Padding.Horizontal, 0);
            toolsLabel.Font = captionFont;
            foreach (var tool in Items.OfType<ToolButton>())
            {
                tool.TabWidth = HostChrome.Px(25, chrome.Dpi);
                tool.Enabled = pages != null;
            }
            var commandPadding = new Padding(HostChrome.Px(5, chrome.Dpi), 0, HostChrome.Px(5, chrome.Dpi), 0);
            foreach (ToolStripItem item in Items)
                if (!(item is PageTabButton) && !(item is ToolStripSeparator) && !(item is ToolButton) && item != bookmarks && item != options && item != newTab) item.Padding = commandPadding;
            foreach (var divider in Items.OfType<ToolStripSeparator>()) SizeDivider(divider);
            foreach (var tab in Items.OfType<PageTabButton>()) SizeTab(tab);
            foreach (var label in labels.Values)
            {
                label.Font = captionFont;
                if (label.ListButton == null) continue;
                // The rows hold scaled fonts. Rebuild them on the next open
                // before releasing the old font handles during a monitor change.
                label.ListButton.HideDropDown();
                ClearMenu(label.ListButton.DropDownItems);
                label.ListButton.DropDown.Font = tabFont;
                label.ListButton.DropDownItems.Add("Open tabs");
            }
            if (oldRegular != null) oldRegular.Dispose();
            if (oldSelected != null) oldSelected.Dispose();
            if (oldCaption != null) oldCaption.Dispose();
            // All captions now use the new monitor's font. Recompute their minimum spans together.
            if (state != null) PerformLayout();
        }
    }
    private void AlignTools()
    {
        int left = AtBottom ? GroupEndPadding(toolsLabel) : topToolsInset;
        var inset = new Padding(left, 0, HostChrome.Px(2, appearance.Dpi), 0);
        if (Padding != inset) Padding = inset;
    }
    private Padding TabMargin(uint dpi)
    {
        int side = HostChrome.Px(1, dpi);
        int gap = WantsCaptionRow ? 0 : HostChrome.Px(3, dpi);
        return new Padding(side, AtBottom ? gap : 0, side, AtBottom ? 0 : gap);
    }
    private void SizeDivider(ToolStripSeparator divider)
    {
        uint dpi = appearance.Dpi;
        divider.AutoSize = false;
        divider.Margin = Padding.Empty;
        divider.Size = new Size(2 * HostChrome.Px(4, dpi) + 1, HostChrome.Px(25, dpi));
        divider.Overflow = ToolStripItemOverflow.Never;
    }
    private void SizeTab(PageTabButton tab)
    {
        uint dpi = appearance.Dpi;
        tab.Dpi = dpi;
        // Measure both states at the heavier weight so selecting a tab never shifts its neighbors.
        tab.Font = selectedTabFont;
        tab.Margin = TabMargin(dpi);
        tab.Padding = new Padding(HostChrome.Px(10, dpi), 0, tab.CloseWidth, 0);
    }
    private void StyleCaption(NotebookTabLabel label)
    {
        label.Palette = appearance;
        GroupAnimation effect;
        animations.TryGetValue(highContrast ? GroupEffect.None : state.EffectFor(label.GroupKey), out effect);
        if (label.Animation != effect)
        {
            label.Animation = effect;
            label.Invalidate(true);
            Invalidate();
        }
        Color fill = Color.Empty;
        if (ShowGroupColors)
        {
            if (label.Pinned) fill = appearance.PinnedBand;
            else if (label.Notebook != null) fill = appearance.NotebookCover(label.Notebook.Color, label.Notebook.GroupKey);
            if (fill.IsEmpty && label.IsCombined) fill = appearance.Surface;
        }
        label.ForeColor = fill.IsEmpty ? appearance.Ink : appearance.NotebookInk(fill);
        if (label.IsCombined)
        {
            label.BandColors = fill.IsEmpty ? null : label.Books.Select(book => {
                var cover = appearance.NotebookCover(book.Color, book.GroupKey);
                return cover.IsEmpty ? appearance.Surface : cover;
            }).ToArray();
            label.BandInks = label.BandColors == null ? null : label.BandColors.Select(appearance.NotebookInk).ToArray();
            label.Gradient = state.GradientGroupColors;
            label.Invalidate(true);
            Invalidate();
        }
        if (label.ListButton != null) label.ListButton.DropDown.Renderer = appearance;
        if (label.Buttons != null)
        {
            var leftBand = label.BandColors != null ? label.BandColors[0] : fill;
            var face = appearance.GroupButtonFill(leftBand);
            label.Buttons.BackColor = face;
            label.Buttons.ForeColor = highContrast ? appearance.Ink : appearance.NotebookInk(face);
            label.Buttons.Invalidate(true);
        }
        if (label.GroupFill != fill)
        {
            label.GroupFill = fill;
            PerformLayout();
            label.Invalidate(true);
            Invalidate();
        }
    }
    internal bool WantsCaptionRow { get { return state != null && state.GroupByNotebook && state.ShowNotebookLabels; } }
    private bool ShowGroupColors { get { return WantsCaptionRow && state.ThemesEnabled && !highContrast; } }
    private void RefreshOptions()
    {
        foreach (ToolStripMenuItem toggle in toolVisibility.DropDownItems)
        {
            var tool = (ToolStripItem)toggle.Tag;
            bool show = !state.HiddenTools.Contains(tool.Name);
            toggle.Checked = show;
            if (tool.Available != show) tool.Available = show;
        }
        groupTabs.Checked = state.GroupByNotebook;
        showLabels.Enabled = state.GroupByNotebook;
        showLabels.Checked = WantsCaptionRow;
        gradient.Checked = state.GradientGroupColors;
        gradient.Enabled = ShowGroupColors;
        enableThemes.Checked = state.ThemesEnabled;
        var choices = themeSettings.DropDownItems.OfType<ToolStripMenuItem>().Where(item => item.Tag is MoreTabsTheme);
        foreach (var option in choices)
        {
            option.Enabled = state.ThemesEnabled;
            option.Checked = state.ThemesEnabled && (MoreTabsTheme)option.Tag == state.Theme;
        }
        useQuickNotes.Checked = state.NewNoteSectionId == null;
        chooseSection.Text = "New note location (" + (state.NewNoteSectionName ?? "Quick Notes").Replace("&", "&&") + ")";
        chooseHome.Text = "Home page (" + (state.HomePage == null ? "Choose a page" : state.HomePage.Caption.Replace("&", "&&")) + ")";
        string appearanceSummary = state.ThemesEnabled ? ThemeTitle(state.Theme) : "Themes off";
        if (ShowGroupColors) appearanceSummary += state.GradientGroupColors ? " · Gradients on" : " · Gradients off";
        themeSettings.SetSummary(highContrast ? "Windows high contrast" : appearanceSummary);
        layoutSettings.SetSummary(state.GroupByNotebook ? (WantsCaptionRow ? "By notebook · Labels on" : "By notebook · Labels off") : "Notebook grouping off");
        var tools = toolVisibility.DropDownItems.OfType<ToolStripMenuItem>();
        toolVisibility.SetSummary(tools.Count(t => t.Checked) + " of " + tools.Count() + " visible");
        destinations.SetSummary((state.HomePage == null ? "Home unset" : "Home set") +
            (state.NewNoteSectionId == null ? " · Quick Notes" : " · Custom section"));
    }
    private void SaveNoteSection(string id, string name)
    {
        ApplyState(store.Change(s => { s.NewNoteSectionId = id; s.NewNoteSectionName = name; return true; }));
    }
    private void GoHome()
    {
        var page = store.Read().HomePage;
        if (page == null)
        {
            options.ShowDropDown();
            openHomeAfterPicking = true;
            destinations.Select();
            destinations.ShowDropDown();
            chooseHome.Select();
            chooseHome.ShowDropDown();
            return;
        }
        if (activeKey == null) { OpenSaved(page); return; }
        bool alreadyDisplayed = IsShowingPage(page);
        pendingTab = null;
        focusPending = false;
        if (alreadyDisplayed || NavigateSaved(page)) RefreshActive();
    }
    private void NavigateHistory(bool goForward)
    {
        if (GetForegroundWindow() != frame) return;
        ReturnToEditor();
        var focus = ForegroundFocus();
        if (NativeLayout.RootOf(focus) != frame || ContainsFocus) return;
        // OneNote owns the window history, including visits made through its native navigation.
        pendingTab = null;
        focusPending = false;
        SendKeys.SendWait(goForward ? "%{RIGHT}" : "%{LEFT}");
    }
    private void ChangeOption(ToolStripMenuItem item)
    {
        if (!item.Enabled) return;
        bool enable = !item.Checked;
        try
        {
            ApplyState(store.Change(s => {
                var tool = item.Tag as ToolStripItem;
                if (tool != null) return enable ? s.HiddenTools.Remove(tool.Name) : s.HiddenTools.Add(tool.Name);
                if (item.Tag is MoreTabsTheme)
                {
                    var choice = (MoreTabsTheme)item.Tag;
                    if (!s.ThemesEnabled || s.Theme == choice) return false;
                    s.Theme = choice;
                    return true;
                }
                if (item == enableThemes) { s.ThemesEnabled = enable; return true; }
                if (item != groupTabs && !s.GroupByNotebook) return false;
                if (item == gradient) s.GradientGroupColors = enable;
                else if (item == showLabels) s.ShowNotebookLabels = enable;
                else if (item == groupTabs) s.GroupByNotebook = enable;
                else return false;
                return true;
            }));
        }
        catch (System.IO.IOException) { notice.Show("Could not save MoreTabs options.", this, 4, Height, 4000); }
        catch (UnauthorizedAccessException) { notice.Show("Could not save MoreTabs options.", this, 4, Height, 4000); }
    }
    internal void AddCurrent()
    {
        SavedPage page = CaptureCurrent();
        if (page != null) ExpectNavigation(KeepTab(page), false);
        RefreshActive();
    }
    private SavedTab KeepTab(SavedPage page)
    {
        string key = null;
        ApplyState(store.Change(s => s.KeepTab(page, out key)));
        return state.Tabs.Find(t => t.Key == key);
    }
    private void ExpectNavigation(SavedTab tab, bool focus)
    {
        menuSource = followedFrom = null;
        pendingTab = tab;
        focusPending = focus;
        navigationDeadline = DateTime.UtcNow.AddSeconds(5);
        nextCaptionCheck = DateTime.MinValue;
    }
    private SavedPage NavigateMenuPage(string id)
    {
        BookmarkLocation location;
        pages.PageLocations(new[] { id }).TryGetValue(id, out location);
        var page = new SavedPage(id, pages.Caption(id), pages.LinkFor(id), location);
        if (!IsShowingPage(page)) pages.Navigate(id);
        return page;
    }
    internal void OpenPageInNewTab(string id)
    {
        QueueMenuRequest(true, id, false);
    }
    private void QueueMenuRequest(bool pageList, string pageId, bool pin)
    {
        menuRequests.Enqueue(new MenuRequest { PageList = pageList, Pin = pin, Source = pageList ? menuSource : null, PageId = pageId });
        menuSource = null;
        ProcessMenuRequest();
    }
    internal void MarkPageMenuGesture(int inputTime)
    {
        menuSource = null;
        if (activeKey == null || pendingTab != null) return;
        var tab = state.Tabs.Find(t => t.Key == activeKey);
        if (tab == null) return;
        // Input can be queued while the strip is inside a OneNote COM call. Recover the
        // source only when that follow happened after this gesture and into this exact slot.
        menuSource = followedFrom != null && tab.Key == followedFrom.Key && tab.Page.Matches(followedTo) &&
            unchecked((uint)(followedAt - inputTime)) < 60000 ? followedFrom : tab;
    }
    internal bool ProcessMenuRequest()
    {
        if (openingMenuPage) return true;
        if (menuRequests.Count == 0) return false;
        var request = menuRequests.Peek();
        openingMenuPage = true;
        try
        {
            SavedPage page = null;
            try
            {
                if (request.PageId == null) request.PageId = request.PageList ?
                    pages.SelectedPage(request.Source == null ? null : request.Source.Page.Id) : pages.Current;
                if (!String.IsNullOrEmpty(request.PageId)) page = NavigateMenuPage(request.PageId);
            }
            catch (COMException e)
            {
                if (Program.EditorBusy(e) && DateTime.UtcNow < request.Deadline) return true;
                menuRequests.Dequeue();
                Console.WriteLine("OneNote page menu navigation failed (0x{0:X8}).", e.HResult);
                notice.Show("OneNote could not open the selected page.", this, 4, Height, 4000);
                return true;
            }
            menuRequests.Dequeue();
            if (page == null)
            {
                Console.WriteLine("OneNote page menu: no single page could be identified.");
                notice.Show("Select a single page in OneNote's page list and try again.", this, 4, Height, 4000);
            }
            else if (SaveOpenedTab(page, request.Source, pin: request.Pin))
                Console.WriteLine("OneNote page menu: {0} ({1} tabs).", request.Pin ? "pinned the selected page" : "activated the selected page", TabCount);
            return true;
        }
        finally { openingMenuPage = false; }
    }
    private bool SaveOpenedTab(SavedPage page, SavedTab source = null, bool pin = false)
    {
        string key = null;
        try
        {
            ApplyState(store.Change(s => {
                bool restored = false;
                if (source != null && source.Key == activeKey && followedFrom != null && followedFrom.Key == source.Key &&
                    followedFrom.Page.Matches(source.Page) && followedTo.Matches(page))
                    restored = s.UpdateTab(new SavedTab(source.Key, followedTo), source.Page);
                if (pin) return s.PinPage(page, out key) || restored;
                bool changed = s.KeepTab(page, out key);
                // The picked page can supply the first notebook ID for a group saved by name.
                s.ResolveNotebookPins();
                return s.RememberGroupSelection(key) || changed || restored;
            }));
        }
        catch (System.IO.IOException) { ExplainUnsavedTab(); return false; }
        catch (UnauthorizedAccessException) { ExplainUnsavedTab(); return false; }
        ExpectNavigation(state.Tabs.Find(t => t.Key == key), true);
        RefreshActive();
        return true;
    }
    private void ExplainUnsavedTab()
    {
        activeKey = null;
        pendingTab = null;
        focusPending = false;
        notice.Show("The page opened, but MoreTabs could not save the tab.", this, 4, Height, 4000);
    }
    private void CreateNote(string sectionId)
    {
        pendingTab = null;
        focusPending = false;
        string id;
        try { id = pages.CreateNote(sectionId); }
        catch (Exception error)
        {
            if (!(error is COMException || error is InvalidOperationException || error is UnauthorizedAccessException)) throw;
            Console.WriteLine("Note creation failed ({0}, 0x{1:X8}).", error.GetType().Name, error.HResult);
            notice.Show(sectionId == null ? "OneNote could not create a Quick Note. Check the Quick Notes location and write access." :
                "OneNote could not create the note. Check write access or choose another section in Settings.", this, 4, Height, 6000);
            return;
        }
        var page = new SavedPage(id, "Untitled", pages.LinkFor(id));
        SavedTab saved = null;
        try { saved = KeepTab(page); }
        catch (System.IO.IOException) { }
        catch (UnauthorizedAccessException) { }
        if (saved != null) ExpectNavigation(saved, true);
        try { pages.Navigate(id); }
        catch (COMException error)
        {
            pendingTab = null;
            focusPending = false;
            Console.WriteLine("Opening the newly created note failed (0x{0:X8}).", error.HResult);
            notice.Show(saved != null ? "Note created. Click its tab to try opening it again." :
                "Note created in OneNote. MoreTabs could not save or open its tab.", this, 4, Height, 6000);
            return;
        }
        if (saved == null) { activeKey = null; notice.Show("Note opened. MoreTabs could not save its tab.", this, 4, Height, 6000); }
        RefreshActive();
    }
    internal string ActiveTabKey { get { return activeKey; } }
    internal void ConnectNativePageMenu(One.Application app)
    {
        var connection = new PageMenuConnection(app);
        Disposed += delegate { connection.Dispose(); };
        options.DropDownItems.Add(new ToolStripSeparator());
        options.DropDownItems.Add("Connect OneNote page menu", null, delegate {
            MessageBox.Show(Host, connection.Reconnect(), "MoreTabs");
        });
    }
    internal void RestoreOrSeed(string preferredKey = null)
    {
        activeKey = preferredKey;
        if (state.Revision == null)
        {
            SavedPage page = CaptureCurrent();
            if (page != null) ApplyState(store.Change(s => { string key; return s.Revision == null && s.KeepTab(page, out key); }));
        }
        RefreshActive();
        Console.WriteLine("Working set attached: {0} tab(s), {1} bookmark(s).", state.Tabs.Count, state.Bookmarks.Count);
    }
    private SavedPage CaptureCurrent()
    {
        string id = pages.Current;
        if (String.IsNullOrEmpty(id)) return null;
        var captured = new SavedPage(id, pages.Caption(id), pages.LinkFor(id));
        return pages.Current == id ? captured : null;
    }
    private void RefreshCaption(SavedTab active, string id)
    {
        if (DateTime.UtcNow >= nextCaptionCheck)
        {
            nextCaptionCheck = DateTime.UtcNow.AddMilliseconds(750);
            try
            {
                var caption = pages.Caption(id);
                if ((active.Page.Id != id || active.Page.Caption != caption) && pages.Current == id)
                {
                    ApplyState(store.Change(s => s.UpdateTab(active, new SavedPage(id, caption, displayedPage.Link))));
                }
            }
            catch (COMException) { /* Retry on the next tick if OneNote is busy with an edit. */ }
        }
    }
    private void ApplyState(WorkingSet updated)
    {
        state = updated;
        if (appearance.Theme != state.EffectiveTheme) ApplyAppearance(currentChrome);
        AlignTools();
        RefreshOptions();
        if (displayedRevision == updated.Revision) return;
        foreach (var animation in animations.Values)
            if (!updated.GroupEffects.ContainsValue(animation.Kind)) animation.ClearFrames();
        bool resize = attachedLayout != null && attachedLayout.ShowCaptions != WantsCaptionRow;
        SuspendLayout();
        try { UpdateTabItems(); displayedRevision = updated.Revision; }
        finally { ResumeLayout(true); }
        if (resize && Host.Visible && attachedLayout.StillReserved(Host.StripBounds))
        {
            Rectangle slot = attachedLayout.Reserve(true);
            if (!slot.IsEmpty) Attach(slot, attachedLayout);
        }
    }
    private void UpdateTabItems()
    {
        toolsLabel.TextAlign = state.LabelAlignment;
        foreach (var id in buttons.Keys.Where(id => !state.Tabs.Any(t => t.Key == id)).ToArray())
        {
            if (id == activeKey) activeKey = null;
            var obsolete = buttons[id];
            buttons.Remove(id);
            Items.Remove(obsolete);
            obsolete.Dispose();
        }
        foreach (var slot in state.Tabs)
        {
            SavedPage page = slot.Page;
            PageTabButton button;
            if (!buttons.TryGetValue(slot.Key, out button))
            {
                var pageTab = new PageTabButton { DisplayStyle = ToolStripItemDisplayStyle.Text };
                SizeTab(pageTab);
                button = pageTab;
                var tab = button;
                tab.Click += delegate { Perform(delegate { var target = (SavedTab)tab.Tag; OpenSaved(target.Page, target); }); };
                tab.MouseUp += delegate(object sender, MouseEventArgs e)
                {
                    if (e.Button == MouseButtons.Right) TabMenuFor((SavedTab)tab.Tag).Show(Cursor.Position);
                    if (e.Button == MouseButtons.Middle) Perform(delegate { CloseTab((SavedTab)tab.Tag); });
                };
                buttons.Add(slot.Key, button);
            }
            else if (((SavedTab)button.Tag).Page.Id != page.Id)
            {
                button.SectionColor = Color.Empty;
                button.NextColorCheck = DateTime.MinValue;
                button.Invalidate();
            }
            button.Text = page.BookmarkTitle;
            button.AccessibleName = page.Caption;
            button.ToolTipText = page.Caption + (slot.Pinned ? "\nPinned tab" : "") + "\nClick × to close this tab. Right-click for tab options.";
            if (appearance.UsesCustomColors && button.SectionName != (page.Location == null ? null : page.Location.SectionName))
                button.Invalidate();
            button.Tag = slot;
        }
        int position = Items.IndexOf(bookmarkDivider) + 1;
        var used = new HashSet<string>();
        var known = state.KnownNotebooks();
        foreach (bool pinned in new[] { true, false })
        {
            // GroupBy keeps the order of first appearance and the saved order inside each notebook.
            var groups = state.Tabs.Where(tab => tab.Pinned == pinned).Select(tab => {
                var book = WorkingSet.BookFor(tab, known);
                var combined = !pinned && state.GroupByNotebook ? state.GroupFor(book.GroupKey) : null;
                return new { Tab = tab, Book = book, Combined = combined };
            }).ToLookup(entry => !pinned && state.GroupByNotebook ? (entry.Combined == null ? entry.Book.GroupKey : entry.Combined.Key) : "");
            // Pinned also holds independent Floaties, including before a first tab is pinned.
            var keys = pinned ? new[] { "" } : groups.Select(g => g.Key).OrderBy(state.NotebookPinOrder).ToArray();
            foreach (var groupKey in keys)
            {
                var group = groups[groupKey];
                var key = (pinned ? "p:" : "r:") + groupKey;
                var combined = pinned ? null : group.First().Combined;
                bool notebookGroup = !pinned && state.GroupByNotebook;
                used.Add(key);
                NotebookTabLabel label;
                if (!labels.TryGetValue(key, out label))
                {
                    labels.Add(key, label = new NotebookTabLabel(notebookGroup, pinned) {
                        Font = captionFont, Visible = false, Divider = new ToolStripSeparator()
                    });
                    SizeDivider(label.Divider);
                    AddCaption(label);
                }
                label.TextAlign = state.LabelAlignment;
                label.GroupKey = pinned ? WorkingSet.PinnedGroupKey : groupKey;
                if (pinned) floaties.SetPages(label, state.Floaties);
                var byNotebook = group.GroupBy(entry => entry.Book.GroupKey)
                    .OrderBy(g => combined == null ? 0 : combined.Books.IndexOf(g.Key)).ToArray();
                label.Books = byNotebook.Select(g => g.First().Book).ToArray();
                label.Notebook = !pinned && state.GroupByNotebook ? label.Books[0] : null;
                string caption = pinned ? "Pinned" : label.Notebook == null ? "" : String.Join(" / ", label.Books.Select(b => b.Name));
                label.IsCombined = combined != null;
                label.CanCollapse = (pinned || notebookGroup) && group.Skip(1).Any();
                bool stack = label.IsCombined ? !combined.Expanded : state.CollapsedGroups.ContainsKey(label.GroupKey);
                label.Collapsed = label.CanCollapse && stack;
                // Keep an already-open list alive for its last row so consecutive close clicks still work.
                bool lastOpenRow = stack && group.Any() && label.ListButton != null && label.ListButton.DropDown.Visible;
                if (label.Collapsed || lastOpenRow)
                {
                    label.Representative = combined == null ? state.CollapsedGroups[label.GroupKey] : combined.SelectedTab;
                    if (label.ListButton == null)
                    {
                        label.ListButton = new GroupListButton { Tag = label };
                        label.ListButton.DropDownOpening += delegate { Perform(delegate { BuildGroupMenu(label); }); };
                        label.ListButton.DropDownClosed += delegate { FinishSingleTabMenu(label); };
                    }
                    // The menu and its previews use the same page slots and notebook order.
                    label.ListButton.MenuSections = pinned ? new[] { group.Select(e => buttons[e.Tab.Key]).ToArray() } :
                        byNotebook.Select(g => g.Select(e => buttons[e.Tab.Key]).ToArray()).ToArray();
                    label.ListButton.ShowExpandArrow = label.Collapsed;
                    label.ListButton.AccessibleName = "Choose a tab from " + caption;
                    label.ListButton.ToolTipText = label.ListButton.AccessibleName;
                    // The shared session can change while this window's tab list is open.
                    if (label.IsCombined && label.ListButton.DropDown.Visible &&
                        !label.ListButton.DropDownItems.OfType<BookmarkHeader>().Select(h => h.Notebook.GroupKey)
                            .SequenceEqual(label.Books.Select(b => b.GroupKey)))
                        RefreshOpenGroupMenu(label);
                }
                else if (label.ListButton != null)
                {
                    var obsolete = label.ListButton;
                    label.ListButton = null;
                    obsolete.Dispose();
                }
                if (label.Text != caption)
                {
                    label.Text = label.AccessibleName = caption;
                    notice.SetToolTip(label, label.Text + Environment.NewLine + label.AccessibleDescription);
                }
                if (label.Pin != null)
                {
                    string close = "Close all tabs in " + caption;
                    if (label.CloseGroup.AccessibleName != close)
                    {
                        label.CloseGroup.AccessibleName = close;
                        notice.SetToolTip(label.CloseGroup, close);
                    }
                    label.Pin.Checked = state.NotebookPinOrder(groupKey) != Int32.MaxValue;
                    string action = (label.Pin.Checked ? "Unpin " : "Pin ") + caption + " notebook group";
                    if (label.Pin.AccessibleName != action)
                    {
                        label.Pin.AccessibleName = action;
                        notice.SetToolTip(label.Pin, action);
                    }
                }
                StyleCaption(label);
                foreach (var entry in label.IsCombined ? byNotebook.SelectMany(g => g) : group)
                {
                    var button = buttons[entry.Tab.Key];
                    button.Group = label;
                    PlaceItem(button, position++);
                }
                if (label.ListButton != null) PlaceItem(label.ListButton, position++);
                if (pinned) PlaceItem(emptyPinned, position++);
                PlaceItem(label.Divider, position++);
            }
        }
        foreach (string key in labels.Keys.Where(key => !used.Contains(key)).ToArray())
        {
            labels[key].Divider.Dispose();
            if (labels[key].ListButton != null) labels[key].ListButton.Dispose();
            labels[key].Dispose();
            labels.Remove(key);
        }
        Host.Captions.Visible = WantsCaptionRow;
        if (floatingPage != null && !state.Floaties.Any(floatingPage.Matches)) CloseFloatieViewer();
        if (attachedLayout != null) attachedLayout.ShowCaptions = WantsCaptionRow;
        PerformLayout();
    }
    private void PlaceItem(ToolStripItem item, int index)
    {
        if (Items.IndexOf(item) == index) return;
        Items.Remove(item);
        Items.Insert(index, item);
    }
    private void FinishSingleTabMenu(NotebookTabLabel label)
    {
        if (label.CanCollapse || label.IsDisposed || IsDisposed || Disposing || !IsHandleCreated) return;
        // WinForms is finishing mouse/keyboard handling on this dropdown. Dispose it after the event returns.
        var list = label.ListButton;
        BeginInvoke((Action)delegate {
            if (label.IsDisposed || list == null || list.IsDisposed || label.ListButton != list || label.CanCollapse || list.DropDown.Visible) return;
            label.ListButton = null;
            list.Dispose();
            PerformLayout();
        });
    }
    protected override void OnLayout(LayoutEventArgs e)
    {
        if (appearance != null && stop != null) FitNotebookGroups();
        base.OnLayout(e);
        if (appearance != null && Host != null) AlignNotebookCaptions();
    }
    protected override void OnMouseUp(MouseEventArgs e)
    {
        base.OnMouseUp(e);
        if (e.Button != MouseButtons.Right || GetItemAt(e.Location) != null || !WantsCaptionRow) return;
        // The exposed band between and beside tabs belongs to the strip window.
        var group = labels.Values.FirstOrDefault(label => label.Visible && label.Buttons != null && label.EffectBounds.Contains(e.Location));
        if (group != null) groupMenu.Show(group, group.PointToClient(PointToScreen(e.Location)));
    }
    protected override void OnPaintBackground(PaintEventArgs e)
    {
        base.OnPaintBackground(e);
        Host.PaintBackdrop(e.Graphics, e.ClipRectangle, Left);
        if (appearance != null && appearance.UsesCustomColors && !highContrast)
        {
            // Use only spare space. The ornament never takes width from a tab or covers a command.
            int left = 0, right = DisplayRectangle.Right;
            foreach (ToolStripItem item in DisplayedItems)
            {
                if (item.Alignment == ToolStripItemAlignment.Right) right = Math.Min(right, item.Bounds.Left);
                else if (item != OverflowButton) left = Math.Max(left, item.Bounds.Right);
            }
            appearance.PaintThemeArt(e.Graphics, left, right, Height);
        }
        // The caption and the tab strip have separate windows. Continue each visible
        // caption's fill across the tab row before WinForms paints the individual tabs.
        foreach (var label in Host.Captions.Controls.OfType<NotebookTabLabel>())
        {
            if (!label.Visible) continue;
            var band = new Rectangle(label.Left, 0, label.Width, Height);
            if (!label.GroupFill.IsEmpty)
                using (var fill = new SolidBrush(label.GroupFill)) e.Graphics.FillRectangle(fill, band);
            if (label.BandColors != null)
            {
                var saved = e.Graphics.Save();
                e.Graphics.TranslateTransform(label.Left, 0);
                label.PaintSegments(e.Graphics, 0, Height);
                e.Graphics.Restore(saved);
            }
        }
        // Keep effects on the background, including the gaps between tabs when captions are hidden.
        foreach (var group in animatedGroups)
            group.PaintEffect(e.Graphics, group.EffectBounds, group.EffectBounds.Location);
    }
    private void ShowDropFrame(NotebookTabLabel target, NotebookTabLabel source, int opacity)
    {
        dropTarget = source == null ? null : target;
        if (source == null) target.DropFrame = null;
        else
        {
            if (target.DropFrame == null) target.DropFrame = new GroupDropFrame(this, target, source);
            target.DropFrame.Opacity = opacity;
        }
        if (IsDisposed || Disposing || !Host.IsHandleCreated || !Host.Visible) return;
        var bounds = target.EffectBounds;
        bounds.Offset(Location);
        NativeLayout.RepaintChildren(Host.Handle, bounds);
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        if (dropTarget != null && dropTarget.Visible)
            dropTarget.DropFrame.Paint(e.Graphics, dropTarget.EffectBounds.Location);
    }
    private void AlignNotebookCaptions()
    {
        var tools = MenuTabBounds;
        toolsLabel.Align(tools.Left, tools.Right, Host.Captions.Height, appearance.Dpi, GroupEndPadding(toolsLabel));
        // Use the final main-row item bounds. Overflow pages and notebook names consume no caption width.
        var visible = Items.OfType<PageTabButton>().Where(t => t.Available && t.Placement == ToolStripItemPlacement.Main).ToLookup(t => t.Group);
        animatedGroups.Clear();
        foreach (var label in labels.Values)
        {
            var tabs = visible[label];
            var first = tabs.FirstOrDefault();
            bool placeholder = label.Pinned && emptyPinned.Available && emptyPinned.Placement == ToolStripItemPlacement.Main;
            if (label.Buttons != null && ((!placeholder && first == null) || !WantsCaptionRow)) label.Buttons.Hide();
            if (!placeholder && first == null) { label.Hide(); continue; }
            int pad = GroupEndPadding(label);
            int captionHeight = WantsCaptionRow ? Host.Captions.Height : 0;
            int buttonSpace = GroupButtonSpace(label);
            int firstItemLeft = placeholder ? emptyPinned.Bounds.Left + pad + buttonSpace : first.Bounds.Left;
            int lastItemRight = placeholder ? emptyPinned.Bounds.Right - pad :
                label.ListButton == null ? tabs.Last().Bounds.Right : label.ListButton.Bounds.Right;
            int left = Math.Max(0, firstItemLeft - pad - buttonSpace);
            int right = lastItemRight + pad;
            label.EffectBounds = new Rectangle(left, AtBottom ? -captionHeight : 0, right - left, Height + captionHeight);
            label.Dpi = appearance.Dpi;
            if (label.Animation != null) animatedGroups.Add(label);
            if (!WantsCaptionRow) { label.Hide(); continue; }
            label.Align(firstItemLeft, lastItemRight, captionHeight, appearance.Dpi, pad, buttonSpace);
            label.Show();
            if (label.Pinned) floaties.Align(label, appearance.Dpi);
            if (label.Buttons != null)
            {
                // Extend the grid into the leading inset, keeping its right edge and the first tab in place.
                label.Buttons.Place(new Rectangle(Left + left, Host.Padding.Top,
                    label.Buttons.GridWidth(appearance.Dpi) + pad, label.EffectBounds.Height));
                label.Buttons.Show();
            }
        }
        UpdateEffectTimer();
        ReanchorFloatie();
    }
    private void UpdateEffectTimer()
    {
        if (!Disposing && !IsDisposed && effectTimer != null)
            effectTimer.Enabled = allowAnimation && Visible && animatedGroups.Count != 0;
    }
    private int GroupEndPadding(NotebookTabLabel label)
    {
        return WantsCaptionRow && !label.GroupFill.IsEmpty ? TabMargin(appearance.Dpi).Horizontal : 0;
    }
    private int GroupButtonSpace(NotebookTabLabel label)
    {
        return WantsCaptionRow && label.Buttons != null ? label.Buttons.GridWidth(appearance.Dpi) + TabMargin(appearance.Dpi).Horizontal : 0;
    }
    private void FitNotebookGroups()
    {
        var all = Items.OfType<PageTabButton>().Where(t => t.Group != null).ToList();
        var tabs = new List<PageTabButton>();
        int iconWidth = HostChrome.Px(20, appearance.Dpi);
        foreach (var group in all.GroupBy(t => t.Group))
        {
            foreach (var tab in group) { tab.WidthLimit = 0; tab.CaptionWidth = 0; }
            var label = group.Key;
            if (WantsCaptionRow && label.Pinned && state.Floaties.Count != 0)
                group.First().CaptionWidth = floaties.DesiredWidth(label, appearance.Dpi);
            if (label.ListButton == null) { tabs.AddRange(group); continue; }
            var face = group.FirstOrDefault(t => ((SavedTab)t.Tag).Key == activeKey) ??
                group.FirstOrDefault(t => ((SavedTab)t.Tag).Key == label.Representative) ?? group.First();
            if (WantsCaptionRow && label.Pinned && state.Floaties.Count != 0)
                face.CaptionWidth = Math.Max(0, floaties.DesiredWidth(label, appearance.Dpi) - iconWidth);
            tabs.Add(face);
            foreach (var tab in group.Where(t => t != face))
            {
                tab.ShowCollapseArrow = false;
                tab.Available = false;
            }
        }
        var visible = new HashSet<PageTabButton>();
        var margin = TabMargin(appearance.Dpi);
        MoreTabs.Margin = margin;
        newTab.TabWidth = HostChrome.Px(25, appearance.Dpi);
        bool showDividers = !ShowGroupColors;
        int dividerWidth = showDividers ? bookmarkDivider.Width : 0;
        int toolsEndMargin = GroupEndPadding(toolsLabel) + margin.Right;
        // When Bookmarks is hidden, Settings takes its place at the notebook icon's inset.
        options.TabWidth = bookmarks.Available ? newTab.TabWidth : Math.Max(bookmarks.TabWidth, newTab.TabWidth);
        int commandWidth = Math.Max(OverflowButton.Width, HostChrome.Px(16, appearance.Dpi));
        int space = DisplayRectangle.Width - options.TabWidth - newTab.TabWidth - toolsEndMargin - commandWidth;
        if (bookmarks.Available) space -= bookmarks.TabWidth;
        var groups = tabs.ToLookup(t => t.Group);
        var captionWidths = groups.ToDictionary(g => g.Key, g => WantsCaptionRow ?
            Math.Max(0, g.Key.MinimumTabSpan(appearance.Dpi) - (g.Key.ListButton == null ? 0 : iconWidth)) : 0);
        var groupWidths = groups.ToDictionary(g => g.Key, g => dividerWidth + 2 * GroupEndPadding(g.Key) + GroupButtonSpace(g.Key) +
            (g.Key.ListButton == null ? 0 : iconWidth));
        var tools = toolGroup.OfType<ToolButton>().Where(t => t.Available).ToArray();
        int toolsWidth = tools.Sum(tool => tool.TabWidth);
        var preferred = tabs.ToDictionary(t => t, t =>
            t.StripSize(Size.Empty, t.Group.CanCollapse && !t.Group.Collapsed && t == groups[t.Group].First()).Width);
        int readable = HostChrome.Px(104, appearance.Dpi);
        int minimumTotal = groups.Sum(g => groupWidths[g.Key] + margin.Horizontal +
            Math.Max(captionWidths[g.Key], g.Sum(t => Math.Min(preferred[t], readable)) + (g.Count() - 1) * margin.Horizontal));
        NotebookTabLabel pinned;
        bool showEmpty = WantsCaptionRow && labels.TryGetValue("p:", out pinned) && !all.Any(t => t.Group.Pinned);
        int shelfWidth = 0;
        if (showEmpty)
        {
            pinned = labels["p:"];
            int grid = GroupButtonSpace(pinned) + 2 * GroupEndPadding(pinned);
            int captionSpace = Math.Max(0, space - toolsWidth - dividerWidth - grid - margin.Horizontal);
            int extra = Math.Max(0, captionSpace - minimumTotal);
            int minimumShelf = floaties.DesiredWidth(pinned, appearance.Dpi, 0);
            if (state.Floaties.Count != 0)
            {
                minimumShelf += HostChrome.Px(17, appearance.Dpi);
                int activeWidth = groupWidths.Count == 0 ? 0 : readable + groupWidths.Values.Max() + HostChrome.Px(50, appearance.Dpi);
                extra = Math.Max(extra, Math.Min(minimumShelf, captionSpace - activeWidth));
            }
            showEmpty = extra >= minimumShelf;
            shelfWidth = grid + floaties.DesiredWidth(pinned, appearance.Dpi, extra);
        }
        emptyPinned.Available = showEmpty;
        if (showEmpty)
        {
            // The shelf substitutes for a page tab, including its half of each inter-group gap.
            emptyPinned.Margin = margin;
            emptyPinned.Width = shelfWidth;
            space -= shelfWidth + margin.Horizontal + dividerWidth;
        }
        // Size for the largest possible count so crossing 9/10 hidden tabs never oscillates on resize.
        string digits = new string('8', all.Count.ToString().Length);
        int countWidth = TextRenderer.MeasureText(digits + " more", Font).Width + HostChrome.Px(16, appearance.Dpi);
        int largestGroup = groups.Count == 0 ? 0 : groupWidths.Values.Max();
        var active = tabs.FirstOrDefault(t => ((SavedTab)t.Tag).Key == activeKey);
        int priorityWidth = active == null ? readable : Math.Max(readable, captionWidths[active.Group]);
        bool collapseTools = space - toolsWidth < minimumTotal && space - toolsWidth <
            countWidth + margin.Horizontal * 2 + priorityWidth + largestGroup;
        foreach (var tool in tools) tool.Overflow = collapseTools ? ToolStripItemOverflow.Always : ToolStripItemOverflow.Never;
        foreach (var tool in toolGroup)
            tool.Margin = new Padding(0, margin.Top, tool == newTab ? toolsEndMargin : 0, margin.Bottom);
        if (!collapseTools) space -= toolsWidth;
        bool singleActiveFits = tabs.Count == 1 && ((SavedTab)tabs[0].Tag).Key == activeKey &&
            space >= Math.Max(HostChrome.Px(48, appearance.Dpi), captionWidths[tabs[0].Group]) + margin.Horizontal + largestGroup;
        bool needsMenu = minimumTotal > space && tabs.Count > 0 && !singleActiveFits;
        bool compact = needsMenu && space < countWidth + margin.Horizontal * 2 + priorityWidth + largestGroup;
        if (needsMenu)
        {
            if (compact)
            {
                // Compact mode shows only the count, with three logical pixels on either side.
                countWidth = TextRenderer.MeasureText(digits, Font, Size.Empty, TextFormatFlags.NoPadding).Width + 2 * HostChrome.Px(3, appearance.Dpi);
                int compactPicker = HostChrome.Px(20, appearance.Dpi);
                space += newTab.TabWidth - compactPicker;
                newTab.TabWidth = compactPicker;
            }
            space -= countWidth + margin.Horizontal + dividerWidth;
        }
        // Items are already in pinned-first strip order. Reserve the active slot first,
        // then spend the remaining space on the other tabs without changing their order.
        var captionReserve = new Dictionary<NotebookTabLabel, int>();
        foreach (var tab in tabs.OrderByDescending(t => ((SavedTab)t.Tag).Key == activeKey))
        {
            var saved = (SavedTab)tab.Tag;
            int reserved;
            bool first = !captionReserve.TryGetValue(tab.Group, out reserved);
            int overhead = margin.Horizontal + (first ? groupWidths[tab.Group] : 0);
            int floor = first ? captionWidths[tab.Group] : 0;
            int available = space - overhead + reserved;
            if (available < floor) continue;
            int width = Math.Min(preferred[tab], readable);
            if (width > available)
            {
                if (saved.Key != activeKey && !saved.Pinned && (tab.Group.Pin == null || !tab.Group.Pin.Checked)) continue;
                if (available < HostChrome.Px(saved.Key == activeKey ? 48 : 70, appearance.Dpi)) continue;
                width = available;
            }
            tab.WidthLimit = width;
            visible.Add(tab);
            // The first visible page reserves the full caption. Additional pages and their
            // intervening gaps count toward that same span.
            int cost = first ? overhead + Math.Max(width, floor) : Math.Max(0, width + overhead - reserved);
            space -= cost;
            captionReserve[tab.Group] = first ? Math.Max(0, floor - width) : Math.Max(0, reserved - width - overhead);
        }
        foreach (var group in tabs.Where(visible.Contains).GroupBy(t => t.Group))
        {
            int extra = captionReserve[group.Key], count = group.Count();
            if (extra == 0) continue;
            foreach (var tab in group)
            {
                int share = extra / count;
                count--;
                extra -= share;
                tab.WidthLimit += share;
                tab.CaptionWidth = Math.Max(tab.CaptionWidth, tab.WidthLimit);
                preferred[tab] = Math.Max(preferred[tab], tab.WidthLimit);
            }
        }
        if (needsMenu && visible.Count == tabs.Count) space += countWidth + margin.Horizontal + dividerWidth;
        // Give the first preview its expand arrow when it fits beside a usable page tab.
        // The second preview only uses otherwise free space.
        foreach (var face in tabs.Where(t => visible.Contains(t) && t.Group.ListButton != null)
            .OrderByDescending(t => ((SavedTab)t.Tag).Key == activeKey))
        {
            int needed = Math.Max(0, iconWidth - space);
            int floor = HostChrome.Px(((SavedTab)face.Tag).Key == activeKey ? 48 : 70, appearance.Dpi);
            if (face.Group.Collapsed && face.WidthLimit - needed >= floor)
            {
                face.WidthLimit -= needed;
                space += needed;
            }
            space -= face.Group.ListButton.FitPreviews(face, iconWidth, space);
        }
        // Restore width evenly to the visible titles, stopping at each title's natural width.
        var growing = tabs.Where(t => visible.Contains(t) && t.WidthLimit < preferred[t]).ToList();
        while (space > 0 && growing.Count > 0)
        {
            int share = Math.Max(1, space / growing.Count);
            foreach (var tab in growing)
            {
                int extra = Math.Min(Math.Min(share, space), preferred[tab] - tab.WidthLimit);
                tab.WidthLimit += extra;
                space -= extra;
            }
            growing.RemoveAll(t => t.WidthLimit == preferred[t]);
        }
        var hiddenTabs = all.Where(t => !visible.Contains(t) && (t.Group.ListButton == null || !captionReserve.ContainsKey(t.Group))).ToList();
        int hidden = hiddenTabs.Count;
        if (MoreTabs.DropDown.Visible && !MoreTabs.DropDownItems.OfType<PageTabButton>().Select(t => ((SavedTab)t.Tag).Key)
            .SequenceEqual(hiddenTabs.Select(t => ((SavedTab)t.Tag).Key))) MoreTabs.HideDropDown();
        if (hidden > 0)
        {
            MoreTabs.ShowDropDownArrow = !compact;
            MoreTabs.TabWidth = countWidth;
            MoreTabs.Text = compact ? hidden.ToString() : hidden + " more";
            MoreTabs.AccessibleName = MoreTabs.ToolTipText = hidden + (hidden == 1 ? " more open tab" : " more open tabs");
        }
        MoreTabs.Available = hidden > 0;
        foreach (var group in groups)
        {
            var first = group.FirstOrDefault(t => visible.Contains(t));
            var last = group.LastOrDefault(t => visible.Contains(t));
            int pad = GroupEndPadding(group.Key);
            var list = group.Key.ListButton;
            if (list != null)
            {
                list.Available = first != null;
                list.Margin = new Padding(0, 0, margin.Right + pad, margin.Bottom + pad);
            }
            foreach (var tab in group)
            {
                bool showArrow = group.Key.CanCollapse && !group.Key.Collapsed && tab == first;
                if (tab.ShowCollapseArrow != showArrow)
                {
                    tab.ShowCollapseArrow = showArrow;
                    tab.Invalidate();
                }
                int rightMargin = margin.Right;
                if (tab == last) rightMargin = list == null ? margin.Right + pad : 0;
                tab.Margin = new Padding(margin.Left + (tab == first ? pad + GroupButtonSpace(group.Key) : 0), 0,
                    rightMargin, margin.Bottom + pad);
                tab.Overflow = ToolStripItemOverflow.Never;
                tab.Available = visible.Contains(tab);
            }
        }
        bookmarkDivider.Available = showDividers && (visible.Count != 0 || showEmpty || hidden > 0);
        var lastGroup = all.Where(visible.Contains).Select(t => t.Group).LastOrDefault();
        foreach (var label in labels.Values)
            label.Divider.Available = showDividers && (captionReserve.ContainsKey(label) || (label.Pinned && showEmpty)) &&
                (hidden > 0 || (lastGroup != null && label != lastGroup));
    }
    private void BuildGroupMenu(NotebookTabLabel label)
    {
        var popup = label.ListButton.DropDown;
        popup.MinimumSize = popup.MaximumSize = Size.Empty;
        popup.Font = tabFont;
        var menu = label.ListButton.DropDownItems;
        ClearMenu(menu);
        var sections = label.ListButton.MenuSections;
        string groupKey = label.GroupKey;
        for (int i = 0; i < sections.Length; i++)
        {
            if (label.Pinned) menu.Add(new BookmarkHeader(label.Text, label.GroupFill));
            else
            {
                var book = label.Books[i];
                Action detach = null;
                if (label.CanSeparateNotebook)
                    detach = () => Perform(delegate {
                        // Separating a pair disposes the list button along with its group.
                        if (popup.Visible) popup.Close(ToolStripDropDownCloseReason.ItemClicked);
                        SeparateNotebook(groupKey, book.GroupKey);
                    });
                menu.Add(NotebookHeading(book, detach));
            }
            foreach (var page in sections[i]) AddGroupPage(menu, label, page);
        }
        if (!WantsCaptionRow)
        {
            menu.Add(new ToolStripSeparator());
            menu.Add(EffectMenu(groupKey));
        }
        SizePageMenu(popup);
    }
    private BookmarkHeader NotebookHeading(BookmarkNotebook book, Action detach = null)
    {
        Color fill = state.ThemesEnabled ? appearance.NotebookCover(book.Color, book.GroupKey) : Color.Empty;
        return new BookmarkHeader(book.Name, fill, book, detach);
    }
    private void AddGroupPage(ToolStripItemCollection menu, NotebookTabLabel label, PageTabButton button)
    {
        var tab = (SavedTab)button.Tag;
        bool current = tab.Key == activeKey;
        var row = new PageMenuRow(tab.Page, tab.Page.Location, button.GroupSectionColor, current, current ? selectedTabFont : tabFont,
            captionFont, appearance.Dpi, AtBottom, () => Perform(delegate { CloseListedTab(label, tab); })) { Tag = tab.Key };
        row.Click += delegate { Perform(delegate {
            ApplyState(store.Read());
            var selected = state.Tabs.Find(t => t.Key == tab.Key);
            if (selected != null) OpenSaved(selected.Page, selected);
        }); };
        menu.Add(row);
    }
    private void CloseListedTab(NotebookTabLabel label, SavedTab tab)
    {
        var list = label.ListButton;
        var popup = list.DropDown;
        int index = popup.Items.OfType<PageMenuRow>().TakeWhile(row => (string)row.Tag != tab.Key).Count();
        CloseTab(tab);
        if (popup.IsDisposed || !popup.Visible) return;
        if (label.IsDisposed || list.IsDisposed || label.ListButton != list || !list.Available)
        {
            popup.Close();
            return;
        }
        if (popup.Items.OfType<PageMenuRow>().Any(row => (string)row.Tag == tab.Key))
            RefreshOpenGroupMenu(label);
        var rows = popup.Items.OfType<PageMenuRow>().ToArray();
        if (rows.Length > 0) rows[Math.Min(index, rows.Length - 1)].Select();
    }
    private void RefreshOpenGroupMenu(NotebookTabLabel label)
    {
        var list = label.ListButton;
        var popup = list.DropDown;
        var selected = popup.Items.OfType<PageMenuRow>().FirstOrDefault(row => row.Selected);
        var selectedKey = selected == null ? null : (string)selected.Tag;
        popup.SuspendLayout();
        try { BuildGroupMenu(label); }
        finally { popup.ResumeLayout(true); }
        list.AlignOpenMenu();
        if (selectedKey != null)
        {
            var row = popup.Items.OfType<PageMenuRow>().FirstOrDefault(item => (string)item.Tag == selectedKey);
            if (row != null) row.Select();
        }
    }
    private void AddCollapseCommand(ToolStripItemCollection menu, NotebookTabLabel label)
    {
        bool collapse = !label.Collapsed;
        menu.Add((collapse ? "Collapse " : "Expand ") + (label.Pinned ? "pinned tabs" : "notebook tabs"), null,
            delegate { Perform(delegate { SetGroupCollapsed(label, collapse); }); });
    }
    private void SetGroupCollapsed(NotebookTabLabel label, bool collapsed)
    {
        string selected = label.Representative;
        PageTabButton active;
        if (activeKey != null && buttons.TryGetValue(activeKey, out active) && active.Group == label) selected = activeKey;
        ApplyState(store.Change(s => s.SetGroupCollapsed(label.GroupKey, collapsed, selected)));
    }
    private void AddSeparateCommand(ToolStripItemCollection menu, string key)
    {
        menu.Add("Separate notebook groups", null, delegate { Perform(delegate { ApplyState(store.Change(s => s.Separate(key))); }); });
    }
    private void SeparateNotebook(string groupKey, string bookKey)
    {
        ApplyState(store.Change(s => s.SeparateNotebook(groupKey, bookKey)));
    }
    private void BuildOverflowMenu()
    {
        var menu = MoreTabs.DropDownItems;
        var popup = MoreTabs.DropDown;
        popup.MaximumSize = popup.MinimumSize = Size.Empty;
        ClearMenu(menu);
        foreach (var group in Items.OfType<PageTabButton>().Where(t => !t.Available &&
            (t.Group.ListButton == null || !t.Group.ListButton.Available)).GroupBy(t => t.Group))
        {
            string heading = group.Key.Text;
            if (heading.Length != 0 || state.Tabs.Any(t => t.Pinned))
                menu.Add(new BookmarkHeader(heading.Length == 0 ? "Open tabs" : heading, group.Key.GroupFill));
            foreach (var source in group)
            {
                var saved = (SavedTab)source.Tag;
                var row = new PageTabButton {
                    Text = group.Key.Notebook == null ? saved.Page.Caption : saved.Page.BookmarkTitle,
                    Tag = saved, SectionColor = source.SectionColor, Dpi = appearance.Dpi,
                    AccessibleName = saved.Page.Caption, ToolTipText = saved.Page.Caption,
                    DisplayStyle = ToolStripItemDisplayStyle.Text, Padding = source.Padding, Margin = Padding.Empty
                };
                row.Click += delegate {
                    MoreTabs.HideDropDown();
                    Perform(delegate {
                        ApplyState(store.Read());
                        PageTabButton current;
                        if (buttons.TryGetValue(saved.Key, out current))
                        {
                            var target = (SavedTab)current.Tag;
                            OpenSaved(target.Page, target);
                        }
                    });
                };
                row.MouseUp += delegate(object sender, MouseEventArgs e) {
                    if (e.Button == MouseButtons.Middle) { MoreTabs.HideDropDown(); Perform(delegate { CloseTab(saved); }); }
                    if (e.Button == MouseButtons.Right) TabMenuFor(saved).Show(Cursor.Position);
                };
                menu.Add(row);
            }
        }
        if (menu.Count > 0)
        {
            SizePageMenu(popup);
            popup.MaximumSize = new Size(popup.MinimumSize.Width + popup.Padding.Horizontal, 0);
        }
    }
    internal ContextMenuStrip TabMenuFor(SavedTab tab)
    {
        ClearMenu(tabMenu.Items);
        tabMenu.Items.Add("Open in new tab", null, delegate { Perform(delegate { OpenSaved(tab.Page, newTab: true); }); });
        tabMenu.Items.Add(tab.Pinned ? "Unpin tab" : "Pin tab", null, delegate { Perform(delegate { SetPinned(tab.Key, !tab.Pinned); }); });
        PageTabButton button;
        if (buttons.TryGetValue(tab.Key, out button) && button.Group.Pin != null)
        {
            string key = button.Group.GroupKey;
            bool pin = !button.Group.Pin.Checked;
            tabMenu.Items.Add(pin ? "Pin notebook group" : "Unpin notebook group", null,
                delegate { Perform(delegate { SetNotebookPinned(key, pin); }); });
            var destinations = labels.Values.Where(l => l.Pin != null && l != button.Group).OrderBy(l => l.Text).ToList();
            if (destinations.Count > 0)
            {
                var combine = new ToolStripMenuItem("Combine group with");
                combine.DropDown.Renderer = appearance;
                foreach (var destination in destinations)
                {
                    string target = destination.GroupKey;
                    combine.DropDownItems.Add(destination.Text.Replace("&", "&&"), null,
                        delegate { Perform(delegate { ApplyState(store.Change(s => s.Combine(target, key, activeKey))); }); });
                }
                tabMenu.Items.Add(combine);
            }
            if (button.Group.CanSeparateNotebook)
            {
                var book = WorkingSet.BookFor((SavedTab)button.Tag, state.KnownNotebooks());
                tabMenu.Items.Add("Separate " + book.Name.Replace("&", "&&") + " from group", null,
                    delegate { Perform(delegate { SeparateNotebook(key, book.GroupKey); }); });
            }
            if (button.Group.IsCombined) AddSeparateCommand(tabMenu.Items, key);
        }
        if (button != null && button.Group.CanCollapse) AddCollapseCommand(tabMenu.Items, button.Group);
        tabMenu.Items.Add("Bookmark this tab", null, delegate { Perform(delegate { SaveBookmark(tab.Page); }); });
        tabMenu.Items.Add("Close tab", null, delegate { Perform(delegate { CloseTab(tab); }); });
        return tabMenu;
    }
    private ToolStripMenuItem EffectMenu(string key)
    {
        var menu = new ToolStripMenuItem("Apply effect");
        menu.DropDown.Renderer = appearance;
        GroupEffect selected = state.EffectFor(key);
        foreach (GroupEffect effect in Enum.GetValues(typeof(GroupEffect)))
        {
            var choice = new ToolStripMenuItem(GroupAnimation.DisplayName(effect)) { Checked = selected == effect };
            choice.Click += delegate { Perform(delegate { ApplyState(store.Change(s => s.SetGroupEffect(key, effect))); }); };
            menu.DropDownItems.Add(choice);
        }
        return menu;
    }
    private void SetPinned(string key, bool pinned)
    {
        ApplyState(store.Change(s => {
            if (!s.SetPinned(key, pinned)) return false;
            if (key == activeKey) s.RememberGroupSelection(key);
            return true;
        }));
        RefreshActive();
    }
    private void SetNotebookPinned(string key, bool pinned)
    {
        ApplyState(store.Change(s => s.SetNotebookPinned(key, pinned)));
    }
    internal static void ClearMenu(ToolStripItemCollection items, int keep = 0)
    {
        while (items.Count > keep) { var item = items[keep]; items.RemoveAt(keep); item.Dispose(); }
    }
    internal void CloseTab(SavedTab tab)
    {
        if (pendingTab != null && pendingTab.Key == tab.Key) pendingTab = null;
        ApplyState(store.Change(s => s.Tabs.RemoveAll(t => t.Key == tab.Key) > 0));
        RefreshActive();
    }
    private void CloseNotebookGroup(string groupKey)
    {
        ApplyState(store.Change(s => s.CloseGroup(groupKey)));
        // OneNote may still navigate to a just-closed tab. Let RefreshActive finish
        // that request so the arriving page cannot replace a surviving tab.
        RefreshActive();
    }
    internal void SaveBookmark(SavedPage page)
    {
        if (page == null) return;
        BookmarkLocation owner;
        if (pages.PageLocations(new[] { page.Id }).TryGetValue(page.Id, out owner))
            page = new SavedPage(page.Id, page.Caption, page.Link, owner);
        ApplyState(store.Change(s => WorkingSet.Keep(s.Bookmarks, page)));
    }
    internal void RemoveBookmark(SavedPage page)
    {
        ApplyState(store.Change(s => s.Bookmarks.RemoveAll(page.Matches) > 0));
    }
    private void BuildBookmarksMenu()
    {
        ApplyState(store.Read());
        var menu = bookmarks.DropDownItems;
        ClearMenu(menu);
        bookmarks.DropDown.MinimumSize = Size.Empty;
        menu.Add("Bookmark current page", null, delegate { Perform(delegate { SaveBookmark(CaptureCurrent()); }); });
        if (state.Bookmarks.Count == 0) return;
        var owners = pages.PageLocations(state.Bookmarks.Select(page => page.Id), true);
        if (state.Bookmarks.Any(p => owners.ContainsKey(p.Id) && !owners[p.Id].SameAs(p.Location)))
        {
            // The menu can still use live colors if the optional offline cache cannot be written.
            try { ApplyState(store.Change(s => s.UpdateBookmarkOwners(owners))); }
            catch (System.IO.IOException) { }
            catch (UnauthorizedAccessException) { }
        }
        if (state.Bookmarks.Count == 0) return;
        var booksById = owners.Values.Select(o => o.Notebook).Concat(state.Bookmarks.Select(p => p.Notebook).Where(n => n != null))
            .GroupBy(n => n.Id).ToDictionary(g => g.Key, g => g.First());
        var known = booksById.Values.ToLookup(n => n.Name, StringComparer.CurrentCultureIgnoreCase);
        var entries = state.Bookmarks.Select(page => {
            BookmarkLocation location;
            if (!owners.TryGetValue(page.Id, out location)) location = page.Location;
            var book = location != null ? booksById[location.Notebook.Id] : page.NotebookForMenu();
            if (book.Id.Length == 0 && known[book.Name].Count() == 1) book = known[book.Name].First();
            return new { Page = page, Book = book, Location = location };
        }).ToList();
        var activeTab = state.Tabs.Find(t => t.Key == activeKey);
        var groups = entries.GroupBy(item => item.Book.GroupKey)
          .OrderBy(group => group.First().Book.Name, StringComparer.CurrentCultureIgnoreCase);
        foreach (var group in groups)
        {
            var book = group.First().Book;
            menu.Add(NotebookHeading(book));
            foreach (var entry in group)
            {
                var page = entry.Page;
                bool current = activeTab != null && page.Matches(activeTab.Page);
                Color accent = entry.Location == null ? Color.Empty : entry.Location.SectionColor;
                var font = current ? selectedTabFont : tabFont;
                var row = new PageMenuRow(page, entry.Location, accent, current, font, captionFont, appearance.Dpi, AtBottom) { Tag = page };
                row.Click += delegate { Perform(delegate { OpenSaved(page); }); };
                menu.Add(row);
            }
        }
        SizePageMenu(bookmarks.DropDown);
    }
    private void SizePageMenu(ToolStripDropDown menu)
    {
        int screenWidth = Screen.FromControl(this).WorkingArea.Width;
        var rows = menu.Items.OfType<PageMenuRow>().ToArray();
        if (rows.Length > 0)
        {
            int column = Math.Min(rows.Max(row => row.MeasuredSectionWidth), Math.Max(0, screenWidth - HostChrome.Px(90, appearance.Dpi)));
            foreach (var row in rows) row.SectionWidth = column;
        }
        int contentWidth = menu.Items.Cast<ToolStripItem>().Max(item => item.GetPreferredSize(Size.Empty).Width);
        // The native menu measures only standard text and icon columns. Widen both the popup and its hit targets.
        int border = 2 * SystemInformation.BorderSize.Width;
        int width = Math.Min(screenWidth - border, Math.Max(contentWidth, menu.GetPreferredSize(Size.Empty).Width - border));
        foreach (ToolStripItem item in menu.Items)
        {
            int height = item.GetPreferredSize(Size.Empty).Height;
            item.AutoSize = false;
            item.Size = new Size(width - item.Margin.Horizontal, height);
        }
        menu.MinimumSize = new Size(width + border, 0);
    }
    private void ShowStickyPicker(bool cloud)
    {
        BeginInvoke((Action)delegate {
            if (!Host.Visible || !Host.Enabled || IsDisposed) return;
            CloseFloaties();
            var picker = new StickyFloatiePicker(page => Perform(delegate {
                ApplyState(store.Change(s => WorkingSet.Keep(s.Floaties, page)));
            }), appearance, cloud, listSticky);
            stickyPicker = picker;
            picker.FormClosed += delegate { if (stickyPicker == picker) stickyPicker = null; };
            picker.Show(Host);
        });
    }

    private async void OpenFloatie(SavedPage page, Func<Rectangle> anchor)
    {
        bool same = floatingPage != null && page.Matches(floatingPage);
        // Activating the strip can dismiss its owned preview before the button receives Click.
        bool dismissed = page.Matches(dismissedAtIcon) && unchecked((uint)(Environment.TickCount - dismissedAtTick)) <
            SystemInformation.DoubleClickTime;
        dismissedAtIcon = null;
        CloseFloatieViewer();
        if (same || dismissed || anchor().IsEmpty || !Host.Visible || !Host.Enabled) return;
        if (stickyPicker != null) stickyPicker.Close();
        var read = new System.Threading.CancellationTokenSource();
        floatieRead = read;
        floatingPage = page;
        floatieAnchor = anchor;
        try
        {
            string xml;
            BookmarkLocation sourceLocation = null;
            Action openInTab = null;
            Func<string, Color, Color> readPaper = null;
            if (CloudStickyNotes.IsNote(page)) xml = await CloudStickyNotes.ReadAsync(page, read.Token);
            else if (StickyNotes.IsSticky(page)) xml = await StickyNotes.RunAsync(() => StickyNotes.Read(page), read.Token);
            else
            {
                var source = pages as IFloatiePages;
                if (source == null) throw new InvalidOperationException();
                // The canvas may have been observed just before the user changed pages,
                // or in another OneNote window, ahead of the normal shelf refresh.
                var reference = store.Read().Floaties.Find(page.Matches) ?? page;
                page = ResolveOpenedReference(reference);
                xml = source.ReadFloatie(page);
                var paperPage = page;
                readPaper = (revision, declared) => source.ReadFloatiePaper(paperPage, revision, declared,
                    (color, stamp) => SaveFloatiePaper(reference, color, stamp));
                BookmarkLocation owner;
                if (pages.PageLocations(new[] { page.Id }).TryGetValue(page.Id, out owner))
                    page = new SavedPage(page.Id, page.BookmarkTitle + " / " + owner.Notebook.Name, page.Link, owner);
                sourceLocation = page.Location ?? new BookmarkLocation(page.NotebookForMenu(), null, Color.Empty);
                openInTab = delegate { Perform(delegate { OpenSaved(page, newTab: true); }); };
            }
            // Both Windows COM and a cloud sign-in may dispatch host/strip events while reading.
            if (read.IsCancellationRequested || IsDisposed || !Host.Visible || !Host.Enabled) return;
            var viewer = new FloatieViewer(xml, page.BookmarkTitle, appearance, sourceLocation, openInTab, readPaper);
            // The desktop color lookup, like GetPageContent, can pump a COM or strip event.
            if (read.IsCancellationRequested || IsDisposed || !Host.Visible || !Host.Enabled) { viewer.Dispose(); return; }
            floatieViewer = viewer;
            viewer.FormClosed += delegate {
                if (GetAsyncKeyState(1) < 0 && anchor().Contains(Cursor.Position))
                {
                    dismissedAtIcon = page;
                    dismissedAtTick = Environment.TickCount;
                }
                if (viewer == floatieViewer) { floatieViewer = null; floatingPage = null; floatieAnchor = null; }
            };
            if (!viewer.ShowAnchored(frame, NativeLayout.ClientScreenBounds(frame), anchor(), AtBottom))
            {
                floatieViewer = null;
                viewer.Dispose();
            }
        }
        catch (OperationCanceledException) { }
        catch (Exception error)
        {
            if (!read.IsCancellationRequested && !IsDisposed && Host.Visible)
            {
                string message = (StickyNotes.IsSticky(page) || CloudStickyNotes.IsNote(page)) && error is InvalidOperationException ?
                    error.Message : "Could not read this page. Open its notebook and try the Floatie again.";
                var point = PointToClient(anchor().Location);
                notice.Show(message, this, point.X, AtBottom ? 0 : Height, 5000);
            }
        }
        finally
        {
            if (floatieRead == read)
            {
                floatieRead = null;
                if (floatieViewer == null) { floatingPage = null; floatieAnchor = null; }
            }
            read.Dispose();
        }
    }

    private void ReanchorFloatie()
    {
        if (floatieViewer != null && floatieAnchor != null)
            floatieViewer.Reanchor(NativeLayout.ClientScreenBounds(frame), floatieAnchor(), AtBottom);
    }

    private void SaveFloatiePaper(SavedPage reference, Color color, string revision)
    {
        if (reference.PaperColor.ToArgb() == color.ToArgb() &&
            (color.IsEmpty || reference.PaperRevision == revision)) return;
        // Persist only the observation, merging with the latest working set. The next
        // refresh will update the shelf without disturbing the popup being opened.
        try { store.Change(s => s.SetFloatiePaper(reference, color, revision)); }
        catch (System.IO.IOException) { }
        catch (UnauthorizedAccessException) { }
    }

    private void CloseFloatieViewer()
    {
        var read = floatieRead;
        floatieRead = null;
        if (read != null) read.Cancel();
        if (floatieViewer != null) floatieViewer.Close();
        floatieViewer = null;
        floatingPage = null;
        floatieAnchor = null;
    }

    private void CloseFloaties()
    {
        if (stickyPicker != null) stickyPicker.Close();
        CloseFloatieViewer();
    }

    internal bool OpenSaved(SavedPage page, SavedTab target = null, bool newTab = false)
    {
        openingSavedPage = true;
        try
        {
            bool alreadyDisplayed = IsShowingPage(page);
            pendingTab = null;
            focusPending = false;
            if (!alreadyDisplayed && !NavigateSaved(page)) return false;
            if (target == null) page = ResolveOpenedReference(page);
            if (newTab) return SaveOpenedTab(page);
            ExpectNavigation(target ?? KeepTab(page), false);
            RefreshActive();
            return true;
        }
        finally { openingSavedPage = false; }
    }
    private SavedPage ResolveOpenedReference(SavedPage requested)
    {
        // A saved link can open the same page under a new OneNote ID. Confirm the
        // destination before merging with open tabs; navigation can complete asynchronously.
        if (requested.Link.Length == 0) return requested;
        try
        {
            string id = pages.Current;
            if (String.IsNullOrEmpty(id) || id == requested.Id) return requested;
            string link = pages.LinkFor(id);
            if (!new SavedPage(id, "", link).Matches(requested)) return requested;
            BookmarkLocation owner;
            pages.PageLocations(new[] { id }).TryGetValue(id, out owner);
            var live = new SavedPage(id, pages.Caption(id), link, owner ?? requested.Location,
                requested.PaperColor, requested.PaperRevision);
            return pages.Current == id ? live : requested;
        }
        catch (COMException) { return requested; }
    }
    private bool IsShowingPage(SavedPage page)
    {
        if (pendingTab != null && !pendingTab.Page.Matches(page)) return false;
        try
        {
            string current = pages.Current;
            return current == page.Id || (displayedPage != null && current == displayedPage.Id && displayedPage.Matches(page));
        }
        catch (COMException) { return false; }
    }
    private bool NavigateSaved(SavedPage page)
    {
        try { pages.Navigate(page.Id); }
        catch (COMException)
        {
            bool opened = false;
            if (page.Link.Length > 0)
            {
                try { pages.NavigateLink(page.Link); opened = true; }
                catch (COMException) { /* Keep the reference so the user can retry or remove it. */ }
            }
            if (!opened)
            {
                notice.Show("OneNote could not open this page. Open its notebook and try again.", this, 4, Height, 4500);
                return false;
            }
        }
        return true;
    }
    internal void RefreshActive()
    {
        ReanchorFloatie();
        // During an explicit tab switch OneNote can pump the timer before we have the destination slot.
        if ((openingSavedPage || openingMenuPage) && pendingTab == null) return;
        if (DateTime.UtcNow >= nextRead)
        {
            ApplyState(store.Read());
            nextRead = DateTime.UtcNow.AddSeconds(2);
        }
        string id = pages.Current;
        int observedAt = Environment.TickCount;
        if (String.IsNullOrEmpty(id))
        {
            // OneNote can clear the displayed page briefly. Saved tabs still have their own page IDs.
            RefreshSectionColors(null, false);
            return;
        }
        bool moved = displayedPage == null || displayedPage.Id != id;
        var visible = moved ? new SavedPage(id, "", pages.LinkFor(id)) : displayedPage;
        if (moved) nextPaperObservation = DateTime.UtcNow.AddMilliseconds(750);
        else if (floatieViewer == null && floatieRead == null && DateTime.UtcNow >= nextPaperObservation)
        {
            nextPaperObservation = DateTime.UtcNow.AddSeconds(4);
            var desktop = pages as NotebookPages;
            var reference = state.Floaties.Find(visible.Matches);
            if (desktop != null && reference != null)
                desktop.ObserveFloatiePaper(reference, id, (color, revision) => SaveFloatiePaper(reference, color, revision));
        }
        var activeTab = state.Tabs.Find(t => t.Key == activeKey);
        if (pendingTab != null)
        {
            // A tab click may return before OneNote switches pages. Never copy the outgoing page into the requested tab.
            if (!pendingTab.Page.Matches(visible) && DateTime.UtcNow < navigationDeadline) return;
            activeTab = state.Tabs.Find(t => t.Key == pendingTab.Key && t.Page.Matches(visible));
            if (activeTab == null) focusPending = false;
            pendingTab = null;
        }
        else if (moved && activeTab != null && activeTab.Page.Matches(displayedPage) && !activeTab.Page.Matches(visible))
        {
            focusPending = false;
            followedFrom = null;
            var source = activeTab;
            activeTab = state.Tabs.Find(t => t.Page.Matches(visible));
            // Native navigation to an open page selects its tab, including a pinned tab.
            // An untracked page continues in the source tab unless another window just opened it.
            if (activeTab == null)
            {
                try
                {
                    var next = new SavedPage(id, pages.Caption(id), visible.Link);
                    if (pages.Current != id || activeKey != source.Key || pendingTab != null) return;
                    bool followed = false;
                    ApplyState(store.Change(s => followed = s.UpdateTab(source, next)));
                    if (followed)
                    {
                        followedFrom = source;
                        followedTo = next;
                        followedAt = observedAt;
                    }
                }
                catch (COMException) { return; } // Retry the same transition once OneNote finishes loading the page.
            }
        }
        if (activeTab == null || !activeTab.Page.Matches(visible))
            activeTab = state.Tabs.Find(t => t.Page.Matches(visible));
        string selectedKey = activeTab == null ? null : activeTab.Key;
        bool selectionChanged = moved || selectedKey != activeKey;
        activeKey = selectedKey;
        displayedPage = visible;
        if (moved) nextCaptionCheck = DateTime.MinValue;
        if (activeTab != null) RefreshCaption(activeTab, id);
        RefreshSectionColors(id, selectionChanged);
        PageTabButton current;
        if (selectionChanged && selectedKey != null && buttons.TryGetValue(selectedKey, out current) &&
            (current.Group.Pin != null || current.Group.Pinned))
        {
            var group = current.Group;
            group.Representative = selectedKey;
            if (group.IsCombined || state.CollapsedGroups.ContainsKey(group.GroupKey))
                ApplyState(store.Change(s => s.RememberGroupSelection(selectedKey)));
        }
        foreach (var entry in buttons)
        {
            bool active = entry.Key == activeKey;
            if (entry.Value.Checked != active)
            {
                entry.Value.Checked = active;
                entry.Value.AccessibleDescription = active ? "Active page tab" : "Page tab";
                entry.Value.Invalidate();
            }
        }
        if (selectionChanged) PerformLayout();
        if (focusPending && (activeKey == null || DateTime.UtcNow > navigationDeadline ||
            FocusTab(VisibleTabControl(buttons[activeKey]), ForegroundFocus())))
            focusPending = false;
    }
    private void RefreshSectionColors(string currentId, bool selectionChanged)
    {
        DateTime now = DateTime.UtcNow;
        PageTabButton active = activeKey == null ? null : buttons[activeKey];
        if (active != null && selectionChanged) active.NextColorCheck = DateTime.MinValue;
        // Prioritize the displayed page, then service the oldest entries. Bound COM work per tick on large restores.
        if (!buttons.Values.Any(button => button.NextColorCheck <= now)) return;
        var byPage = buttons.Values.ToLookup(button => ((SavedTab)button.Tag).Page.Id);
        var due = buttons.Values.Where(button => button.NextColorCheck <= now)
            .OrderByDescending(button => button == active).ThenBy(button => button.NextColorCheck)
            .Select(button => ((SavedTab)button.Tag).Page.Id).Distinct().Take(3).ToArray();
        var lookup = due.ToDictionary(pageId => pageId, pageId =>
            currentId != null && byPage[pageId].Contains(active) ? currentId : pageId);
        var locations = pages.PageLocations(lookup.Values.Distinct());
        var owners = new Dictionary<string, BookmarkLocation>();
        foreach (string pageId in due)
        {
            var tabs = byPage[pageId];
            BookmarkLocation owner;
            bool found = locations.TryGetValue(lookup[pageId], out owner);
            if (found && tabs.Any(t => !owner.SameAs(((SavedTab)t.Tag).Page.Location))) owners.Add(pageId, owner);
            Color color = found ? owner.SectionColor : Color.Empty;
            foreach (var tab in tabs)
            {
                tab.NextColorCheck = now.AddSeconds(3);
                if (tab.SectionColor == color) continue;
                tab.SectionColor = color;
                tab.Invalidate();
                var list = tab.Group.ListButton;
                if (list != null && Array.IndexOf(list.Previews, tab) >= 0) list.InvalidateStack();
            }
        }
        if (owners.Count > 0)
        {
            try { ApplyState(store.Change(s => s.UpdateTabLocations(owners))); }
            catch (System.IO.IOException) { ShowUncachedLocations(owners); }
            catch (UnauthorizedAccessException) { ShowUncachedLocations(owners); }
        }
    }
    private void ShowUncachedLocations(Dictionary<string, BookmarkLocation> owners)
    {
        state.UpdateTabLocations(owners);
        state.ResolveNotebookPins();
        SuspendLayout();
        try { UpdateTabItems(); }
        finally { ResumeLayout(true); }
    }
    internal void ClickNewQuickNote() { newTab.QuickNote.PerformClick(); }
    internal void ClickKeepCurrent() { newTab.KeepCurrent.PerformClick(); }
    internal void ClickTab(string id)
    {
        var tab = state.Tabs.First(t => t.Page.Id == id);
        var button = buttons[tab.Key];
        if (button.Available) { button.PerformClick(); return; }
        var list = button.Group.ListButton;
        if (list != null && list.Available)
        {
            list.ShowDropDown();
            list.DropDownItems.OfType<ToolStripMenuItem>().Single(row => (string)row.Tag == tab.Key).PerformClick();
            list.HideDropDown();
            return;
        }
        MoreTabs.ShowDropDown();
        MoreTabs.DropDownItems.OfType<PageTabButton>().Single(row => ((SavedTab)row.Tag).Key == tab.Key).PerformClick();
    }
    internal bool IsSelected(string id) { return buttons.Values.Any(b => b.Checked && ((SavedTab)b.Tag).Page.Id == id); }
    internal bool HasTabFocus(string id) { return ContainsFocus && IsSelected(id) && buttons[activeKey].Selected; }
    internal int TabCount { get { return buttons.Count; } }
}
