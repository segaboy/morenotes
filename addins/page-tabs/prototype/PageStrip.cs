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
    string ReadFloatie(SavedPage page, bool includeBinary = true);
    void PublishFloatie(SavedPage page, string path);
    Color ReadFloatiePaper(SavedPage page, string lastModified, Color declared, Action<Color, string> save);
}

internal sealed partial class NotebookPages : IPages, IFloatiePages, IBookmarkCatalog, IDisposable
{
    internal One.Window Window { get; private set; }
    internal One.Application App { get; private set; }
    private readonly string quickNotesPath;
    private readonly FloatiePaperResolver floatiePaper;
    private BookmarkCatalog bookmarkCatalog;
    private readonly HashSet<string> observedLocalPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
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

    public void Dispose()
    {
        var window = Window;
        var app = App;
        Window = null;
        App = null;
        try { OfficeReference.Release(window); }
        finally { OfficeReference.Release(app); }
    }

    internal static NotebookPages Bind(List<NativeLayout> layouts, IntPtr requested, string quickNotesPath = null)
    {
        One.Application app = null;
        One.Windows windows = null;
        var acquired = new List<One.Window>();
        try
        {
            app = new One.Application();
            windows = app.Windows;
            IntPtr current = IntPtr.Zero;
            if (requested == IntPtr.Zero)
            {
                One.Window currentWindow = null;
                try { currentWindow = windows.CurrentWindow; current = HandleOf(currentWindow); }
                catch (COMException error) { Console.WriteLine("Current COM window unavailable (0x{0:X8}).", error.HResult); }
                finally { OfficeReference.Release(currentWindow); }
            }
            var matches = new List<KeyValuePair<IntPtr, One.Window>>();
            uint count = windows.Count;
            for (uint i = 0; i < count; i++)
            {
                try
                {
                    var window = windows[i];
                    acquired.Add(window);
                    var root = NativeLayout.RootOf(HandleOf(window));
                    if (layouts.Exists(layout => layout.Frame == root))
                        matches.Add(new KeyValuePair<IntPtr, One.Window>(root, window));
                }
                catch (COMException)
                {
                    // A sibling may be closing. An assigned worker still needs an exact match.
                    if (requested == IntPtr.Zero) throw;
                }
            }
            var frame = SelectFrame(matches.Select(pair => pair.Key).ToList(), NativeLayout.RootOf(current), requested);
            var selected = matches.Single(pair => pair.Key == frame).Value;
            var binding = new NotebookPages(app, selected, quickNotesPath);
            acquired.Remove(selected);
            app = null;
            return binding;
        }
        finally
        {
            foreach (var window in acquired) OfficeReference.Release(window);
            OfficeReference.Release(windows);
            OfficeReference.Release(app);
        }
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
    public string ReadFloatie(SavedPage page, bool includeBinary = true)
    {
        string xml;
        App.GetPageContent(page.Id, out xml, includeBinary ? One.PageInfo.piBinaryData : One.PageInfo.piBasic, One.XMLSchema.xs2013);
        return xml;
    }
    public void PublishFloatie(SavedPage page, string path)
    {
        App.Publish(page.Id, path, One.PublishFormat.pfXPS);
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
    public BookmarkCatalog ReadBookmarkCatalog(bool refresh = false)
    {
        if (refresh || DateTime.UtcNow >= nextHierarchyRead)
        {
            // A busy editor or a temporarily unavailable notebook must not erase
            // the last successfully read locations.
            try
            {
                string xml;
                App.GetHierarchy("", One.HierarchyScope.hsSections, out xml, One.XMLSchema.xs2013);
                if (!String.IsNullOrWhiteSpace(xml))
                {
                    bookmarkCatalog = new BookmarkCatalog(XElement.Parse(xml));
                    var newPaths = bookmarkCatalog.LocalNotebookPaths.Where(p => observedLocalPaths.Add(p)).ToArray();
                    if (newPaths.Length != 0) NotebookStorage.KnownLocal(newPaths);
                }
            }
            catch (COMException) { }
            catch (UnauthorizedAccessException) { }
            catch (System.Xml.XmlException) { }
            nextHierarchyRead = DateTime.UtcNow.AddSeconds(3);
        }
        return bookmarkCatalog;
    }
    public Dictionary<string, BookmarkLocation> PageLocations(IEnumerable<string> pageIds, bool refresh = false)
    {
        var result = new Dictionary<string, BookmarkLocation>();
        var catalog = ReadBookmarkCatalog(refresh);
        if (catalog == null) return result;
        foreach (string pageId in pageIds.Distinct())
        {
            string section;
            try { App.GetHierarchyParent(pageId, out section); }
            catch (COMException) { continue; } // A closed notebook can still be shown using its saved heading.
            var owner = catalog.SectionForId(section);
            if (owner != null && !owner.IsSectionGroup) result[pageId] = owner;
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
internal sealed partial class PageStrip : ToolStrip
{
    private readonly IntPtr frame;
    private readonly IPages pages;
    private sealed class MenuRequest
    {
        internal bool PageList, Background;
        internal bool Pin;
        internal string PageId;
        internal SavedTab Source;
        internal string BodyPage, BodyLink;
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
    private NotebookTabLabel gapLeft, gapRight;
    private int gapInset;
    private bool insertBefore;
    internal readonly ToolButton MoveButton = new ToolButton("Dock position", ToolIcon.Dock, needsPages: false);
#if MORETABS_DEVELOPMENT
    private readonly ToolButton exitPrototype = new ToolButton("Close prototype", ToolIcon.ExitPrototype, needsPages: false);
#endif
    private readonly ThemeStripScene edgeScene = new ThemeStripScene();
    private bool showStripImage;
    private ArtChoice<GroupEffect> stripEffect;
    private int themeMenuRevision = -1;
    private ToolStripLabel installedThemesStart;
    private readonly NotebookGroupLabel themeManagement = new NotebookGroupLabel("Manage themes");
    private ThemePromptDialog themePrompt;
    private readonly ToolStripMenuItem removeTheme = new ThemeMenuItem("Uninstall theme", ThemeCommand.Uninstall);
    private readonly ToolButton killswitch = new ToolButton("Killswitch", ToolIcon.Killswitch, needsPages: false);
    private Rectangle trailingGroup;
    private readonly BookmarkPicker bookmarkPicker;
    private readonly FloatieShelf floaties;
    private FloatieViewer floatieViewer;
    private DateTime nextPaperObservation;
    private string primedCanvasId;
    private int canvasPrimeAttempts;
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
    private readonly AnchoredPicker pagePicker = new AnchoredPicker {
        Name = WorkingSet.PagePickerToolId, AccessibleName = BookmarkPicker.CommandName, ToolTipText = BookmarkPicker.CommandName,
        AutoToolTip = false, ShowDropDownArrow = false, DisplayStyle = ToolStripItemDisplayStyle.None,
        Overflow = ToolStripItemOverflow.Never
    };
    private readonly StripMenuButton options = new StripMenuButton {
        AccessibleName = "MoreTabs options", ToolTipText = "MoreTabs options", AutoToolTip = false,
        Name = "Settings", Text = "Settings", ShowDropDownArrow = false, DisplayStyle = ToolStripItemDisplayStyle.None, Overflow = ToolStripItemOverflow.Never
    };
    private readonly ToolButton back = new ToolButton("Back", ToolIcon.Back), forward = new ToolButton("Forward", ToolIcon.Forward);
    private readonly ToolButton home = new ToolButton("Home", ToolIcon.Home), newNote = new ToolButton("New note", ToolIcon.NewNote);
    private readonly SettingsCategory toolVisibility = new SettingsCategory("Toolbar buttons", SettingsIcon.Toolbar);
    private readonly SettingsCategory destinations = new SettingsCategory("Page destinations", SettingsIcon.Destinations);
    private readonly SettingsCategory layoutSettings = new SettingsCategory("Tab layout", SettingsIcon.Tabs);
    private readonly ToolStripItem[] toolGroup;
    private readonly Dictionary<string, Action> toolActions = new Dictionary<string, Action>();
    private readonly ToolStripLabel toolsSpacer = new ToolStripLabel { AutoSize = false, Overflow = ToolStripItemOverflow.Never, Available = false };
    internal bool IsToolsSpacer(ToolStripItem item) { return item == toolsSpacer; }
    internal bool IsToolsTabItem(ToolStripItem item)
    {
        return IsToolsSpacer(item) || (toolGroup != null && Array.IndexOf(toolGroup, item) >= 0);
    }
    private ToolStripItem contextTool;
    private readonly ToolStripMenuItem chooseHome = new ToolStripMenuItem("Home page");
    private readonly ToolStripMenuItem chooseSection = new ToolStripMenuItem("New note location");
    private readonly ToolStripMenuItem useQuickNotes = new ToolStripMenuItem("Use default Quick Notes");
    private readonly NotebookTabLabel toolsLabel = new NotebookTabLabel {
        Text = "Tools", AccessibleName = "Tools", GroupKey = WorkingSet.ToolsGroupKey
    };
    private bool openHomeAfterPicking;
    internal Color ToolsStripeColor { get { return toolsLabel.GroupFill; } }
    internal int LeadingToolInset { get { return (HostChrome.Px(25, appearance.Dpi) - TabRenderer.GlyphSize(appearance.Dpi)) / 2; } }
    internal Rectangle MenuTabBounds
    {
        get
        {
            var bounds = toolsSpacer.Available ? toolsSpacer.Bounds : Rectangle.Empty;
            foreach (var tool in toolGroup)
                if (tool.Available && tool.Placement == ToolStripItemPlacement.Main)
                    bounds = bounds.IsEmpty ? tool.Bounds : Rectangle.Union(bounds, tool.Bounds);
            return bounds;
        }
    }
    private readonly SettingsCategory themeSettings = new SettingsCategory("Appearance", SettingsIcon.Appearance);
    private readonly ToolStripMenuItem enableThemes = new ThemeMenuItem("Enable themes", ThemeCommand.Toggle);
    private readonly ToolStripMenuItem useThemeSuite = new ThemeMenuItem("Apply whole theme suite", ThemeCommand.Toggle);
    private readonly ToolStripMenuItem restoreSuite = new ThemeMenuItem("Restore suite defaults", ThemeCommand.Restore);
    private readonly ToolStripMenuItem showLabels = new ToolStripMenuItem("Show notebook labels");
    private readonly ToolStripMenuItem groupTabs = new ToolStripMenuItem("Group tabs by notebook");
    private readonly ToolStripMenuItem alphabeticalGroups = new ToolStripMenuItem("Sort notebook groups alphabetically");
    private readonly ToolStripMenuItem showNativeSectionTabs = new ToolStripMenuItem("Show OneNote section tabs");
    private readonly ToolStripMenuItem showNativePageList = new ToolStripMenuItem("Show OneNote page list");
    private readonly ToolStripMenuItem showEmptyPage = new ToolStripMenuItem("Show start screen when all tabs are closed");
    private readonly ToolStripSeparator bookmarkDivider = new ToolStripSeparator();
    private readonly ContextMenuStrip groupMenu = new ContextMenuStrip();
    internal readonly BookmarkPickerMenu TabSectionMenu = new BookmarkPickerMenu { ShowItemToolTips = true };
    private readonly Dictionary<ArtChoice<GroupEffect>, GroupAnimation> animations = new Dictionary<ArtChoice<GroupEffect>, GroupAnimation>();
    private GroupAnimation AnimationFor(ArtChoice<GroupEffect> choice)
    {
        if (choice == GroupEffect.None) return null;
        GroupAnimation animation;
        if (!animations.TryGetValue(choice, out animation)) animations.Add(choice, animation = new GroupAnimation(choice));
        return animation;
    }
    private readonly Timer effectTimer = new Timer { Interval = GroupPatternArt.FrameMilliseconds };
    private readonly List<NotebookTabLabel> animatedGroups = new List<NotebookTabLabel>();
    private readonly List<NotebookTabLabel> displayedGroups = new List<NotebookTabLabel>();
    private bool allowAnimation, previewingResize;
    private readonly ToolTip notice = new ToolTip();
    private readonly TabActionInput stripActions, overflowActions;
    private TabRenderer appearance;
    private int topToolsInset;
    private readonly HostChrome defaultChrome = new HostChrome();
    private HostChrome currentChrome;
    internal readonly StripHost Host;
    private NativeLayout attachedLayout;
    internal NativeSectionHeader SectionHeader { get; private set; }
    private string sectionHeaderPage;
    private Color sectionHeaderStoredColor;
    private DateTime nextSectionHeaderRead;
    internal bool AtBottom { get; private set; }
    private bool highContrast;
    private Font tabFont, selectedTabFont, captionFont;
    private readonly SessionStore store;
    private WorkingSet state;
    private string displayedRevision;
    private SavedPage displayedPage;
    private string displayedTabKey;
    private readonly List<string> recentVisits = new List<string>();
    // OneNote can finish an asynchronous navigation after its destination tab has been closed.
    private readonly Dictionary<SavedPage, DateTime> closedRequests = new Dictionary<SavedPage, DateTime>();
    private string activeKey;
    private SavedTab pendingTab;
    private bool focusPending;
    private DateTime nextRead;
    private DateTime nextCaptionCheck;
    private DateTime navigationDeadline;
    private readonly Action<Exception> onError;
    private const int FocusShortcut = 1;
    private bool shortcutRegistered;
    private DateTime retryShortcut;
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
        SetStyle(ControlStyles.Selectable | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
        AccessibleName = "MoreTabs page tabs";
        if (pages != null) Text = PageMenuCommand.ReceiverName;
        AccessibleDescription = "Ctrl+Alt+F6 focuses the page tabs. Use the arrow keys, Enter to open, Delete to close a tab, or Escape to return.";
        bookmarkPicker = new BookmarkPicker(pages, () => state, edit => Perform(delegate { ApplyState(this.store.Change(edit)); }),
            page => Perform(delegate { OpenSaved(page, newTab: true); }),
            message => { if (!IsDisposed) notice.Show(message, this, 4, Height, 6000); },
            createPage: section => Perform(delegate { CreateNote(section.SectionId, section); }),
            afterDelete: forget => Perform(delegate { CloseTabs(forget, deleted: true); }, requiresEditor: false));
        floaties = new FloatieShelf(this, pages, page => Perform(() => KeepFloatie(page)),
            (page, anchor) => Perform(delegate { OpenFloatie(page, anchor); }), page => Perform(delegate {
            ApplyState(this.store.Change(s => s.Floaties.RemoveAll(page.Matches) > 0));
        }), SetFloatieIcon, ShowStickyPicker, page => Perform(() => OpenSaved(page, newTab: true)));
        var overflowMenu = new OverflowTabMenu(this);
        MoreTabs.DropDown = overflowMenu;
        overflowMenu.ShowImageMargin = overflowMenu.ShowCheckMargin = false;
        overflowMenu.ShowItemToolTips = true;
        MoreTabs.DropDownItems.Add("Open tabs");
        MoreTabs.DropDownOpening += delegate { Perform(BuildOverflowMenu); };
        overflowMenu.VisibleChanged += delegate { UpdateEffectTimer(); };
        OverflowButton.AccessibleName = OverflowButton.ToolTipText = "More commands";
        ConfigureBookmarksMenu(bookmarks);
        bookmarkPicker.Attach(pagePicker, footer: GlobalPickerFooter());
        toolGroup = new ToolStripItem[] { bookmarks, pagePicker, options, back, forward, home, newNote, MoveButton, killswitch,
#if MORETABS_DEVELOPMENT
            exitPrototype
#endif
        };
        BuildSettings();
        BindTool(back, delegate { NavigateHistory(false); });
        BindTool(forward, delegate { NavigateHistory(true); });
        BindTool(home, GoHome);
        BindTool(newNote, delegate { CreateNote(this.store.Read().NewNoteSectionId); });
        BindTool(MoveButton, MoveStrip);
        BindTool(killswitch, delegate { ApplyState(this.store.Change(s => { s.Killswitch = !s.Killswitch; return true; })); });
#if MORETABS_DEVELOPMENT
        BindTool(exitPrototype, close);
#endif
        Items.AddRange(toolGroup);
        Items.Add(toolsSpacer);
        Items.AddRange(new ToolStripItem[] { bookmarkDivider, MoreTabs });
        Action<SavedTab> closePageTab = tab => Perform(delegate { CloseTab(tab); });
        Action<SavedTab, bool> pinPageTab = (tab, pinned) => Perform(delegate { SetTabPinned(tab, pinned); });
        Action<SavedTab, bool> bookmarkPageTab = (tab, marked) => Perform(delegate { SetTabBookmarked(tab, marked); });
        stripActions = new TabActionInput(this, closePageTab, pinPageTab, bookmarkPageTab, ShowTabSection,
            (group, collapsed) => Perform(delegate { SetGroupCollapsed(group, collapsed); }));
        overflowActions = new TabActionInput(MoreTabs.DropDown, closePageTab, pinPageTab, bookmarkPageTab, ShowTabSection);
        Host = new StripHost(frame, this);
        Host.VisibleChanged += delegate { if (!Host.Visible) { CloseFloaties(); HideSectionHeader(); } };
        Host.EnabledChanged += delegate { if (!Host.Enabled) { CloseFloaties(); HideSectionHeader(); } };
        groupMenu.Opening += delegate(object sender, System.ComponentModel.CancelEventArgs args) {
            var control = groupMenu.SourceControl;
            ClearMenu(groupMenu.Items);
            if (control == this || control == Host.Captions)
            {
                var theme = state.Theme;
                bool show = state.HiddenStripImages.Contains(theme.Id);
                groupMenu.Items.Add(show ? "Show theme image" : "Hide theme image", null, delegate {
                    Perform(delegate { ApplyState(this.store.Change(s => show ? s.HiddenStripImages.Remove(theme.Id) : s.HiddenStripImages.Add(theme.Id))); });
                });
                var effects = EffectMenu(state.StripEffect, (s, effect) => s.SetStripEffect(theme, effect));
                effects.Enabled = !show;
                groupMenu.Items.Add(effects);
                args.Cancel = false;
                return;
            }
            var label = control as NotebookTabLabel;
            var grid = control as GroupButtonGrid ?? (control == null ? null : control.Parent as GroupButtonGrid);
            if (grid != null) label = grid.Group;
            args.Cancel = label == null || !Host.Enabled;
            if (!args.Cancel)
            {
                if (contextTool != null)
                    AddMoveToolCommand(groupMenu.Items, contextTool.Name, true);
                else AddGroupCommands(groupMenu.Items, label);
            }
        };
        effectTimer.Tick += delegate { AdvanceArtwork(); };
        VisibleChanged += delegate { UpdateEffectTimer(); };
        groupDrag = new GroupDrag(GroupAt, (target, source, action) =>
            Perform(delegate { ApplyState(this.store.Change(s => action == GroupDropAction.Combine
                ? s.Combine(target, source, activeKey) : s.MoveGroup(source, target, action == GroupDropAction.After))); }), ShowGroupDrop);
        AddCaption(toolsLabel);
        notice.SetToolTip(toolsLabel, toolsLabel.AccessibleDescription);
        Host.OpenPage += delegate(string id) { Perform(delegate { OpenPageInNewTab(id); }); };
        Host.Captions.SizeChanged += delegate { Host.Captions.Invalidate(); Invalidate(); };
        SetDirection(false);
        defaultChrome.Update(IntPtr.Zero, 96);
        ApplyAppearance(defaultChrome);
        ApplyState(this.store.Read());
        StartCloud();
    }
    internal static string ThemeTitle(MoreTabsTheme theme)
    {
        return ((ThemeDefinition)theme).Name;
    }
    private void RefreshSettings()
    {
        openHomeAfterPicking = false;
        Perform(delegate { ApplyState(store.Read()); });
    }
    private void AddThemeChoice(ThemeDefinition theme)
    {
        var item = new ThemeMenuItem(theme);
        item.Click += delegate { Perform(delegate { ChangeOption(item); }); };
        if (installedThemesStart == null) themeSettings.DropDownItems.Add(item);
        else themeSettings.DropDownItems.Insert(themeSettings.DropDownItems.IndexOf(themeManagement), item);
    }

    private void RefreshInstalledThemeChoices()
    {
        if (themeMenuRevision == store.Themes.Revision) return;
        foreach (var item in themeSettings.DropDownItems.OfType<ToolStripMenuItem>()
            .Where(i => i.Tag is ThemeDefinition && ((ThemeDefinition)i.Tag).Class == ThemeClass.UserInstalled).ToArray())
            item.Dispose();
        ClearMenu(removeTheme.DropDownItems);
        foreach (var theme in store.Themes.Installed)
        {
            AddThemeChoice(theme);
            var module = theme;
            removeTheme.DropDownItems.Add(theme.Name.Replace("&", "&&"), null, delegate { Perform(delegate { UninstallTheme(module); }); });
        }
        removeTheme.Enabled = removeTheme.DropDownItems.Count != 0;
        installedThemesStart.Available = removeTheme.Enabled;
        themeMenuRevision = store.Themes.Revision;
    }

    private void ShowThemePrompt()
    {
        if (IsDisposed || !Host.Enabled || !NativeLayout.IsWindow(frame)) return;
        if (themePrompt != null && !themePrompt.IsDisposed)
        {
            themePrompt.Activate();
            return;
        }
        themePrompt = new ThemePromptDialog(appearance);
        themePrompt.FormClosed += delegate { themePrompt = null; };
        themePrompt.ShowFor(frame);
    }

    private void BrowseForTheme()
    {
        if (IsDisposed || !Host.Enabled) return;
        var owner = new OneNoteFrameOwner(frame);
        using (var picker = new OpenFileDialog { Title = "Install a MoreTabs theme", Filter = "MoreTabs themes (*.moretabstheme)|*.moretabstheme",
            DefaultExt = "moretabstheme", RestoreDirectory = true })
        {
            if (picker.ShowDialog(owner) != DialogResult.OK) return;
            try { InstallTheme(picker.FileName); }
            catch (Exception ex)
            {
                if (!(ex is System.IO.InvalidDataException || ex is System.IO.IOException || ex is UnauthorizedAccessException)) throw;
                MessageBox.Show(owner, ex.Message, "MoreTabs could not install the theme", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
    }

    internal void InstallTheme(string path)
    {
        ApplyState(store.Change(s => { s.Theme = store.Themes.Install(path); s.ThemesEnabled = true; return true; }));
    }

    internal void UninstallTheme(ThemeDefinition theme)
    {
        ApplyState(store.Change(s => {
            if (!store.Themes.Uninstall(theme)) return false;
            s.ForgetTheme(theme);
            return true;
        }));
    }

    private void BuildSettings()
    {
        SettingsMenu.Attach(options);
        SettingsMenu.Attach(layoutSettings);
        SettingsMenu.Attach(toolVisibility);
        SettingsMenu.Attach(destinations);
        SettingsMenu.Attach(removeTheme);
        var themes = new ThemeMenu { ShowItemToolTips = true };
        SettingsMenu.Attach(themeSettings, themes);
        themeSettings.DropDownOpening += delegate { themes.Prepare(themeSettings, selectedTabFont, captionFont); };
        var menu = (ToolStripDropDownMenu)options.DropDown;
        menu.ShowImageMargin = menu.ShowCheckMargin = false;
        options.DropDownItems.AddRange(new ToolStripItem[] { themeSettings, layoutSettings, toolVisibility, destinations });
        themeSettings.DropDownItems.AddRange(new ToolStripItem[] { enableThemes, useThemeSuite, restoreSuite });
        restoreSuite.Click += delegate {
            var selectedTheme = state.Theme;
            Perform(delegate { ApplyState(store.Change(s => s.Theme == selectedTheme && s.RestoreSuiteDefaults())); });
        };
        themeSettings.DropDownItems.Add(new NotebookGroupLabel("Default themes"));
        foreach (var theme in ThemeDefinition.BuiltIns) AddThemeChoice(theme);
        installedThemesStart = new NotebookGroupLabel("User-installed themes");
        themeSettings.DropDownItems.Add(installedThemesStart);
        themeSettings.DropDownItems.Add(themeManagement);
        var create = new ThemeMenuItem("Create your own theme...", ThemeCommand.Create);
        create.Click += delegate { BeginInvoke((Action)ShowThemePrompt); };
        themeSettings.DropDownItems.Add(create);
        themeSettings.DropDownItems.Add(removeTheme);
        var install = new ThemeMenuItem("Install theme...", ThemeCommand.Install);
        install.Click += delegate { BeginInvoke((Action)BrowseForTheme); };
        themeSettings.DropDownItems.Add(install);
        RefreshInstalledThemeChoices();
        layoutSettings.DropDownItems.AddRange(new ToolStripItem[] { groupTabs, alphabeticalGroups, showLabels, new ToolStripSeparator(), showNativeSectionTabs, showNativePageList, showEmptyPage });
        options.DropDownOpening += delegate { RefreshSettings(); };
        options.DropDown.Closed += delegate(object sender, ToolStripDropDownClosedEventArgs e) {
            var popup = (ToolStripDropDown)sender;
            var row = popup.OwnerItem as MenuToolsRow;
            if (row == null) return;
            row.ReleaseSettings();
            popup.OwnerItem = options;
            if (e.CloseReason == ToolStripDropDownCloseReason.ItemClicked && row.Owner != null)
                ((ToolStripDropDown)row.Owner).Close(e.CloseReason);
        };
        foreach (var item in new[] { groupTabs, alphabeticalGroups, showLabels, showNativeSectionTabs, showNativePageList, showEmptyPage, enableThemes, useThemeSuite })
        {
            var setting = item;
            setting.Click += delegate { Perform(delegate { ChangeOption(setting); }); };
        }
        AddVisibilityOption(FloatieShelf.PickerId, floaties.Picker.AccessibleName);
        foreach (var tool in toolGroup.OfType<ToolButton>()) AddVisibilityOption(tool.Name, tool.AccessibleName, tool);
        destinations.DropDownItems.AddRange(new ToolStripItem[] { chooseHome, chooseSection });
        useQuickNotes.Click += delegate { Perform(delegate { SaveNoteSection(null, null); }); };
        HierarchyPicker.Attach(chooseSection, pages, null, (id, name) => Perform(delegate { SaveNoteSection(id, name); }),
            new ToolStripSeparator(), useQuickNotes);
        HierarchyPicker.Attach(chooseHome, pages, page => Perform(delegate {
            ApplyState(this.store.Change(s => { s.HomePage = page; return true; }));
            if (openHomeAfterPicking) GoHome();
        }), null);
    }
    private void AddVisibilityOption(string name, string caption, ToolStripItem tool = null)
    {
        var toggle = new ToolStripMenuItem(caption) { Name = name, Tag = tool };
        toggle.Click += delegate { Perform(delegate { ChangeOption(toggle); }); };
        toolVisibility.DropDownItems.Add(toggle);
    }
    private void Perform(Action action, bool requiresEditor = true)
    {
        if (requiresEditor && Host != null && !Host.Enabled) return;
        try { action(); } catch (Exception e) { onError(e); }
    }
    private void AddCaption(NotebookTabLabel label)
    {
        if (label.Buttons != null)
            label.CloseGroup.Click += delegate { Perform(delegate { CloseNotebookGroup(label.GroupKey); }); };
        if (label.Pin != null && !label.Pinned)
        {
            groupDrag.Attach(label);
            label.Pin.Click += delegate { Perform(delegate { SetNotebookPinned(label.GroupKey, !label.Pin.Checked); }); };
            label.BrowseRequested += button => Perform(delegate {
                if (TabSectionMenu.Visible) TabSectionMenu.Close();
                TabSectionMenu.Renderer = appearance.NotebookMenu;
                TabSectionMenu.AccessibleName = "Sections in " + button.Book.Name;
                bookmarkPicker.ShowNotebook(TabSectionMenu, button.Book, button, AtBottom);
            });
            label.DetachRequested += bookKey => Perform(delegate { SeparateNotebook(label.GroupKey, bookKey); });
            label.DetachHoverChanged += book => notice.SetToolTip(label, book == null ?
                label.Text + Environment.NewLine + label.AccessibleDescription : "Separate " + book.Name + " from group");
        }
        label.MouseClick += delegate(object sender, MouseEventArgs e) {
            if (e.Button == MouseButtons.Left && (label.Pin == null || label.Pinned || !groupDrag.SuppressClick))
                Perform(delegate { ApplyState(store.Change(s => s.CycleLabelAlignment())); });
        };
        if (label.Buttons != null || label.Pinned || label == toolsLabel)
        {
            label.AccessibleDescription += label.Pinned || label == toolsLabel ?
                " Right-click for group color and effects." : " Right-click for group effects.";
            label.ContextMenuStrip = groupMenu;
            if (label.Buttons != null)
            {
                label.Buttons.ContextMenuStrip = groupMenu;
                foreach (Control button in label.Buttons.Controls) button.ContextMenuStrip = groupMenu;
            }
        }
        Host.Captions.Controls.Add(label);
        if (label.Buttons != null)
        {
            Host.Controls.Add(label.Buttons);
            label.Buttons.BringToFront();
        }
    }
    private NotebookTabLabel GroupAt(Point screen, NotebookTabLabel source, out GroupDropAction action)
    {
        action = GroupDropAction.Combine;
        if (!WantsCaptionRow || !Host.Visible || !Host.Enabled) return null;
        var point = PointToClient(screen);
        NotebookTabLabel body = null, edgeTarget = null;
        int nearest = Int32.MaxValue;
        bool atEdge = false;
        foreach (var group in displayedGroups)
        {
            var bounds = group.EffectBounds;
            // Keep the resting hit area while the two painted edges move away from the pointer.
            if (group == gapLeft) bounds.Width += gapInset;
            if (group == gapRight) { bounds.X -= gapInset; bounds.Width += gapInset; }
            if (point.Y < bounds.Top || point.Y >= bounds.Bottom) continue;
            if (group.Pin == null || group.Pinned)
            {
                if (bounds.Contains(point)) return null;
                continue;
            }
            if (bounds.Contains(point) && group != source) body = group;
            int left = Math.Abs(point.X - bounds.Left), right = Math.Abs(point.X - bounds.Right);
            int distance = Math.Min(left, right);
            if (distance > Math.Min(HostChrome.Px(10, group.Dpi), bounds.Width / 4)) continue;
            atEdge = true;
            bool before = left <= right;
            if (group == source || group.Pin.Checked != source.Pin.Checked || distance >= nearest ||
                group.OrderIndex == source.OrderIndex + (before ? 1 : -1)) continue;
            nearest = distance;
            edgeTarget = group;
            action = before ? GroupDropAction.Before : GroupDropAction.After;
        }
        // Both sides of the same divider mean the same insertion. Crossing its center
        // by one pixel should not restart the animation or release the target.
        if (edgeTarget != null && gapInset > 0 && dropTarget != null && dropTarget.Visible &&
            ((edgeTarget == gapLeft && action == GroupDropAction.After) || (edgeTarget == gapRight && action == GroupDropAction.Before)) &&
            edgeTarget.Pin.Checked == dropTarget.Pin.Checked)
        {
            action = dropTarget == gapLeft ? GroupDropAction.After : GroupDropAction.Before;
            return dropTarget;
        }
        return atEdge ? edgeTarget : body;
    }
    private void BindTool(ToolButton button, Action action)
    {
        // Finish the mouse-up and dismiss any overflow menu before changing focus or opening a picker.
        toolActions.Add(button.Name, action);
        button.Click += delegate { QueueTool(button.Name); };
        button.MouseUp += delegate(object sender, MouseEventArgs e) {
            if (e.Button == MouseButtons.Right && button.Placement == ToolStripItemPlacement.Overflow)
                ShowToolContext(button, button.GetCurrentParent().PointToScreen(new Point(button.Bounds.Left + e.X, button.Bounds.Top + e.Y)));
        };
    }
    private void QueueTool(string id)
    {
        BeginInvoke((Action)delegate { Perform(toolActions[id]); });
    }
    private void ShowToolContext(ToolStripItem tool, Point screen)
    {
        if (tool != null && WorkingSet.IsFixedTool(tool.Name)) return;
        contextTool = tool;
        try { groupMenu.Show(toolsLabel, toolsLabel.PointToClient(screen)); }
        finally { contextTool = null; }
    }
    private void AddMoveToolCommand(ToolStripItemCollection items, string id, bool toMenu)
    {
        if (WorkingSet.IsFixedTool(id)) return;
        items.Add(toMenu ? "Move to MoreTabs menu" : "Move back to toolstrip", null, delegate {
            Perform(delegate { ApplyState(store.Change(s => s.PlaceTool(id, toMenu))); });
        });
    }
    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            StopCloud();
            if (themePrompt != null) themePrompt.Dispose();
            if (attachedLayout != null) attachedLayout.ExtraCaptionHeight = null;
            ReleaseEmptyPage();
            CloseFloaties();
            floaties.Dispose();
            groupDrag.Dispose();
            edgeScene.Dispose();
            effectTimer.Dispose();
            foreach (var animation in animations.Values) animation.Dispose();
            groupMenu.Dispose();
            TabSectionMenu.Dispose();
            stripActions.Dispose();
            overflowActions.Dispose();
            notice.Dispose();
            if (SectionHeader != null)
            {
                if (attachedLayout != null) attachedLayout.SectionHeaderWindow = IntPtr.Zero;
                SectionHeader.Dispose();
                SectionHeader = null;
            }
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
        if (GetForegroundWindow() != frame || NativeLayout.IsIconic(frame))
        {
            ReleaseFocusShortcut();
            return;
        }
        // A sibling window may still hold the shortcut until its next idle tick.
        if (shortcutRegistered || DateTime.UtcNow < retryShortcut) return;
        const uint ctrlAltNoRepeat = 0x4003;
        shortcutRegistered = RegisterHotKey(Handle, FocusShortcut, ctrlAltNoRepeat, (uint)Keys.F6);
        if (shortcutRegistered) Console.WriteLine("Ctrl+Alt+F6 ready for this editor.");
        else retryShortcut = DateTime.UtcNow.AddMilliseconds(500);
    }

    private void ReleaseFocusShortcut()
    {
        if (shortcutRegistered) UnregisterHotKey(Handle, FocusShortcut);
        shortcutRegistered = false;
        retryShortcut = DateTime.MinValue;
    }
    internal void PauseForDialog()
    {
        ReleaseEmptyPage();
        ReleaseFocusShortcut();
        Host.Hide();
    }
    internal void ShowReadOnlyRow(Rectangle row, Rectangle slot)
    {
        ReleaseEmptyPage();
        ReleaseFocusShortcut();
        ApplyAppearance(attachedLayout.Appearance(Host.Enabled, editorVisible: false));
        Host.Enabled = false;
        Host.Place(row, slot);
        FinishResizePreview();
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
            (message.WParam == IntPtr.Zero || message.WParam == (IntPtr)1 || message.WParam == (IntPtr)2))
        {
            bool pageList = message.WParam == (IntPtr)1;
            bool background = message.WParam == (IntPtr)2;
            Perform(delegate { QueueMenuRequest(pageList, null, pin, background); });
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
        FocusTab(active == null ? (bookmarks.Available ? (ToolStripItem)bookmarks : options.Available ? (ToolStripItem)options : OverflowButton) : VisibleTabControl(active), previous);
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
    internal bool HandleTabShortcut(PageTabButton button, Keys keys)
    {
        if (button != null && button.Enabled && (keys == Keys.Apps || keys == (Keys.Shift | Keys.F10)))
        {
            var owner = button.GetCurrentParent();
            ShowTabSection(button, owner.PointToScreen(new Point(button.Bounds.Left, AtBottom ? button.Bounds.Top : button.Bounds.Bottom)));
            return true;
        }
        if (button == null || !button.Enabled || (keys != Keys.Delete && keys != (Keys.Control | Keys.P) && keys != (Keys.Control | Keys.D)))
            return false;
        if (keys == Keys.Delete && !button.CanClose) return true;
        var tab = (SavedTab)button.Tag;
        bool bookmarked = button.Bookmarked;
        var popup = button.Owner as ToolStripDropDown;
        if (popup != null) popup.Close(ToolStripDropDownCloseReason.Keyboard);
        Perform(delegate {
            if (keys == Keys.Delete) { CloseTab(tab); FocusPageTabs(IntPtr.Zero); }
            else if (keys == (Keys.Control | Keys.P)) SetTabPinned(tab, !tab.Pinned);
            else SetTabBookmarked(tab, !bookmarked);
        });
        return true;
    }
    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        if (!ContainsFocus) return base.ProcessCmdKey(ref msg, keyData);
        var choices = Items.Cast<ToolStripItem>().Where(item => (item is ToolStripButton || item is ToolStripDropDownItem) &&
            item.Available && item.Enabled && item.Placement == ToolStripItemPlacement.Main).OrderBy(item => item.Bounds.Left).ToList();
        if (OverflowButton.Visible) choices.Add(OverflowButton);
        int index = choices.FindIndex(item => item.Selected);
        if (index >= 0 && HandleTabShortcut(choices[index] as PageTabButton, keyData)) return true;
        if (index >= 0 && toolGroup.Contains(choices[index]) && (keyData == Keys.Apps || keyData == (Keys.Shift | Keys.F10)))
        {
            var tool = choices[index];
            ShowToolContext(tool, PointToScreen(new Point(tool.Bounds.Left, tool.Bounds.Bottom)));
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
        if (attachedLayout != layout)
        {
            ReleaseEmptyPage();
            if (attachedLayout != null)
            {
                attachedLayout.SectionHeaderWindow = IntPtr.Zero;
                attachedLayout.ExtraCaptionHeight = null;
            }
            attachedLayout = layout;
            if (layout != null) layout.ExtraCaptionHeight = ExtraFloatieHeight;
        }
        var row = layout == null ? slot : layout.RowBounds;
        Host.Place(row, slot);
        FinishResizePreview();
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
        if (layout != null) layout.SetNativeNavigationVisible(state.ShowNativeSectionTabs, state.ShowNativePageList);
        UpdateSectionHeader();
        UpdateEmptyPage();
    }
    internal void FollowResize(Rectangle slot, NativeLayout layout, bool preview = false)
    {
        if (preview && !previewingResize)
        {
            // The tab row still follows its host's bounds. Let Windows clip the
            // existing items until the drag settles, then fit titles, overflow,
            // caption windows and Floatie buttons once at the actual width.
            previewingResize = true;
            SuspendLayout();
            effectTimer.Stop();
        }
        Host.Place(preview ? layout.PreviewRowBounds : layout.RowBounds, slot);
        if (!preview)
        {
            FinishResizePreview();
            if (appearance.Dpi != layout.Dpi) ApplyAppearance(layout.Appearance());
        }
        if (!Host.Visible) Host.Show();
        layout.KeepStripVisible(slot);
        Host.RestoreTabRow();
        UpdateSectionHeader(preview);
        UpdateEmptyPage();
        ReanchorFloatie();
    }
    private void FinishResizePreview()
    {
        if (!previewingResize) return;
        previewingResize = false;
        ResumeLayout(true);
        UpdateEffectTimer();
    }
    private void HideSectionHeader()
    {
        if (SectionHeader == null || !SectionHeader.Visible) return;
        SectionHeader.Hide();
        nextSectionHeaderRead = DateTime.MinValue;
    }
    private void UpdateSectionHeader(bool preview = false)
    {
        if (!Host.Visible || !Host.Enabled || state == null || state.ShowNativeSectionTabs || attachedLayout == null)
        {
            HideSectionHeader();
            return;
        }
        var area = preview ? attachedLayout.PreviewSectionHeaderBounds : attachedLayout.HiddenSectionHeaderBounds;
        if (area.IsEmpty) { HideSectionHeader(); return; }
        if (SectionHeader == null) SectionHeader = new NativeSectionHeader(frame, Host);
        attachedLayout.SectionHeaderWindow = SectionHeader.Handle;
        Color color = StartScreen != null ? appearance.StartBand : highContrast ? SystemColors.Highlight : sectionHeaderStoredColor.IsEmpty ? Host.BackColor :
            SectionPalette.Native(sectionHeaderStoredColor, appearance.DarkSections);
        SectionHeader.Place(attachedLayout.SectionHeaderBackdropBounds(area, preview), area, attachedLayout, color);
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
            notice.Show(error.Message, this, MoveButton.Bounds.Left, Height, 4000);
        }
    }
    private void SetDirection(bool bottom)
    {
        if (AtBottom != bottom) CloseFloaties();
        AtBottom = bottom;
        Host.Captions.Dock = bottom ? DockStyle.Top : DockStyle.Bottom;
        Host.Captions.Invalidate(true);
        DefaultDropDownDirection = bottom ? ToolStripDropDownDirection.AboveRight : ToolStripDropDownDirection.BelowRight;
        MoveButton.Text = MoveButton.AccessibleName = MoveButton.ToolTipText = bottom ? "Move tabs to top" : "Move tabs to bottom";
        MoveButton.Invalidate();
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
        notice.Show(message, this, MoveButton.Bounds.Left, Height, 4000);
    }
    internal void ApplyAppearance(HostChrome chrome)
    {
        currentChrome = chrome;
        int previousBackdrop = Host.BackdropRevision;
        Host.SetBackdrop(chrome.HighContrast ? null : chrome.Backdrop, chrome.NavigationBounds);
        groupDrag.AllowAnimation = chrome.AllowAnimation && !chrome.HighContrast;
        bool motionChanged = allowAnimation != chrome.AllowAnimation;
        if (motionChanged)
        {
            allowAnimation = chrome.AllowAnimation;
            UpdateEffectTimer();
        }
        var theme = state == null ? MoreTabsTheme.NotebookColors : state.EffectiveTheme;
        bool metrics = appearance == null || appearance.Dpi != chrome.Dpi;
        bool paletteChanged = metrics || appearance.Surface.ToArgb() != chrome.Surface.ToArgb() || highContrast != chrome.HighContrast ||
            appearance.DarkSections != chrome.DarkSections || appearance.Theme != theme;
        if (paletteChanged)
        {
            bool newPalette = metrics || appearance.HighContrast != chrome.HighContrast || appearance.Theme != theme ||
                appearance.DarkSections != chrome.DarkSections;
            if (newPalette) CloseFloaties();
            highContrast = chrome.HighContrast;
            appearance = new TabRenderer(chrome.Surface, chrome.Dpi, highContrast, chrome.DarkSections, theme) { SuppressDecorations = state != null && state.Killswitch };
            Renderer = appearance;
            floaties.Style(appearance, tabFont);
            foreach (var category in options.DropDownItems.OfType<SettingsCategory>()) category.DropDown.Renderer = appearance;
            removeTheme.DropDown.Renderer = appearance;
            groupMenu.Renderer = bookmarks.DropDown.Renderer = options.DropDown.Renderer = MoreTabs.DropDown.Renderer = OverflowButton.DropDown.Renderer = appearance;
            chooseHome.DropDown.Renderer = chooseSection.DropDown.Renderer = appearance.NotebookMenu;
            BackColor = appearance.Surface;
            ForeColor = appearance.Ink;
            Host.Style(appearance);
            Host.SetContentGap(HostChrome.ContentGap(chrome.Dpi, AtBottom));
            foreach (var label in labels.Values) StyleCaption(label);
            StyleCaption(toolsLabel);
            if (state != null) { RefreshOptions(); PerformLayout(); }
            Host.Invalidate(true);
        }
        // The top dock anchors the glyph to the notebook icon. The bottom dock anchors the Tools band to the ribbon.
        topToolsInset = Math.Max(0, chrome.Inset - LeadingToolInset);
        AlignTools();
        if (metrics)
        {
            Font oldRegular = tabFont, oldSelected = selectedTabFont, oldCaption = captionFont;
            // Rebuild bookmark rows before releasing their old scaled fonts.
            bookmarks.HideDropDown();
            pagePicker.HideDropDown();
            ClearMenu(bookmarks.DropDownItems, 1);
            var menuFont = SystemFonts.MenuFont;
            tabFont = new Font(menuFont.FontFamily, menuFont.SizeInPoints * chrome.Dpi / 72f, FontStyle.Regular, GraphicsUnit.Pixel);
            selectedTabFont = new Font(tabFont, FontStyle.Bold);
            captionFont = HostChrome.CaptionFont(chrome.Dpi);
            Font = groupMenu.Font = tabFont;
            floaties.Style(appearance, tabFont);
            chooseHome.DropDown.Font = chooseSection.DropDown.Font = tabFont;
            pagePicker.DropDown.Font = bookmarks.DropDown.Font = MoreTabs.DropDown.Font = tabFont;
            options.DropDown.Font = tabFont;
            removeTheme.DropDown.Font = tabFont;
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
                tool.Enabled = pages != null || !tool.NeedsPages;
            }
            var commandPadding = new Padding(HostChrome.Px(5, chrome.Dpi), 0, HostChrome.Px(5, chrome.Dpi), 0);
            foreach (ToolStripItem item in Items)
                if (!(item is PageTabButton) && !(item is ToolStripSeparator) && !(item is ToolButton) && item != bookmarks && item != pagePicker && item != options) item.Padding = commandPadding;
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
        if (motionChanged || paletteChanged)
        {
            if (!allowAnimation || highContrast) appearance.PatternFrame = 0;
            UpdateEffectTimer();
            Host.Invalidate(true);
            if (MoreTabs.DropDown.Visible) MoreTabs.DropDown.Invalidate();
            if (bookmarks.DropDown.Visible) bookmarks.DropDown.Invalidate();
            foreach (var label in labels.Values)
                if (label.ListButton != null && label.ListButton.DropDown.Visible) label.ListButton.DropDown.Invalidate();
        }
        if (paletteChanged && StartScreen != null) UpdateEmptyPage();
        if ((paletteChanged || previousBackdrop != Host.BackdropRevision) && SectionHeader != null && SectionHeader.Visible)
            UpdateSectionHeader();
    }
    private void AlignTools()
    {
        int left = AtBottom ? GroupEndPadding(toolsLabel) : topToolsInset;
        var inset = new Padding(left, 0, HostChrome.Px(2, appearance.Dpi), 0);
        if (Padding != inset) Padding = inset;
    }
    private Padding TabMargin(uint dpi)
    {
        int side = HostChrome.TabSideMargin(dpi);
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
        tab.Padding = new Padding(2 * tab.ActionWidth + HostChrome.Px(4, dpi), 0, tab.CloseWidth, 0);
    }
    private void StyleCaption(NotebookTabLabel label)
    {
        label.Palette = appearance;
        var effect = highContrast || state == null || state.Killswitch ? null : AnimationFor(state.EffectFor(label.GroupKey));
        var pattern = highContrast || state == null || state.Killswitch ? GroupPattern.None : state.PatternFor(label.GroupKey);
        bool loop = pattern != GroupPattern.None && state.PatternAnimatedFor(label.GroupKey);
        if (label.Animation != effect || label.Pattern != pattern || label.PatternAnimated != loop)
        {
            label.Animation = effect;
            label.Pattern = pattern;
            label.PatternAnimated = loop;
            label.Invalidate(true);
            Invalidate();
        }
        Color fill = Color.Empty;
        if (label == toolsLabel)
            fill = state != null && state.ThemesEnabled && !highContrast ?
                state.GroupColorFor(WorkingSet.ToolsGroupKey, appearance.ToolsBand) : appearance.ToolsBand;
        else if (ShowGroupColors)
        {
            if (label.Pinned) fill = state.GroupColorFor(WorkingSet.PinnedGroupKey, appearance.PinnedBand);
            else if (label.Notebook != null) fill = appearance.NotebookCover(label.Notebook.Color, label.Notebook.GroupKey);
            if (fill.IsEmpty && label.IsCombined) fill = appearance.Surface;
        }
        label.ForeColor = label == toolsLabel && highContrast ? SystemColors.ControlText :
            fill.IsEmpty ? appearance.Ink : appearance.NotebookInk(fill);
        if (label.IsCombined)
        {
            label.BandColors = fill.IsEmpty ? null : label.Books.Select(book => {
                var cover = appearance.NotebookCover(book.Color, book.GroupKey);
                return cover.IsEmpty ? appearance.Surface : cover;
            }).ToArray();
            label.BandInks = label.BandColors == null ? null : label.BandColors.Select(appearance.NotebookInk).ToArray();
            label.Gradient = state.GradientFor(label.GroupKey);
            label.AngledGradient = state.GradientAngledFor(label.GroupKey);
            label.Invalidate(true);
            Invalidate();
        }
        if (label.ListButton != null) label.ListButton.DropDown.Renderer = appearance;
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
            bool show = !state.HiddenTools.Contains(toggle.Name);
            toggle.Checked = show;
            bool onStrip = show && !state.MenuTools.Contains(toggle.Name);
            if (tool != null && tool.Available != onStrip) tool.Available = onStrip;
        }
        options.Available = !state.MenuTools.Contains(options.Name);
        groupTabs.Checked = state.GroupByNotebook;
        alphabeticalGroups.Enabled = state.GroupByNotebook;
        alphabeticalGroups.Checked = state.AlphabeticalGroups;
        showLabels.Enabled = state.GroupByNotebook;
        showLabels.Checked = WantsCaptionRow;
        showNativeSectionTabs.Checked = state.ShowNativeSectionTabs;
        showNativePageList.Checked = state.ShowNativePageList;
        showEmptyPage.Checked = state.ShowEmptyPage;
        enableThemes.Checked = state.ThemesEnabled;
        useThemeSuite.Enabled = state.ThemesEnabled;
        useThemeSuite.Checked = state.ThemesEnabled && state.UseThemeSuite;
        restoreSuite.Available = useThemeSuite.Checked && state.HasSuiteOverrides;
        RefreshInstalledThemeChoices();
        var choices = themeSettings.DropDownItems.OfType<ToolStripMenuItem>().Where(item => item.Tag is ThemeDefinition);
        foreach (var option in choices)
        {
            option.Enabled = state.ThemesEnabled;
            option.Checked = state.ThemesEnabled && (ThemeDefinition)option.Tag == state.Theme;
        }
        useQuickNotes.Checked = state.NewNoteSectionId == null;
        chooseSection.Text = "New note location (" + (state.NewNoteSectionName ?? "Quick Notes").Replace("&", "&&") + ")";
        chooseHome.Text = "Home page (" + (state.HomePage == null ? "Choose a page" : state.HomePage.Caption.Replace("&", "&&")) + ")";
        string appearanceSummary = state.ThemesEnabled ? state.Theme.Name : "Themes off";
        if (useThemeSuite.Checked) appearanceSummary += " suite";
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
            if (options.Available) options.ShowDropDown();
            else options.ShowFrom(RectangleToScreen(bookmarks.Available ? bookmarks.Bounds : OverflowButton.Bounds));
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
                // An explicitly assigned popup releases OwnerItem when it closes.
                // The item still belongs to the same Tools collection during Click.
                if (item.Owner == toolVisibility.DropDown) return enable ? s.HiddenTools.Remove(item.Name) : s.HiddenTools.Add(item.Name);
                if (item.Tag is ThemeDefinition)
                {
                    var choice = (ThemeDefinition)item.Tag;
                    if (!s.ThemesEnabled || s.Theme == choice || store.Themes.Resolve(choice.Id) != choice) return false;
                    s.Theme = choice;
                    return true;
                }
                if (item == enableThemes) { s.ThemesEnabled = enable; return true; }
                if (item == useThemeSuite)
                {
                    if (!s.ThemesEnabled || s.UseThemeSuite == enable) return false;
                    s.UseThemeSuite = enable;
                    return true;
                }
                if (item == showNativeSectionTabs) s.ShowNativeSectionTabs = enable;
                else if (item == showNativePageList) s.ShowNativePageList = enable;
                else if (item == showEmptyPage) { s.ShowEmptyPage = enable; if (!enable) s.ClosedLastTab = false; }
                else if (item == showLabels && s.GroupByNotebook) s.ShowNotebookLabels = enable;
                else if (item == groupTabs) s.GroupByNotebook = enable;
                else if (item == alphabeticalGroups && s.GroupByNotebook) s.AlphabeticalGroups = enable;
                else return false;
                return true;
            }));
            if (item == showEmptyPage && !enable && pages != null) RefreshActive();
            if (item == showNativeSectionTabs && !enable && attachedLayout != null && attachedLayout.SectionTabsUnavailable)
                notice.Show("MoreTabs couldn't identify visible section tabs in this window. It will check again when the layout changes.",
                    this, 4, Height, 5000);
            if (item == showNativePageList && !enable && attachedLayout != null && attachedLayout.PageListUnavailable)
                notice.Show("The page list stays visible in this OneNote layout.", this, 4, Height, 5000);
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
    private void QueueMenuRequest(bool pageList, string pageId, bool pin, bool background = false)
    {
        menuRequests.Enqueue(new MenuRequest { PageList = pageList, Background = background, Pin = pin, Source = pageList ? menuSource : null, PageId = pageId });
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
    private string ResolveBodyMenu(MenuRequest request)
    {
        var source = pages as IPageTextMenu;
        if (request.Background || source == null) return pages.Current;
        if (request.BodyPage == null) request.BodyPage = pages.Current;
        if (String.IsNullOrEmpty(request.BodyPage) || pages.Current != request.BodyPage) return null;
        if (request.BodyLink == null)
            request.BodyLink = PageTextLink.Selected(source.MenuSelectionXml(request.BodyPage), request.BodyPage);
        if (request.BodyLink == null) return request.BodyPage;
        var target = PageTextLink.Parse(request.BodyLink);
        return target == null ? null : source.FindMenuPage(target);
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
                    pages.SelectedPage(request.Source == null ? null : request.Source.Page.Id) : ResolveBodyMenu(request);
                if (!String.IsNullOrEmpty(request.PageId) && (request.BodyPage == null || pages.Current == request.BodyPage))
                    page = NavigateMenuPage(request.PageId);
            }
            catch (System.Xml.XmlException)
            {
                // An incomplete selection or hierarchy cannot identify a destination.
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
                notice.Show(request.PageList ? "Select a single page in OneNote's page list and try again." :
                    "Could not identify the linked page. Open its notebook in OneNote and right-click the page link again.",
                    this, 4, Height, 5000);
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
    private void CreateNote(string sectionId, BookmarkLocation location = null)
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
                "OneNote could not create the page in this section. Check that the section is open and writable.", this, 4, Height, 6000);
            return;
        }
        var page = new SavedPage(id, "Untitled", pages.LinkFor(id), location);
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
        var connection = new PageMenuConnection(app, () => attachedLayout != null && attachedLayout.FrameVisible &&
            attachedLayout.FrameEnabled && attachedLayout.Alive);
        Disposed += delegate { connection.Dispose(); };
    }
    internal void RestoreOrSeed(string preferredKey = null)
    {
        activeKey = preferredKey;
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
        bool nativeTabsChanged = showNativeSectionTabs.Checked != updated.ShowNativeSectionTabs ||
            showNativePageList.Checked != updated.ShowNativePageList;
        bool showImage = updated.ThemesEnabled && !updated.HiddenStripImages.Contains(updated.Theme.Id);
        var effectiveEffect = updated.Killswitch ? GroupEffect.None : updated.StripEffect;
        if (appearance.SuppressDecorations != updated.Killswitch || stripEffect != effectiveEffect || showStripImage != showImage || (state != null && state.ThemesEnabled != updated.ThemesEnabled))
            Host.Invalidate(true);
        showStripImage = showImage;
        stripEffect = effectiveEffect;
        appearance.SuppressDecorations = updated.Killswitch;
        killswitch.Checked = updated.Killswitch;
        killswitch.ToolTipText = updated.Killswitch ? "Killswitch on (restore patterns and effects)" : "Killswitch off (suppress patterns and effects)";
        if (updated.ShowEmptyPage && updated.ClosedLastTab && updated.Tabs.Count == 0 && !WaitingOnEmptyPage)
        {
            emptyPageId = displayedPage == null ? null : displayedPage.Id;
            activeKey = displayedTabKey = null;
        }
        state = updated;
        if (appearance.Theme != state.EffectiveTheme) ApplyAppearance(currentChrome);
        AlignTools();
        RefreshOptions();
        if (nativeTabsChanged && attachedLayout != null && Host.Enabled)
        {
            attachedLayout.SetNativeNavigationVisible(state.ShowNativeSectionTabs, state.ShowNativePageList);
            UpdateSectionHeader();
        }
        if (displayedRevision == updated.Revision) return;
        foreach (var key in animations.Keys.Where(k => k.Provider != null && store.Themes.Resolve(k.Provider.Id) != k.Provider).ToArray())
        {
            animations[key].Dispose();
            animations.Remove(key);
        }
        foreach (var animation in animations.Values)
            if (animation.Kind != stripEffect && !updated.UsesEffect(animation.Kind)) animation.ClearFrames();
        SuspendLayout();
        try { UpdateTabItems(); displayedRevision = updated.Revision; }
        finally { ResumeLayout(true); }
        // Edits can arrive from another attached window while either menu is open.
        foreach (var label in labels.Values)
            if (label.ListButton != null && label.ListButton.DropDown.Visible) RefreshOpenGroupMenu(label);
        if (bookmarks.DropDown.Visible) RefreshOpenBookmarksMenu(bookmarks);
        if (pagePicker.DropDown.Visible) ((BookmarkPickerMenu)pagePicker.DropDown).RefreshVisibleStars();
        if (TabSectionMenu.Visible) TabSectionMenu.RefreshVisibleStars();
        if (attachedLayout != null && Host.Visible &&
            Host.Height != HostChrome.StripHeight(appearance.Dpi, WantsCaptionRow, AtBottom) +
                ExtraFloatieHeight(Host.StripBounds.Width, appearance.Dpi, AtBottom) &&
            attachedLayout.StillReserved(Host.StripBounds))
        {
            Rectangle slot = attachedLayout.Reserve(true);
            if (!slot.IsEmpty) Attach(slot, attachedLayout);
        }
    }
    private void UpdateTabItems()
    {
        StyleCaption(toolsLabel);
        toolsLabel.TextAlign = state.LabelAlignment;
        floaties.SetPages(toolsLabel, state.Floaties);
        foreach (var id in buttons.Keys.Where(id => !state.Tabs.Any(t => t.Key == id)).ToArray())
        {
            if (id == activeKey) activeKey = null;
            var obsolete = buttons[id];
            recentVisits.Remove(id);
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
            if (appearance.UsesCustomColors && button.SectionName != (page.Location == null ? null : page.Location.SectionName))
                button.Invalidate();
            var bookmark = state.Bookmarks.Find(page.Matches);
            bool showedClose = button.ShowsClose;
            button.SetPage(slot, bookmark != null, bookmark == null ? GroupPattern.None : bookmark.BookmarkPattern,
                bookmark != null && bookmark.BookmarkPatternAnimated, state.ShowEmptyPage || state.Tabs.Count > 1);
            if (button.ShowsClose != showedClose) SizeTab(button);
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
            int groupIndex = 0;
            var keys = groups.Select(g => g.Key);
            if (!pinned && state.GroupByNotebook) keys = state.OrderedGroups(keys);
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
                label.OrderIndex = groupIndex++;
                label.GroupKey = pinned ? WorkingSet.PinnedGroupKey : groupKey;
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
                        ((PageActionMenu)label.ListButton.DropDown).ConfigureTabGroupStyles(
                            () => state.EffectFor(label.GroupKey), () => state.PatternFor(label.GroupKey), () => state.PatternAnimatedFor(label.GroupKey),
                            () => allowAnimation && !highContrast);
                        label.ListButton.DropDownOpening += delegate { Perform(delegate { BuildGroupMenu(label); }); };
                        label.ListButton.DropDownClosed += delegate { FinishSingleTabMenu(label); };
                    }
                    // The menu and its previews use the same page slots and notebook order.
                    label.ListButton.MenuSections = pinned ? new[] { group.Select(e => buttons[e.Tab.Key]).ToArray() } :
                        byNotebook.Select(g => g.Select(e => buttons[e.Tab.Key]).ToArray()).ToArray();
                    label.ListButton.ShowExpandArrow = label.Collapsed;
                    label.ListButton.AccessibleName = "Choose a tab from " + caption;
                    label.ListButton.ToolTipText = label.ListButton.AccessibleName;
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
            label.CloseGroup.Visible = pinned || state.ShowEmptyPage || state.Tabs.Count > 1;
                    string close = "Close all tabs in " + caption;
                    if (label.CloseGroup.AccessibleName != close)
                    {
                        label.CloseGroup.AccessibleName = close;
                        notice.SetToolTip(label.CloseGroup, close);
                    }
                    label.Pin.Checked = pinned || state.NotebookPinOrder(groupKey) != Int32.MaxValue;
                    string action = pinned ? "Pinned tabs always appear first" : (label.Pin.Checked ? "Unpin " : "Pin ") + caption + " notebook group";
                    if (label.Pin.AccessibleName != action)
                    {
                        label.Pin.AccessibleName = action;
                        notice.SetToolTip(label.Pin, action);
                    }
                }
                if (label.CanCollapse && !label.Collapsed)
                {
                    if (label.CollapseButton == null)
                    {
                        label.CollapseButton = new GroupCollapseButton(label);
                        label.CollapseButton.Click += delegate { Perform(delegate { SetGroupCollapsed(label, true); }); };
                    }
                    label.CollapseButton.AccessibleName = label.CollapseButton.ToolTipText = "Collapse tabs in " + caption;
                    PlaceItem(label.CollapseButton, position++);
                }
                else if (label.CollapseButton != null)
                {
                    label.CollapseButton.Dispose();
                    label.CollapseButton = null;
                }
                StyleCaption(label);
                foreach (var entry in label.IsCombined ? byNotebook.SelectMany(g => g) : group)
                {
                    var button = buttons[entry.Tab.Key];
                    button.Group = label;
                    button.GroupBook = entry.Book;
                    PlaceItem(button, position++);
                }
                if (label.ListButton != null) PlaceItem(label.ListButton, position++);
                PlaceItem(label.Divider, position++);
            }
        }
        foreach (string key in labels.Keys.Where(key => !used.Contains(key)).ToArray())
        {
            labels[key].Divider.Dispose();
            if (labels[key].CollapseButton != null) labels[key].CollapseButton.Dispose();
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
        if (appearance != null && toolGroup != null) FitNotebookGroups();
        base.OnLayout(e);
        if (appearance != null && Host != null) AlignNotebookCaptions();
    }
    protected override void OnMouseUp(MouseEventArgs e)
    {
        base.OnMouseUp(e);
        if (e.Button != MouseButtons.Right) return;
        var item = GetItemAt(e.Location);
        if (toolGroup.Contains(item) || item == toolsSpacer || (item == null && toolsLabel.EffectBounds.Contains(e.Location)))
        {
            ShowToolContext(item == toolsSpacer ? null : item, PointToScreen(e.Location));
            return;
        }
        if (item != null || !WantsCaptionRow) return;
        // The exposed band between and beside tabs belongs to the strip window.
        var group = labels.Values.FirstOrDefault(label => label.Visible && (label.Pinned || label.Buttons != null) && label.EffectBounds.Contains(e.Location));
        if (group != null) groupMenu.Show(group, group.PointToClient(PointToScreen(e.Location)));
    }
    private void ShowTabSection(PageTabButton button, Point screen)
    {
        Perform(delegate {
            var tab = (SavedTab)button.Tag;
            var overflow = button.GetCurrentParent() as ToolStripDropDown;
            if (overflow != null) overflow.Close();
            if (TabSectionMenu.Visible) TabSectionMenu.Close();
            BookmarkLocation section = null;
            if (pages != null) pages.PageLocations(new[] { tab.Page.Id }, true).TryGetValue(tab.Page.Id, out section);
            TabSectionMenu.Renderer = appearance.NotebookMenu;
            TabSectionMenu.AccessibleName = section == null ? "Section pages" : "Pages in " + section.SectionName;
            bookmarkPicker.ShowSection(TabSectionMenu, section, this, screen, AtBottom);
        });
    }
    internal bool ShowStripImageMenu(Control source, Point screen)
    {
        if (source != this && source != Host.Captions) return false;
        if (!EdgeSceneBounds.Contains(Host.PointToClient(screen))) return false;
        Point point = source.PointToClient(screen);
        if (source == this && (GetItemAt(point) != null || toolsLabel.EffectBounds.Contains(point) ||
            displayedGroups.Any(group => group.Visible && group.EffectBounds.Contains(point)))) return false;
        if (source == Host.Captions && source.GetChildAtPoint(point, GetChildAtPointSkip.Invisible) != null) return false;
        groupMenu.Show(source, point, AtBottom ? ToolStripDropDownDirection.AboveRight : ToolStripDropDownDirection.BelowRight);
        return true;
    }
    // Hiding the picture preserves its hit target so the same background can restore it.
    internal Rectangle EdgeSceneBounds
    {
        get
        {
            if (appearance == null || state == null || !state.ThemesEnabled || highContrast) return Rectangle.Empty;
            int inset = Math.Max(0, Padding.Left - GroupEndPadding(toolsLabel));
            int left = Left + inset;
            int width = Math.Max(0, Width - 2 * inset);
            int height = Height + (Host.Captions.Visible ? Host.Captions.Height : 0);
            return new Rectangle(left, Math.Min(Top, Host.Captions.Visible ? Host.Captions.Top : Top), width, height);
        }
    }
    internal void PaintEdgeScene(Graphics g, Rectangle clip, Point origin)
    {
        if (!showStripImage) return;
        var bounds = EdgeSceneBounds;
        if (bounds.Width <= 0 || bounds.Height <= 0) return;
        var tip = new Point(Left + trailingGroup.Right - bounds.Left,
            Top + (AtBottom ? trailingGroup.Top : trailingGroup.Bottom) - bounds.Top);
        bounds.Offset(-origin.X, -origin.Y);
        GroupAnimation overlay = null;
        if (stripEffect != GroupEffect.None) overlay = AnimationFor(stripEffect);
        edgeScene.Paint(g, bounds, clip, appearance, AtBottom, tip, overlay, allowAnimation);
    }
    protected override void OnPaintBackground(PaintEventArgs e)
    {
        base.OnPaintBackground(e);
        Host.PaintTabBackdrop(e.Graphics, e.ClipRectangle, Location);
        // The caption and the tab strip have separate windows. Continue each visible
        // caption's fill across the tab row before WinForms paints the individual tabs.
        foreach (var label in displayedGroups)
        {
            var bounds = label.EffectBounds;
            var band = new Rectangle(0, 0, bounds.Width, Height);
            var saved = e.Graphics.Save();
            e.Graphics.TranslateTransform(bounds.Left, 0);
            if (label.Visible)
            {
                if (!label.GroupFill.IsEmpty)
                    using (var fill = new SolidBrush(label.GroupFill)) e.Graphics.FillRectangle(fill, band);
                label.PaintSegments(e.Graphics, 0, Height, canvasTop: bounds.Top);
                label.PaintPattern(e.Graphics, band, new Point(0, bounds.Top));
            }
            else if (!highContrast)
                GroupPatternArt.Paint(e.Graphics, band, new Point(0, bounds.Top), label.Dpi, label.Pattern, appearance.Surface, label.PatternFrame);
            e.Graphics.Restore(saved);
        }
        // Keep effects on the background, including the gaps between tabs when captions are hidden.
        foreach (var group in animatedGroups)
            if (group.Animation != null) group.PaintEffect(e.Graphics, group.EffectBounds, group.EffectBounds.Location);
    }
    private void ShowGroupDrop(NotebookTabLabel target, NotebookTabLabel source, GroupDropAction action, int opacity)
    {
        if (action != GroupDropAction.Combine)
        {
            int inset = source == null ? 0 : Math.Max(1, (HostChrome.Px(6, appearance.Dpi) * opacity + 127) / 255);
            var previous = InsertionGap;
            dropTarget = source == null ? null : target;
            insertBefore = action == GroupDropAction.Before;
            if (gapInset != inset)
            {
                gapInset = inset;
                if (!IsDisposed && !Disposing && Host.Visible)
                {
                    PerformLayout();
                    var current = InsertionGap;
                    var dirty = previous.IsEmpty ? current : current.IsEmpty ? previous : Rectangle.Union(previous, current);
                    if (!dirty.IsEmpty) { dirty.Inflate(1, 0); dirty.Offset(Location); Host.Invalidate(dirty, true); }
                }
            }
            return;
        }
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
        if (dropTarget != null && dropTarget.Visible && dropTarget.DropFrame != null)
            dropTarget.DropFrame.Paint(e.Graphics, dropTarget.EffectBounds.Location);
        PaintInsertionMarker(e.Graphics, Location);
    }

    // In strip coordinates, so the tab and caption rows draw one continuous line.
    internal Rectangle InsertionGap
    {
        get
        {
            if (gapInset == 0 || dropTarget == null || !dropTarget.Visible || (gapLeft == null && gapRight == null)) return Rectangle.Empty;
            var bounds = dropTarget.EffectBounds;
            int left = gapLeft == null ? gapRight.EffectBounds.Left - gapInset : gapLeft.EffectBounds.Right;
            int right = gapRight == null ? gapLeft.EffectBounds.Right + gapInset : gapRight.EffectBounds.Left;
            return Rectangle.FromLTRB(left, bounds.Top, Math.Max(left, right), bounds.Bottom);
        }
    }
    internal void PaintInsertionMarker(Graphics graphics, Point origin)
    {
        var gap = InsertionGap;
        if (gap.Width < 1) return;
        int width = Math.Min(gap.Width, HostChrome.Px(2, appearance.Dpi));
        int pad = HostChrome.Px(2, appearance.Dpi);
        gap.Offset(Left - origin.X, Top - origin.Y);
        using (var ink = new SolidBrush(highContrast ? SystemColors.Highlight : appearance.ActiveMarker))
            graphics.FillRectangle(ink, gap.Left + (gap.Width - width) / 2, gap.Top + pad, width, Math.Max(1, gap.Height - 2 * pad));
    }
    private void AlignNotebookCaptions()
    {
        var tools = MenuTabBounds;
        Host.SetCaptionRows(appearance.Dpi, floaties.ExtraHeight(floatieColumns, appearance.Dpi, ShowFloatiePicker));
        toolsLabel.Align(tools.Left, tools.Right, Host.Captions.Height, appearance.Dpi, GroupEndPadding(toolsLabel));
        floaties.Align(toolsLabel, appearance.Dpi, ShowFloatiePicker, floatieColumns);
        // Use the final main-row item bounds. Overflow pages and notebook names consume no caption width.
        var visible = Items.OfType<PageTabButton>().Where(t => t.Available && t.Placement == ToolStripItemPlacement.Main).ToLookup(t => t.Group);
        animatedGroups.Clear();
        displayedGroups.Clear();
        displayedGroups.Add(toolsLabel);
        int toolsCaptionHeight = WantsCaptionRow ? Host.Captions.Height : 0;
        toolsLabel.EffectBounds = new Rectangle(toolsLabel.Left, AtBottom ? -toolsCaptionHeight : 0,
            toolsLabel.Width, Height + toolsCaptionHeight);
        var lastFace = WantsCaptionRow ? toolsLabel.EffectBounds : tools;
        toolsLabel.Dpi = appearance.Dpi;
        if (toolsLabel.Animation != null || toolsLabel.PatternAnimated) animatedGroups.Add(toolsLabel);
        foreach (var label in labels.Values)
        {
            var tabs = visible[label];
            var first = tabs.FirstOrDefault();
            if (label.Buttons != null && (first == null || !WantsCaptionRow)) label.Buttons.Hide();
            if (first == null) { label.Hide(); continue; }
            displayedGroups.Add(label);
            int pad = GroupEndPadding(label);
            int captionHeight = WantsCaptionRow ? Host.Captions.Height : 0;
            int buttonSpace = GroupButtonSpace(label);
            int firstItemLeft = label.CollapseButton == null ? first.Bounds.Left : label.CollapseButton.Bounds.Left;
            var lastItem = label.ListButton == null ? tabs.Last().Bounds : label.ListButton.Bounds;
            int lastItemRight = lastItem.Right;
            int left = Math.Max(0, firstItemLeft - pad - buttonSpace);
            int right = lastItemRight + pad;
            label.EffectBounds = new Rectangle(left, AtBottom ? -captionHeight : 0, right - left, Height + captionHeight);
            var faceBounds = WantsCaptionRow && !label.GroupFill.IsEmpty ? label.EffectBounds : lastItem;
            if (label == gapLeft) faceBounds.Width += gapInset;
            if (faceBounds.Right > lastFace.Right) lastFace = faceBounds;
            label.Dpi = appearance.Dpi;
            if (label.Animation != null || label.PatternAnimated || tabs.Any(t => t.BookmarkPatternAnimated) ||
                (label.CollapseButton != null && label.CollapseButton.Preview.BookmarkPatternAnimated) ||
                (label.ListButton != null && label.ListButton.Available && label.ListButton.Previews.Any(t => t.BookmarkPatternAnimated)))
                animatedGroups.Add(label);
            if (!WantsCaptionRow) { label.Hide(); continue; }
            label.Align(firstItemLeft, lastItemRight, captionHeight, appearance.Dpi, pad, buttonSpace);
            if (label.AlignMemberBands(tabs)) Invalidate(label.EffectBounds);
            label.AlignBrowseButtons(notice, pages != null);
            label.Show();
            if (label.Buttons != null)
            {
                var face = appearance.GroupButtonFill(label.LeadingBandFill);
                label.Buttons.BackColor = face;
                label.Buttons.ForeColor = highContrast ? appearance.Ink : appearance.NotebookInk(face);
                // Extend the grid into the leading inset, keeping its right edge and the first tab in place.
                var tabContent = appearance.PageContent(first, first.Bounds);
                tabContent.Offset(Location);
                label.Buttons.Place(new Rectangle(Left + left, Host.Padding.Top,
                    label.Buttons.GridWidth(appearance.Dpi) + pad, label.EffectBounds.Height), tabContent);
                label.Buttons.Show();
            }
        }
        if (lastFace != trailingGroup)
        {
            trailingGroup = lastFace;
            Host.Invalidate(true);
        }
        UpdateEffectTimer();
        ReanchorFloatie();
    }
    internal void AdvanceArtwork()
    {
        if (NativeLayout.IsIconic(frame)) return;
        var sceneAnimation = stripEffect == GroupEffect.None ? null : AnimationFor(stripEffect);
        int lastSceneFrame = sceneAnimation == null ? 0 : sceneAnimation.VisibleFrame;
        foreach (var animation in animations.Values) animation.Frame = (animation.Frame + 1) % GroupAnimation.FrameCount;
        appearance.PatternFrame = GroupPatternArt.CurrentFrame;
        if (showStripImage && sceneAnimation != null && lastSceneFrame != sceneAnimation.VisibleFrame)
        {
            // The two buffered windows own the scene. Erasing the native host and its descendants flashes Office's surface.
            Invalidate();
            if (Host.Captions.Visible) Host.Captions.Invalidate();
        }
        foreach (var group in animatedGroups)
        {
            Invalidate(new Rectangle(group.EffectBounds.Left, 0, group.EffectBounds.Width, Height));
            if (group.Visible && (group.Animation != null || group.PatternAnimated)) group.Invalidate();
        }
        if (MoreTabs.DropDown.Visible) MoreTabs.DropDown.Invalidate();
    }

    private void UpdateEffectTimer()
    {
        if (!Disposing && !IsDisposed && effectTimer != null)
            effectTimer.Enabled = !previewingResize && allowAnimation && !highContrast && state != null && !state.Killswitch && Visible &&
                ((showStripImage && stripEffect != GroupEffect.None) || animatedGroups.Count != 0 || MoreTabs.DropDown.Visible && MoreTabs.DropDownItems.OfType<PageTabButton>().Any(t => t.BookmarkPatternAnimated));
    }
    private int GroupEndPadding(NotebookTabLabel label)
    {
        return WantsCaptionRow && !label.GroupFill.IsEmpty ? HostChrome.TabGroupPadding(appearance.Dpi) : 0;
    }
    private int GroupButtonSpace(NotebookTabLabel label)
    {
        return WantsCaptionRow && label.Buttons != null ? label.Buttons.GridWidth(appearance.Dpi) + TabMargin(appearance.Dpi).Horizontal : 0;
    }
    private bool ShowFloatiePicker { get { return state == null || !state.HiddenTools.Contains(FloatieShelf.PickerId); } }
    private int floatieColumns;
    private int FloatieColumns(int slotWidth, uint dpi, bool bottom)
    {
        if (!WantsCaptionRow) return 0;
        int side = HostChrome.Px(1, dpi);
        int inset = bottom ? 2 * side : Math.Max(0, topToolsInset);
        int controls = Math.Max(OverflowButton.Width, HostChrome.Px(16, dpi));
        // Leave both overflow buttons reachable when every page tab has to give way to the pins.
        if (state.Tabs.Count > 0)
            controls += TextRenderer.MeasureText(state.Tabs.Count.ToString(), Font, Size.Empty, TextFormatFlags.NoPadding).Width +
                2 * HostChrome.Px(3, dpi) + 2 * side + (ShowGroupColors ? 0 : bookmarkDivider.Width);
        int margins = inset + HostChrome.Px(2, dpi) + 3 * side + 2 * TabRenderer.CornerRadius(dpi);
        return floaties.Columns(slotWidth - controls - margins, dpi, ShowFloatiePicker);
    }
    internal int ExtraFloatieHeight(int slotWidth, uint dpi, bool bottom)
    {
        if (!WantsCaptionRow || (state.Floaties.Count == 0)) return 0;
        return floaties.ExtraHeight(FloatieColumns(slotWidth, dpi, bottom), dpi, ShowFloatiePicker);
    }
    private void FitNotebookGroups()
    {
        var all = Items.OfType<PageTabButton>().Where(t => t.Group != null).ToList();
        var tabs = new List<PageTabButton>();
        int iconWidth = TabRenderer.DisclosureWidth(appearance.Dpi);
        foreach (var group in all.GroupBy(t => t.Group))
        {
            foreach (var tab in group) { tab.WidthLimit = 0; tab.CaptionWidth = 0; }
            var label = group.Key;
            if (label.ListButton == null) { tabs.AddRange(group); continue; }
            var face = group.FirstOrDefault(t => ((SavedTab)t.Tag).Key == activeKey) ??
                group.FirstOrDefault(t => ((SavedTab)t.Tag).Key == label.Representative) ?? group.First();
            tabs.Add(face);
            foreach (var tab in group.Where(t => t != face))
                tab.Available = false;
        }
        var visible = new HashSet<PageTabButton>();
        var margin = TabMargin(appearance.Dpi);
        MoreTabs.Margin = margin;
        int toolWidth = HostChrome.Px(25, appearance.Dpi);
        bool showDividers = !ShowGroupColors;
        int dividerWidth = showDividers ? bookmarkDivider.Width : 0;
        int toolsEndMargin = GroupEndPadding(toolsLabel) + margin.Right;
        bookmarks.TabWidth = options.TabWidth = toolWidth;
        pagePicker.TabWidth = toolWidth;
        int fixedToolsWidth = pagePicker.TabWidth + (options.Available ? options.TabWidth : 0) + (bookmarks.Available ? bookmarks.TabWidth : 0);
        int commandWidth = Math.Max(OverflowButton.Width, HostChrome.Px(16, appearance.Dpi));
        int space = DisplayRectangle.Width - fixedToolsWidth - toolsEndMargin - commandWidth;
        var groups = tabs.ToLookup(t => t.Group);
        // A visible stack always has both a list target and an expand target. Count the
        // first preview as required before choosing how many page tabs fit.
        var controlWidths = groups.ToDictionary(g => g.Key, g => g.Key.CollapseButton != null ? iconWidth :
            g.Key.ListButton == null ? 0 : iconWidth * (g.Key.Collapsed ? 2 : 1));
        var captions = tabs.ToLookup(t => t.CaptionKey);
        var captionWidths = captions.ToDictionary(g => g.Key, g => {
            var tab = g.First();
            return WantsCaptionRow ? Math.Max(0, tab.Group.MinimumTabSpan(appearance.Dpi,
                tab.Group.ExpandedMembers ? tab.GroupBook : null) -
                (tab.Group.ExpandedMembers ? 0 : controlWidths[tab.Group])) : 0;
        });
        var groupWidths = groups.ToDictionary(g => g.Key, g => dividerWidth + 2 * GroupEndPadding(g.Key) + GroupButtonSpace(g.Key) +
            controlWidths[g.Key]);
        var tools = toolGroup.OfType<ToolButton>().Where(t => t.Available).ToArray();
        int toolsWidth = tools.Sum(tool => tool.TabWidth);
        var preferred = tabs.ToDictionary(t => t, t => t.GetPreferredSize(Size.Empty).Width);
        int readable = HostChrome.Px(104, appearance.Dpi);
        int minimumTotal = groupWidths.Values.Sum() + captions.Sum(g => margin.Horizontal +
            Math.Max(captionWidths[g.Key], g.Sum(t => Math.Min(preferred[t], readable)) + (g.Count() - 1) * margin.Horizontal));
        // Size for the largest possible count so crossing 9/10 hidden tabs never oscillates on resize.
        string digits = new string('8', all.Count.ToString().Length);
        int countWidth = TextRenderer.MeasureText(digits + " more", Font).Width + HostChrome.Px(16, appearance.Dpi);
        int largestGroup = groups.Count == 0 ? 0 : groupWidths.Values.Max();
        var active = tabs.FirstOrDefault(t => ((SavedTab)t.Tag).Key == activeKey);
        int priorityWidth = active == null ? readable : Math.Max(readable, captionWidths[active.CaptionKey]);
        // Account for the Pinned toolbox before letting movable tools crowd out the first pin.
        var firstPin = tabs.FirstOrDefault(t => t.Pinned);
        int pinSpace = firstPin == null || active == null || active.Pinned ? 0 :
            groupWidths[firstPin.Group] + margin.Horizontal + Math.Max(HostChrome.Px(70, appearance.Dpi), captionWidths[firstPin.CaptionKey]);
        bool collapseTools = space < toolsWidth || (space - toolsWidth < minimumTotal && space - toolsWidth <
            countWidth + margin.Horizontal * 2 + priorityWidth + largestGroup + pinSpace);
        foreach (var tool in tools) tool.Overflow = collapseTools ? ToolStripItemOverflow.Always : ToolStripItemOverflow.Never;
        int captionExtra = 0;
        floatieColumns = FloatieColumns(Width, appearance.Dpi, AtBottom);
        if (WantsCaptionRow)
        {
            int toolsSpan = fixedToolsWidth + (collapseTools ? 0 : toolsWidth);
            int iconsWidth = floatieColumns * FloatieShelf.CellWidth(appearance.Dpi);
            int minimum = 2 * TabRenderer.CornerRadius(appearance.Dpi) + iconsWidth;
            int withTitle = toolsLabel.MinimumTabSpan(appearance.Dpi) + iconsWidth;
            if ((state.Floaties.Count == 0) || withTitle <= toolsSpan ||
                (floaties.ExtraHeight(floatieColumns, appearance.Dpi, ShowFloatiePicker) == 0 &&
                withTitle <= space + fixedToolsWidth - minimumTotal))
                minimum = withTitle;
            captionExtra = Math.Max(0, minimum - toolsSpan);
            if (options.Available) options.TabWidth += captionExtra;
            space -= captionExtra;
        }
        toolsSpacer.Available = captionExtra > 0 && !options.Available;
        if (toolsSpacer.Available) toolsSpacer.Size = new Size(captionExtra, Height);
        var lastTool = toolsSpacer.Available ? toolsSpacer : toolGroup.LastOrDefault(tool => tool.Available && tool.Overflow != ToolStripItemOverflow.Always);
        if (!collapseTools) space -= toolsWidth;
        bool singleActiveFits = tabs.Count == 1 && ((SavedTab)tabs[0].Tag).Key == activeKey &&
            space >= Math.Max(HostChrome.Px(48, appearance.Dpi), captionWidths[tabs[0].CaptionKey]) + margin.Horizontal + largestGroup;
        bool needsMenu = minimumTotal > space && tabs.Count > 0 && !singleActiveFits;
        bool compact = needsMenu && space < countWidth + margin.Horizontal * 2 + priorityWidth + largestGroup;
        if (needsMenu)
        {
            if (compact)
            {
                // Compact mode shows only the count, with three logical pixels on either side.
                countWidth = TextRenderer.MeasureText(digits, Font, Size.Empty, TextFormatFlags.NoPadding).Width + 2 * HostChrome.Px(3, appearance.Dpi);
            }
            space -= countWidth + margin.Horizontal + dividerWidth;
        }
        // Items are already in pinned-first strip order. Reserve the active slot first,
        // then spend the remaining space on the other tabs without changing their order.
        var captionReserve = new Dictionary<string, int>();
        var visibleGroups = new HashSet<NotebookTabLabel>();
        foreach (var tab in tabs.OrderByDescending(t => ((SavedTab)t.Tag).Key == activeKey))
        {
            var saved = (SavedTab)tab.Tag;
            int reserved;
            string caption = tab.CaptionKey;
            bool first = !captionReserve.TryGetValue(caption, out reserved);
            int overhead = margin.Horizontal + (visibleGroups.Contains(tab.Group) ? 0 : groupWidths[tab.Group]);
            int floor = first ? captionWidths[caption] : 0;
            int available = space - overhead + reserved;
            if (available < floor) continue;
            int width = Math.Min(preferred[tab], readable);
            if (tab == active && pinSpace > 0 && available - pinSpace >= Math.Max(floor, HostChrome.Px(48, appearance.Dpi)))
                width = Math.Min(width, available - pinSpace);
            if (width > available)
            {
                if (saved.Key != activeKey && !saved.Pinned && (tab.Group.Pin == null || !tab.Group.Pin.Checked)) continue;
                if (available < HostChrome.Px(saved.Key == activeKey ? 48 : 70, appearance.Dpi)) continue;
                width = available;
            }
            tab.WidthLimit = width;
            visible.Add(tab);
            visibleGroups.Add(tab.Group);
            // The first visible page reserves the full caption. Additional pages and their
            // intervening gaps count toward that same span.
            int cost = first ? overhead + Math.Max(width, floor) : Math.Max(0, width + overhead - reserved);
            space -= cost;
            captionReserve[caption] = first ? Math.Max(0, floor - width) : Math.Max(0, reserved - width - overhead);
        }
        foreach (var group in tabs.Where(visible.Contains).GroupBy(t => t.CaptionKey))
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
        // The second preview only uses otherwise free space.
        foreach (var face in tabs.Where(t => visible.Contains(t) && t.Group.ListButton != null)
            .OrderByDescending(t => ((SavedTab)t.Tag).Key == activeKey))
        {
            if (face.Group.Collapsed) space += iconWidth;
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
        var hiddenTabs = all.Where(t => !visible.Contains(t) && (t.Group.ListButton == null || !visibleGroups.Contains(t.Group))).ToList();
        int hidden = hiddenTabs.Count;
        if (MoreTabs.DropDown.Visible)
        {
            var rows = MoreTabs.DropDownItems.OfType<PageTabButton>().ToArray();
            if (!rows.Select(t => ((SavedTab)t.Tag).Key).SequenceEqual(hiddenTabs.Select(t => ((SavedTab)t.Tag).Key)))
                MoreTabs.HideDropDown();
            else
            {
                for (int i = 0; i < rows.Length; i++)
                {
                    var source = hiddenTabs[i];
                    var saved = (SavedTab)source.Tag;
                    var row = rows[i];
                    if (row.AccessibleName != saved.Page.Caption || !saved.Page.Matches(((SavedTab)row.Tag).Page))
                    {
                        MoreTabs.HideDropDown();
                        break;
                    }
                    row.SetPage(saved, source.Bookmarked, source.BookmarkPattern, source.BookmarkPatternAnimated, source.CanClose);
                }
            }
        }
        if (hidden > 0)
        {
            MoreTabs.ShowDropDownArrow = !compact;
            MoreTabs.TabWidth = countWidth;
            MoreTabs.Text = compact ? hidden.ToString() : hidden + " more";
            MoreTabs.AccessibleName = MoreTabs.ToolTipText = hidden + (hidden == 1 ? " more open tab" : " more open tabs");
        }
        MoreTabs.Available = hidden > 0;
        gapLeft = gapRight = null;
        if (gapInset > 0 && dropTarget != null && visibleGroups.Contains(dropTarget))
        {
            var notebooks = visibleGroups.Where(g => g.Pin != null && !g.Pinned);
            gapLeft = insertBefore ? notebooks.Where(g => g.OrderIndex < dropTarget.OrderIndex).OrderByDescending(g => g.OrderIndex).FirstOrDefault() : dropTarget;
            gapRight = insertBefore ? dropTarget : notebooks.Where(g => g.OrderIndex > dropTarget.OrderIndex).OrderBy(g => g.OrderIndex).FirstOrDefault();
        }
        foreach (var group in groups)
        {
            var first = group.FirstOrDefault(t => visible.Contains(t));
            var last = group.LastOrDefault(t => visible.Contains(t));
            int pad = GroupEndPadding(group.Key);
            int leftInset = group.Key == gapRight && first != null ? gapInset : 0;
            int rightInset = group.Key == gapLeft && last != null ? gapInset : 0;
            // Trade exactly this much page-title width for external margin AFTER fitting.
            // The group's outer footprint, overflow decisions and glyph sizes stay stable.
            if (leftInset > 0) first.WidthLimit = first.GetPreferredSize(Size.Empty).Width - leftInset;
            if (rightInset > 0) last.WidthLimit = last.GetPreferredSize(Size.Empty).Width - rightInset;
            var list = group.Key.ListButton;
            if (list != null)
            {
                list.Available = first != null;
                list.Margin = new Padding(0, 0, margin.Right + pad + rightInset, margin.Bottom + pad);
            }
            var collapse = group.Key.CollapseButton;
            int leadingInset = margin.Left + pad + GroupButtonSpace(group.Key) + leftInset;
            if (collapse != null)
            {
                collapse.SetPages(first, group.First(t => t != first));
                collapse.Margin = new Padding(leadingInset, 0, 0, margin.Bottom + pad);
                collapse.Available = first != null;
            }
            foreach (var tab in group)
            {
                int rightMargin = margin.Right;
                if (tab == last) rightMargin = list == null ? margin.Right + pad + rightInset : 0;
                tab.Margin = new Padding(tab == first ? (collapse == null ? leadingInset : 0) : margin.Left, 0,
                    rightMargin, margin.Bottom + pad);
                tab.Overflow = ToolStripItemOverflow.Never;
                tab.Available = visible.Contains(tab);
            }
        }
        // All of the Tools commands form one tab and share the page row's vertical edges.
        var referenceTab = tabs.FirstOrDefault(visible.Contains);
        var pageMargin = referenceTab == null ? new Padding(0, 0, 0, margin.Bottom + GroupEndPadding(toolsLabel)) : referenceTab.Margin;
        foreach (var tool in toolGroup)
            tool.Margin = new Padding(0, pageMargin.Top, tool == lastTool ? toolsEndMargin : 0, pageMargin.Bottom);
        toolsSpacer.Margin = new Padding(0, pageMargin.Top, toolsSpacer.Available ? toolsEndMargin : 0, pageMargin.Bottom);
        bookmarkDivider.Available = showDividers && (visible.Count != 0 || hidden > 0);
        var lastGroup = all.Where(visible.Contains).Select(t => t.Group).LastOrDefault();
        foreach (var label in labels.Values)
            label.Divider.Available = showDividers && visibleGroups.Contains(label) &&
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
            AddGroupCommands(menu, label);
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
        bool bookmarked = button.Bookmarked;
        var row = new PageMenuRow(tab.Page, tab.Page.Location, button.GroupSectionColor, current, current ? selectedTabFont : tabFont,
            captionFont, appearance.Dpi, AtBottom,
            button.CanClose ? (Action)(() => Perform(delegate { EditListedTab(label, tab, () => CloseTab(tab)); })) : null,
            () => Perform(delegate { EditListedTab(label, tab, () => SetTabPinned(tab, !tab.Pinned)); }),
            () => Perform(delegate { EditListedTab(label, tab, () => SetTabBookmarked(tab, !bookmarked)); }))
            { Tag = tab.Key, Pinned = tab.Pinned, Bookmarked = bookmarked, BookmarkPattern = button.BookmarkPattern,
                BookmarkPatternAnimated = button.BookmarkPatternAnimated };
        row.Click += delegate { Perform(delegate {
            ApplyState(store.Read());
            var selected = state.Tabs.Find(t => t.Key == tab.Key);
            if (selected != null) OpenSaved(selected.Page, selected);
        }); };
        menu.Add(row);
    }
    private void EditListedTab(NotebookTabLabel label, SavedTab tab, Action edit)
    {
        var list = label.ListButton;
        if (label.IsDisposed || list == null || list.IsDisposed) return;
        var popup = list.DropDown;
        int index = popup.Items.OfType<PageMenuRow>().TakeWhile(row => (string)row.Tag != tab.Key).Count();
        edit();
        if (popup.IsDisposed || !popup.Visible) return;
        if (label.IsDisposed || list.IsDisposed || label.ListButton != list || !list.Available)
        {
            popup.Close();
            return;
        }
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
    private void SetGroupCollapsed(NotebookTabLabel label, bool collapsed)
    {
        string selected = label.Representative;
        PageTabButton active;
        if (activeKey != null && buttons.TryGetValue(activeKey, out active) && active.Group == label) selected = activeKey;
        ApplyState(store.Change(s => s.SetGroupCollapsed(label.GroupKey, collapsed, selected)));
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
                    SectionColor = source.SectionColor, Dpi = appearance.Dpi,
                    AccessibleName = saved.Page.Caption, ToolTipText = saved.Page.Caption,
                    DisplayStyle = ToolStripItemDisplayStyle.Text, Padding = source.Padding, Margin = Padding.Empty
                };
                row.SetPage(saved, source.Bookmarked, source.BookmarkPattern, source.BookmarkPatternAnimated, source.CanClose);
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
    private ToolStripMenuItem PatternMenu(ArtChoice<GroupPattern> selected, Func<WorkingSet, ArtChoice<GroupPattern>, bool> apply,
        bool loop, Func<WorkingSet, bool, bool> setLoop, bool bookmark = false)
    {
        var menu = StyleMenu("Patterns", selected, t => t.Suite.Pattern, GroupPatternArt.DisplayName, apply, bookmark);
        menu.DropDownItems.Add(new ToolStripSeparator());
        menu.DropDownItems.Add(new ToolStripMenuItem("Loop pattern", null, delegate {
            Perform(delegate { ApplyState(store.Change(s => setLoop(s, !loop))); });
        }) { Checked = loop, Enabled = selected != GroupPattern.None });
        return menu;
    }
    private ToolStripMenuItem EffectMenu(ArtChoice<GroupEffect> selected, Func<WorkingSet, ArtChoice<GroupEffect>, bool> apply, bool bookmark = false)
    {
        return StyleMenu("Effects", selected, t => t.Suite.Effect, GroupAnimation.DisplayName, apply, bookmark);
    }
    private ToolStripMenuItem StyleMenu<T>(string title, ArtChoice<T> selected, Func<ThemeDefinition, ArtChoice<T>> contribution,
        Func<T, string> displayName, Func<WorkingSet, ArtChoice<T>, bool> apply, bool bookmark) where T : struct
    {
        var menu = new ToolStripMenuItem(title);
        if (bookmark) menu.DropDown = new BookmarkStyleChoices();
        menu.DropDown.Renderer = appearance;
        // Inline category headings keep all choices reachable in one click, including in bookmark popups.
        Action<string> heading = name => menu.DropDownItems.Add(new ToolStripLabel(name.Replace("&", "&&")) { AccessibleName = name });
        Action<ArtChoice<T>> add = option => {
            var choice = new ToolStripMenuItem(displayName(option.Slot)) { Checked = selected == option };
            choice.Click += delegate { Perform(delegate { ApplyState(store.Change(s =>
                (option.Provider == null || store.Themes.Resolve(option.Provider.Id) == option.Provider) && apply(s, option))); }); };
            menu.DropDownItems.Add(choice);
        };
        heading("Default");
        foreach (T slot in Enum.GetValues(typeof(T))) add(slot);
        foreach (var theme in store.Themes.Installed)
        {
            var option = contribution(theme);
            if (option.Provider == null) continue;
            menu.DropDownItems.Add(new ToolStripSeparator());
            heading(theme.Name);
            add(option);
        }
        return menu;
    }
    private void SetTabPinned(SavedTab tab, bool pinned)
    {
        ApplyState(store.Change(s => {
            if (!s.Tabs.Exists(t => t.Key == tab.Key && t.Page.Matches(tab.Page)) || !s.SetPinned(tab.Key, pinned)) return false;
            if (tab.Key == activeKey) s.RememberGroupSelection(tab.Key);
            return true;
        }));
        RefreshActive();
    }
    private void SetTabBookmarked(SavedTab tab, bool bookmarked)
    {
        // Another window can close this tab or navigate its slot between pressing
        // the icon and releasing it. Apply the command only to the page it showed.
        ApplyState(store.Change(s => {
            var current = s.Tabs.Find(t => t.Key == tab.Key && t.Page.Matches(tab.Page));
            if (current == null) return false;
            return s.SetBookmarked(current.Page, bookmarked);
        }));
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
        CloseTabs(s => (s.ShowEmptyPage || s.Tabs.Count > 1) && s.Tabs.RemoveAll(t => t.Key == tab.Key && t.Page.Matches(tab.Page)) > 0);
    }
    private void CloseNotebookGroup(string groupKey)
    {
        CloseTabs(s => s.CloseGroup(groupKey));
    }
    private string deletedActivePageId;
    private void CloseTabs(Func<WorkingSet, bool> remove, bool deleted = false)
    {
        var visible = displayedPage;
        // OneNote may already be showing a neighbor by the time deletion returns.
        if (!deleted && pages != null)
        {
            try
            {
                string current = pages.Current;
                if (String.IsNullOrEmpty(current)) visible = null;
                else if (visible == null || current != visible.Id)
                    visible = new SavedPage(current, pages.Caption(current), pages.LinkFor(current));
            }
            catch (COMException) { /* Use the last confirmed page while the editor is busy. */ }
        }
        int closedIndex = -1;
        bool changed = false;
        bool emptied = false;
        bool unavailable = false;
        bool canCover = attachedLayout != null && attachedLayout.PageCanvas != IntPtr.Zero;
        var updated = store.Change(s => {
            int previousCount = s.Tabs.Count;
            var original = !deleted && s.ShowEmptyPage && !canCover ? s.Tabs.ToArray() : null;
            var shown = visible == null ? s.Tabs.Find(t => t.Key == activeKey) : s.Tabs.Find(t => visible.Matches(t.Page));
            // A second close can remove the intended successor while OneNote still displays the first closed tab.
            var closing = shown ?? (displayedTabKey != null && pendingTab != null ? s.Tabs.Find(t => t.Key == pendingTab.Key) : null);
            int index = s.Tabs.IndexOf(closing);
            changed = remove(s);
            emptied = changed && previousCount > 0 && s.Tabs.Count == 0;
            if (emptied && original != null)
            {
                s.Tabs.AddRange(original);
                unavailable = true;
                changed = emptied = false;
                return false;
            }
            if (emptied && s.ShowEmptyPage)
                s.ClosedLastTab = true;
            else if (emptied && !deleted && visible != null)
            {
                string key;
                s.KeepTab(shown != null ? shown.Page : visible, out key);
            }
            if (changed && closing != null && !s.Tabs.Contains(closing)) closedIndex = index;
            return changed;
        });
        ApplyState(updated);
        if (deleted && closedIndex >= 0 && visible != null)
            deletedActivePageId = visible.Id;
        if (unavailable)
        {
            notice.Show("MoreTabs could not locate the page canvas for the start screen.", this, 4, Height, 4000);
            return;
        }
        if (emptied && WaitingOnEmptyPage)
        {
            activeKey = displayedTabKey = null;
            emptyPageId = visible == null ? null : visible.Id;
            UpdateEmptyPage();
        }
        if (changed && pendingTab != null && pendingTab.Key != null && !state.Tabs.Exists(t => t.Key == pendingTab.Key))
        {
            if (!pendingTab.Page.Matches(visible)) closedRequests[pendingTab.Page] = navigationDeadline;
            pendingTab = null;
            focusPending = false;
        }
        if (!emptied && changed && closedIndex >= 0 && pendingTab == null && pages != null && RestoreAfterClose(closedIndex)) return;
        RefreshActive();
    }

    private bool RestoreAfterClose(int index)
    {
        // After a restart the window might never have visited any of the surviving tabs.
        // Start with the nearest one in saved order in that case.
        var tabs = state.Tabs;
        var nearest = tabs.Skip(index).Concat(tabs.Take(index).Reverse());
        var byKey = tabs.ToDictionary(t => t.Key);
        var visited = recentVisits.AsEnumerable().Reverse()
            .Where(byKey.ContainsKey).Select(key => byKey[key]);
        var candidates = visited.Concat(nearest).Distinct().ToArray();
        foreach (var tab in candidates)
            if (OpenSaved(tab.Page, tab, reportFailure: false)) return true;
        if (candidates.Length != 0)
            notice.Show("OneNote could not reopen the previous page.", this, 4, Height, 4500);
        return false;
    }
    internal void SaveBookmark(SavedPage page)
    {
        if (page == null) return;
        BookmarkLocation owner;
        if (pages.PageLocations(new[] { page.Id }).TryGetValue(page.Id, out owner))
            page = new SavedPage(page.Id, page.Caption, page.Link, owner);
        ApplyState(store.Change(s => s.SetBookmarked(page, true)));
    }
    internal void RemoveBookmark(SavedPage page)
    {
        ApplyState(store.Change(s => s.SetBookmarked(page, false)));
    }
    private void SizePageMenu(ToolStripDropDown menu)
    {
        var groupedMenu = menu as PageActionMenu;
        if (groupedMenu != null)
        {
            BookmarkScopeItem.ArrangeNotebookGroups(menu.Items);
            groupedMenu.UpdateGroupViewport();
        }
        int screenWidth = Screen.FromControl(this).WorkingArea.Width;
        var rows = menu.Items.OfType<PageMenuRow>().ToArray();
        if (rows.Length > 0)
        {
            int column = Math.Min(rows.Max(row => row.MeasuredSectionWidth),
                Math.Max(0, screenWidth - rows.Max(row => row.ActionsWidth) - HostChrome.Px(90, appearance.Dpi)));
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
    private void SetFloatieIcon(SavedPage page, string emoji)
    {
        // The modal picker can leave the strip read-only until the next editor poll.
        // A confirmed shelf preference can be saved without an active OneNote editor.
        Perform(delegate { ApplyState(store.Change(s => s.SetFloatieEmoji(page, emoji))); }, requiresEditor: false);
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

    private void KeepFloatie(SavedPage page)
    {
        ApplyState(store.Change(s => WorkingSet.Keep(s.Floaties, page)));
        nextPaperObservation = DateTime.UtcNow.AddMilliseconds(750);
        RefreshActive();
        if (pages.Current == page.Id) PrimeFloatie(page, page.Id, true);
    }

    // After a restart or a pin from another page, there may be no native drawing
    // in memory. Take one when the user visits the page, never by navigating there.
    private void PrimeFloatie(SavedPage reference, string liveId, bool pinnedNow)
    {
        var canvas = pages as ILiveFloatiePages;
        var source = pages as IFloatiePages;
        if (canvas == null || source == null || (!pinnedNow && primedCanvasId == liveId)) return;
        if (pinnedNow) canvasPrimeAttempts = 0;
        primedCanvasId = liveId;
        // Let the picker close and the current OneNote navigation finish first.
        BeginInvoke((Action)delegate {
            if (IsDisposed || primedCanvasId != liveId) return;
            bool complete = false;
            try
            {
                if (!Host.Visible || !Host.Enabled || floatieRead != null || floatieViewer != null ||
                    !state.Floaties.Any(reference.Matches) || pages.Current != liveId) return;
                var page = reference.Id == liveId ? reference : new SavedPage(liveId, reference.Caption, reference.Link,
                    reference.Location, reference.PaperColor, reference.PaperRevision);
                // Idle observation must not cause a file export. Use the visible
                // paper, or let an explicit open resolve it later.
                var sample = !pinnedNow && pages is NotebookPages ? NativePaper.Read(frame) : Color.Empty;
                if (!pinnedNow && pages is NotebookPages && sample.IsEmpty) return;
                canvasPrimeAttempts++;
                string xml = source.ReadFloatie(page, false);
                if (String.IsNullOrEmpty(xml)) return;
                if (xml.Length > FloatieCanvas.MaxXmlLength) { complete = true; return; }
                if (sample.IsEmpty)
                    sample = new FloatieContent(xml, page.BookmarkTitle, appearance,
                        readPaper: (stamp, declared) => source.ReadFloatiePaper(page, stamp, declared,
                            (color, revision) => SaveFloatiePaper(reference, color, revision))).Background;
                if (!IsDisposed && pages.Current == liveId && state.Floaties.Any(reference.Matches))
                    complete = canvas.ReadCanvas(page, xml, sample) != null;
            }
            catch (COMException) { } // A departing editor can no longer supply its canvas.
            catch (System.Xml.XmlException) { }
            catch (System.IO.InvalidDataException) { }
            finally
            {
                // The picker or a repaint can briefly cover a margin. Retry on the next
                // paper observation, with at most two expensive reads per page visit.
                if (!complete && primedCanvasId == liveId && canvasPrimeAttempts < 2)
                    primedCanvasId = null;
            }
        });
    }

    private async void OpenFloatie(SavedPage page, Func<Rectangle> anchor)
    {
        bool same = floatingPage != null && page.Matches(floatingPage);
        // Activating the strip can dismiss its owned preview before the button receives Click.
        bool dismissed = page.Matches(dismissedAtIcon) && unchecked((uint)(Environment.TickCount - dismissedAtTick)) <
            SystemInformation.DoubleClickTime;
        dismissedAtIcon = null;
        if (!CloseFloatieViewer()) return;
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
            Action<string> publishArchive = null;
            Func<Color, FloatieWebArchive> captureCanvas = null;
            Func<string> readBinary = null;
            if (CloudStickyNotes.IsNote(page)) xml = await CloudStickyNotes.ReadAsync(page, read.Token);
            else if (StickyNotes.IsSticky(page)) xml = await StickyNotes.RunAsync(() => StickyNotes.Read(page), read.Token);
            else
            {
                var source = pages as IFloatiePages;
                if (source == null) throw new InvalidOperationException();
                // The canvas may have been observed just before the user changed pages,
                // or in another OneNote window, ahead of the normal shelf refresh.
                var saved = store.Read();
                var reference = saved.Floaties.Find(page.Matches) ?? page;
                page = ResolveOpenedReference(reference);
                var canvas = pages as ILiveFloatiePages;
                if (canvas != null) page = canvas.ResolveLive(page);
                var paperPage = page;
                xml = source.ReadFloatie(paperPage, false);
                var archives = pages as IFloatieArchivePages;
                if (archives != null) publishArchive = path => archives.PublishArchive(paperPage, path);
                readBinary = () => source.ReadFloatie(paperPage);
                if (canvas != null) captureCanvas = paper => canvas.ReadCanvas(paperPage, xml, paper);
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
            var viewer = new FloatieViewer(xml, page.BookmarkTitle, appearance, sourceLocation, openInTab, readPaper,
                readBinary: readBinary, publishArchive: publishArchive, captureCanvas: captureCanvas);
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
            bool shown = false;
            try { shown = viewer.ShowAnchored(frame, NativeLayout.ClientScreenBounds(frame), anchor(), AtBottom); }
            finally
            {
                if (!shown)
                {
                    if (floatieViewer == viewer) floatieViewer = null;
                    viewer.Dispose();
                }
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

    private bool CloseFloatieViewer()
    {
        var read = floatieRead;
        floatieRead = null;
        if (read != null) read.Cancel();
        var viewer = floatieViewer;
        if (viewer != null)
        {
            viewer.Close();
            if (!viewer.IsDisposed) return false;
        }
        floatieViewer = null;
        floatingPage = null;
        floatieAnchor = null;
        return true;
    }

    private void CloseFloaties()
    {
        if (stickyPicker != null) stickyPicker.Close();
        CloseFloatieViewer();
    }

    internal bool OpenSaved(SavedPage page, SavedTab target = null, bool newTab = false, bool pin = false, bool reportFailure = true)
    {
        openingSavedPage = true;
        try
        {
            bool alreadyDisplayed = IsShowingPage(page);
            pendingTab = null;
            focusPending = false;
            if (!alreadyDisplayed && !NavigateSaved(page, reportFailure)) return false;
            if (target == null) page = ResolveOpenedReference(page);
            if (newTab || pin) return SaveOpenedTab(page, pin: pin);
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
    private bool NavigateSaved(SavedPage page, bool reportFailure = true)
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
                if (reportFailure) notice.Show("OneNote could not open this page. Open its notebook and try again.", this, 4, Height, 4500);
                return false;
            }
        }
        return true;
    }
    internal void RefreshActive()
    {
        // Desktop OneNote pumps messages inside DeleteHierarchy. Following that switch
        // here would overwrite the selected tab before the successful delete can close it.
        if (displayedPage != null && bookmarkPicker.IsDeletingPage(displayedPage.Id)) return;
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
        if (deletedActivePageId != null && pendingTab == null)
        {
            // With no available tab to restore, OneNote may switch to its neighbor later.
            // Leave that automatic selection untracked. A subsequent navigation is intentional.
            if (id == deletedActivePageId) return;
            if (displayedPage != null && displayedPage.Id == deletedActivePageId)
            {
                displayedPage = new SavedPage(id, "", pages.LinkFor(id));
                emptyPageId = id;
            }
            if (displayedPage != null && id == displayedPage.Id) return;
        }
        bool moved = displayedPage == null || displayedPage.Id != id;
        var visible = moved ? new SavedPage(id, "", pages.LinkFor(id)) : displayedPage;
        if (closedRequests.Count != 0)
        {
            bool arrived = false;
            foreach (var request in closedRequests.ToArray())
            {
                if (request.Value <= DateTime.UtcNow) closedRequests.Remove(request.Key);
                else if (request.Key.Matches(visible)) { closedRequests.Remove(request.Key); arrived = true; }
            }
            if (arrived && (pendingTab == null || !pendingTab.Page.Matches(visible)) && !state.Tabs.Exists(t => t.Page.Matches(visible)))
            {
                var intended = pendingTab ?? state.Tabs.Find(t => t.Key == activeKey);
                if (intended != null && OpenSaved(intended.Page, intended)) return;
                // The closed request must never be followed into another tab's slot.
                activeKey = null;
                if (WaitingOnEmptyPage) emptyPageId = id;
            }
        }
        if (WaitingOnEmptyPage && attachedLayout != null && attachedLayout.PageCanvas != IntPtr.Zero)
        {
            UpdateEmptyPage();
            if (emptyPageId == null) emptyPageId = id;
            if (emptyPageId == id) { displayedPage = visible; return; }
        }
        if (moved)
        {
            primedCanvasId = null;
            canvasPrimeAttempts = 0;
            nextPaperObservation = DateTime.UtcNow.AddMilliseconds(750);
        }
        else if (floatieViewer == null && floatieRead == null && DateTime.UtcNow >= nextPaperObservation)
        {
            nextPaperObservation = DateTime.UtcNow.AddSeconds(4);
            var desktop = pages as NotebookPages;
            var reference = state.Floaties.Find(visible.Matches);
            if (desktop != null && reference != null)
                desktop.ObserveFloatiePaper(reference, id, (color, revision) => SaveFloatiePaper(reference, color, revision));
            if (reference != null && pendingTab == null) PrimeFloatie(reference, id, false);
        }
        var activeTab = state.Tabs.Find(t => t.Key == activeKey);
        if (pendingTab != null)
        {
            // A tab click may return before OneNote switches pages. Never copy the outgoing page into the requested tab.
            if (!pendingTab.Page.Matches(visible))
            {
                if (DateTime.UtcNow < navigationDeadline) return;
                if (keepPageCovered && state.Tabs.Count == 1 && state.Tabs[0].Key == pendingTab.Key)
                {
                    // OneNote accepted the request but never displayed the chosen page.
                    // Return to the start screen without manufacturing a tab for the hidden page.
                    var failed = pendingTab;
                    pendingTab = null;
                    focusPending = false;
                    CloseTab(failed);
                    notice.Show("OneNote did not open that page. Choose a page to try again.", this, 4, Height, 4000);
                    return;
                }
            }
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
        if (activeTab == null)
        {
            // An empty legacy session, a new window, or a native page without a saved tab.
            // Capture only after any pending navigation settles and the editor confirms the page.
            var captured = CaptureCurrent();
            if (captured == null || !captured.Matches(visible)) return;
            activeTab = KeepTab(captured);
        }
        string selectedKey = activeTab.Key;
        bool selectionChanged = moved || selectedKey != activeKey;
        if (recentVisits.Count == 0 || recentVisits[recentVisits.Count - 1] != selectedKey)
        {
            recentVisits.Remove(selectedKey);
            recentVisits.Add(selectedKey);
        }
        displayedTabKey = selectedKey;
        activeKey = selectedKey;
        displayedPage = visible;
        deletedActivePageId = null;
        emptyPageId = null;
        keepPageCovered = false;
        ReleaseEmptyPage();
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
                entry.Value.DescribeActions();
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
        // The actual OneNote page may have no MoreTabs tab. Include it in the same batched hierarchy lookup.
        bool readHeader = currentId != null && SectionHeader != null && SectionHeader.Visible &&
            (sectionHeaderPage != currentId || now >= nextSectionHeaderRead);
        // Prioritize the displayed page, then service the oldest entries. Bound COM work per tick on large restores.
        if (!readHeader && !buttons.Values.Any(button => button.NextColorCheck <= now)) return;
        var byPage = buttons.Values.ToLookup(button => ((SavedTab)button.Tag).Page.Id);
        var due = buttons.Values.Where(button => button.NextColorCheck <= now)
            .OrderByDescending(button => button == active).ThenBy(button => button.NextColorCheck)
            .Select(button => ((SavedTab)button.Tag).Page.Id).Distinct().Take(3).ToArray();
        var lookup = due.ToDictionary(pageId => pageId, pageId =>
            currentId != null && byPage[pageId].Contains(active) ? currentId : pageId);
        IEnumerable<string> requests = lookup.Values;
        if (readHeader) requests = requests.Concat(new[] { currentId });
        var locations = pages.PageLocations(requests.Distinct());
        BookmarkLocation currentLocation = null;
        bool currentLocated = currentId != null && locations.TryGetValue(currentId, out currentLocation);
        if (readHeader || currentLocated)
        {
            if (sectionHeaderPage != currentId)
            {
                var saved = state.Tabs.Find(t => t.Page.Id == currentId);
                sectionHeaderStoredColor = saved != null && saved.Page.Location != null ? saved.Page.Location.SectionColor : Color.Empty;
                sectionHeaderPage = currentId;
            }
            if (currentLocated) sectionHeaderStoredColor = currentLocation.SectionColor;
            nextSectionHeaderRead = now.AddSeconds(currentLocated ? 3 : 1);
            if (SectionHeader != null && SectionHeader.Visible) UpdateSectionHeader();
        }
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
                tab.InvalidateGroupPreview();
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
        state.RefreshGroupOrder();
        SuspendLayout();
        try { UpdateTabItems(); }
        finally { ResumeLayout(true); }
    }
    internal void ClickNewQuickNote() { Perform(delegate { CreateNote(null); }); }
    internal void ClickKeepCurrent() { Perform(AddCurrent); }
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
