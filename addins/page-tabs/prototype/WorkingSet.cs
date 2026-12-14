using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Xml.Linq;

internal sealed class SavedPage
{
    internal readonly string Id, Caption, Link;
    internal readonly BookmarkLocation Location;
    internal readonly Color PaperColor;
    internal readonly string PaperRevision, FloatieEmoji;
    internal readonly ArtChoice<GroupPattern> BookmarkPattern;
    internal readonly bool BookmarkPatternAnimated;
    internal BookmarkNotebook Notebook { get { return Location == null ? null : Location.Notebook; } }
    internal readonly Guid PageGuid;

    internal SavedPage(string id, string caption, string link, BookmarkLocation location = null,
        Color paperColor = default(Color), string paperRevision = null, string floatieEmoji = null,
        ArtChoice<GroupPattern> bookmarkPattern = default(ArtChoice<GroupPattern>), bool bookmarkPatternAnimated = false)
    {
        Id = id;
        Caption = caption;
        Location = location;
        PaperColor = paperColor;
        PaperRevision = paperColor.IsEmpty || String.IsNullOrEmpty(paperRevision) ? null : paperRevision;
        FloatieEmoji = floatieEmoji;
        BookmarkPattern = bookmarkPattern;
        BookmarkPatternAnimated = bookmarkPattern != GroupPattern.None && bookmarkPatternAnimated;
        Link = !String.IsNullOrEmpty(link) && link.StartsWith("onenote:", StringComparison.OrdinalIgnoreCase) ? link : "";
        // OneNote desktop hyperlinks carry a page-id in the fragment after the section path.
        foreach (var part in Link.Split('#', '&', '?'))
            if (part.StartsWith("page-id=", StringComparison.OrdinalIgnoreCase))
            {
                Guid.TryParse(Uri.UnescapeDataString(part.Substring(8)), out PageGuid);
                break;
            }
    }
    internal bool Matches(SavedPage other)
    {
        return other != null && (Id == other.Id || (PageGuid != Guid.Empty && PageGuid == other.PageGuid));
    }
    internal string BookmarkTitle
    {
        get
        {
            string suffix = Notebook == null ? null : " / " + Notebook.Name;
            if (suffix != null && Caption.EndsWith(suffix, StringComparison.Ordinal) && Caption.Length > suffix.Length)
                return Caption.Substring(0, Caption.Length - suffix.Length);
            int split = Caption.LastIndexOf(" / ", StringComparison.Ordinal);
            return split > 0 ? Caption.Substring(0, split) : Caption;
        }
    }
    internal BookmarkNotebook NotebookForMenu()
    {
        if (Notebook != null) return Notebook;
        int split = Caption.LastIndexOf(" / ", StringComparison.Ordinal);
        return new BookmarkNotebook("", split > 0 ? Caption.Substring(split + 3) : "Unknown notebook", Color.Empty);
    }
    internal XElement ToXml(bool includeFloatieSettings = false, bool includeBookmarkSettings = false)
    {
        return new XElement("page", new XAttribute("id", Id), new XAttribute("caption", Caption), new XAttribute("link", Link),
            includeFloatieSettings && !PaperColor.IsEmpty ? new XAttribute("paperColor", "#" + (PaperColor.ToArgb() & 0xffffff).ToString("X6")) : null,
            includeFloatieSettings && PaperRevision != null ? new XAttribute("paperRevision", PaperRevision) : null,
            includeFloatieSettings && FloatieEmoji != null ? new XAttribute("emoji", FloatieEmoji) : null,
            includeBookmarkSettings && BookmarkPattern != GroupPattern.None ? new XAttribute("pattern", BookmarkPattern) : null,
            includeBookmarkSettings && BookmarkPatternAnimated ? new XAttribute("animatePattern", true) : null,
            Notebook != null ? Notebook.ToXml() : null, Location == null ? null : Location.SectionXml());
    }
}

internal sealed class SavedTab
{
    internal readonly string Key;
    internal readonly SavedPage Page;
    internal readonly bool Pinned;
    internal SavedTab(string key, SavedPage page, bool pinned = false) { Key = key; Page = page; Pinned = pinned; }
}

internal enum MoreTabsTheme { NotebookColors, Fall, Winter, Spring, Summer, Christmas }

internal sealed class CombinedGroup
{
    internal readonly string Key;
    internal readonly List<string> Books;
    internal string SelectedTab;
    internal bool Expanded, Gradient, GradientAngled = true;
    internal CombinedGroup(string key, IEnumerable<string> books, string selected)
    {
        Key = key;
        Books = books.ToList();
        SelectedTab = selected;
    }
}

internal struct PatternStyle
{
    internal readonly ArtChoice<GroupPattern> Pattern;
    internal readonly bool Animated;

    internal PatternStyle(ArtChoice<GroupPattern> pattern, bool animated)
    {
        Pattern = pattern;
        Animated = pattern != GroupPattern.None && animated;
    }
}

internal sealed class WorkingSet
{
    internal const string PinnedGroupKey = "pinned";
    internal const string ToolsGroupKey = "tools";
    private const string BookmarkStylePrefix = "bookmark:";
    internal bool DefaultGroupGradient = true;
    internal readonly List<SavedTab> Tabs = new List<SavedTab>();
    internal readonly List<SavedPage> Bookmarks = new List<SavedPage>();
    // A child represents its parents until the last child is removed. Empty branches are stored separately.
    internal readonly List<BookmarkNotebook> BookmarkedNotebooks = new List<BookmarkNotebook>();
    internal readonly List<BookmarkLocation> BookmarkedSections = new List<BookmarkLocation>();
    internal readonly List<SavedPage> Floaties = new List<SavedPage>();
    internal readonly List<string> PinnedNotebookKeys = new List<string>();
    internal readonly List<string> NotebookGroupOrder = new List<string>();
    internal bool AlphabeticalGroups;
    internal readonly List<CombinedGroup> CombinedGroups = new List<CombinedGroup>();
    internal readonly GroupArtwork ManualArtwork = new GroupArtwork();
    internal readonly Dictionary<string, GroupArtwork> SuiteArtwork = new Dictionary<string, GroupArtwork>();
    internal Dictionary<string, ArtChoice<GroupEffect>> GroupEffects { get { return ManualArtwork.Effects; } }
    internal readonly Dictionary<string, Color> GroupColors = new Dictionary<string, Color>(StringComparer.Ordinal);
    // A null tab key is valid for a notebook collapsed by an earlier version.
    internal readonly Dictionary<string, string> CollapsedGroups = new Dictionary<string, string>(StringComparer.Ordinal);
    internal string Revision;
    internal static readonly string[] DefaultMenuTools = { "Settings", "Killswitch", "Dock", "NewNote" };
    internal readonly List<string> MenuTools = new List<string>(DefaultMenuTools);
    internal const string MoreTabsToolId = "Bookmarks"; // Stable ID from older profiles.
    internal const string PagePickerToolId = "NewTab";
    internal static bool IsFixedTool(string id) { return id == MoreTabsToolId || id == PagePickerToolId; }
    internal bool PlaceTool(string id, bool inMenu)
    {
        if (IsFixedTool(id)) return false;
        if (!inMenu) return MenuTools.Remove(id);
        if (MenuTools.Contains(id)) return false;
        MenuTools.Add(id);
        return true;
    }
    internal readonly HashSet<string> HiddenTools = new HashSet<string>(StringComparer.Ordinal);
    internal readonly HashSet<string> HiddenStripImages = new HashSet<string>();
    internal SavedPage HomePage;
    internal string NewNoteSectionId, NewNoteSectionName;
    internal bool Killswitch;
    internal bool ThemesEnabled = true, UseThemeSuite, ShowNotebookLabels = true, GroupByNotebook = true;
    internal bool ShowNativeSectionTabs = true;
    internal bool ShowNativePageList = true;
    internal bool ShowEmptyPage = true;
    internal bool ClosedLastTab;
    internal ThemeDefinition Theme = MoreTabsTheme.NotebookColors;
    internal ThemeDefinition EffectiveTheme { get { return ThemesEnabled ? Theme : MoreTabsTheme.NotebookColors; } }
    internal readonly Dictionary<string, ArtChoice<GroupEffect>> StripEffects = new Dictionary<string, ArtChoice<GroupEffect>>();
    internal ArtChoice<GroupEffect> StripEffect
    {
        get { ArtChoice<GroupEffect> effect; return StripEffects.TryGetValue(Theme.Id, out effect) ? effect : Theme.ImageEffect; }
    }
    internal bool SetStripEffect(ThemeDefinition theme, ArtChoice<GroupEffect> effect)
    {
        if (Theme.Id != theme.Id || effect == StripEffect) return false;
        if (effect == theme.ImageEffect) StripEffects.Remove(theme.Id);
        else StripEffects[theme.Id] = effect;
        return true;
    }
    internal ContentAlignment LabelAlignment = ContentAlignment.MiddleLeft;

    private ThemeSuite SuiteDefaults { get { return ThemesEnabled && UseThemeSuite ? Theme.Suite : default(ThemeSuite); } }

    internal bool HasSuiteOverrides
    {
        get
        {
            GroupArtwork artwork;
            return SuiteArtwork.TryGetValue(Theme.Id, out artwork) && artwork.HasChoices;
        }
    }

    internal bool RestoreSuiteDefaults()
    {
        return ThemesEnabled && UseThemeSuite && SuiteArtwork.Remove(Theme.Id);
    }

    private GroupArtwork CurrentArtwork(bool create = false)
    {
        if (!ThemesEnabled || !UseThemeSuite) return ManualArtwork;
        GroupArtwork artwork;
        if (!SuiteArtwork.TryGetValue(Theme.Id, out artwork) && create)
            SuiteArtwork.Add(Theme.Id, artwork = new GroupArtwork());
        return artwork;
    }

    private IEnumerable<GroupArtwork> AllArtwork
    {
        get
        {
            yield return ManualArtwork;
            foreach (var artwork in SuiteArtwork.Values) yield return artwork;
        }
    }

    internal void ForgetTheme(ThemeDefinition theme)
    {
        if (Theme == theme) Theme = MoreTabsTheme.NotebookColors;
        HiddenStripImages.Remove(theme.Id);
        SuiteArtwork.Remove(theme.Id);
        StripEffects.Remove(theme.Id);
        foreach (var key in StripEffects.Where(p => p.Value.Provider == theme).Select(p => p.Key).ToArray()) StripEffects.Remove(key);
        foreach (var group in AllArtwork)
        {
            foreach (var key in group.Effects.Where(p => p.Value.Provider == theme).Select(p => p.Key).ToArray()) group.Effects.Remove(key);
            foreach (var key in group.Patterns.Where(p => p.Value.Pattern.Provider == theme).Select(p => p.Key).ToArray()) group.Patterns.Remove(key);
        }
        foreach (var page in Bookmarks.Where(p => p.BookmarkPattern.Provider == theme).ToArray()) SetBookmarkPattern(page, GroupPattern.None);
    }

    internal bool CycleLabelAlignment()
    {
        switch (LabelAlignment)
        {
            case ContentAlignment.MiddleLeft: LabelAlignment = ContentAlignment.MiddleCenter; break;
            case ContentAlignment.MiddleCenter: LabelAlignment = ContentAlignment.MiddleRight; break;
            default: LabelAlignment = ContentAlignment.MiddleLeft; break;
        }
        return true;
    }

    internal bool KeepTab(SavedPage page, out string key)
    {
        var tab = Tabs.Find(t => page.Matches(t.Page));
        key = tab == null ? Guid.NewGuid().ToString("N") : tab.Key;
        if (tab != null) return UpdateTab(tab, page);
        ClosedLastTab = false;
        Tabs.Add(new SavedTab(key, page));
        return true;
    }

    internal bool PinPage(SavedPage page, out string key)
    {
        bool changed = KeepTab(page, out key);
        changed |= SetPinned(key, true);
        return RememberGroupSelection(key) || changed;
    }

    internal bool UpdateTab(SavedTab expected, SavedPage page)
    {
        int index = Tabs.FindIndex(t => t.Key == expected.Key);
        if (index < 0 || !expected.Page.Matches(Tabs[index].Page)) return false;
        var old = Tabs[index].Page;
        bool hasOther = Tabs.Exists(t => t.Key != expected.Key && page.Matches(t.Page));
        if (page.Matches(old))
            page = new SavedPage(page.Id, page.Caption, page.Link.Length == 0 ? old.Link : page.Link, page.Location ?? old.Location);
        else if (hasOther) return false;
        if (page.Id == old.Id && page.Caption == old.Caption && page.Link == old.Link &&
            (page.Location == old.Location || (page.Location != null && page.Location.SameAs(old.Location)))) return false;
        Tabs[index] = new SavedTab(expected.Key, page, Tabs[index].Pinned);
        // A newly discovered page GUID can prove previously unrelated IDs were aliases.
        if (hasOther) MergeDuplicateTabs();
        return true;
    }

    internal bool MergeDuplicateTabs()
    {
        // Older sessions allowed independent slots. A legacy record with only a COM ID
        // can be linked by a later record to another slot with a different COM ID.
        var ids = new Dictionary<string, int>(StringComparer.Ordinal);
        var guids = new Dictionary<Guid, int>();
        var first = new int[Tabs.Count];
        bool changed = false;
        for (int i = 0; i < Tabs.Count; i++)
        {
            first[i] = i;
            var page = Tabs[i].Page;
            LinkSlots(page.Id, i, ids, first);
            if (page.PageGuid != Guid.Empty) LinkSlots(page.PageGuid, i, guids, first);
            if (first[i] != i) changed = true;
        }
        if (!changed) return false;

        var replacements = new Dictionary<string, string>(StringComparer.Ordinal);
        for (int i = 0; i < Tabs.Count; i++)
        {
            int keep = FirstSlot(i, first);
            if (keep == i) continue;
            var original = Tabs[keep];
            var duplicate = Tabs[i];
            var page = original.Page;
            var link = page.PageGuid == Guid.Empty && duplicate.Page.Link.Length != 0 ? duplicate.Page.Link : page.Link;
            var location = page.Location;
            if (location == null || (location.SectionName == null && duplicate.Page.Location != null &&
                duplicate.Page.Location.SectionName != null)) location = duplicate.Page.Location;
            if (link != page.Link || location != page.Location)
                page = new SavedPage(page.Id, page.Caption, link, location);
            Tabs[keep] = new SavedTab(original.Key, page, original.Pinned || duplicate.Pinned);
            replacements[duplicate.Key] = original.Key;
        }
        for (int i = Tabs.Count - 1; i >= 0; i--)
            if (first[i] != i) Tabs.RemoveAt(i);
        string key;
        foreach (var group in CombinedGroups)
            if (group.SelectedTab != null && replacements.TryGetValue(group.SelectedTab, out key)) group.SelectedTab = key;
        foreach (var selection in CollapsedGroups.ToArray())
            if (selection.Value != null && replacements.TryGetValue(selection.Value, out key)) CollapsedGroups[selection.Key] = key;
        return true;
    }

    private static void LinkSlots<T>(T identity, int index, Dictionary<T, int> seen, int[] first)
    {
        int prior;
        if (!seen.TryGetValue(identity, out prior)) { seen.Add(identity, index); return; }
        int a = FirstSlot(prior, first), b = FirstSlot(index, first);
        first[Math.Max(a, b)] = Math.Min(a, b);
    }

    private static int FirstSlot(int index, int[] first)
    {
        while (index != first[index]) index = first[index];
        return index;
    }

    internal bool SetPinned(string key, bool pinned)
    {
        int index = Tabs.FindIndex(t => t.Key == key);
        if (index < 0 || Tabs[index].Pinned == pinned) return false;
        Tabs[index] = new SavedTab(key, Tabs[index].Page, pinned);
        return true;
    }

    internal int NotebookPinOrder(string key)
    {
        int position = PinnedNotebookKeys.IndexOf(key);
        return position < 0 ? Int32.MaxValue : position;
    }

    // Group positions outlive individual page tabs. A notebook that completely
    // leaves the strip gets a fresh position the next time it opens.
    internal void RefreshGroupOrder()
    {
        var known = KnownNotebooks();
        var open = Tabs.Where(t => !t.Pinned).Select(t => BookFor(t, known).GroupKey)
            .Select(key => { var group = GroupFor(key); return group == null ? key : group.Key; }).Distinct().ToList();
        var remaining = new HashSet<string>(open);
        var ordered = new List<string>();
        foreach (string saved in NotebookGroupOrder)
        {
            var key = saved.StartsWith("name:", StringComparison.Ordinal) ? ResolveNamedPin(saved, known) : saved;
            if (remaining.Remove(key)) ordered.Add(key);
        }
        ordered.AddRange(open.Where(remaining.Contains));
        NotebookGroupOrder.Clear();
        NotebookGroupOrder.AddRange(ordered);
    }

    internal IEnumerable<string> OrderedGroups(IEnumerable<string> keys)
    {
        var pinnedFirst = keys.OrderBy(NotebookPinOrder);
        if (!AlphabeticalGroups) return pinnedFirst.ThenBy(NotebookGroupOrder.IndexOf);
        var known = KnownNotebooks();
        var books = Tabs.Where(t => !t.Pinned).Select(t => BookFor(t, known)).ToLookup(b => b.GroupKey);
        return pinnedFirst.ThenBy(key => {
            var group = CombinedGroups.Find(g => g.Key == key);
            return group == null ? books[key].First().Name : String.Join(" / ",
                group.Books.Where(books.Contains).Select(k => books[k].First().Name));
        }, StringComparer.CurrentCultureIgnoreCase);
    }

    internal bool MoveGroup(string source, string target, bool after)
    {
        if (!GroupByNotebook || source == target || !NotebookGroupOrder.Contains(source) || !NotebookGroupOrder.Contains(target)) return false;
        bool pinned = PinnedNotebookKeys.Contains(source);
        if (pinned != PinnedNotebookKeys.Contains(target)) return false;
        var order = pinned ? PinnedNotebookKeys : NotebookGroupOrder;
        var arranged = !pinned && AlphabeticalGroups ? OrderedGroups(order).ToList() : order.ToList();
        int from = arranged.IndexOf(source);
        arranged.RemoveAt(from);
        int to = arranged.IndexOf(target) + (after ? 1 : 0);
        if (from == to) return false;
        arranged.Insert(to, source);
        order.Clear();
        order.AddRange(arranged);
        if (!pinned) AlphabeticalGroups = false;
        return true;
    }

    internal CombinedGroup GroupFor(string book)
    {
        return CombinedGroups.Find(group => group.Books.Contains(book));
    }

    internal bool CloseGroup(string key)
    {
        if (key == PinnedGroupKey) return Tabs.RemoveAll(tab => tab.Pinned) > 0;
        if ((Tabs.Count <= 1 && !ShowEmptyPage) || !GroupByNotebook || String.IsNullOrEmpty(key)) return false;
        var known = KnownNotebooks();
        if (key.StartsWith("name:", StringComparison.Ordinal)) key = ResolveNamedPin(key, known);
        return Tabs.RemoveAll(tab => {
            if (tab.Pinned) return false;
            string book = BookFor(tab, known).GroupKey;
            var combined = GroupFor(book);
            return (combined == null ? book : combined.Key) == key;
        }) > 0;
    }

    internal bool SetGroupCollapsed(string key, bool collapsed, string selected = null)
    {
        if (key.StartsWith("name:", StringComparison.Ordinal)) key = ResolveNamedPin(key, KnownNotebooks());
        if (key != PinnedGroupKey && (!GroupByNotebook || GroupFor(key) != null)) return false;
        if (key.StartsWith("group:", StringComparison.Ordinal))
        {
            var group = CombinedGroups.Find(g => g.Key == key);
            bool expand = !collapsed;
            if (group == null || group.Expanded == expand) return false;
            group.Expanded = expand;
            if (collapsed && selected != null) group.SelectedTab = selected;
            return true;
        }
        if (!collapsed) return CollapsedGroups.Remove(key);
        if (CollapsedGroups.ContainsKey(key)) return false;
        CollapsedGroups.Add(key, selected);
        return true;
    }

    internal bool RememberGroupSelection(string tabKey)
    {
        var tab = Tabs.Find(t => t.Key == tabKey);
        if (tab == null || (!tab.Pinned && !GroupByNotebook)) return false;
        string book = tab.Pinned ? PinnedGroupKey : BookFor(tab, KnownNotebooks()).GroupKey;
        var combined = GroupFor(book);
        bool changed = combined != null && combined.SelectedTab != tabKey;
        if (changed) combined.SelectedTab = tabKey;
        string previous;
        if (CollapsedGroups.TryGetValue(book, out previous) && previous != tabKey)
        {
            CollapsedGroups[book] = tabKey;
            changed = true;
        }
        return changed;
    }

    internal bool Combine(string destination, string source, string active)
    {
        if (destination == source || !GroupByNotebook) return false;
        var known = KnownNotebooks();
        var open = new HashSet<string>(Tabs.Where(tab => !tab.Pinned)
            .Select(tab => BookFor(tab, known).GroupKey));
        var members = new List<string>();
        var replaced = new List<CombinedGroup>();
        foreach (string key in new[] { destination, source })
        {
            var group = CombinedGroups.Find(g => g.Key == key);
            // A stale drag from another window must not absorb an unrelated group.
            if (group == null && (!open.Contains(key) || GroupFor(key) != null)) return false;
            if (group != null && !group.Books.Any(open.Contains)) return false;
            if (group == null) members.Add(key);
            else { members.AddRange(group.Books); replaced.Add(group); }
        }
        int index = Math.Min(NotebookPinOrder(destination), NotebookPinOrder(source));
        string selected = Tabs.Any(t => !t.Pinned && t.Key == active && members.Contains(BookFor(t, known).GroupKey))
            ? active : replaced.Select(g => g.SelectedTab).FirstOrDefault(key => key != null);
        var combined = new CombinedGroup("group:" + Guid.NewGuid().ToString("N"), members, selected) {
            Gradient = replaced.Count == 0 ? DefaultGroupGradient : replaced[0].Gradient,
            GradientAngled = replaced.Count == 0 || replaced[0].GradientAngled
        };
        var destinationGroup = PatternGroup(destination);
        var sourceGroup = PatternGroup(source);
        foreach (var artwork in AllArtwork)
            artwork.Combine(destination, destinationGroup, source, sourceGroup, combined.Key);
        foreach (var old in replaced)
        {
            CombinedGroups.Remove(old);
            foreach (var artwork in AllArtwork) artwork.RemoveGroup(old.Key);
        }
        CombinedGroups.Add(combined);
        NotebookGroupOrder.Remove(source);
        int position = NotebookGroupOrder.IndexOf(destination);
        if (position >= 0) NotebookGroupOrder[position] = combined.Key;
        PinnedNotebookKeys.Remove(destination);
        PinnedNotebookKeys.Remove(source);
        if (index != Int32.MaxValue) PinnedNotebookKeys.Insert(index, combined.Key);
        return true;
    }

    internal bool Separate(string key)
    {
        var group = CombinedGroups.Find(g => g.Key == key);
        if (group == null) return false;
        int index = PinnedNotebookKeys.IndexOf(key);
        int position = NotebookGroupOrder.IndexOf(key);
        if (position >= 0)
        {
            NotebookGroupOrder.RemoveAt(position);
            NotebookGroupOrder.InsertRange(position, group.Books);
        }
        if (index >= 0)
        {
            PinnedNotebookKeys.RemoveAt(index);
            PinnedNotebookKeys.InsertRange(index, group.Books);
        }
        foreach (var artwork in AllArtwork) artwork.RemoveGroup(key);
        return CombinedGroups.Remove(group);
    }

    internal bool GradientFor(string key)
    {
        var group = CombinedGroups.Find(g => g.Key == key);
        return group != null && group.Gradient;
    }

    internal bool SetGroupGradient(string key, bool enabled)
    {
        var group = CombinedGroups.Find(g => g.Key == key);
        if (group == null || group.Gradient == enabled) return false;
        group.Gradient = enabled;
        return true;
    }

    internal bool GradientAngledFor(string key)
    {
        var group = CombinedGroups.Find(g => g.Key == key);
        return group != null && group.GradientAngled;
    }

    internal bool SetGroupGradientAngled(string key, bool enabled)
    {
        var group = CombinedGroups.Find(g => g.Key == key);
        if (group == null || group.GradientAngled == enabled) return false;
        group.GradientAngled = enabled;
        return true;
    }

    internal bool SeparateNotebook(string groupKey, string bookKey)
    {
        var group = CombinedGroups.Find(g => g.Key == groupKey);
        if (!GroupByNotebook || group == null || String.IsNullOrEmpty(bookKey)) return false;
        var known = KnownNotebooks();
        // A menu opened before another window learned the notebook ID can still identify its member.
        if (!group.Books.Contains(bookKey) && bookKey.StartsWith("name:", StringComparison.Ordinal))
            bookKey = ResolveNamedPin(bookKey, known);
        int bookIndex = group.Books.IndexOf(bookKey);
        if (bookIndex < 0) return false;
        var tabs = Tabs.Where(t => !t.Pinned).ToLookup(t => BookFor(t, known).GroupKey);
        // Another window may have closed or pinned a member's last tab since this action was shown.
        if (!tabs.Contains(bookKey) || !group.Books.Any(key => key != bookKey && tabs.Contains(key))) return false;
        if (CollapsedGroups.ContainsKey(bookKey) && tabs[bookKey].Any(t => t.Key == group.SelectedTab))
            CollapsedGroups[bookKey] = group.SelectedTab;
        if (group.Books.Count == 2) return Separate(groupKey);

        group.Books.RemoveAt(bookIndex);
        int position = NotebookGroupOrder.IndexOf(groupKey);
        if (position >= 0) NotebookGroupOrder.Insert(bookIndex == 0 ? position : position + 1, bookKey);
        int pinIndex = PinnedNotebookKeys.IndexOf(groupKey);
        if (pinIndex >= 0) PinnedNotebookKeys.Insert(bookIndex == 0 ? pinIndex : pinIndex + 1, bookKey);

        var remainingTabs = group.Books.SelectMany(key => tabs[key]).Select(t => t.Key);
        if (!remainingTabs.Contains(group.SelectedTab)) group.SelectedTab = remainingTabs.FirstOrDefault();
        return true;
    }

    internal static BookmarkNotebook BookFor(SavedTab tab, ILookup<string, BookmarkNotebook> known)
    {
        var book = tab.Page.NotebookForMenu();
        return book.Id.Length == 0 && known[book.Name].Count() == 1 ? known[book.Name].First() : book;
    }

    internal ArtChoice<GroupEffect> EffectFor(string key)
    {
        if (String.IsNullOrEmpty(key)) return GroupEffect.None;
        var artwork = CurrentArtwork();
        ArtChoice<GroupEffect> effect;
        return artwork != null && artwork.Effects.TryGetValue(key, out effect) ? effect : SuiteDefaults.Effect;
    }

    internal bool UsesEffect(ArtChoice<GroupEffect> effect)
    {
        var artwork = CurrentArtwork();
        return SuiteDefaults.Effect == effect || (artwork != null && artwork.Effects.ContainsValue(effect));
    }

    private PatternStyle PatternStyleFor(string key)
    {
        if (String.IsNullOrEmpty(key)) return default(PatternStyle);
        var artwork = CurrentArtwork();
        PatternStyle style;
        return artwork != null && artwork.TryPattern(key, PatternGroup(key), out style)
            ? style : new PatternStyle(SuiteDefaults.Pattern, false);
    }

    private CombinedGroup PatternGroup(string key)
    {
        return key.StartsWith("group:", StringComparison.Ordinal) ? CombinedGroups.Find(g => g.Key == key) : GroupFor(key);
    }

    internal ArtChoice<GroupPattern> PatternFor(string key) { return PatternStyleFor(key).Pattern; }
    internal bool PatternAnimatedFor(string key) { return PatternStyleFor(key).Animated; }

    internal Color GroupColorFor(string key, Color fallback)
    {
        Color color;
        return GroupColors.TryGetValue(key, out color) ? color : fallback;
    }

    internal bool SetGroupColor(string key, Color color)
    {
        if (key != ToolsGroupKey && key != PinnedGroupKey) return false;
        if (color.IsEmpty) return GroupColors.Remove(key);
        color = Color.FromArgb(color.R, color.G, color.B);
        if (GroupColorFor(key, Color.Empty) == color) return false;
        GroupColors[key] = color;
        return true;
    }

    internal ArtChoice<GroupEffect> BookmarkEffectFor(BookmarkNotebook book)
    {
        return EffectFor(BookmarkStylePrefix + book.GroupKey);
    }

    internal ArtChoice<GroupPattern> BookmarkPatternFor(BookmarkNotebook book)
    {
        return PatternFor(book.GroupKey);
    }

    internal bool SetBookmarkPattern(BookmarkNotebook book, ArtChoice<GroupPattern> pattern)
    {
        return IsBookmarked(book) && SetGroupPattern(book.GroupKey, pattern);
    }

    internal bool BookmarkPatternAnimatedFor(BookmarkNotebook book) { return PatternAnimatedFor(book.GroupKey); }
    internal bool SetBookmarkPatternAnimated(BookmarkNotebook book, bool animated)
    {
        return IsBookmarked(book) && SetGroupPatternAnimated(book.GroupKey, animated);
    }
    internal bool SetBookmarkEffect(BookmarkNotebook book, ArtChoice<GroupEffect> effect)
    {
        // A second OneNote window can remove the heading while its effect menu is open.
        return IsBookmarked(book) && SetGroupEffect(BookmarkStylePrefix + book.GroupKey, effect);
    }

    internal bool SetGroupEffect(string key, ArtChoice<GroupEffect> effect)
    {
        if (String.IsNullOrEmpty(key)) return false;
        if (key.StartsWith("group:", StringComparison.Ordinal) && !CombinedGroups.Any(g => g.Key == key)) return false;
        if (key.StartsWith("name:", StringComparison.Ordinal)) key = ResolveNamedPin(key, KnownNotebooks());
        return SetStyle(CurrentArtwork(true).Effects, key, effect, SuiteDefaults.Effect);
    }

    internal bool SetGroupPattern(string key, ArtChoice<GroupPattern> pattern)
    {
        return SetNotebookPattern(key, pattern, null);
    }

    internal bool SetGroupPatternAnimated(string key, bool animated)
    {
        return SetNotebookPattern(key, null, animated);
    }

    private bool SetNotebookPattern(string key, ArtChoice<GroupPattern>? pattern, bool? animated)
    {
        if (String.IsNullOrEmpty(key)) return false;
        if (key.StartsWith("name:", StringComparison.Ordinal) && !HasUnresolvedNotebookBookmark(key))
            key = ResolveNamedPin(key, KnownNotebooks());
        var group = PatternGroup(key);
        if (group == null && key.StartsWith("group:", StringComparison.Ordinal)) return false;
        var old = PatternStyleFor(key);
        if (animated.HasValue && old.Pattern == GroupPattern.None) return false;
        var style = new PatternStyle(pattern ?? old.Pattern, animated ?? old.Animated);
        var patterns = CurrentArtwork(true).Patterns;
        var inherited = new PatternStyle(SuiteDefaults.Pattern, false);
        if (group == null) return SetStyle(patterns, key, style, inherited);
        // Joining alone preserves each original. Editing the shared pattern
        // also changes each member, including notebooks that are currently closed.
        bool changed = SetStyle(patterns, group.Key, style, inherited);
        foreach (string member in group.Books) changed |= SetStyle(patterns, member, style, inherited);
        return changed;
    }

    private static bool SetStyle<T>(Dictionary<string, T> styles, string key, T style, T inherited) where T : struct
    {
        var comparer = EqualityComparer<T>.Default;
        if (comparer.Equals(style, inherited)) return styles.Remove(key);
        T previous;
        if (styles.TryGetValue(key, out previous) && comparer.Equals(previous, style)) return false;
        styles[key] = style;
        return true;
    }

    private bool HasUnresolvedNotebookBookmark(string key)
    {
        return IsBookmarked(new BookmarkNotebook("", key.Substring(5), Color.Empty));
    }

    internal bool SetNotebookPinned(string key, bool pinned)
    {
        if (key.StartsWith("group:", StringComparison.Ordinal) && !CombinedGroups.Any(g => g.Key == key)) return false;
        var combined = GroupFor(key);
        if (combined != null) key = combined.Key;
        if (!pinned)
        {
            if (PinnedNotebookKeys.Remove(key)) return true;
            // Another window may have learned the ID since this pin menu opened.
            return key.StartsWith("name:", StringComparison.Ordinal) &&
                PinnedNotebookKeys.Remove(ResolveNamedPin(key, KnownNotebooks()));
        }
        if (PinnedNotebookKeys.Contains(key)) return false;
        PinnedNotebookKeys.Add(key);
        return true;
    }

    internal ILookup<string, BookmarkNotebook> KnownNotebooks()
    {
        return Tabs.Select(t => t.Page.Notebook).Concat(Bookmarks.Select(p => p.Notebook)).Concat(BookmarkedNotebooks)
            .Concat(BookmarkedSections.Select(location => location.Notebook))
            .Where(book => book != null && book.Id.Length != 0).GroupBy(book => book.Id).Select(g => g.First())
            .ToLookup(book => book.Name, StringComparer.OrdinalIgnoreCase);
    }

    internal void ResolveSyncedArtwork()
    {
        if (!AllArtwork.SelectMany(a=>a.Keys).Any(k=>k.StartsWith("drive:",StringComparison.Ordinal) ||
            k.StartsWith("bookmark:drive:",StringComparison.Ordinal))) return;
        foreach (var book in KnownNotebooks().SelectMany(g=>g).Where(b=>NotebookDiscovery.Cloud(b.Path)))
        {
            string from = SettingsSync.StyleKey(book.Path);
            foreach (var art in AllArtwork)
            {
                MovePreference(art.Patterns,from,book.GroupKey);
                MovePreference(art.Effects,from,book.GroupKey);
                MovePreference(art.Effects,BookmarkStylePrefix+from,BookmarkStylePrefix+book.GroupKey);
            }
        }
    }

    internal void ResolveNotebookPins()
    {
        ResolveSyncedArtwork();
        // Older tabs can supply just a notebook name until OneNote identifies the page.
        var styleKeys = AllArtwork.SelectMany(artwork => artwork.Keys);
        if (!PinnedNotebookKeys.Concat(CollapsedGroups.Keys).Concat(styleKeys)
            .Concat(CombinedGroups.SelectMany(g => g.Books)).Any(k => k.StartsWith("name:", StringComparison.Ordinal))) return;
        var known = KnownNotebooks();
        foreach (string key in styleKeys.Concat(CollapsedGroups.Keys)
            .Where(k => k.StartsWith("name:", StringComparison.Ordinal)).Distinct().ToArray())
        {
            string resolved = ResolveNamedPin(key, known);
            if (key == resolved) continue;
            // Name-only bookmarks need the complete catalog to rule out a
            // same-name notebook that does not currently have a tab.
            bool promotePattern = !HasUnresolvedNotebookBookmark(key);
            foreach (var artwork in AllArtwork)
            {
                MovePreference(artwork.Effects, key, resolved);
                if (promotePattern) MovePreference(artwork.Patterns, key, resolved);
            }
            MovePreference(CollapsedGroups, key, resolved);
        }
        foreach (var group in CombinedGroups)
        {
            for (int i = 0; i < group.Books.Count; i++)
                if (group.Books[i].StartsWith("name:", StringComparison.Ordinal))
                {
                    string resolved = ResolveNamedPin(group.Books[i], known);
                    // An explicit notebook ID already claimed by a group takes precedence over a legacy name.
                    if (GroupFor(resolved) == null) group.Books[i] = resolved;
                }
        }
        for (int i = 0; i < PinnedNotebookKeys.Count; i++)
        {
            string key = PinnedNotebookKeys[i];
            if (key.StartsWith("name:", StringComparison.Ordinal)) key = ResolveNamedPin(key, known);
            var group = GroupFor(key);
            PinnedNotebookKeys[i] = group == null ? key : group.Key;
        }
        var seen = new HashSet<string>(StringComparer.Ordinal);
        PinnedNotebookKeys.RemoveAll(key => !seen.Add(key));
    }
    private static string ResolveNamedPin(string key, ILookup<string, BookmarkNotebook> known)
    {
        var matches = known[key.Substring(5)];
        return matches.Count() == 1 ? matches.First().GroupKey : key;
    }

    private static void MovePreference<T>(Dictionary<string, T> values, string key, string resolved)
    {
        T value;
        if (!values.TryGetValue(key, out value)) return;
        if (!values.ContainsKey(resolved)) values[resolved] = value;
        values.Remove(key);
    }

    internal bool SameBookmarkNotebook(BookmarkNotebook a, BookmarkNotebook b)
    {
        if (a == null || b == null) return false;
        if (NotebookDiscovery.SameLocation(a.Path, b.Path)) return true;
        // A caption-only bookmark gets a real notebook ID only from OneNote's
        // catalog or page location. The current tabs cannot prove the name is unique.
        if (a.Id.Length != 0 || b.Id.Length != 0) return a.Id == b.Id;
        return String.Equals(a.Name, b.Name, StringComparison.OrdinalIgnoreCase);
    }

    internal bool SameBookmarkSection(BookmarkLocation a, BookmarkLocation b)
    {
        if (a == null || b == null || a.IsSectionGroup != b.IsSectionGroup) return false;
        // Name-only records come from older files. The live catalog resolves these before
        // grouping. Never merge an unresolved entry into an identified same-name sibling.
        if (a.SectionId.Length != 0 || b.SectionId.Length != 0) return a.SectionId == b.SectionId;
        return SameBookmarkNotebook(a.Notebook, b.Notebook) && String.Equals(a.SectionName, b.SectionName, StringComparison.OrdinalIgnoreCase);
    }

    private bool WithinBookmarkSection(BookmarkLocation location, BookmarkLocation branch)
    {
        return SameBookmarkSection(location, branch) || (location != null && branch.IsSectionGroup &&
            branch.SectionId.Length != 0 && location.AncestorIds.Contains(branch.SectionId));
    }

    internal bool IsBookmarked(SavedPage page) { return Bookmarks.Exists(page.Matches); }
    internal bool ForgetDeleted(SavedPage page)
    {
        return ForgetDeletedPages(page.Matches, SetBookmarked(page, false));
    }
    internal bool ForgetDeleted(BookmarkLocation section)
    {
        bool changed = SetBookmarked(section, false);
        if (NewNoteSectionId == section.SectionId && !String.IsNullOrEmpty(NewNoteSectionId))
        {
            NewNoteSectionId = NewNoteSectionName = null;
            changed = true;
        }
        return ForgetDeletedPages(p => WithinBookmarkSection(p.Location, section), changed);
    }
    internal bool ForgetDeleted(BookmarkNotebook book)
    {
        return ForgetDeletedPages(p => SameBookmarkNotebook(p.NotebookForMenu(), book), SetBookmarked(book, false));
    }
    private bool ForgetDeletedPages(Predicate<SavedPage> matches, bool changed)
    {
        int removed = Tabs.RemoveAll(t => matches(t.Page)) + Floaties.RemoveAll(matches);
        if (HomePage != null && matches(HomePage)) { HomePage = null; changed = true; }
        return changed || removed != 0;
    }
    internal bool SetBookmarkPattern(SavedPage page, ArtChoice<GroupPattern> pattern)
    {
        return EditPagePattern(page, pattern, null);
    }
    internal bool SetBookmarkPatternAnimated(SavedPage page, bool animated)
    {
        return EditPagePattern(page, null, animated);
    }
    private bool EditPagePattern(SavedPage page, ArtChoice<GroupPattern>? pattern, bool? animated)
    {
        int index = Bookmarks.FindIndex(page.Matches);
        if (index < 0) return false;
        var saved = Bookmarks[index];
        var style = new PatternStyle(pattern ?? saved.BookmarkPattern, animated ?? saved.BookmarkPatternAnimated);
        if (saved.BookmarkPattern == style.Pattern && saved.BookmarkPatternAnimated == style.Animated) return false;
        Bookmarks[index] = new SavedPage(saved.Id, saved.Caption, saved.Link, saved.Location,
            bookmarkPattern: style.Pattern, bookmarkPatternAnimated: style.Animated);
        return true;
    }
    internal bool IsBookmarked(BookmarkNotebook book)
    {
        return BookmarkedNotebooks.Exists(b => SameBookmarkNotebook(b, book)) ||
            BookmarkedSections.Exists(s => SameBookmarkNotebook(s.Notebook, book)) ||
            Bookmarks.Exists(p => SameBookmarkNotebook(p.NotebookForMenu(), book));
    }
    internal bool IsBookmarked(BookmarkLocation section)
    {
        return BookmarkedSections.Exists(s => WithinBookmarkSection(s, section)) ||
            Bookmarks.Exists(p => WithinBookmarkSection(p.Location, section));
    }

    internal bool SetBookmarked(SavedPage page, bool keep)
    {
        if (keep)
        {
            // A tab opened from an old bookmark can still hold that bookmark's snapshot.
            // Re-adding a removed bookmark starts a new entry with the default appearance.
            if (page.BookmarkPattern != GroupPattern.None) page = new SavedPage(page.Id, page.Caption, page.Link, page.Location);
            return Keep(Bookmarks, page);
        }
        var saved = Bookmarks.Find(page.Matches);
        if (saved == null) return false;
        Bookmarks.Remove(saved);
        // Use the saved location if the command came from an older window or a tab without metadata.
        var section = saved.Location ?? page.Location;
        if (section != null && section.SectionName != null && !Bookmarks.Any(p => SameBookmarkSection(p.Location, section)))
        {
            int index = BookmarkedSections.FindIndex(s => SameBookmarkSection(s, section));
            if (index < 0) BookmarkedSections.Add(section.RetainEmptySection());
            else BookmarkedSections[index] = BookmarkedSections[index].RetainEmptySection();
        }
        var book = section == null ? saved.NotebookForMenu() : section.Notebook;
        if (!IsBookmarked(book)) SetBookmarked(book, true);
        return true;
    }
    internal bool SetBookmarked(BookmarkNotebook book, bool keep)
    {
        if (keep)
        {
            if (BookmarkedNotebooks.Exists(b => SameBookmarkNotebook(b, book))) return false;
            BookmarkedNotebooks.Add(book);
            return true;
        }
        int removed = BookmarkedNotebooks.RemoveAll(b => SameBookmarkNotebook(b, book));
        removed += BookmarkedSections.RemoveAll(s => SameBookmarkNotebook(s.Notebook, book));
        removed += Bookmarks.RemoveAll(p => SameBookmarkNotebook(p.NotebookForMenu(), book));
        return removed > 0;
    }
    internal bool SetBookmarked(BookmarkLocation section, bool keep)
    {
        if (keep)
        {
            if (section.SectionName == null ||
                BookmarkedSections.Exists(s => SameBookmarkSection(s, section))) return false;
            BookmarkedSections.Add(section);
            return true;
        }
        // The matching saved children identify the current notebook even if the section moved
        // after the picker opened. A stale second click on a removed section makes no changes.
        var parents = BookmarkedSections.Concat(Bookmarks.Select(p => p.Location))
            .Where(s => WithinBookmarkSection(s, section)).Select(s => s.Notebook)
            .GroupBy(b => b.GroupKey).Select(group => group.First()).ToArray();
        if (parents.Length == 0) return false;
        BookmarkedSections.RemoveAll(s => WithinBookmarkSection(s, section));
        Bookmarks.RemoveAll(p => WithinBookmarkSection(p.Location, section));
        foreach (var book in parents)
            if (!IsBookmarked(book)) SetBookmarked(book, true);
        return true;
    }

    internal bool UpdateBookmarkBranches(BookmarkCatalog catalog)
    {
        bool changed = false;
        // A saved page from an older session may have supplied only a notebook name.
        // Promote its menu preference only when the full OneNote catalog agrees on the identity.
        const string namedHeading = BookmarkStylePrefix + "name:";
        foreach (var artwork in AllArtwork)
        {
            foreach (string key in artwork.Effects.Keys.Where(k => k.StartsWith(namedHeading, StringComparison.Ordinal)).ToArray())
            {
                string name = key.Substring(namedHeading.Length);
                var book = catalog.FindNotebook(new BookmarkNotebook("", name, Color.Empty));
                if (book == null) continue;
                MovePreference(artwork.Effects, key, BookmarkStylePrefix + book.GroupKey);
                changed = true;
            }
            foreach (string key in artwork.Patterns.Keys.Where(k => k.StartsWith("name:", StringComparison.Ordinal)).ToArray())
            {
                var book = catalog.FindNotebook(new BookmarkNotebook("", key.Substring(5), Color.Empty));
                if (book == null) continue;
                MovePreference(artwork.Patterns, key, book.GroupKey);
                changed = true;
            }
        }
        for (int i = BookmarkedNotebooks.Count - 1; i >= 0; i--)
        {
            var old = BookmarkedNotebooks[i];
            var current = catalog.FindNotebook(old);
            if (current == null || current.SameAs(old)) continue;
            if (BookmarkedNotebooks.Any(b => b != old && SameBookmarkNotebook(b, current))) BookmarkedNotebooks.RemoveAt(i);
            else BookmarkedNotebooks[i] = current;
            changed = true;
        }
        for (int i = BookmarkedSections.Count - 1; i >= 0; i--)
        {
            var old = BookmarkedSections[i];
            var current = catalog.FindSection(old);
            if (current == null || current.SameAs(old)) continue;
            int duplicate = BookmarkedSections.FindIndex(s => s != old && SameBookmarkSection(s, current));
            if (duplicate >= 0)
            {
                if (old.RetainedAfterPageRemoval) BookmarkedSections[duplicate] = BookmarkedSections[duplicate].RetainEmptySection();
                BookmarkedSections.RemoveAt(i);
            }
            else BookmarkedSections[i] = old.RetainedAfterPageRemoval ? current.RetainEmptySection() : current;
            changed = true;
        }
        return changed;
    }

    internal bool UpdateBookmarkOwners(Dictionary<string, BookmarkLocation> owners)
    {
        bool changed = false;
        for (int i = 0; i < Bookmarks.Count; i++)
        {
            var page = Bookmarks[i];
            BookmarkLocation owner;
            if (!owners.TryGetValue(page.Id, out owner) || owner.SameAs(page.Location)) continue;
            Bookmarks[i] = new SavedPage(page.Id, page.Caption, page.Link, owner,
                bookmarkPattern: page.BookmarkPattern, bookmarkPatternAnimated: page.BookmarkPatternAnimated);
            changed = true;
        }
        return changed;
    }

    internal bool UpdateTabLocations(Dictionary<string, BookmarkLocation> owners)
    {
        bool changed = false;
        for (int i = 0; i < Tabs.Count; i++)
        {
            var tab = Tabs[i];
            var page = tab.Page;
            BookmarkLocation owner;
            if (!owners.TryGetValue(page.Id, out owner) || owner.SameAs(page.Location)) continue;
            Tabs[i] = new SavedTab(tab.Key, new SavedPage(page.Id, page.Caption, page.Link, owner), tab.Pinned);
            changed = true;
        }
        return changed;
    }

    internal static bool Keep(List<SavedPage> list, SavedPage page)
    {
        int index = list.FindIndex(page.Matches);
        if (index < 0) { list.Add(page); return true; }
        var old = list[index];
        page = new SavedPage(page.Id, page.Caption, page.Link.Length == 0 ? old.Link : page.Link, page.Location ?? old.Location,
            page.PaperColor.IsEmpty ? old.PaperColor : page.PaperColor,
            page.PaperColor.IsEmpty ? old.PaperRevision : page.PaperRevision, page.FloatieEmoji ?? old.FloatieEmoji,
            old.BookmarkPattern, old.BookmarkPatternAnimated);
        if (old.Id == page.Id && old.Caption == page.Caption && old.Link == page.Link &&
            old.PaperColor.ToArgb() == page.PaperColor.ToArgb() && old.PaperRevision == page.PaperRevision && old.FloatieEmoji == page.FloatieEmoji &&
            (old.Location == page.Location || (old.Location != null && old.Location.SameAs(page.Location)))) return false;
        list[index] = page;
        return true;
    }

    internal bool SetFloatieEmoji(SavedPage target, string emoji)
    {
        int index = Floaties.FindIndex(target.Matches);
        if (index < 0 || (emoji != null && !FloatieIconPicker.IsIcon(emoji))) return false;
        var saved = Floaties[index];
        if (saved.FloatieEmoji == emoji) return false;
        Floaties[index] = new SavedPage(saved.Id, saved.Caption, saved.Link, saved.Location, saved.PaperColor, saved.PaperRevision, emoji);
        return true;
    }

    // Update the saved reference in place: observing a page must never recreate a removed Floatie.
    internal bool SetFloatiePaper(SavedPage target, Color paper, string revision)
    {
        int index = Floaties.FindIndex(target.Matches);
        if (index < 0) return false;
        var saved = Floaties[index];
        if (paper.IsEmpty || String.IsNullOrEmpty(revision)) revision = null;
        if (saved.PaperColor.ToArgb() == paper.ToArgb() && saved.PaperRevision == revision) return false;
        // The canvas read may have started before another window recorded a new paper.
        if (saved.PaperColor.ToArgb() != target.PaperColor.ToArgb() || saved.PaperRevision != target.PaperRevision) return false;
        Floaties[index] = new SavedPage(saved.Id, saved.Caption, saved.Link, saved.Location, paper, revision, saved.FloatieEmoji);
        return true;
    }

    internal bool MigrateBookmarkPatterns()
    {
        // Old releases kept an independent "bookmark:id:..." pattern. The
        // notebook's existing strip choice wins when both were explicitly set.
        var patterns = ManualArtwork.Patterns;
        var headings = patterns.Keys.Where(key => key.StartsWith(BookmarkStylePrefix, StringComparison.Ordinal)).ToArray();
        foreach (string key in headings)
            MovePreference(patterns, key, key.Substring(BookmarkStylePrefix.Length));
        return headings.Length != 0;
    }
}

// The in-memory form is used by fixture runs. Only normal Run opens the user's file.
internal sealed partial class SessionStore
{
    private readonly string path;
    private readonly WorkingSet memory = new WorkingSet();
    internal readonly ThemeCatalog Themes;
    private string catalogRevision;
    internal SessionStore(string path, ThemeCatalog themes = null)
    {
        this.path = path;
        Themes = themes ?? new ThemeCatalog(null);
    }

    private static string UserRoot
    {
        get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MoreNotes", "MoreTabs"); }
    }

    // Apply the saved native layout as soon as we own a verified editor. Loading
    // theme packs, building the strip and asking Office for pages can all take longer.
    internal static void PrepareNavigation(NativeLayout layout, string sessionPath = null)
    {
        var root = ReadRoot(sessionPath ?? Path.Combine(UserRoot, "working-set.xml"));
        var options = root == null ? null : root.Element("options");
        if (options == null) return;
        bool sections = (bool?)options.Attribute("showNativeSectionTabs") ?? true;
        bool pages = (bool?)options.Attribute("showNativePageList") ?? true;
        if (sections && pages) return;
        layout.ShowCaptions = ((bool?)options.Attribute("groupByNotebook") ?? true) &&
            ((bool?)options.Attribute("showLabels") ?? true);
        layout.SetNativeNavigationVisible(sections, pages);
        layout.Reserve(true);
    }

    internal static SessionStore ForUser()
    {
        string root = UserRoot;
        var store = new SessionStore(Path.Combine(root, "working-set.xml"), new ThemeCatalog(Path.Combine(root, "Themes")));
        Directory.CreateDirectory(root);
        using (store.LockForWrite()) store.Themes.MigrateLegacy(File.Exists(store.path));
        return store;
    }

    internal WorkingSet Read()
    {
        if (path == null) return memory;
        bool repaired;
        var state = ReadFile(out repaired);
        // Repair older saved layouts under the same lock as a user edit.
        // Reload inside Change in case another OneNote window updated it in the meantime.
        return repaired ? Change(s => false) : state;
    }

    private static XElement ReadRoot(string path)
    {
        XElement root;
        try
        {
            using (var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var reader = System.Xml.XmlReader.Create(file, new System.Xml.XmlReaderSettings {
                DtdProcessing = System.Xml.DtdProcessing.Prohibit, XmlResolver = null }))
                root = XElement.Load(reader);
        }
        catch (FileNotFoundException) { return null; }
        catch (DirectoryNotFoundException) { return null; }
        catch (System.Xml.XmlException ex) { throw new InvalidDataException("Cannot read the saved MoreTabs file: " + path, ex); }
        string version = (string)root.Attribute("version");
        if (root.Name != "workingSet" || (version != "1" && version != "2" && version != "3" && version != "4" && version != "5") ||
            String.IsNullOrEmpty((string)root.Attribute("revision")))
            throw new InvalidDataException("Unrecognized MoreTabs file: " + path);
        return root;
    }

    private WorkingSet ReadFile(out bool repaired)
    {
        repaired = false;
        var root = ReadRoot(path);
        if (root == null) return new WorkingSet();
        string version = (string)root.Attribute("version");
        var state = new WorkingSet { Revision = (string)root.Attribute("revision") };
        if (catalogRevision != state.Revision) { Themes.Refresh(); catalogRevision = state.Revision; }
        var options = root.Element("options");
        bool legacyArtwork = options != null && options.Attribute("artworkFormat") == null;
        if (options != null) state.Theme = Themes.Resolve((string)options.Attribute("theme")) ?? MoreTabsTheme.NotebookColors;
        var legacyTheme = legacyArtwork ? state.Theme : null;
        if (options != null)
        {
            foreach (var pin in options.Elements("pinnedNotebook"))
            {
                string key = (string)pin.Attribute("key");
                if (!String.IsNullOrEmpty(key) && !state.PinnedNotebookKeys.Contains(key)) state.PinnedNotebookKeys.Add(key);
            }
            var claimed = new HashSet<string>();
            state.DefaultGroupGradient = (bool?)options.Attribute("gradientGroupColors") ?? true;
            foreach (var entry in options.Elements("groupColor"))
            {
                var color = BookmarkNotebook.ReadColor((string)entry.Attribute("rgb"));
                if (!color.IsEmpty) state.SetGroupColor((string)entry.Attribute("key"), color);
            }
            var pinnedGroup = options.Element("collapsedPinned");
            if (pinnedGroup != null) state.CollapsedGroups[WorkingSet.PinnedGroupKey] = (string)pinnedGroup.Attribute("selected");
            foreach (var element in options.Elements("collapsedNotebook"))
            {
                string key = (string)element.Attribute("key");
                if (!String.IsNullOrEmpty(key)) state.CollapsedGroups[key] = (string)element.Attribute("selected");
            }
            foreach (var element in options.Elements("combinedGroup"))
            {
                string key = (string)element.Attribute("key");
                var books = element.Elements("book").Select(b => (string)b.Attribute("key")).ToList();
                if (key == null || !key.StartsWith("group:", StringComparison.Ordinal) || !claimed.Add(key) ||
                    books.Count < 2 || books.Any(book => String.IsNullOrEmpty(book) || !claimed.Add(book)))
                    throw new InvalidDataException("Invalid combined notebook group.");
                state.CombinedGroups.Add(new CombinedGroup(key, books, (string)element.Attribute("selected")) {
                    Expanded = (bool?)element.Attribute("expanded") ?? false,
                    Gradient = (bool?)element.Attribute("blend") ?? state.DefaultGroupGradient,
                    GradientAngled = (bool?)element.Attribute("angle") ?? true
                });
            }
            state.ManualArtwork.ReadXml(options, false, Themes, legacyTheme);
            state.UseThemeSuite = (bool?)options.Attribute("useThemeSuite") ?? false;
            foreach (var element in options.Elements("themeArtwork"))
            {
                string name = (string)element.Attribute("theme");
                name = ThemeCatalog.Canonical(name);
                if (Themes.Resolve(name) == null) continue;
                var artwork = new GroupArtwork();
                artwork.ReadXml(element, true, Themes, legacyArtwork ? Themes.Resolve(name) : null);
                state.SuiteArtwork[name] = artwork;
            }
            var placements = options.Element("menuTools");
            if (placements != null)
            {
                state.MenuTools.Clear();
                foreach (var tool in placements.Elements("tool"))
                {
                    var id = (string)tool.Attribute("id");
                    if (WorkingSet.IsFixedTool(id)) repaired = true;
                    else if (!String.IsNullOrEmpty(id)) state.PlaceTool(id, true);
                }
                // The previous writer persisted its default as a Settings-only list.
                // Tag new writes so moving those commands back to the strip sticks.
                if (placements.Attribute("layout") == null && state.MenuTools.SequenceEqual(new[] { "Settings" }))
                {
                    state.MenuTools.Clear();
                    state.MenuTools.AddRange(WorkingSet.DefaultMenuTools);
                    repaired = true;
                }
            }
            foreach (var tool in options.Elements("hiddenTool"))
            {
                string id = (string)tool.Attribute("id");
                if (WorkingSet.IsFixedTool(id)) repaired = true;
                else if (!String.IsNullOrEmpty(id)) state.HiddenTools.Add(id);
            }
            state.Killswitch = (bool?)options.Attribute("killswitch") ?? false;
            state.ThemesEnabled = (bool?)options.Attribute("coloredLabels") ?? true;
            foreach (var image in options.Elements("hiddenStripImage"))
            {
                string name = (string)image.Attribute("theme");
                if (!String.IsNullOrEmpty(name)) state.HiddenStripImages.Add(ThemeCatalog.Canonical(name));
            }
            foreach (var element in options.Elements("stripEffect"))
            {
                string id = (string)element.Attribute("theme"), effect = (string)element.Attribute("name");
                var target = Themes.Resolve(id);
                var choice = Themes.ReadChoice(effect, legacyArtwork ? target : null, t => t.Suite.Effect);
                if (target != null && choice.HasValue) state.StripEffects[target.Id] = choice.Value;
            }
            state.ShowNotebookLabels = (bool?)options.Attribute("showLabels") ?? true;
            state.GroupByNotebook = (bool?)options.Attribute("groupByNotebook") ?? true;
            state.AlphabeticalGroups = (bool?)options.Attribute("alphabeticalGroups") ?? false;
            state.NotebookGroupOrder.AddRange(options.Elements("groupPosition").Select(e => (string)e.Attribute("key")).Where(k => !String.IsNullOrEmpty(k)));
            state.ShowNativeSectionTabs = (bool?)options.Attribute("showNativeSectionTabs") ?? true;
            state.ShowNativePageList = (bool?)options.Attribute("showNativePageList") ?? true;
            // 0.2.13 and 0.2.14 wrote showEmptyPage=false even when the user never chose it.
            // Only an opt-out saved under the new default should protect the last tab.
            state.ShowEmptyPage = !((bool?)options.Attribute("keepLastTabOpen") ?? false);
            state.ClosedLastTab = state.ShowEmptyPage && ((bool?)options.Attribute("closedLastTab") ?? false);
            switch ((string)options.Attribute("labelAlignment"))
            {
                case "MiddleCenter": state.LabelAlignment = ContentAlignment.MiddleCenter; break;
                case "MiddleRight": state.LabelAlignment = ContentAlignment.MiddleRight; break;
            }
            var home = options.Element("page");
            if (home != null) state.HomePage = ReadPage(home);
            var section = options.Element("newNoteSection");
            if (section != null)
            {
                state.NewNoteSectionId = (string)section.Attribute("id");
                state.NewNoteSectionName = (string)section.Attribute("name");
                if (String.IsNullOrEmpty(state.NewNoteSectionId) || String.IsNullOrEmpty(state.NewNoteSectionName))
                    throw new InvalidDataException("Invalid saved new note section.");
            }
        }
        var keys = new Dictionary<string, SavedPage>(StringComparer.Ordinal);
        foreach (var element in Pages(root.Element("tabs")))
        {
            var page = ReadPage(element);
            // Two processes reading the same unmigrated file must agree on each slot's identity.
            string key = version == "1" ? "legacy-" + page.Id : (string)element.Attribute("tabId");
            SavedPage previous;
            if (String.IsNullOrEmpty(key) || (keys.TryGetValue(key, out previous) && !previous.Matches(page)))
                throw new InvalidDataException("Invalid saved tab identity.");
            keys[key] = page;
            string pin = version != "1" && version != "2" ? (string)element.Attribute("pinned") : null;
            if (pin != null && pin != "true" && pin != "false") throw new InvalidDataException("Invalid saved tab pin.");
            state.Tabs.Add(new SavedTab(key, page, pin == "true"));
        }
        var bookmarks = root.Element("bookmarks");
        foreach (var element in Pages(bookmarks)) WorkingSet.Keep(state.Bookmarks, ReadPage(element, includeBookmarkSettings: true, legacyTheme: legacyTheme));
        if (version == "5")
        {
            foreach (var element in bookmarks.Elements("notebook"))
            {
                var book = BookmarkNotebook.FromXml(element);
                if (book == null) throw new InvalidDataException("Invalid saved notebook bookmark.");
                state.SetBookmarked(book, true);
            }
            foreach (var element in bookmarks.Elements("location"))
            {
                var section = BookmarkLocation.FromXml(element);
                if (section == null || section.SectionId.Length == 0 || section.SectionName == null)
                    throw new InvalidDataException("Invalid saved section bookmark.");
                state.SetBookmarked(section, true);
            }
            // Older page links may only identify their notebook or section by its name.
            foreach (var element in bookmarks.Elements("unresolved"))
            {
                var branch = BookmarkLocation.FromXml(element, true);
                if (branch == null) throw new InvalidDataException("Invalid saved bookmark parent.");
                if (element.Element("section") == null) state.SetBookmarked(branch.Notebook, true);
                else if (branch.SectionName != null) state.SetBookmarked(branch, true);
                else throw new InvalidDataException("Invalid saved section bookmark.");
            }
        }
        if (version == "4" || version == "5")
            foreach (var element in Pages(root.Element("floaties"))) WorkingSet.Keep(state.Floaties, ReadPage(element, true));
        if (version == "5")
        {
            foreach (var trial in root.Element("floaties").Elements("live"))
            {
                // Keep the original shelf order and appearance when both buttons pinned the same page.
                foreach (var element in trial.Elements("page"))
                {
                    var page = ReadPage(element, true);
                    var current = state.Floaties.Find(page.Matches);
                    WorkingSet.Keep(state.Floaties, current == null ? page : new SavedPage(current.Id, current.Caption,
                        current.Link.Length == 0 ? page.Link : current.Link, current.Location ?? page.Location,
                        current.PaperColor.IsEmpty ? page.PaperColor : current.PaperColor,
                        current.PaperColor.IsEmpty ? page.PaperRevision : current.PaperRevision, current.FloatieEmoji ?? page.FloatieEmoji));
                }
                repaired = true;
            }
        }
        repaired |= state.MergeDuplicateTabs();
        state.RefreshGroupOrder();
        state.ResolveSyncedArtwork();
        repaired |= state.MigrateBookmarkPatterns();
        return state;
    }
    private static IEnumerable<XElement> Pages(XElement container)
    {
        if (container == null) throw new InvalidDataException("Missing MoreTabs page list.");
        return container.Elements("page");
    }
    private SavedPage ReadPage(XElement element, bool includeFloatieSettings = false, bool includeBookmarkSettings = false, ThemeDefinition legacyTheme = null)
    {
        string id = (string)element.Attribute("id"), caption = (string)element.Attribute("caption");
        if (String.IsNullOrEmpty(id) || caption == null) throw new InvalidDataException("Invalid saved page reference.");
        string emoji = includeFloatieSettings ? (string)element.Attribute("emoji") : null;
        string pattern = includeBookmarkSettings ? (string)element.Attribute("pattern") : null;
        return new SavedPage(id, caption, (string)element.Attribute("link"), BookmarkLocation.FromXml(element),
            includeFloatieSettings ? BookmarkNotebook.ReadColor((string)element.Attribute("paperColor")) : Color.Empty,
            includeFloatieSettings ? (string)element.Attribute("paperRevision") : null, FloatieIconPicker.IsIcon(emoji) ? emoji : null,
            Themes.ReadChoice(pattern, legacyTheme, t => t.Suite.Pattern) ?? GroupPattern.None,
            includeBookmarkSettings && (bool?)element.Attribute("animatePattern") == true);
    }

    internal WorkingSet Change(Func<WorkingSet, bool> edit)
    {
        if (path == null)
        {
            if (edit(memory))
            {
                memory.MergeDuplicateTabs();
                memory.ResolveNotebookPins();
                memory.RefreshGroupOrder();
                memory.Revision = Guid.NewGuid().ToString("N");
            }
            return memory;
        }
        Directory.CreateDirectory(Path.GetDirectoryName(path));
        using (LockForWrite())
        {
            bool repaired;
            var state = ReadFile(out repaired);
            bool changed = edit(state);
            if (!changed && !repaired) return state;
            if (changed) state.MergeDuplicateTabs();
            state.ResolveNotebookPins();
            state.RefreshGroupOrder();
            state.Revision = Guid.NewGuid().ToString("N");
            var root = Serialize(state);
            string temporary = path + "." + state.Revision + ".tmp";
            try
            {
                using (var output = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    root.Save(output);
                    output.Flush(true);
                }
                if (File.Exists(path)) File.Replace(temporary, path, null);
                else File.Move(temporary, path);
            }
            finally { File.Delete(temporary); }
            return state;
        }
    }
    internal static XElement Serialize(WorkingSet state)
    {
        return new XElement("workingSet", new XAttribute("version", "5"), new XAttribute("revision", state.Revision),
            new XElement("options", new XAttribute("artworkFormat", "2"),
                state.Killswitch ? new XAttribute("killswitch", true) : null, new XAttribute("coloredLabels", state.ThemesEnabled), new XAttribute("theme", state.Theme),
                state.UseThemeSuite ? new XAttribute("useThemeSuite", true) : null,
                new XAttribute("showLabels", state.ShowNotebookLabels), new XAttribute("groupByNotebook", state.GroupByNotebook),
                state.AlphabeticalGroups ? new XAttribute("alphabeticalGroups", true) : null,
                new XAttribute("showNativeSectionTabs", state.ShowNativeSectionTabs),
                new XAttribute("showNativePageList", state.ShowNativePageList),
                state.ShowEmptyPage ? null : new XAttribute("keepLastTabOpen", true),
                new XAttribute("showEmptyPage", state.ShowEmptyPage), new XAttribute("closedLastTab", state.ClosedLastTab),
                new XAttribute("labelAlignment", state.LabelAlignment),
                new XAttribute("gradientGroupColors", state.DefaultGroupGradient),
                state.GroupColors.OrderBy(pair => pair.Key, StringComparer.Ordinal).Select(pair =>
                    new XElement("groupColor", new XAttribute("key", pair.Key),
                        new XAttribute("rgb", "#" + (pair.Value.ToArgb() & 0xffffff).ToString("X6")))),
                state.ManualArtwork.WriteXml(),
                state.SuiteArtwork.Where(pair => pair.Value.HasChoices).OrderBy(pair => pair.Key).Select(pair =>
                    new XElement("themeArtwork", new XAttribute("theme", pair.Key), pair.Value.WriteXml())),
                state.PinnedNotebookKeys.Select(key => new XElement("pinnedNotebook", new XAttribute("key", key))),
                state.NotebookGroupOrder.Select(key => new XElement("groupPosition", new XAttribute("key", key))),
                state.CollapsedGroups.OrderBy(pair => pair.Key, StringComparer.Ordinal)
                    .Select(pair => new XElement(pair.Key == WorkingSet.PinnedGroupKey ? "collapsedPinned" : "collapsedNotebook",
                        pair.Key == WorkingSet.PinnedGroupKey ? null : new XAttribute("key", pair.Key),
                        pair.Value == null ? null : new XAttribute("selected", pair.Value))),
                state.CombinedGroups.Select(g => new XElement("combinedGroup", new XAttribute("key", g.Key),
                    new XAttribute("blend", g.Gradient),
                    !g.GradientAngled ? new XAttribute("angle", false) : null,
                    g.Expanded ? new XAttribute("expanded", true) : null,
                    g.SelectedTab == null ? null : new XAttribute("selected", g.SelectedTab),
                    g.Books.Select(book => new XElement("book", new XAttribute("key", book))))),
                new XElement("menuTools", new XAttribute("layout", 2), state.MenuTools.Select(id => new XElement("tool", new XAttribute("id", id)))),
                state.HiddenTools.OrderBy(id => id, StringComparer.Ordinal).Select(id => new XElement("hiddenTool", new XAttribute("id", id))),
                state.StripEffects.OrderBy(p => p.Key).Select(p => new XElement("stripEffect", new XAttribute("theme", p.Key), new XAttribute("name", p.Value))),
                state.HiddenStripImages.OrderBy(theme => theme).Select(theme => new XElement("hiddenStripImage", new XAttribute("theme", theme))),
                state.HomePage == null ? null : state.HomePage.ToXml(),
                state.NewNoteSectionId == null ? null : new XElement("newNoteSection",
                    new XAttribute("id", state.NewNoteSectionId), new XAttribute("name", state.NewNoteSectionName))),
            new XElement("tabs", state.Tabs.Select(tab => {
                var xml = tab.Page.ToXml();
                xml.SetAttributeValue("tabId", tab.Key);
                if (tab.Pinned) xml.SetAttributeValue("pinned", true);
                return xml;
            })),
            new XElement("bookmarks", state.BookmarkedNotebooks.Select(book =>
                book.Id.Length == 0 ? new XElement("unresolved", book.ToXml()) : book.ToXml()),
                state.BookmarkedSections.Select(section => new XElement(section.SectionId.Length == 0 ? "unresolved" : "location",
                    section.RetainedAfterPageRemoval ? new XAttribute("retainedAfterPageRemoval", true) : null,
                    section.Notebook.ToXml(), section.SectionXml())),
                state.Bookmarks.Select(page => page.ToXml(includeBookmarkSettings: true))),
            new XElement("floaties", state.Floaties.Select(page => page.ToXml(true))));
    }
    private FileStream LockForWrite()
    {
        for (int retry = 0; ; retry++)
        {
            try { return new FileStream(path + ".lock", FileMode.OpenOrCreate, FileAccess.Write, FileShare.None); }
            catch (IOException error)
            {
                int code = error.HResult & 0xffff;
                if ((code != 32 && code != 33) || retry >= 30) throw;
                Thread.Sleep(25);
            }
        }
    }
}
