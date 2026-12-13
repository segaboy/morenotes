using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;

internal class StripMenuButton : ToolStripDropDownButton
{
    internal int TabWidth;
    private Rectangle? commandAnchor;
    internal void ShowFrom(Rectangle anchor)
    {
        commandAnchor = anchor;
        try { ShowDropDown(); }
        finally { commandAnchor = null; }
    }
    protected override Point DropDownLocation
    {
        get { return commandAnchor.HasValue ? MenuLocation(commandAnchor.Value, Owner is PageStrip && ((PageStrip)Owner).AtBottom) : base.DropDownLocation; }
    }
    internal void AlignOpenMenu() { DropDown.Location = DropDownLocation; }

    protected Point MenuLocation(Rectangle anchor, bool openAbove)
    {
        var work = Screen.FromPoint(anchor.Location).WorkingArea;
        var size = DropDown.GetPreferredSize(Size.Empty);
        return MenuLocation(anchor, openAbove, size, work);
    }
    internal static Point MenuLocation(Rectangle anchor, bool openAbove, Size size, Rectangle work)
    {
        int below = work.Bottom - anchor.Bottom, above = anchor.Top - work.Top;
        bool up = openAbove ? above >= size.Height || above >= below : below < size.Height && above > below;
        return new Point(Math.Max(work.Left, Math.Min(anchor.Left, work.Right - size.Width)),
            Math.Max(work.Top, Math.Min(up ? anchor.Top - size.Height : anchor.Bottom, work.Bottom - size.Height)));
    }
    public override Size GetPreferredSize(Size constrainingSize)
    {
        var size = base.GetPreferredSize(constrainingSize);
        size.Width = TabWidth;
        return size;
    }
}

internal sealed class BookmarkButton : AnchoredPicker
{
    protected override ToolStripDropDown CreateDefaultDropDown() { return new PageActionMenu { OwnerItem = this }; }
    internal BookmarkButton()
    {
        Name = WorkingSet.MoreTabsToolId;
        AccessibleName = ToolTipText = "MoreTabs";
        AutoToolTip = false;
        ShowDropDownArrow = false;
        DisplayStyle = ToolStripItemDisplayStyle.None;
        Overflow = ToolStripItemOverflow.Never;
        Margin = Padding.Empty;
    }
}

internal sealed class GroupListButton : StripMenuButton
{
    protected override ToolStripDropDown CreateDefaultDropDown() { return new PageActionMenu { OwnerItem = this }; }
    internal PageTabButton[][] MenuSections = new PageTabButton[0][];
    internal PageTabButton[] Previews { get; private set; }
    internal int IconWidth { get; private set; }
    internal Rectangle IconBounds { get { return new Rectangle(Bounds.Right - IconWidth, Bounds.Top, IconWidth, Height); } }
    internal bool ShowExpandArrow;
    internal Rectangle ExpandBounds
    {
        get { return ShowExpandArrow && Previews.Length != 0 ?
            new Rectangle((Previews.Length - 1) * IconWidth, 0, IconWidth, Height) : Rectangle.Empty; }
    }
    internal bool ExpandHovered { get; private set; }
    internal PageTabButton FrontTab { get; private set; }
    private Color lastFace;
    internal int FitPreviews(PageTabButton page, int iconWidth, int spareWidth)
    {
        var hidden = MenuSections.SelectMany(section => section).Where(tab => tab != page).Take(2).ToArray();
        var front = hidden.Length == 0 ? null : page;
        int count = Math.Min(hidden.Length, Math.Max(0, spareWidth) / iconWidth);
        if (count != hidden.Length) Array.Resize(ref hidden, count);
        if (front != FrontTab || iconWidth != IconWidth || !hidden.SequenceEqual(Previews))
        {
            if (FrontTab != null && !FrontTab.IsDisposed) FrontTab.Invalidate();
            FrontTab = front;
            IconWidth = iconWidth;
            Previews = hidden;
            TabWidth = (1 + count) * iconWidth;
            InvalidateStack();
        }
        return count * iconWidth;
    }
    internal void InvalidateStack()
    {
        Invalidate();
        if (FrontTab != null) FrontTab.Invalidate();
    }
    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        SetExpandHover(ExpandBounds.Contains(e.Location));
    }
    protected override void OnMouseLeave(EventArgs e)
    {
        SetExpandHover(false);
        base.OnMouseLeave(e);
    }
    private void SetExpandHover(bool hovered)
    {
        if (ExpandHovered == hovered) return;
        ExpandHovered = hovered;
        Invalidate();
    }
    protected override Point DropDownLocation
    {
        get
        {
            var group = (NotebookTabLabel)Tag;
            var strip = Owner as PageStrip;
            if (strip == null) return base.DropDownLocation;
            var anchor = IconBounds;
            if (group.Visible) { anchor.Y = group.EffectBounds.Top; anchor.Height = group.EffectBounds.Height; }
            return MenuLocation(strip.RectangleToScreen(anchor), strip.AtBottom);
        }
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        if (FrontTab == null || Previews.Length != 0 || Owner == null) return;
        // In a narrow row the list icon itself can still show through the page's curved corner.
        var palette = Owner.Renderer as TabRenderer;
        if (palette == null) return;
        Color face = palette.Background(this);
        if (lastFace == face) return;
        lastFace = face;
        FrontTab.Invalidate();
    }

    internal GroupListButton()
    {
        Previews = new PageTabButton[0];
        ShowDropDownArrow = false;
        DisplayStyle = ToolStripItemDisplayStyle.None;
        Overflow = ToolStripItemOverflow.Never;
        var menu = (ToolStripDropDownMenu)DropDown;
        menu.ShowImageMargin = menu.ShowCheckMargin = false;
        menu.ShowItemToolTips = true;
        DropDownItems.Add("Open tabs");
    }
}

// The arrow is a separate tab stop and mouse target beside the leading page.
internal sealed class GroupCollapseButton : ToolStripButton
{
    internal PageTabButton Front { get; private set; }
    internal PageTabButton Preview { get; private set; }
    internal void SetPages(PageTabButton front, PageTabButton preview)
    {
        if (front == Front && preview == Preview) return;
        if (Front != null && !Front.IsDisposed) Front.Invalidate();
        Front = front;
        Preview = preview;
        InvalidatePreview();
    }
    internal void InvalidatePreview()
    {
        Invalidate();
        if (Front != null) Front.Invalidate();
    }
    public override Size GetPreferredSize(Size constrainingSize)
    {
        var size = base.GetPreferredSize(constrainingSize);
        size.Width = TabRenderer.DisclosureWidth(Preview == null ? 96u : Preview.Dpi);
        return size;
    }
    internal GroupCollapseButton(NotebookTabLabel group)
    {
        Tag = group;
        Overflow = ToolStripItemOverflow.Never;
        DisplayStyle = ToolStripItemDisplayStyle.None;
    }
}

internal enum ToolIcon { Settings, Back, Forward, Home, NewNote, GroupList, Floatie, Bookmarks, Dock, Killswitch, SyncNotebook,
#if MORETABS_DEVELOPMENT
    ExitPrototype
#endif
}
internal enum GroupGlyph { Collapse, Expand, Separate, Close, Pin, Pinned }

internal sealed class ToolButton : ToolStripButton
{
    internal int TabWidth;
    internal readonly ToolIcon Icon;
    internal readonly bool NeedsPages;
    internal ToolButton(string name, ToolIcon icon, bool needsPages = true) : base(name)
    {
        NeedsPages = needsPages;
        Name = icon.ToString();
        Icon = icon;
        AccessibleName = ToolTipText = name;
        AutoToolTip = false;
        DisplayStyle = ToolStripItemDisplayStyle.None;
        Overflow = ToolStripItemOverflow.Never;
    }
    public override Size GetPreferredSize(Size constrainingSize)
    {
        var size = base.GetPreferredSize(constrainingSize);
        size.Width = TabWidth;
        return size;
    }
}

internal enum TabAction { None, Collapse, Expand, Pin, Bookmark, Close, DisabledClose }

internal sealed class PageTabButton : ToolStripButton
{
    internal NotebookTabLabel Group;
    internal BookmarkNotebook GroupBook;
    internal string CaptionKey { get { return Group.ExpandedMembers ? GroupBook.GroupKey : Group.GroupKey; } }
    internal int WidthLimit;
    internal int CaptionWidth;
    internal Color SectionColor { get; set; }
    internal Color GroupSectionColor
    {
        get
        {
            var tab = (SavedTab)Tag;
            return SectionColor.IsEmpty && tab.Page.Location != null ? tab.Page.Location.SectionColor : SectionColor;
        }
    }
    internal string SectionName
    {
        get
        {
            var tab = Tag as SavedTab;
            return tab == null || tab.Page.Location == null ? null : tab.Page.Location.SectionName;
        }
    }
    internal DateTime NextColorCheck { get; set; }
    internal uint Dpi = 96;
    internal PageTabButton() { CanClose = true; }
    internal bool CanClose { get; private set; }
    internal bool ShowsClose { get { return CanClose || Pinned; } }
    internal int CloseWidth { get { return ShowsClose ? HostChrome.Px(28, Dpi) + 2 * HostChrome.Px(1, Dpi) : 0; } }
    internal int ActionWidth { get { return HostChrome.Px(16, Dpi); } }
    internal bool Bookmarked { get; private set; }
    internal ArtChoice<GroupPattern> BookmarkPattern { get; private set; }
    internal bool BookmarkPatternAnimated { get; private set; }
    internal bool Pinned { get { var tab = Tag as SavedTab; return tab != null && tab.Pinned; } }
    private int FittedActionWidth
    {
        get { return Math.Min(ActionWidth, Math.Max(0, Width - HostChrome.Px(16, Dpi)) / 3); }
    }
    internal Rectangle CloseBounds
    {
        get
        {
            if (!ShowsClose) return Rectangle.Empty;
            int width = Width < HostChrome.Px(90, Dpi) ? FittedActionWidth : CloseWidth;
            return Rectangle.FromLTRB(Math.Max(0, Width - width), 0, Width, Height);
        }
    }
    internal Rectangle PinBounds { get { return new Rectangle(0, 0, FittedActionWidth, Height); } }
    internal Rectangle BookmarkBounds { get { return new Rectangle(PinBounds.Right, 0, FittedActionWidth, Height); } }
    internal TabAction HoverAction { get; private set; }
    internal void SetPage(SavedTab tab, bool bookmarked, ArtChoice<GroupPattern> pattern, bool animatePattern, bool canClose = true)
    {
        bool patternChanged = BookmarkPattern != pattern || BookmarkPatternAnimated != animatePattern;
        bool changed = Pinned != tab.Pinned || Bookmarked != bookmarked || patternChanged || CanClose != canClose;
        Tag = tab;
        CanClose = canClose;
        if (!CanClose && HoverAction == TabAction.Close) HoverAction = TabAction.None;
        Bookmarked = bookmarked;
        BookmarkPattern = pattern;
        BookmarkPatternAnimated = animatePattern && pattern != GroupPattern.None;
        DescribeActions();
        UpdateTip();
        if (changed) Invalidate();
        if (patternChanged) InvalidateGroupPreview();
    }
    internal void InvalidateGroupPreview()
    {
        if (Group == null) return;
        var collapse = Group.CollapseButton;
        if (collapse != null && collapse.Preview == this) collapse.InvalidatePreview();
        var list = Group.ListButton;
        if (list != null && Array.IndexOf(list.Previews, this) >= 0) list.InvalidateStack();
    }
    internal void DescribeActions()
    {
        AccessibleDescription = (Checked ? "Active page tab. " : "Page tab. ") + (Pinned ? "Pinned. " : "") + (Bookmarked ? "Bookmarked. " : "") +
            "Ctrl+P toggles pin, Ctrl+D toggles bookmark. " + (CanClose ? "Delete closes the tab. " : "Last open tab. ") +
            "Right-click or press Shift+F10 to browse pages in this section.";
    }
    internal TabAction ActionAt(Point p)
    {
        if (PinBounds.Contains(p)) return TabAction.Pin;
        if (BookmarkBounds.Contains(p)) return TabAction.Bookmark;
        if (CloseBounds.Contains(p)) return CanClose ? TabAction.Close : TabAction.DisabledClose;
        return TabAction.None;
    }
    private void UpdateTip()
    {
        if (HoverAction == TabAction.Pin) ToolTipText = Pinned ? "Unpin tab" : "Pin tab";
        else if (HoverAction == TabAction.Bookmark) ToolTipText = Bookmarked ? "Remove bookmark" : "Bookmark page";
        else if (HoverAction == TabAction.Close) ToolTipText = "Close tab";
        else ToolTipText = AccessibleName;
    }
    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        SetHover(ActionAt(e.Location));
    }
    protected override void OnMouseLeave(EventArgs e)
    {
        SetHover(TabAction.None);
        base.OnMouseLeave(e);
    }
    private void SetHover(TabAction action)
    {
        if (HoverAction == action) return;
        HoverAction = action;
        UpdateTip();
        Invalidate();
    }
    public override Size GetPreferredSize(Size constrainingSize)
    {
        if (Owner is ToolStripDropDown) return base.GetPreferredSize(constrainingSize);
        var size = base.GetPreferredSize(constrainingSize);
        size.Width = Math.Max(HostChrome.Px(70, Dpi), Math.Min(size.Width, HostChrome.Px(184, Dpi) + 2 * ActionWidth));
        size.Width = Math.Max(size.Width, CaptionWidth);
        if (WidthLimit > 0) size.Width = Math.Min(WidthLimit, size.Width);
        return size;
    }
}

// The toolbox shares one painted backing across the strip and caption rows.
internal sealed class GroupButtonGrid : Panel
{
    internal readonly NotebookTabLabel Group;
    internal GroupButtonGrid(NotebookTabLabel group)
    {
        Group = group;
        TabStop = false;
        Visible = false;
    }
    internal int GridWidth(uint dpi) { return HostChrome.Px(16, dpi); }
    internal Rectangle CloseGlyphBounds { get; private set; }

    internal void Place(Rectangle bounds, Rectangle tabContent)
    {
        Bounds = bounds;
        int topHeight = Height / 2;
        var top = new Rectangle(0, 0, Width, topHeight);
        var bottom = new Rectangle(0, topHeight, Width, Height - topHeight);
        bool bottomDock = Group.Parent.Dock == DockStyle.Top;
        Group.CloseGroup.Bounds = bottomDock ? bottom : top;
        Group.Pin.Bounds = bottomDock ? top : bottom;

        // The tab row and this grid are sibling windows. Keep the X on the tab
        // action centerline even when extra floaties make the caption row taller.
        var glyph = new Rectangle(0, tabContent.Top - bounds.Top - Group.CloseGroup.Top, Width, tabContent.Height);
        if (CloseGlyphBounds != glyph)
        {
            CloseGlyphBounds = glyph;
            Group.CloseGroup.Invalidate();
        }
    }

    // Extend the outline past the grid's clip so only its outside left corner is rounded.
    internal void PaintBacking(Graphics graphics, Point offset)
    {
        graphics.Clear(Group.BackColor);
        var state = graphics.Save();
        graphics.TranslateTransform(-offset.X, -offset.Y);
        var host = Parent as StripHost;
        if (host != null) host.PaintTabBackdrop(graphics, ClientRectangle, Location);
        int radius = TabRenderer.CornerRadius(Group.Dpi);
        bool bottomDock = Group.Parent.Dock == DockStyle.Top;
        graphics.SmoothingMode = SmoothingMode.AntiAlias;
        graphics.PixelOffsetMode = PixelOffsetMode.Half;
        using (var face = TabRenderer.TabOutline(Width + radius, Height, radius, bottomDock))
        using (var brush = new SolidBrush(BackColor))
            graphics.FillPath(brush, face);
        graphics.Restore(state);
    }

    protected override void OnPaintBackground(PaintEventArgs e)
    {
        PaintBacking(e.Graphics, Point.Empty);
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        if (Group.DropFrame != null) Group.DropFrame.Paint(e.Graphics, Point.Empty);
    }
}

internal sealed class NotebookCaptionButton : CheckBox
{
    private readonly GroupGlyph icon;

    internal NotebookCaptionButton(GroupGlyph icon)
    {
        this.icon = icon;
        AutoSize = AutoCheck = TabStop = false;
        SetStyle(ControlStyles.Selectable, false);
        SetStyle(ControlStyles.Opaque | ControlStyles.OptimizedDoubleBuffer, true);
        AccessibleRole = icon == GroupGlyph.Close ? AccessibleRole.PushButton : AccessibleRole.CheckButton;
        if (icon == GroupGlyph.Close) AccessibleDefaultActionDescription = "Close group";
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var grid = (GroupButtonGrid)Parent;
        var g = e.Graphics;
        grid.PaintBacking(g, Location);
        var palette = grid.Group.Palette;
        if (palette != null)
        {
            bool close = icon == GroupGlyph.Close;
            palette.PaintGroupGlyph(g, close ? grid.CloseGlyphBounds : ClientRectangle,
                !close && Checked ? GroupGlyph.Pinned : icon, ForeColor, grid.BackColor,
                close && ClientRectangle.Contains(PointToClient(Cursor.Position)));
        }
        if (grid.Group.DropFrame != null) grid.Group.DropFrame.Paint(g, new Point(-Left, -Top));
    }
}

internal class CaptionActionButton : Button
{
    protected CaptionActionButton()
    {
        FlatStyle = FlatStyle.Flat;
        FlatAppearance.BorderSize = 0;
        UseVisualStyleBackColor = false;
        SetStyle(ControlStyles.Opaque | ControlStyles.Selectable, false);
        SetStyle(ControlStyles.SupportsTransparentBackColor | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        BackColor = Color.Transparent;
        TabStop = false;
    }
}

internal sealed class GroupNotebookButton : CaptionActionButton
{
    internal BookmarkNotebook Book;
    internal Color Face, Ink;
    internal GroupNotebookButton()
    {
        Cursor = Cursors.Hand;
        AccessibleRole = AccessibleRole.ButtonDropDown;
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var label = (NotebookTabLabel)Parent;
        if (label.Palette != null)
            label.Palette.PaintPickerButton(e.Graphics, ClientRectangle, HostChrome.Px(13, label.Dpi), Face, Ink, Enabled);
    }
}

internal sealed class NotebookTabLabel : Label
{
    internal BookmarkNotebook Notebook;
    internal string GroupKey;
    internal BookmarkNotebook[] Books = new BookmarkNotebook[0];
    internal Color[] BandColors, BandInks;
    internal bool Gradient, AngledGradient;
    internal GroupListButton ListButton;
    internal GroupCollapseButton CollapseButton;
    internal bool DropReady;
    internal int OrderIndex;
    internal GroupDropFrame DropFrame;
    internal string Representative;
    internal readonly bool Pinned;
    internal bool CanCollapse, Collapsed, IsCombined;
    // Saved combinations may include notebooks with no open group tabs.
    internal bool CanSeparateNotebook { get { return IsCombined && Books.Length > 1; } }
    internal bool ExpandedMembers { get { return CanSeparateNotebook && !Collapsed; } }
    private struct MemberBand
    {
        internal int TabLeft, TabRight, End;
    }
    private MemberBand[] memberBands;
    internal Color LeadingBandFill
    {
        get
        {
            if (BandColors == null) return GroupFill;
            int i = memberBands == null ? 0 : Array.FindIndex(memberBands, b => b.End > 0);
            return BandColors[Math.Max(0, i)];
        }
    }
    internal TabRenderer Palette;
    internal event Action<string> DetachRequested;
    internal event Action<GroupNotebookButton> BrowseRequested;
    private readonly List<GroupNotebookButton> browseButtons = new List<GroupNotebookButton>();
    internal event Action<BookmarkNotebook> DetachHoverChanged;
    private string pressedBook, hoverBook;
    private bool justDetached;
    internal readonly NotebookCaptionButton CloseGroup, Pin;
    internal int FloatieInset;
    internal readonly GroupButtonGrid Buttons;
    internal ArtChoice<GroupPattern> Pattern;
    internal bool PatternAnimated;
    internal int PatternFrame { get { return PatternAnimated && Palette != null ? Palette.PatternFrame : 0; } }
    internal GroupAnimation Animation;
    // The group rectangle in strip coordinates includes the separate caption window.
    internal Rectangle EffectBounds { get; set; }
    internal uint Dpi;
    internal ToolStripSeparator Divider;
    internal Color GroupFill { get; set; }
    private int cornerRadius;
    private const TextFormatFlags Flags = TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding;
    internal NotebookTabLabel(bool hasNotebookPin = false, bool pinned = false)
    {
        AccessibleRole = AccessibleRole.StaticText;
        AccessibleDescription = "Click to cycle all group labels through left, center, and right alignment.";
        TextAlign = ContentAlignment.MiddleLeft;
        TabStop = false;
        UseMnemonic = false;
        SetStyle(ControlStyles.Selectable | ControlStyles.StandardDoubleClick, false);
        DoubleBuffered = true;
        Pinned = pinned;
        if (!hasNotebookPin && !pinned) return;
        Buttons = new GroupButtonGrid(this);
        CloseGroup = new NotebookCaptionButton(GroupGlyph.Close);
        Pin = new NotebookCaptionButton(GroupGlyph.Pin) { Checked = pinned, Enabled = !pinned };
        Buttons.Controls.Add(CloseGroup);
        Buttons.Controls.Add(Pin);
    }
    protected override void Dispose(bool disposing)
    {
        if (disposing && Buttons != null) Buttons.Dispose();
        base.Dispose(disposing);
    }
    internal void PaintBand(Graphics graphics, int height, int canvasTop)
    {
        if (GroupFill.IsEmpty && Animation == null && Pattern == GroupPattern.None) return;
        var saved = graphics.Save();
        using (var shape = TabRenderer.TabOutline(Width, height, cornerRadius, Parent.Dock == DockStyle.Top))
        {
            graphics.SmoothingMode = SmoothingMode.AntiAlias;
            graphics.PixelOffsetMode = PixelOffsetMode.Half;
            if (!GroupFill.IsEmpty)
                using (var brush = new SolidBrush(GroupFill)) graphics.FillPath(brush, shape);
            graphics.SetClip(shape, CombineMode.Intersect);
            var area = new Rectangle(0, 0, Width, height);
            var origin = new Point(0, canvasTop);
            PaintSegments(graphics, 0, height, canvasTop: canvasTop);
            PaintPattern(graphics, area, origin);
            if (Animation != null) PaintEffect(graphics, area, origin);
        }
        graphics.Restore(saved);
    }
    internal void PaintPattern(Graphics graphics, Rectangle area, Point origin, int alpha = 255)
    {
        if (Pattern == GroupPattern.None || Palette == null || Palette.HighContrast) return;
        if (BandColors == null || BandColors.Length == 0 || Width < 1)
        {
            Color face = Color.FromArgb(alpha, GroupFill.IsEmpty ? Palette.Surface : GroupFill);
            GroupPatternArt.Paint(graphics, area, origin, Dpi, Pattern, face, PatternFrame);
            return;
        }
        var shades = BandColors.Select(c => Color.FromArgb(alpha, GroupPatternArt.Shade(c))).ToArray();
        using (var ink = BandBrush(shades, new Size(Width, EffectBounds.Height), origin))
            GroupPatternArt.Paint(graphics, area, origin, Dpi, Pattern, ink, PatternFrame);
    }
    internal void PaintEffect(Graphics graphics, Rectangle area, Point origin)
    {
        if (Animation.Kind == GroupEffect.RoboCopVisor && Visible)
        {
            // Center the scanner on the exposed caption at either dock edge.
            int captionTop = Parent.Dock == DockStyle.Top ? 0 : EffectBounds.Height - Height;
            origin.Y += captionTop + Height / 2 - EffectBounds.Height * GroupEffectArt.VisorY / GroupEffectArt.Height;
        }
        Animation.Paint(graphics, area, origin, EffectBounds.Height, Dpi);
    }
    private int Boundary(int index)
    {
        if (index == 0) return 0;
        if (memberBands != null && memberBands.Length == Books.Length) return memberBands[index - 1].End;
        if (index == Books.Length) return Width;
        int span = Width - Padding.Horizontal;
        return Padding.Left + Math.Max(0, span) * index / Books.Length;
    }
    // Once WinForms has placed the expanded tabs, use each notebook's last visible tab
    // to locate its color seam. A notebook entirely in overflow occupies zero pixels.
    internal bool AlignMemberBands(IEnumerable<PageTabButton> tabs)
    {
        MemberBand[] bands = null;
        if (ExpandedMembers)
        {
            var byBook = tabs.ToLookup(t => t.GroupBook.GroupKey);
            bands = new MemberBand[Books.Length];
            int right = 0;
            for (int i = 0; i < Books.Length; i++)
            {
                var pages = byBook[Books[i].GroupKey];
                var first = pages.FirstOrDefault();
                if (first != null)
                {
                    var last = pages.Last();
                    bands[i].TabLeft = first.Bounds.Left - Left;
                    bands[i].TabRight = last.Bounds.Right - Left;
                    right = Math.Min(Width, bands[i].TabRight + last.Margin.Right);
                }
                bands[i].End = right;
            }
        }
        if (bands == null ? memberBands == null : memberBands != null && bands.SequenceEqual(memberBands)) return false;
        memberBands = bands;
        Invalidate();
        return true;
    }
    internal int MinimumTabSpan(uint dpi, BookmarkNotebook member = null)
    {
        int radius = TabRenderer.CornerRadius(dpi);
        int browseWidth = Notebook == null ? 0 : HostChrome.Px(18, dpi);
        if (member != null)
            return 2 * radius + browseWidth + HostChrome.Px(18, dpi) + TextRenderer.MeasureText(member.Name, Font, Size.Empty, Flags).Width;
        if (!CanSeparateNotebook)
            return 2 * radius + browseWidth + TextRenderer.MeasureText(Text, Font, Size.Empty, Flags).Width;
        int segment = 0;
        for (int i = 0; i < Books.Length; i++)
        {
            int gaps = (i > 0 ? radius / 2 : 0) + (i < Books.Length - 1 ? radius / 2 : 0);
            int name = TextRenderer.MeasureText(Books[i].Name, Font, Size.Empty, Flags).Width;
            segment = Math.Max(segment, browseWidth + name + HostChrome.Px(18, dpi) + gaps);
        }
        return 2 * radius + Books.Length * segment;
    }
    internal void MemberCaption(int index, out Rectangle browse, out Rectangle name, out Rectangle detach)
    {
        browse = name = detach = Rectangle.Empty;
        if (Notebook == null || index < 0 || index >= Books.Length || Height <= 0) return;
        int start = Boundary(index), end = Boundary(index + 1);
        if (end <= start) return;
        bool expanded = memberBands != null && memberBands.Length == Books.Length;
        int left = start == 0 ? Padding.Left - cornerRadius : expanded ? memberBands[index].TabLeft : start;
        left = Math.Max(start, left) + HostChrome.Px(1, Dpi);
        int right = expanded ? memberBands[index].TabRight - cornerRadius :
            index == Books.Length - 1 ? Width - Padding.Right : end - cornerRadius / 2;
        if (right <= left) return;
        int actionWidth = HostChrome.Px(18, Dpi);
        int lineHeight = Math.Max(0, Height - Padding.Vertical);
        browse = new Rectangle(left, 0, Math.Min(actionWidth, right - left), lineHeight);
        int detachWidth = CanSeparateNotebook ? Math.Min(actionWidth, right - browse.Right) : 0;
        int titleEnd = right - detachWidth;
        int textWidth = Math.Min(titleEnd - browse.Right,
            TextRenderer.MeasureText(Books[index].Name, Font, Size.Empty, Flags).Width);
        int x = browse.Right;
        if (TextAlign == ContentAlignment.MiddleRight) x = titleEnd - textWidth;
        if (TextAlign == ContentAlignment.MiddleCenter)
        {
            int midpoint = (start + end) / 2;
            textWidth = Math.Min(textWidth, 2 * Math.Max(0, Math.Min(midpoint - x, titleEnd - midpoint)));
            x = textWidth > 0 ? (start + end - textWidth) / 2 : x;
        }
        name = new Rectangle(x, 0, textWidth, lineHeight);
        if (detachWidth > 0) detach = new Rectangle(name.Right, 0, detachWidth, lineHeight);
    }
    internal void AlignBrowseButtons(ToolTip tip, bool enabled)
    {
        int count = Notebook == null ? 0 : Books.Length;
        while (browseButtons.Count > count)
        {
            int last = browseButtons.Count - 1;
            browseButtons[last].Dispose();
            browseButtons.RemoveAt(last);
        }
        for (int i = 0; i < count; i++)
        {
            if (i == browseButtons.Count)
            {
                var button = new GroupNotebookButton();
                button.Click += delegate { if (BrowseRequested != null) BrowseRequested(button); };
                Controls.Add(button);
                browseButtons.Add(button);
            }
            var item = browseButtons[i];
            item.Book = Books[i];
            string action = "Browse " + item.Book.Name + " notebook";
            if (item.AccessibleName != action) { item.AccessibleName = action; tip.SetToolTip(item, action); }
            Rectangle browse, name, detach;
            MemberCaption(i, out browse, out name, out detach);
            item.Bounds = browse;
            item.Visible = !browse.IsEmpty;
            item.Enabled = enabled;
            item.Face = BandColors == null ? GroupFill.IsEmpty ? BackColor : GroupFill : BandColors[i];
            item.Ink = BandInks == null ? ForeColor : BandInks[i];
            item.Invalidate();
        }
    }
    internal Rectangle DetachBounds(int memberIndex)
    {
        Rectangle browse, name, button;
        MemberCaption(memberIndex, out browse, out name, out button);
        return button;
    }
    private BookmarkNotebook BookAt(Point point)
    {
        if (!CanSeparateNotebook || !ClientRectangle.Contains(point)) return null;
        for (int i = 0; i < Books.Length; i++)
            if (point.X >= Boundary(i) && point.X < Boundary(i + 1) && DetachBounds(i).Contains(point)) return Books[i];
        return null;
    }
    private void SetHover(BookmarkNotebook book)
    {
        string key = book == null ? null : book.GroupKey;
        if (key == hoverBook) return;
        hoverBook = key;
        Invalidate();
        if (DetachHoverChanged != null) DetachHoverChanged(book);
    }
    protected override void OnMouseMove(MouseEventArgs e)
    {
        SetHover(BookAt(e.Location));
        base.OnMouseMove(e);
    }
    protected override void OnMouseLeave(EventArgs e)
    {
        SetHover(null);
        base.OnMouseLeave(e);
    }
    protected override void OnMouseClick(MouseEventArgs e)
    {
        if (e.Button == MouseButtons.Left && BookAt(e.Location) != null) return;
        base.OnMouseClick(e);
    }
    protected override void WndProc(ref Message m)
    {
        const int leftDown = 0x0201, leftUp = 0x0202, leftDouble = 0x0203, cancel = 0x001F, captureChanged = 0x0215;
        if (m.Msg == leftDown || m.Msg == leftDouble)
        {
            // The first release can move the remaining names under the cursor.
            if (m.Msg == leftDouble && justDetached) return;
            justDetached = false;
            var book = BookAt(new Point(unchecked((int)m.LParam.ToInt64())));
            if (book != null)
            {
                pressedBook = book.GroupKey;
                Capture = true;
                return; // The label's regular mouse-down would start a group drag.
            }
        }
        else if (m.Msg == leftUp && pressedBook != null)
        {
            var book = BookAt(new Point(unchecked((int)m.LParam.ToInt64())));
            string key = pressedBook;
            pressedBook = null;
            Capture = false;
            if (book != null && book.GroupKey == key && DetachRequested != null)
            {
                justDetached = true;
                SetHover(null);
                DetachRequested(key);
            }
            return;
        }
        else if (m.Msg == cancel || m.Msg == captureChanged) pressedBook = null;
        base.WndProc(ref m);
    }
    internal void PaintSegments(Graphics graphics, int y, int height, Color[] colors = null, int canvasTop = 0)
    {
        colors = colors ?? BandColors;
        if (colors == null || colors.Length == 0 || Width <= 0) return;
        using (var brush = BandBrush(colors, new Size(Width, EffectBounds.Height), new Point(0, canvasTop)))
        {
            var offset = graphics.PixelOffsetMode;
            graphics.PixelOffsetMode = PixelOffsetMode.Half;
            graphics.FillRectangle(brush, 0, y, Width, height);
            graphics.PixelOffsetMode = offset;
        }
    }

    // The fill, motif ink and drag frame all sample the same band boundaries.
    // Shear this stationary texture around the group's midline, so its top
    // leans right even when the caption moves above the tabs in the bottom dock.
    internal TextureBrush BandBrush(Color[] colors, Size canvas, Point origin)
    {
        float slope = Gradient && AngledGradient ? .5f : 0;
        int margin = (int)Math.Ceiling(canvas.Height * slope / 2f) + 1;
        using (var row = new Bitmap(canvas.Width + 2 * margin, 1))
        {
            using (var g = Graphics.FromImage(row))
            {
                g.CompositingMode = CompositingMode.SourceCopy;
                g.PixelOffsetMode = PixelOffsetMode.Half;
                g.TranslateTransform(margin, 0);
                PaintColorRow(g, colors, canvas.Width, margin);
            }
            var brush = new TextureBrush(row, WrapMode.Tile);
            using (var transform = new Matrix(1, 0, -slope, 1,
                origin.X - margin + canvas.Height * slope / 2f, origin.Y))
                brush.Transform = transform;
            return brush;
        }
    }

    private void PaintColorRow(Graphics graphics, Color[] colors, int outputWidth, int margin)
    {
        int previous = -1, previousWidth = 0, end = 0;
        for (int i = 0; i < Books.Length; i++)
        {
            int start = end;
            end = (int)Math.Round(Boundary(i + 1) * (double)outputWidth / Width);
            int width = end - start;
            if (width <= 0) continue;
            int left = previous < 0 ? -margin : start;
            using (var fill = new SolidBrush(colors[i])) graphics.FillRectangle(fill, left, 0, end - left, 1);
            // Eight logical pixels on either side of the seam at every group width.
            // Very short bands can yield half their width to each neighboring seam.
            int radius = Gradient && previous >= 0 ?
                Math.Min(HostChrome.Px(8, Dpi), Math.Min(previousWidth, width) / 2) : 0;
            if (radius > 0)
            {
                var area = new Rectangle(start - radius, 0, 2 * radius, 1);
                using (var blend = new LinearGradientBrush(area, colors[previous], colors[i], LinearGradientMode.Horizontal) { WrapMode = WrapMode.TileFlipX })
                    graphics.FillRectangle(blend, area);
            }
            previous = i;
            previousWidth = width;
        }
        // Extend the outer colors past the crop so a slant cannot wrap the
        // last notebook's color into the left edge or vice versa.
        using (var right = new SolidBrush(colors[Math.Max(0, previous)]))
            graphics.FillRectangle(right, end, 0, outputWidth + margin - end, 1);
    }
    internal void PaintCaptionBackground(Graphics g, Rectangle clip)
    {
        var host = Parent.Parent as StripHost;
        if (host != null) host.PaintTabBackdrop(g, clip, new Point(Left + Parent.Left, Top + Parent.Top));
        PaintBand(g, Height, Parent.Dock == DockStyle.Top ? 0 : Height - EffectBounds.Height);
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        PaintCaptionBackground(e.Graphics, e.ClipRectangle);
        var title = new Rectangle(Padding.Left, 0, Math.Max(0, Width - Padding.Horizontal - FloatieInset), Height - Padding.Vertical);
        TextFormatFlags horizontal = TextFormatFlags.Left;
        if (TextAlign == ContentAlignment.MiddleCenter)
            horizontal = TextFormatFlags.HorizontalCenter;
        if (TextAlign == ContentAlignment.MiddleRight) horizontal = TextFormatFlags.Right;
        var flags = Flags | horizontal | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis;
        if (Notebook == null)
        {
            if (FloatieInset == 0 || title.Width >= TextRenderer.MeasureText(Text, Font, Size.Empty, Flags).Width)
                TextRenderer.DrawText(e.Graphics, Text, Font, title, ForeColor, flags);
        }
        else for (int i = 0; i < Books.Length; i++)
        {
            Rectangle browse, name, button;
            MemberCaption(i, out browse, out name, out button);
            Color ink = BandInks == null ? ForeColor : BandInks[i];
            if (name.Width > 0) TextRenderer.DrawText(e.Graphics, Books[i].Name, Font, name, ink,
                flags);
            if (Palette != null && button.Width > 0)
            {
                Color face = BandColors == null ? Palette.Surface : BandColors[i];
                Palette.PaintGroupGlyph(e.Graphics, button, GroupGlyph.Separate, ink, face, Books[i].GroupKey == hoverBook);
            }
        }
        if (DropFrame != null) DropFrame.Paint(e.Graphics, new Point(0, Parent.Dock == DockStyle.Top ? 0 : Height - EffectBounds.Height));
    }

    internal void Align(int left, int right, int height, uint dpi, int endPadding = 0, int buttonSpace = 0)
    {
        cornerRadius = TabRenderer.CornerRadius(dpi);
        int bandLeft = Math.Max(0, left - endPadding - buttonSpace);
        // The menu font leaves more space above its visible glyphs than below them.
        int inset = cornerRadius + left - bandLeft;
        Padding = new Padding(inset, 0, cornerRadius + endPadding, 2 * HostChrome.Px(1, dpi));
        Bounds = Rectangle.FromLTRB(bandLeft, 0, right + endPadding, height);
    }
}

internal sealed class TabRenderer : ToolStripProfessionalRenderer
{
    internal int PatternFrame;
    internal readonly Color Surface, Ink, MutedInk, Tab, Active, Hover, ActiveMarker, ToolsBand, PinnedBand;
    private readonly bool contrast;
    private readonly bool dark;
    internal readonly ThemeSprites Artwork;
    internal readonly ThemeDefinition Theme;
    internal bool UsesCustomColors { get { return Theme != MoreTabsTheme.NotebookColors; } }
    private bool suppressDecorations;
    internal bool SuppressDecorations
    {
        get { return suppressDecorations; }
        set
        {
            suppressDecorations = value;
            if (notebookMenu != null) notebookMenu.SuppressDecorations = value;
        }
    }
    internal Color StartBand { get { return HighContrast ? SystemColors.Highlight : UsesCustomColors ? Artwork.Accent(0, DarkSections) : ActiveMarker; } }
    internal bool HighContrast { get { return contrast; } }
    internal readonly uint Dpi;
    internal readonly bool DarkSections;
    private TabRenderer notebookMenu;
    internal TabRenderer NotebookMenu
    {
        get
        {
            if (contrast || UsesCustomColors) return this;
            if (notebookMenu == null)
            {
                int gray = dark ? 40 : 250;
                notebookMenu = new TabRenderer(Color.FromArgb(gray, gray, gray), Dpi, false, DarkSections, Theme) { SuppressDecorations = SuppressDecorations };
            }
            return notebookMenu;
        }
    }
    // Tools, shelf icons and group commands share the detach glyph's drawing grid.
    internal static int GlyphSize(uint dpi) { return HostChrome.Px(13, dpi); }
    internal int MenuEmblemSize { get { return Artwork.Icon == MenuLogo.NotebookIcon ? GlyphSize(Dpi) : HostChrome.Px(16, Dpi); } }
    internal static int DisclosureWidth(uint dpi) { return HostChrome.Px(20, dpi); }
    internal static int CornerRadius(uint dpi) { return HostChrome.Px(8, dpi); }
    internal static GraphicsPath TabOutline(int width, int height, int radius, bool bottomDock, bool roundLeft = true, bool roundRight = true)
    {
        var shape = new GraphicsPath();
        int diameter = Math.Min(2 * radius, Math.Min(width, 2 * height));
        if (diameter < 2) return shape;
        int flat = bottomDock ? height : 0;
        int arcTop = bottomDock ? 0 : height - diameter;
        int turn = bottomDock ? -90 : 90;
        shape.AddLine(0, flat, width, flat);
        if (roundRight) shape.AddArc(width - diameter, arcTop, diameter, diameter, 0, turn);
        else shape.AddLine(width, flat, width, bottomDock ? 0 : height);
        if (roundLeft) shape.AddArc(0, arcTop, diameter, diameter, turn, turn);
        else shape.AddLine(0, bottomDock ? 0 : height, 0, flat);
        shape.CloseFigure();
        return shape;
    }
    internal TabRenderer(Color surface, uint dpi, bool highContrast, bool darkSections, ThemeDefinition theme)
    {
        Theme = theme;
        Artwork = theme.Artwork;
        DarkSections = darkSections;
        Dpi = dpi;
        contrast = highContrast;
        Surface = highContrast ? SystemColors.Window : surface;
        dark = 299 * surface.R + 587 * surface.G + 114 * surface.B < 138000;
        Ink = highContrast ? SystemColors.WindowText : dark ? Color.White : Color.FromArgb(30, 30, 30);
        Color toward = dark ? Color.White : Color.Black;
        MutedInk = highContrast ? Ink : Blend(Ink, Surface, 13);
        Tab = highContrast ? Surface : Blend(Surface, toward, 9);
        Active = highContrast ? SystemColors.Highlight : Blend(Surface, toward, 22);
        var neutralBand = dark ? Active : Tab;
        int gray = (299 * neutralBand.R + 587 * neutralBand.G + 114 * neutralBand.B) / 1000;
        ToolsBand = highContrast ? SystemColors.Control : Color.FromArgb(gray, gray, gray);
        PinnedBand = highContrast ? Color.Empty : dark ? Color.FromArgb(128, 89, 28) : Color.FromArgb(232, 197, 120);
        Color accent = dark ? Color.FromArgb(207, 169, 255) : Color.FromArgb(99, 48, 160);
        double a = Luminance(accent), b = Luminance(Active);
        if ((Math.Max(a, b) + .05) / (Math.Min(a, b) + .05) < 3)
            accent = b > .179 ? Color.Black : Color.White;
        ActiveMarker = highContrast ? SystemColors.HighlightText : accent;
        Hover = highContrast ? SystemColors.Highlight : Blend(Surface, toward, 15);
        if (UsesCustomColors && !highContrast)
        {
            Color primary = Artwork.Accent(0, dark), secondary = Artwork.Accent(1, dark);
            Tab = Blend(Surface, primary, dark ? 26 : 13);
            Hover = Blend(Surface, secondary, dark ? 36 : 24);
            Active = Blend(Surface, primary, 48);
            ToolsBand = Blend(Surface, primary, dark ? 42 : 35);
            PinnedBand = Blend(Surface, secondary, dark ? 55 : 60);
            ActiveMarker = primary;
        }
        if (theme == MoreTabsTheme.Fall && !highContrast)
        {
            Color bark = dark ? Color.FromArgb(152, 99, 65) : Color.FromArgb(171, 100, 49);
            Tab = Blend(Surface, bark, dark ? 28 : 16);
            Hover = Blend(Surface, dark ? Color.SandyBrown : Color.Peru, dark ? 35 : 28);
            Active = Blend(Surface, Color.Peru, 48);
            ToolsBand = dark ? Color.FromArgb(104, 75, 61) : Color.FromArgb(204, 177, 151);
            PinnedBand = dark ? Color.FromArgb(152, 99, 36) : Color.FromArgb(231, 180, 87);
            ActiveMarker = dark ? Color.FromArgb(250, 189, 93) : Color.FromArgb(163, 65, 29);
        }
        RoundedEdges = false;
        if (theme.Id == "robocop" && !highContrast)
        {
            Tab = Blend(Surface, Color.SteelBlue, dark ? 28 : 17);
            Hover = Blend(Surface, Color.DeepSkyBlue, dark ? 33 : 23);
            Active = Blend(Surface, Color.SteelBlue, 53);
            ToolsBand = dark ? Color.FromArgb(55, 74, 93) : Color.FromArgb(180, 192, 205);
            PinnedBand = dark ? Color.FromArgb(49, 104, 135) : Color.FromArgb(116, 161, 188);
            ActiveMarker = dark ? Color.LightCyan : Color.MidnightBlue;
        }
        if (theme.Id == "alf" && !highContrast)
        {
            Tab = Blend(Surface, Color.Sienna, dark ? 28 : 14);
            Hover = Blend(Surface, Color.CadetBlue, dark ? 42 : 27);
            Active = Blend(Surface, Color.Peru, 49);
            ToolsBand = dark ? Color.FromArgb(97, 69, 60) : Color.FromArgb(218, 188, 158);
            PinnedBand = dark ? Color.FromArgb(57, 109, 109) : Color.FromArgb(136, 191, 177);
            ActiveMarker = dark ? Color.PaleTurquoise : Color.Teal;
        }
        if (theme == MoreTabsTheme.Christmas && !highContrast)
        {
            Tab = Blend(Surface, Color.SeaGreen, dark ? 24 : 12);
            Hover = Blend(Surface, Color.MediumSeaGreen, dark ? 38 : 22);
            Active = Blend(Surface, Color.SeaGreen, 46);
            ToolsBand = dark ? Color.FromArgb(36, 84, 66) : Color.FromArgb(172, 217, 191);
            PinnedBand = dark ? Color.FromArgb(129, 49, 63) : Color.FromArgb(222, 106, 123);
            ActiveMarker = dark ? Color.Khaki : Color.Goldenrod;
        }
        if (theme.Id == "racecar" && !highContrast)
        {
            Tab = Blend(Surface, Color.SlateGray, dark ? 30 : 16);
            Hover = Blend(Surface, Color.Tomato, dark ? 35 : 20);
            Active = Blend(Surface, Color.Firebrick, dark ? 55 : 44);
            ToolsBand = dark ? Color.FromArgb(57, 68, 82) : Color.FromArgb(179, 190, 201);
            PinnedBand = dark ? Color.FromArgb(163, 52, 52) : Color.FromArgb(231, 111, 93);
            ActiveMarker = dark ? Color.Gold : Color.Firebrick;
        }
    }
    internal static Color Blend(Color a, Color b, int percent)
    {
        int keep = 100 - percent;
        return Color.FromArgb((a.R * keep + b.R * percent) / 100,
            (a.G * keep + b.G * percent) / 100, (a.B * keep + b.B * percent) / 100);
    }
    private static bool Highlighted(ToolStripItem item)
    {
        var button = item as ToolStripButton;
        return item.Selected || item.Pressed || (button != null && button.Checked);
    }
    internal Color Background(ToolStripItem item)
    {
        var page = item as PageTabButton;
        if (page != null) return PageFill(page.SectionColor, page.SectionName, page.Checked, item.Selected, item.Pressed);
        var group = item.Tag as NotebookTabLabel;
        if (!contrast && item is GroupListButton && group != null)
        {
            var bands = group.BandColors;
            var band = bands == null ? group.GroupFill : bands[bands.Length - 1];
            var face = GroupButtonFill(band);
            return item.Pressed ? Blend(face, Color.Black, 12) : item.Selected ? Blend(face, Color.White, 10) : face;
        }
        var button = item as ToolStripButton;
        if (item.Pressed || (button != null && button.Checked)) return Active;
        if (item.Selected) return Hover;
        var strip = item.GetCurrentParent() as PageStrip;
        if (strip != null && strip.IsToolsTabItem(item)) return RestingPageFill;
        return item is StripMenuButton || item is ToolButton ? Tab : Surface;
    }
    internal Color PageFill(Color section, string name, bool current, bool selected, bool pressed)
    {
        if (!current && !selected && !pressed) return RestingPageFill;
        if (UsesCustomColors && !dark && !contrast)
            return Blend(Color.White, SectionFill(section, name), current ? 46 : 15);
        if (current) return MutedSection(section, name);
        return pressed ? Active : Hover;
    }
    private Color RestingPageFill { get { return dark || contrast ? Tab : Color.White; } }
    internal Color TextColor(ToolStripItem item)
    {
        if (!item.Enabled) return contrast ? SystemColors.GrayText : Blend(Ink, Surface, 40);
        if (contrast && Highlighted(item)) return SystemColors.HighlightText;
        Color background = Background(item);
        Color text = Highlighted(item) ? Ink : MutedInk;
        double bg = Luminance(background), fg = Luminance(text);
        if ((Math.Max(bg, fg) + 0.05) / (Math.Min(bg, fg) + 0.05) >= 4.5) return text;
        return bg > 0.179 ? Color.Black : Color.White;
    }
    internal static double Luminance(Color c)
    {
        return 0.2126 * Linear(c.R) + 0.7152 * Linear(c.G) + 0.0722 * Linear(c.B);
    }
    internal Color NotebookFill(Color notebookColor)
    {
        return contrast ? SystemColors.Highlight : notebookColor.IsEmpty ? Active : notebookColor;
    }
    internal Color NotebookCover(Color stored, string key = null)
    {
        if (contrast) return SystemColors.Highlight;
        return UsesCustomColors ? CustomColor(key) : SectionPalette.NotebookIcon(stored, dark);
    }
    private Color CustomColor(string key)
    {
        return Artwork.Swatch(key, dark);
    }
    internal static Color PickSwatch(string key, int[] colors)
    {
        uint hash = 2166136261;
        foreach (char c in key ?? "") hash = unchecked((hash ^ c) * 16777619);
        return Color.FromArgb(255, Color.FromArgb(colors[hash % colors.Length]));
    }
    internal Color NotebookInk(Color fill)
    {
        return contrast ? SystemColors.HighlightText : Luminance(fill) > 0.179 ? Color.Black : Color.White;
    }
    internal Color GroupButtonFill(Color band)
    {
        return contrast ? Surface : Blend(band.IsEmpty ? Surface : band, Color.Black, 16);
    }
    internal Color SectionFill(Color stored, string name = null)
    {
        if (contrast) return SystemColors.Highlight;
        if (UsesCustomColors) return CustomColor(name ?? "Unknown section");
        return stored.IsEmpty ? ActiveMarker : SectionPalette.Native(stored, DarkSections);
    }
    internal Color MutedSection(Color stored, string name = null)
    {
        if (contrast) return Active;
        if (UsesCustomColors) return Blend(SectionFill(stored, name), Surface, dark ? 60 : 69);
        if (stored.IsEmpty) return Active;
        return SectionFill(stored).ToArgb() == stored.ToArgb() ? Blend(stored, Surface, 25) : stored;
    }
    private static double Linear(byte component)
    {
        double value = component / 255.0;
        return value <= 0.04045 ? value / 12.92 : Math.Pow((value + 0.055) / 1.055, 2.4);
    }
    protected override void OnRenderToolStripBackground(ToolStripRenderEventArgs e) { e.Graphics.Clear(Surface); }
    protected override void OnRenderToolStripBorder(ToolStripRenderEventArgs e)
    {
        var pages = e.ToolStrip as PageActionMenu;
        if (e.ToolStrip is ToolStripDropDown && !(e.ToolStrip is HierarchyPickerMenu) && !(e.ToolStrip is SettingsMenu) &&
            !(pages != null && pages.IsBookmarksMenu))
            ControlPaint.DrawBorder(e.Graphics, e.ToolStrip.ClientRectangle, contrast ? Ink : Hover, ButtonBorderStyle.Solid);
    }
    protected override void OnRenderImageMargin(ToolStripRenderEventArgs e) { }
    protected override void OnRenderArrow(ToolStripArrowRenderEventArgs e)
    {
        e.ArrowColor = TextColor(e.Item);
        base.OnRenderArrow(e);
    }
    protected override void OnRenderItemCheck(ToolStripItemImageRenderEventArgs e)
    {
        if (!(e.Item is CloudMenuItem)) base.OnRenderItemCheck(e);
    }
    protected override void OnRenderItemText(ToolStripItemTextRenderEventArgs e)
    {
        e.TextColor = TextColor(e.Item);
        var cloud = e.Item as CloudMenuItem;
        if (cloud != null) cloud.DrawGlyph(e.Graphics, e.TextRectangle, Dpi, e.TextColor);
        var tab = e.Item as PageTabButton;
        if (tab != null)
        {
            if (!tab.Checked) e.TextFont = e.ToolStrip.Font;
            // A ToolStripButton can supply a text rectangle wider than a capped tab.
            // Truncate against the visible title area, keeping the close target entirely clear.
            int left = tab.BookmarkBounds.Right + HostChrome.Px(2, Dpi);
            int right = tab.ShowsClose ? tab.CloseBounds.Left : tab.Width - HostChrome.Px(2, Dpi);
            var title = PageContent(tab, new Rectangle(left, 0, Math.Max(0, right - left), tab.Height));
            // Use the caption's optical adjustment for the menu font's extra leading above the ink.
            int lineHeight = (int)Math.Ceiling(e.TextFont.GetHeight(e.Graphics));
            title.Height -= Math.Min(2 * HostChrome.Px(1, Dpi), Math.Max(0, title.Height - lineHeight));
            e.TextRectangle = title;
            e.TextFormat = (e.TextFormat & TextFormatFlags.RightToLeft) | TextFormatFlags.SingleLine |
                TextFormatFlags.VerticalCenter | (e.ToolStrip is ToolStripDropDown ? TextFormatFlags.Left : TextFormatFlags.HorizontalCenter) |
                TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix;
        }
        base.OnRenderItemText(e);
        DrawFocus(e, e.TextColor);
    }
    private void DrawFocus(ToolStripItemRenderEventArgs e, Color color)
    {
        if (e.ToolStrip is PageStrip && e.ToolStrip.ContainsFocus && e.Item.Selected)
        {
            int inset = HostChrome.Px(3, Dpi);
            var list = e.Item as GroupListButton;
            int width = list == null ? e.Item.Width : list.IconWidth;
            using (var pen = new Pen(color) { DashStyle = DashStyle.Dot })
                e.Graphics.DrawRectangle(pen, e.Item.Width - width + inset, inset, Math.Max(1, width - 2 * inset - 1), Math.Max(1, e.Item.Height - 2 * inset - 1));
        }
    }
    protected override void OnRenderLabelBackground(ToolStripItemRenderEventArgs e)
    {
        var strip = e.ToolStrip as PageStrip;
        if (strip != null && strip.IsToolsSpacer(e.Item) && e.Item.Bounds != strip.MenuTabBounds) PaintTab(e, null);
        else base.OnRenderLabelBackground(e);
    }
    protected override void OnRenderButtonBackground(ToolStripItemRenderEventArgs e)
    {
        var collapse = e.Item as GroupCollapseButton;
        if (collapse != null)
        {
            var strip = (PageStrip)e.ToolStrip;
            Color previewFace = PaintCollapsePreview(e.Graphics, collapse, 0, strip.AtBottom);
            var body = PageContent(collapse, new Rectangle(Point.Empty, collapse.Size));
            PaintGroupGlyph(e.Graphics, body, GroupGlyph.Collapse, contrast ? Ink : NotebookInk(previewFace), previewFace, collapse.Selected);
            DrawFocus(e, TextColor(collapse));
            return;
        }
        var tool = e.Item as ToolButton;
        if (tool != null)
        {
            if (e.ToolStrip is PageStrip) PaintTab(e, null);
            else PaintCommand(e);
            DrawToolIcon(e, tool.Icon);
            return;
        }
        var tab = e.Item as PageTabButton;
        if (tab == null) { PaintCommand(e); return; }
        PaintTab(e, tab);
        Color ink = TextColor(tab), face = Background(tab);
        PaintPinGlyph(e.Graphics, PageContent(tab, tab.PinBounds), ink, face, tab.Pinned, tab.HoverAction == TabAction.Pin);
        PaintBookmarkGlyph(e.Graphics, PageContent(tab, tab.BookmarkBounds), ink, face, tab.Bookmarked, tab.HoverAction == TabAction.Bookmark);
        if (tab.ShowsClose)
            PaintCloseGlyph(e.Graphics, PageContent(tab, tab.CloseBounds),
                tab.CanClose ? ink : contrast ? SystemColors.GrayText : Blend(face, ink, 45), face, tab.HoverAction == TabAction.Close);
    }
    private static void DrawPin(Graphics g, Color ink, bool pinned, float stroke = 1.25f)
    {
        if (!pinned) g.RotateTransform(32);
        using (var pen = new Pen(ink, stroke) { LineJoin = LineJoin.Round, EndCap = LineCap.Round })
        using (var fill = new SolidBrush(ink))
        {
            var head = new[] { new PointF(-3.4f,-5.6f), new PointF(3.4f,-5.6f),
                new PointF(2.1f,-3.5f), new PointF(2.1f,-.8f), new PointF(4.3f,1.6f),
                new PointF(-4.3f,1.6f), new PointF(-2.1f,-.8f), new PointF(-2.1f,-3.5f) };
            if (pinned) g.FillPolygon(fill, head);
            g.DrawPolygon(pen, head);
            g.DrawLine(pen, 0, 1.6f, 0, 6.2f);
        }
    }
    internal void PaintPinGlyph(Graphics g, Rectangle box, Color ink, Color face, bool active, bool hovered)
    {
        PaintPageAction(g, box, ink, face, TabAction.Pin, active, hovered);
    }
    internal void PaintBookmarkGlyph(Graphics g, Rectangle box, Color ink, Color face, bool active, bool hovered)
    {
        PaintPageAction(g, box, ink, face, TabAction.Bookmark, active, hovered);
    }
    // The picker tools, section cells and tabs can have different brightnesses
    // in the same window. Use the fourth accent pair for bookmarks, choosing
    // the variant for the actual face and retaining its hue on similar colors.
    private Color BookmarkInk(Color face)
    {
        if (!UsesCustomColors) return Artwork.WordmarkInk(face);
        double background = Luminance(face);
        bool onDark = background <= .179;
        Color accent = Artwork.Accent(3, onDark);
        Color limit = onDark ? Color.White : Color.Black;
        background += .05;
        for (int shift = 0; shift < 100; shift += 10)
        {
            Color mark = Blend(accent, limit, shift);
            double foreground = Luminance(mark) + .05;
            if (onDark ? foreground >= 3.5 * background : background >= 3.5 * foreground) return mark;
        }
        return limit;
    }
    private void PaintPageAction(Graphics g, Rectangle box, Color ink, Color face, TabAction action, bool active, bool hovered)
    {
        float diameter = Math.Min(HostChrome.Px(13, Dpi), Math.Min(box.Width, box.Height) - 2);
        if (diameter <= 0) return;
        var saved = g.Save();
        try
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TranslateTransform(box.Left + (box.Width - 1) / 2f, box.Top + (box.Height - 1) / 2f);
            if (hovered)
            {
                float extent = Math.Min(HostChrome.Px(16, Dpi), Math.Min(box.Width, box.Height));
                face = contrast ? SystemColors.Highlight : Blend(face, ink, 18);
                using (var fill = new SolidBrush(face))
                    g.FillEllipse(fill, -extent / 2, -extent / 2, extent, extent);
                if (contrast) ink = SystemColors.HighlightText;
            }
            float scale = diameter / 13f;
            g.ScaleTransform(scale, scale);
            if (action == TabAction.Pin) DrawPin(g, ink, active);
            else
            {
                var points = StarPoints(0, 0, 5.25f);
                if (active)
                {
                    if (!contrast) ink = BookmarkInk(face);
                    using (var fill = new SolidBrush(ink)) g.FillPolygon(fill, points);
                }
                using (var pen = new Pen(ink, 1.2f) { LineJoin = LineJoin.Round }) g.DrawPolygon(pen, points);
            }
        }
        finally { g.Restore(saved); }
    }
    internal void PaintCloseGlyph(Graphics g, Rectangle box, Color ink, Color background, bool hovered, bool removeBookmark = false)
    {
        float cx = box.Left + (box.Width - 1) / 2f, cy = box.Top + (box.Height - 1) / 2f;
        var saved = g.Save();
        try
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            if (hovered)
            {
                int radius = HostChrome.Px(8, Dpi);
                background = contrast ? SystemColors.Highlight : Blend(background, ink, 18);
                using (var fill = new SolidBrush(background))
                    g.FillEllipse(fill, cx - radius, cy - radius, 2 * radius, 2 * radius);
                if (contrast) ink = SystemColors.HighlightText;
            }
            if (removeBookmark && !contrast) ink = BookmarkInk(background);
            float arm = 3.25f * Dpi / 96f;
            using (var pen = new Pen(ink, 1.4f * Dpi / 96f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
            {
                g.DrawLine(pen, cx - arm, cy - arm, cx + arm, cy + arm);
                g.DrawLine(pen, cx - arm, cy + arm, cx + arm, cy - arm);
            }
        }
        finally { g.Restore(saved); }
    }
    internal Color MarkerFor(PageTabButton tab)
    {
        if (contrast) return Highlighted(tab) ? SystemColors.HighlightText : Ink;
        return SectionFill(tab.SectionColor, tab.SectionName);
    }
    private void PaintTab(ToolStripItemRenderEventArgs e, PageTabButton page)
    {
        int w = e.Item.Width, h = e.Item.Height;
        var state = e.Graphics.Save();
        try
        {
            var strip = e.Item.Owner as PageStrip;
            bool sharedTools = page == null && strip != null && strip.IsToolsTabItem(e.Item);
            if (sharedTools)
            {
                // The tools share an outline while retaining individual hit targets.
                Rectangle both = strip.MenuTabBounds;
                e.Graphics.SetClip(new Rectangle(Point.Empty, e.Item.Size), CombineMode.Intersect);
                e.Graphics.TranslateTransform(both.Left - e.Item.Bounds.Left, 0);
                w = both.Width;
            }
            bool bottom = strip != null && strip.AtBottom;
            if (page != null && strip != null && page.Group != null)
            {
                var collapse = page.Group.CollapseButton;
                if (collapse != null && collapse.Available && collapse.Front == page)
                    PaintCollapsePreview(e.Graphics, collapse, -collapse.Width, bottom);
                var list = page.Group.ListButton;
                if (list != null && list.FrontTab == page && list.Available && list.Bounds.Left == page.Bounds.Right)
                    PaintListTab(e.Graphics, list, w, bottom);
            }
            Color face = Background(e.Item);
            PaintTabFace(e.Graphics, w, h, bottom, true, face, sharedTools ? RestingPageFill : page != null ? face : Color.Empty, page);
            if (sharedTools)
                PaintStripe(e.Graphics, w, h, bottom, strip.ToolsStripeColor);
            if (page != null) PaintStripe(e.Graphics, w, h, bottom, MarkerFor(page));
        }
        finally { e.Graphics.Restore(state); }
    }
    private void PaintTabFace(Graphics g, int width, int height, bool bottom, bool roundLeft, Color face, Color borderBase, PageTabButton page, bool roundRight = true)
    {
        int radius = CornerRadius(Dpi);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        using (var shape = TabOutline(width, height, radius, bottom, roundLeft, roundRight))
        using (var fill = new SolidBrush(face))
        {
            if (shape.PointCount == 0) return;
            if (!borderBase.IsEmpty && !contrast)
            {
                int edge = HostChrome.Px(1, Dpi);
                g.PixelOffsetMode = PixelOffsetMode.Half;
                using (var border = new SolidBrush(Blend(borderBase, Color.Black, 25))) g.FillPath(border, shape);
                var saved = g.Save();
                g.TranslateTransform(edge, edge);
                using (var body = TabOutline(width - 2 * edge, height - 2 * edge, radius - edge, bottom, roundLeft, roundRight))
                {
                    g.FillPath(fill, body);
                    if (!SuppressDecorations && page != null && page.BookmarkPattern != GroupPattern.None)
                    {
                        g.SetClip(body, CombineMode.Intersect);
                        GroupPatternArt.Paint(g, new Rectangle(0, 0, width - 2 * edge, height - 2 * edge), Point.Empty, Dpi,
                            page.BookmarkPattern, face, page.BookmarkPatternAnimated ? PatternFrame : 0);
                    }
                }
                g.Restore(saved);
            }
            else g.FillPath(fill, shape);
            if (contrast)
                using (var border = new Pen(Ink) { Alignment = PenAlignment.Inset }) g.DrawPath(border, shape);
        }
    }
    // Each control paints its own slice of the same underlying preview, including the
    // few pixels visible through the front page's rounded corner at the shared seam.
    private Color PaintPreviewFace(Graphics g, PageTabButton page, int width, int height, bool bottom, bool leading)
    {
        Color face = PageFill(page.GroupSectionColor, page.SectionName, false, false, false);
        PaintTabFace(g, width, height, bottom, leading, face, face, page, !leading);
        PaintStripe(g, width, height, bottom, contrast ? Ink : SectionFill(page.GroupSectionColor, page.SectionName));
        return face;
    }
    private Color PaintCollapsePreview(Graphics g, GroupCollapseButton button, int left, bool bottom)
    {
        var saved = g.Save();
        try
        {
            g.TranslateTransform(left, 0);
            return PaintPreviewFace(g, button.Preview, button.Width + CornerRadius(Dpi), button.Height, bottom, true);
        }
        finally { g.Restore(saved); }
    }
    private void PaintListTab(Graphics g, GroupListButton list, int seam, bool bottom)
    {
        // Draw back to front so each curved corner reveals the tab immediately behind it.
        // The page and list items each paint the slice inside their own mouse target.
        int overlap = list.FrontTab == null ? 0 : CornerRadius(Dpi);
        int width = list.IconWidth + overlap;
        int back = seam == 0 ? list.Previews.Length : 0;
        for (int i = back; i >= 0; i--)
        {
            var page = i < list.Previews.Length ? list.Previews[i] : null;
            var saved = g.Save();
            g.TranslateTransform(seam + i * list.IconWidth - overlap, 0);
            if (page != null) PaintPreviewFace(g, page, width, list.Height, bottom, false);
            else
            {
                Color face = Background(list);
                PaintTabFace(g, width, list.Height, bottom, false, face, face, null);
            }
            g.Restore(saved);
        }
    }
    private int StripeHeight { get { return HostChrome.Px(3, Dpi); } }

    // Only the painted content is inset. Action hit targets extend across the full tab height.
    internal Rectangle PageContent(ToolStripItem item, Rectangle box)
    {
        int stripe = Math.Min(box.Height, StripeHeight);
        int edge = Math.Min(box.Height - stripe, contrast ? 1 : HostChrome.Px(1, Dpi));
        var strip = item.Owner as PageStrip;
        int top = box.Top + (strip != null && strip.AtBottom ? edge : stripe);
        return new Rectangle(box.Left, top, box.Width, box.Height - stripe - edge);
    }

    private void PaintStripe(Graphics g, int width, int height, bool bottom, Color color)
    {
        g.SmoothingMode = SmoothingMode.None;
        int stripe = StripeHeight;
        using (var marker = new SolidBrush(color))
            g.FillRectangle(marker, 0, bottom ? height - stripe : 0, width, stripe);
    }
    private void PaintCommand(ToolStripItemRenderEventArgs e)
    {
        if (Highlighted(e.Item))
            using (var brush = new SolidBrush(e.Item.Pressed ? Active : Hover))
                e.Graphics.FillRectangle(brush, 0, 0, e.Item.Width, e.Item.Height);
    }
    protected override void OnRenderMenuItemBackground(ToolStripItemRenderEventArgs e) { PaintCommand(e); }
    protected override void OnRenderDropDownButtonBackground(ToolStripItemRenderEventArgs e)
    {
        if (!(e.Item is StripMenuButton)) { PaintCommand(e); return; }
        var strip = e.ToolStrip as PageStrip;
        var list = e.Item as GroupListButton;
        if (list != null)
        {
            PaintListTab(e.Graphics, list, 0, strip != null && strip.AtBottom);
            var arrow = PageContent(list, list.ExpandBounds);
            if (!arrow.IsEmpty)
            {
                var preview = list.Previews[list.Previews.Length - 1];
                var face = PageFill(preview.GroupSectionColor, preview.SectionName, false, false, false);
                PaintGroupGlyph(e.Graphics, arrow, GroupGlyph.Expand, contrast ? Ink : NotebookInk(face), face, list.ExpandHovered);
            }
            DrawToolIcon(e, ToolIcon.GroupList);
            return;
        }
        PaintTab(e, null);
        if (strip != null && e.Item == strip.MoreTabs) return;
        if (e.Item.Name == WorkingSet.PagePickerToolId)
        {
            var face = PageContent(e.Item, new Rectangle(Point.Empty, e.Item.Size));
            var ink = TextColor(e.Item);
            PaintPickerButton(e.Graphics, face, GlyphSize(Dpi), Background(e.Item), ink, e.Item.Enabled);
            DrawFocus(e, ink);
            return;
        }
        if (!(e.Item is BookmarkButton)) { DrawToolIcon(e, ToolIcon.Settings); return; }
        var content = PageContent(e.Item, new Rectangle(Point.Empty, e.Item.Size));
        int size = Math.Min(MenuEmblemSize, Math.Min(content.Width, content.Height));
        Artwork.DrawIcon(e.Graphics, new Rectangle(content.Left + (content.Width - size) / 2, content.Top + (content.Height - size) / 2, size, size));
        DrawFocus(e, TextColor(e.Item));
    }

    private static PointF[] StarPoints(float cx, float cy, float radius)
    {
        var points = new PointF[10];
        for (int i = 0; i < points.Length; i++)
        {
            double angle = (i * Math.PI / 5) - Math.PI / 2;
            float r = i % 2 == 0 ? radius : radius * 0.46f;
            points[i] = new PointF(cx + r * (float)Math.Cos(angle), cy + r * (float)Math.Sin(angle));
        }
        return points;
    }
    // With PixelOffsetMode.Half a device pixel is centered at n + 0.5. Snap the
    // stroke centers so both edges of every horizontal and vertical land on pixel boundaries.
    private struct IconGrid
    {
        internal readonly int Stroke;
        internal readonly float Scale;
        internal IconGrid(int size)
        {
            Scale = size / 16f;
            Stroke = Math.Max(1, (int)Math.Round(1.5f * Scale));
        }
        private float Snap(int value)
        {
            float phase = (Stroke & 1) * 0.5f;
            return (float)Math.Floor(value * Scale - phase + 0.5f) + phase;
        }
        internal PointF At(int x, int y) { return new PointF(Snap(x), Snap(y)); }
    }

    private static void PaintArrow(Graphics g, Pen pen, IconGrid grid, int size, bool right)
    {
        if (right) { g.TranslateTransform(size, 0); g.ScaleTransform(-1, 1); }
        g.DrawLine(pen, grid.At(2, 8), grid.At(14, 8));
        g.DrawLines(pen, new[] { grid.At(8, 2), grid.At(2, 8), grid.At(8, 14) });
    }

    internal void PaintGroupGlyph(Graphics g, Rectangle bounds, GroupGlyph glyph, Color ink, Color face, bool hovered)
    {
        int size = Math.Min(GlyphSize(Dpi), Math.Min(bounds.Width, bounds.Height));
        if (size <= 0) return;
        if (glyph == GroupGlyph.Close)
        {
            PaintCloseGlyph(g, bounds, ink, face, hovered);
            return;
        }
        var saved = g.Save();
        try
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.Half;
            if (hovered)
            {
                int diameter = Math.Min(HostChrome.Px(17, Dpi), Math.Min(bounds.Width, bounds.Height));
                using (var brush = new SolidBrush(contrast ? SystemColors.Highlight : Blend(face, ink, 18)))
                    g.FillEllipse(brush, bounds.Left + (bounds.Width - diameter) / 2,
                        bounds.Top + (bounds.Height - diameter) / 2, diameter, diameter);
                if (contrast) ink = SystemColors.HighlightText;
            }
            g.TranslateTransform(bounds.Left + (bounds.Width - size) / 2, bounds.Top + (bounds.Height - size) / 2);
            var grid = new IconGrid(size);
            if (glyph == GroupGlyph.Pin || glyph == GroupGlyph.Pinned)
            {
                // Use the same visible span as Separate, from its arrow tip to its bottom edge.
                PointF topLeft = grid.At(2, 2), bottomRight = grid.At(14, 13);
                float scale = (bottomRight.Y - topLeft.Y) / 11.8f; // Pin path runs from -5.6 to 6.2.
                if (scale <= 0) return;
                g.TranslateTransform((topLeft.X + bottomRight.X) / 2, (topLeft.Y + bottomRight.Y) / 2);
                g.ScaleTransform(scale, scale);
                // Center the silhouette of the upright or tilted pin on the group glyph.
                if (glyph == GroupGlyph.Pinned) g.TranslateTransform(0, -0.3f);
                else g.TranslateTransform(-0.67f, 0.65f);
                DrawPin(g, ink, glyph == GroupGlyph.Pinned, grid.Stroke / scale);
                return;
            }
            using (var pen = new Pen(ink, grid.Stroke) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
            {
                if (glyph == GroupGlyph.Separate)
                {
                    // A tab with a diagonal arrow lifting out of its open corner.
                    g.DrawLines(pen, new[] { grid.At(7, 4), grid.At(2, 4), grid.At(2, 12),
                        grid.At(3, 13), grid.At(11, 13), grid.At(12, 12), grid.At(12, 9) });
                    g.DrawLine(pen, grid.At(7, 9), grid.At(14, 2));
                    g.DrawLines(pen, new[] { grid.At(9, 2), grid.At(14, 2), grid.At(14, 7) });
                }
                else PaintArrow(g, pen, grid, size, glyph == GroupGlyph.Expand);
            }
        }
        finally { g.Restore(saved); }
    }

    internal void PaintPickerButton(Graphics g, Rectangle bounds, int size, Color surface, Color ink, bool enabled)
    {
        size = Math.Min(size, Math.Min(bounds.Width, bounds.Height));
        if (size <= 0) return;
        int width = (int)Math.Round(size * 18 / 20.0);
        var cover = HighContrast || !enabled ? ink : Artwork.WordmarkInk(surface);
        PaintNotebook(g, bounds.Left + (bounds.Width - width) / 2, bounds.Top + (bounds.Height - size) / 2,
            size, cover, ink, surface);
    }

    internal void PaintNotebook(Graphics g, int left, int top, int height, Color cover, Color ink, Color background)
    {
        var saved = g.Save();
        try
        {
            g.TranslateTransform(left, top);
            g.ScaleTransform(height / 20f, height / 20f);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var path = new GraphicsPath())
            using (var brush = new SolidBrush(cover))
            {
                path.AddArc(0, 0, 4, 4, 180, 90);
                path.AddArc(11, 0, 4, 4, 270, 90);
                path.AddArc(11, 16, 4, 4, 0, 90);
                path.AddArc(0, 16, 4, 4, 90, 90);
                path.CloseFigure();
                g.FillPath(brush, path);
                if (Math.Abs(cover.GetBrightness() - background.GetBrightness()) < .15f)
                    using (var pen = new Pen(ink)) g.DrawPath(pen, path);
                using (var detail = new SolidBrush(HighContrast ? background : NotebookInk(cover)))
                    g.FillRectangle(detail, 4, 4, 7, 2);
                for (int y = 5; y <= 13; y += 4) g.FillRectangle(brush, 16, y, 2, 3);
            }
        }
        finally { g.Restore(saved); }
    }

    private void DrawToolIcon(ToolStripItemRenderEventArgs e, ToolIcon icon)
    {
        var bounds = new Rectangle(Point.Empty, e.Item.Size);
        var list = e.Item as GroupListButton;
        if (list != null) bounds = new Rectangle(list.Width - list.IconWidth, 0, list.IconWidth, list.Height);
        var strip = e.ToolStrip as PageStrip;
        if (icon == ToolIcon.Settings && strip != null && e.Item.Bounds.Left == strip.MenuTabBounds.Left)
        {
            bounds.X = Math.Max(0, strip.LeadingToolInset - HostChrome.Px(1, Dpi));
            bounds.Width = Math.Min(HostChrome.Px(16, Dpi), e.Item.Width);
        }
        var ink = TextColor(e.Item);
        if (strip != null && list == null) bounds = PageContent(e.Item, bounds);
        var owner = e.Item.Owner as PageStrip;
        PaintToolIcon(e.Graphics, bounds, icon, ink, strip != null && list == null, owner != null && owner.AtBottom);
        DrawFocus(e, ink);
    }

    internal void PaintToolIcon(Graphics g, Rectangle bounds, ToolIcon icon, Color ink, bool compact = false, bool bottom = false)
    {
        int nominal = compact && icon == ToolIcon.Bookmarks ? MenuEmblemSize : compact ? GlyphSize(Dpi) : HostChrome.Px(16, Dpi);
        int size = Math.Min(nominal, Math.Min(bounds.Width, bounds.Height));
        if (size < 1) return;
        if (icon == ToolIcon.Bookmarks)
        {
            Artwork.DrawIcon(g, new Rectangle(bounds.Left + (bounds.Width - size) / 2,
                bounds.Top + (bounds.Height - size) / 2, size, size));
            return;
        }
        var state = g.Save();
        try
        {
            g.TranslateTransform(bounds.Left + (bounds.Width - size) / 2, bounds.Top + (bounds.Height - size) / 2);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.Half;
            var grid = new IconGrid(size);
            using (var pen = new Pen(ink, grid.Stroke) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
            {
                switch (icon)
                {
                    case ToolIcon.SyncNotebook:
                        g.DrawArc(pen, size * .16f, size * .16f, size * .68f, size * .68f, 198, 137);
                        g.DrawLines(pen, new[] { grid.At(13, 2), grid.At(13, 6), grid.At(9, 6) });
                        g.DrawArc(pen, size * .16f, size * .16f, size * .68f, size * .68f, 18, 137);
                        g.DrawLines(pen, new[] { grid.At(3, 14), grid.At(3, 10), grid.At(7, 10) });
                        break;
                    case ToolIcon.Killswitch:
                        g.DrawArc(pen, grid.At(2, 2).X, grid.At(2, 2).Y, grid.At(12, 0).X - grid.At(0, 0).X, grid.At(0, 12).Y - grid.At(0, 0).Y, -55, 290);
                        g.DrawLine(pen, grid.At(8, 1), grid.At(8, 8));
                        if (SuppressDecorations) g.DrawLine(pen, grid.At(5, 10), grid.At(11, 10));
                        break;
                    case ToolIcon.Dock:
                        int tip = bottom ? 2 : 14, arms = bottom ? 7 : 9;
                        g.DrawLine(pen, grid.At(8, 2), grid.At(8, 14));
                        g.DrawLines(pen, new[] { grid.At(3, arms), grid.At(8, tip), grid.At(13, arms) });
                        break;
#if MORETABS_DEVELOPMENT
                    case ToolIcon.ExitPrototype:
                        g.ScaleTransform(grid.Scale, grid.Scale);
                        using (var body = new SolidBrush(ink)) g.FillEllipse(body, 1, 5, 10.5f, 10.5f);
                        pen.Width = 1.5f;
                        g.DrawLine(pen, 8, 5.5f, 9.5f, 3.5f);
                        g.DrawBezier(pen, 9.5f, 4, 10, 0, 12.5f, 6, 13, 2.5f);
                        g.DrawLine(pen, 14, 1.8f, 15, .8f);
                        break;
#endif
                    case ToolIcon.Floatie:
                        g.ScaleTransform(grid.Scale, grid.Scale);
                        var ring = new RectangleF(2.5f, 2.5f, 11, 11);
                        pen.Width = 1.45f;
                        g.DrawEllipse(pen, ring);
                        pen.Width = 3.4f;
                        for (int angle = 20; angle < 360; angle += 90) g.DrawArc(pen, ring, angle, 50);
                        break;
                    case ToolIcon.GroupList:
                        g.ScaleTransform(grid.Scale, grid.Scale);
                        pen.Width = 1.1f;
                        for (int y = 4; y <= 12; y += 4)
                        {
                            g.DrawLine(pen, 2, y, 3, y);
                            g.DrawLine(pen, 6, y, 14, y);
                        }
                        break;
                    case ToolIcon.Back:
                    case ToolIcon.Forward:
                        PaintArrow(g, pen, grid, size, icon == ToolIcon.Forward);
                        break;
                    case ToolIcon.Home:
                        g.DrawLines(pen, new[] { grid.At(1, 8), grid.At(8, 2), grid.At(15, 8) });
                        g.DrawLines(pen, new[] { grid.At(3, 7), grid.At(3, 14), grid.At(6, 14), grid.At(6, 10),
                            grid.At(10, 10), grid.At(10, 14), grid.At(13, 14), grid.At(13, 7) });
                        break;
                    case ToolIcon.NewNote:
                        g.DrawLines(pen, new[] { grid.At(8, 2), grid.At(10, 2), grid.At(14, 6),
                            grid.At(14, 14), grid.At(4, 14), grid.At(4, 10) });
                        g.DrawLines(pen, new[] { grid.At(10, 2), grid.At(10, 6), grid.At(14, 6) });
                        g.DrawLine(pen, grid.At(1, 5), grid.At(7, 5));
                        g.DrawLine(pen, grid.At(4, 2), grid.At(4, 8));
                        break;
                    case ToolIcon.Settings:
                        g.ScaleTransform(grid.Scale, grid.Scale);
                        using (var gear = new GraphicsPath(FillMode.Alternate))
                        using (var fill = new SolidBrush(ink))
                        {
                            gear.AddPolygon(GearOutline);
                            gear.AddEllipse(4.75f, 4.75f, 6.5f, 6.5f);
                            g.FillPath(fill, gear);
                        }
                        break;
                }
            }
        }
        finally { g.Restore(state); }
    }
    private static readonly PointF[] GearOutline = MakeGearOutline();
    private static PointF[] MakeGearOutline()
    {
        var points = new PointF[32];
        // Two outer and two inner corners per tooth, with a flat tip on each cardinal axis.
        double[] offsets = { -6, 6, 11, 34 };
        for (int i = 0; i < points.Length; i++)
        {
            double angle = (45 * (i / 4) + offsets[i % 4]) * Math.PI / 180;
            double radius = i % 4 < 2 ? 7 : 5.6;
            points[i] = new PointF(8 + (float)(radius * Math.Cos(angle)), 8 + (float)(radius * Math.Sin(angle)));
        }
        return points;
    }
    protected override void OnRenderOverflowButtonBackground(ToolStripItemRenderEventArgs e)
    {
        PaintCommand(e);
        var strip = e.ToolStrip as PageStrip;
        DrawArrow(new ToolStripArrowRenderEventArgs(e.Graphics, e.Item, new Rectangle(Point.Empty, e.Item.Size),
            TextColor(e.Item), strip != null && strip.AtBottom ? ArrowDirection.Up : ArrowDirection.Down));
    }
    protected override void OnRenderSeparator(ToolStripSeparatorRenderEventArgs e)
    {
        using (var pen = new Pen(contrast ? Ink : Active))
        {
            // WinForms reports a vertical separator for Flow layouts, even in a top-to-bottom picker.
            if (e.Vertical && !(e.ToolStrip is HierarchyPickerMenu))
            {
                int inset = HostChrome.Px(7, Dpi);
                e.Graphics.DrawLine(pen, e.Item.Width / 2, inset, e.Item.Width / 2, e.Item.Height - inset - 1);
            }
            else e.Graphics.DrawLine(pen, 2, e.Item.Height / 2, e.Item.Width - 3, e.Item.Height / 2);
        }
    }
}
