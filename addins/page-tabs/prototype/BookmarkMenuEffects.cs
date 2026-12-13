using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

internal sealed partial class PageActionMenu
{
    private Func<BookmarkNotebook, ArtChoice<GroupEffect>> readBookmarkEffect;
    private Func<BookmarkNotebook, ArtChoice<GroupPattern>> readBookmarkPattern;
    private Func<BookmarkNotebook, bool> bookmarkPatternAnimated;
    private Action<ToolStripItemCollection, BookmarkNotebook> createBookmarkCommands;
    private Func<ArtChoice<GroupEffect>> readTabGroupEffect;
    private Func<ArtChoice<GroupPattern>> readTabGroupPattern;
    private Func<bool> tabPatternAnimated;
    internal BookmarkHeader FirstHeader { get; private set; }
    internal BookmarkScopeItem LastRow { get; private set; }
    private Func<bool> motionAllowed;
    private readonly Dictionary<ArtChoice<GroupEffect>, GroupAnimation> animations = new Dictionary<ArtChoice<GroupEffect>, GroupAnimation>();
    private Timer effectClock;
    private int effectFrame, patternFrame;
    private PickerCorners corners;
    internal ContextMenuStrip BookmarkContextMenu { get; private set; }
    internal bool IsBookmarksMenu { get { return BookmarkContextMenu != null; } }

    internal void ConfigureBookmarkStyles(Func<BookmarkNotebook, ArtChoice<GroupEffect>> read, Func<BookmarkNotebook, ArtChoice<GroupPattern>> pattern, Func<BookmarkNotebook, bool> animated,
        Action<ToolStripItemCollection, BookmarkNotebook> createMenu, Func<bool> motionAllowed)
    {
        readBookmarkEffect = read;
        readBookmarkPattern = pattern;
        bookmarkPatternAnimated = animated;
        createBookmarkCommands = createMenu;
        this.motionAllowed = motionAllowed;
        BookmarkContextMenu = new ContextMenuStrip { ShowImageMargin = false };
        corners = new PickerCorners(this, base.WndProc);
    }

    protected override void WndProc(ref Message m)
    {
        if (corners == null) base.WndProc(ref m);
        else corners.ProcessMenuMessage(ref m);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        if (corners != null) corners.PaintFallback(e.Graphics);
    }

    internal void ConfigureTabGroupStyles(Func<ArtChoice<GroupEffect>> read, Func<ArtChoice<GroupPattern>> pattern, Func<bool> animated, Func<bool> motionAllowed)
    {
        readTabGroupEffect = read;
        readTabGroupPattern = pattern;
        tabPatternAnimated = animated;
        this.motionAllowed = motionAllowed;
    }

    internal void UpdateGroupViewport()
    {
        FirstHeader = null;
        LastRow = null;
        foreach (ToolStripItem item in Items)
        {
            var header = item as BookmarkHeader;
            if (header == null || !header.Available) continue;
            if (FirstHeader == null) FirstHeader = header;
            LastRow = header.GroupLast;
        }
    }

    internal bool ShowBookmarkHeadingCommands(BookmarkHeader header, Point clientPoint)
    {
        return header != null && header.Notebook != null && createBookmarkCommands != null &&
            ShowBookmarkCommands(header, clientPoint, items => createBookmarkCommands(items, header.Notebook));
    }

    internal bool ShowBookmarkCommands(BookmarkScopeItem item, Point clientPoint, Action<ToolStripItemCollection> fill)
    {
        if (BookmarkContextMenu == null || item.Owner != this || !item.HasScopedPicker) return false;
        if (OpenBookmarkPicker != null) OpenBookmarkPicker.HideDropDown();
        PageStrip.ClearMenu(BookmarkContextMenu.Items);
        BookmarkContextMenu.Renderer = Renderer;
        BookmarkContextMenu.OwnerItem = item;
        fill(BookmarkContextMenu.Items);
        // The popup is shared with bookmark and tool-placement commands.
        BookmarkContextMenu.ShowImageMargin = false;
        foreach (ToolStripItem command in BookmarkContextMenu.Items)
            if (command is CloudMenuItem) { BookmarkContextMenu.ShowImageMargin = true; break; }
        BookmarkContextMenu.Show(PointToScreen(clientPoint));
        return true;
    }

    protected override void OnItemRemoved(ToolStripItemEventArgs e)
    {
        if (BookmarkContextMenu != null && BookmarkContextMenu.OwnerItem == e.Item)
        {
            if (BookmarkContextMenu.Visible) BookmarkContextMenu.Close();
            BookmarkContextMenu.OwnerItem = null;
        }
        base.OnItemRemoved(e);
    }

    // Each item is painted by WinForms in its own coordinates. Sample exactly the
    // same notebook-space texture behind the header and each colored section cell,
    // including when the header has scrolled out of view.
    internal void PaintGroupDecorations(Graphics g, BookmarkScopeItem item, Rectangle area, uint dpi, Color fill)
    {
        if (motionAllowed == null || item.GroupHeader == null ||
            area.Width <= 0 || area.Height <= 0 || (((TabRenderer)Renderer).HighContrast || ((TabRenderer)Renderer).SuppressDecorations)) return;
        bool tabList = readTabGroupEffect != null;
        var header = tabList ? FirstHeader : item.GroupHeader;
        var last = tabList ? LastRow : item.GroupLast;
        if (header == null || last == null) return;
        var kind = tabList ? readTabGroupEffect() : readBookmarkEffect(header.Notebook);
        var pattern = tabList ? readTabGroupPattern() : readBookmarkPattern(header.Notebook);
        if (kind == GroupEffect.None && pattern == GroupPattern.None) return;
        var first = PageMenuRow.FaceBounds(header, dpi);
        var origin = new Point(header.Bounds.Left + first.Left, header.Bounds.Top + first.Top);
        int height = last.Bounds.Top + PageMenuRow.FaceBounds(last, dpi).Bottom - origin.Y;
        origin.Offset(-item.Bounds.Left, -item.Bounds.Top);
        if (pattern != GroupPattern.None)
        {
            int frame = PatternFrame(tabList ? tabPatternAnimated() : bookmarkPatternAnimated(header.Notebook));
            GroupPatternArt.Paint(g, area, origin, dpi, pattern, fill, frame);
        }
        if (kind == GroupEffect.None) return;
        GroupAnimation artwork;
        if (!animations.TryGetValue(kind, out artwork))
            animations.Add(kind, artwork = new GroupAnimation(kind));
        bool moving = motionAllowed();
        artwork.Frame = moving ? effectFrame : 0;
        artwork.Paint(g, area, origin, height, dpi, true);
        if (moving) StartClock();
    }

    internal int PatternFrame(bool animated)
    {
        if (!animated || motionAllowed == null || !motionAllowed()) return 0;
        StartClock();
        return patternFrame;
    }

    private void StartClock()
    {
        if (!Visible) return;
        if (effectClock == null)
        {
            effectClock = new Timer { Interval = GroupPatternArt.FrameMilliseconds };
            effectClock.Tick += AdvanceEffects;
        }
        if (!effectClock.Enabled) patternFrame = GroupPatternArt.CurrentFrame;
        effectClock.Start();
    }

    private void AdvanceEffects(object sender, EventArgs e)
    {
        bool moving = Visible && !((TabRenderer)Renderer).HighContrast && !((TabRenderer)Renderer).SuppressDecorations && motionAllowed();
        bool any = false;
        if (Visible)
        {
            effectFrame = moving ? (effectFrame + 1) % GroupAnimation.FrameCount : 0;
            patternFrame = moving ? GroupPatternArt.CurrentFrame : 0;
            BookmarkHeader previous = null;
            bool tabList = readTabGroupEffect != null;
            bool animated = tabList && (readTabGroupEffect() != GroupEffect.None ||
                readTabGroupPattern() != GroupPattern.None && tabPatternAnimated());
            foreach (ToolStripItem item in DisplayedItems)
            {
                var scope = item as BookmarkScopeItem;
                if (scope == null || scope.GroupHeader == null || !item.Bounds.IntersectsWith(DisplayRectangle)) continue;
                if (!tabList && previous != scope.GroupHeader)
                {
                    previous = scope.GroupHeader;
                    animated = readBookmarkEffect(previous.Notebook) != GroupEffect.None ||
                        readBookmarkPattern(previous.Notebook) != GroupPattern.None && bookmarkPatternAnimated(previous.Notebook);
                }
                var row = item as PageMenuRow;
                if (!animated && (row == null || !row.BookmarkPatternAnimated || row.BookmarkPattern == GroupPattern.None)) continue;
                any = true;
                Invalidate(item.Bounds);
            }
        }
        if (!moving || !any) effectClock.Stop();
    }

    protected override void OnClosed(ToolStripDropDownClosedEventArgs e)
    {
        if (effectClock != null) effectClock.Stop();
        effectFrame = patternFrame = 0;
        contextItemPressed = null;
        if (BookmarkContextMenu != null)
        {
            BookmarkContextMenu.Close();
            BookmarkContextMenu.OwnerItem = null;
        }
        ClearAnimations();
        base.OnClosed(e);
    }

    private void ClearAnimations()
    {
        foreach (var artwork in animations.Values) artwork.Dispose();
        animations.Clear();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            if (effectClock != null) { effectClock.Dispose(); effectClock = null; }
            if (BookmarkContextMenu != null) { BookmarkContextMenu.Dispose(); BookmarkContextMenu = null; }
            ClearAnimations();
        }
        base.Dispose(disposing);
    }
}

// An ordinary command dismisses the entire native menu chain. Keep the notebook
// list active and dismiss only the context menu and its choices.
internal sealed class BookmarkStyleChoices : ToolStripDropDownMenu
{
    protected override void OnItemClicked(ToolStripItemClickedEventArgs e)
    {
        var popup = OwnerItem == null ? null : OwnerItem.Owner as ContextMenuStrip;
        Close();
        if (popup != null) popup.Close();
        // ToolStrip dispatches the choice's own Click after this notification.
    }
}
