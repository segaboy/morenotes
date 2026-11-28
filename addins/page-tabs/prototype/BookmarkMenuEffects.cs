using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

internal sealed partial class PageActionMenu
{
    private Func<BookmarkNotebook, GroupEffect> readBookmarkEffect;
    private Func<BookmarkNotebook, ToolStripMenuItem> createBookmarkEffectMenu;
    private Func<GroupEffect> readTabGroupEffect;
    private BookmarkHeader firstTabHeader;
    private BookmarkScopeItem lastTabItem;
    private Func<bool> motionAllowed;
    private readonly Dictionary<GroupEffect, GroupAnimation> animations = new Dictionary<GroupEffect, GroupAnimation>();
    private Timer effectClock;
    private int effectFrame;
    private BookmarkHeader effectHeaderPressed;
    internal ContextMenuStrip BookmarkEffectPopup { get; private set; }

    internal void ConfigureBookmarkEffects(Func<BookmarkNotebook, GroupEffect> read,
        Func<BookmarkNotebook, ToolStripMenuItem> createMenu, Func<bool> motionAllowed)
    {
        readBookmarkEffect = read;
        createBookmarkEffectMenu = createMenu;
        this.motionAllowed = motionAllowed;
        BookmarkEffectPopup = new ContextMenuStrip { ShowImageMargin = false };
    }

    internal void ConfigureTabGroupEffect(Func<GroupEffect> read, Func<bool> motionAllowed)
    {
        readTabGroupEffect = read;
        this.motionAllowed = motionAllowed;
    }

    internal void UpdateGroupEffectViewport()
    {
        if (readTabGroupEffect == null) return;
        firstTabHeader = null;
        lastTabItem = null;
        foreach (ToolStripItem item in Items)
        {
            var header = item as BookmarkHeader;
            if (header == null) continue;
            if (firstTabHeader == null) firstTabHeader = header;
            lastTabItem = header.GroupLast;
        }
    }

    internal bool ShowBookmarkEffectMenu(BookmarkHeader header, Point clientPoint)
    {
        if (createBookmarkEffectMenu == null || header == null || header.Owner != this ||
            !header.HasScopedPicker || header.Notebook == null) return false;
        if (OpenBookmarkPicker != null) OpenBookmarkPicker.HideDropDown();
        PageStrip.ClearMenu(BookmarkEffectPopup.Items);
        BookmarkEffectPopup.Renderer = Renderer;
        BookmarkEffectPopup.OwnerItem = header;
        var apply = createBookmarkEffectMenu(header.Notebook);
        BookmarkEffectPopup.Items.Add(apply);
        BookmarkEffectPopup.Show(PointToScreen(clientPoint));
        return true;
    }

    protected override void OnItemRemoved(ToolStripItemEventArgs e)
    {
        if (BookmarkEffectPopup != null && BookmarkEffectPopup.OwnerItem == e.Item)
        {
            if (BookmarkEffectPopup.Visible) BookmarkEffectPopup.Close();
            BookmarkEffectPopup.OwnerItem = null;
        }
        base.OnItemRemoved(e);
    }

    // Each item is painted by WinForms in its own coordinates. Sample exactly the
    // same notebook-space texture behind the header and each colored section cell,
    // including when the header has scrolled out of view.
    internal void PaintBookmarkEffect(Graphics g, BookmarkScopeItem item, Rectangle area, uint dpi)
    {
        if (motionAllowed == null || item.GroupHeader == null ||
            area.Width <= 0 || area.Height <= 0 || ((TabRenderer)Renderer).HighContrast) return;
        bool tabList = readTabGroupEffect != null;
        var header = tabList ? firstTabHeader : item.GroupHeader;
        var last = tabList ? lastTabItem : item.GroupLast;
        if (header == null || last == null) return;
        var kind = tabList ? readTabGroupEffect() : readBookmarkEffect(header.Notebook);
        if (kind == GroupEffect.None) return;
        GroupAnimation artwork;
        if (!animations.TryGetValue(kind, out artwork))
            animations.Add(kind, artwork = new GroupAnimation(kind));
        var first = PageMenuRow.FaceBounds(header, dpi);
        var origin = new Point(header.Bounds.Left + first.Left, header.Bounds.Top + first.Top);
        int height = last.Bounds.Top + PageMenuRow.FaceBounds(last, dpi).Bottom - origin.Y;
        origin.Offset(-item.Bounds.Left, -item.Bounds.Top);
        bool moving = motionAllowed();
        artwork.Frame = moving ? effectFrame : 0;
        artwork.Paint(g, area, origin, height, dpi, true);
        if (moving && Visible)
        {
            if (effectClock == null)
            {
                effectClock = new Timer { Interval = 80 };
                effectClock.Tick += AdvanceEffects;
            }
            effectClock.Start();
        }
    }

    private void AdvanceEffects(object sender, EventArgs e)
    {
        bool moving = Visible && !((TabRenderer)Renderer).HighContrast && motionAllowed();
        bool any = false;
        if (Visible)
        {
            effectFrame = moving ? (effectFrame + 1) % GroupAnimation.FrameCount : 0;
            BookmarkHeader previous = null;
            bool tabList = readTabGroupEffect != null;
            bool animated = tabList && readTabGroupEffect() != GroupEffect.None;
            foreach (ToolStripItem item in DisplayedItems)
            {
                var scope = item as BookmarkScopeItem;
                if (scope == null || scope.GroupHeader == null || !item.Bounds.IntersectsWith(DisplayRectangle)) continue;
                if (!tabList && previous != scope.GroupHeader)
                {
                    previous = scope.GroupHeader;
                    animated = readBookmarkEffect(previous.Notebook) != GroupEffect.None;
                }
                if (!animated) continue;
                any = true;
                Invalidate(item.Bounds);
            }
        }
        if (!moving || !any) effectClock.Stop();
    }

    protected override void OnClosed(ToolStripDropDownClosedEventArgs e)
    {
        if (effectClock != null) effectClock.Stop();
        effectFrame = 0;
        effectHeaderPressed = null;
        if (BookmarkEffectPopup != null)
        {
            BookmarkEffectPopup.Close();
            BookmarkEffectPopup.OwnerItem = null;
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
            if (BookmarkEffectPopup != null) { BookmarkEffectPopup.Dispose(); BookmarkEffectPopup = null; }
            ClearAnimations();
        }
        base.Dispose(disposing);
    }
}

// An ordinary command dismisses the entire native menu chain. Keep the notebook
// list active and dismiss only the context menu and its choices.
internal sealed class BookmarkEffectChoices : ToolStripDropDownMenu
{
    protected override void OnItemClicked(ToolStripItemClickedEventArgs e)
    {
        var popup = OwnerItem == null ? null : OwnerItem.Owner as ContextMenuStrip;
        Close();
        if (popup != null) popup.Close();
        // ToolStrip dispatches the choice's own Click after this notification.
    }
}
