using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;

internal sealed class FloatiePicker : FloatiePageButton
{
    internal readonly HierarchyPickerMenu Choices = new HierarchyPickerMenu { ShowItemToolTips = true };

    internal FloatiePicker(PageStrip strip, IPages pages, Action<SavedPage> keep, ToolStripItem[] footer)
    {
        AccessibleName = "Add Floatie";
        AccessibleRole = AccessibleRole.ButtonDropDown;
        AccessibleDescription = "Add a page or Sticky Note as a Floatie";
        Enabled = pages != null;
        var hierarchy = new HierarchyPicker(pages, keep, null);
        Choices.Items.AddRange(footer);
        Click += delegate {
            var anchor = RectangleToScreen(ClientRectangle);
            Choices.SetAnchor(this, anchor, strip.AtBottom);
            hierarchy.PopulateRoot(Choices, footer.Length);
            Choices.ShowAt(this, anchor, strip.AtBottom);
        };
        VisibleChanged += delegate { if (!Visible && Choices.Visible) Choices.Close(); };
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        if (Palette != null) Palette.PaintToolIcon(e.Graphics, ArtworkBounds, ToolIcon.Floatie, ForeColor, true);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) Choices.Dispose();
        base.Dispose(disposing);
    }
}

internal class FloatiePageButton : CaptionActionButton
{
    internal TabRenderer Palette;
    internal string NoteTitle { get { var page = Tag as SavedPage; return page == null ? AccessibleName : page.BookmarkTitle; } }
    private string cachedEmoji;
    private Size cachedSize;
    private Color cachedInk;
    private Bitmap emojiImage;
    private const float EmojiEmScale = .88f;

    private Rectangle GlyphBounds
    {
        get
        {
            int size = Math.Min(TabRenderer.GlyphSize(Palette == null ? 96u : Palette.Dpi), Math.Min(Width, Height));
            return new Rectangle((Width - size) / 2, (Height - size) / 2, size, size);
        }
    }

    protected Rectangle ArtworkBounds
    {
        get
        {
            var box = GlyphBounds;
            // Segoe UI's color emoji leave more room below the artwork. Match its
            // optical center. The high-contrast text renderer centers its ink lower.
            box.Y += Palette != null && Palette.HighContrast ? 1 : -(int)Math.Round(box.Height * (1 - EmojiEmScale) / 2);
            return box;
        }
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        var page = Tag as SavedPage;
        if (page == null) return;
        if (page.FloatieEmoji != null)
        {
            DrawEmoji(g, page.FloatieEmoji, GlyphBounds);
            return;
        }
        var box = ArtworkBounds;
        if (box.Height <= 0) return;
        float scale = box.Height / 15f;
        var state = g.Save();
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.PixelOffsetMode = PixelOffsetMode.Half;
        g.TranslateTransform(box.Left + box.Width / 2f, box.Top + box.Height / 2f);
        g.ScaleTransform(scale, scale);
        DrawPage(g, page);
        g.Restore(state);
    }

    private void DrawEmoji(Graphics g, string emoji, Rectangle box)
    {
        if (box.Height <= 0) return;
        float emSize = box.Height * EmojiEmScale;
        if (Palette == null || !Palette.HighContrast)
        {
            if (cachedEmoji != emoji || cachedSize != box.Size || cachedInk != ForeColor)
            {
                if (emojiImage != null) emojiImage.Dispose();
                emojiImage = FloatieEmojiArt.RenderColor(emoji, box.Size, emSize, ForeColor);
                cachedEmoji = emoji;
                cachedSize = box.Size;
                cachedInk = ForeColor;
            }
            if (emojiImage != null) { g.DrawImageUnscaled(emojiImage, box.Location); return; }
        }
        using (var font = new Font("Segoe UI Emoji", emSize, FontStyle.Regular, GraphicsUnit.Pixel))
            TextRenderer.DrawText(g, emoji, font, box, ForeColor, TextFormatFlags.NoPadding |
                TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine | TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing && emojiImage != null) { emojiImage.Dispose(); emojiImage = null; }
        base.Dispose(disposing);
    }

    private void DrawPage(Graphics g, SavedPage page)
    {
        bool hot = ClientRectangle.Contains(PointToClient(Cursor.Position));
        Color paper = Palette == null ? SystemColors.Window : hot ? Palette.Hover : Palette.Tab;
        Color detail = Palette == null ? SystemColors.WindowText :
            hot && Palette.HighContrast ? SystemColors.HighlightText : Palette.Ink;
        var location = page.Location;
        Color accent = Palette == null || Palette.HighContrast || location == null ? detail :
            Palette.SectionFill(location.SectionColor, location.SectionName);
        using (var sheet = new GraphicsPath())
        using (var face = new SolidBrush(paper))
        using (var edge = new Pen(ForeColor, hot ? 1.45f : 1f) { LineJoin = LineJoin.Round })
        using (var ribbon = new SolidBrush(accent))
        using (var line = new Pen(detail, 1f) { LineJoin = LineJoin.Round })
        {
            sheet.AddArc(-4.75f, -5.75f, 2, 2, 180, 90);
            sheet.AddLine(1.25f, -5.75f, 4.75f, -2.25f);
            sheet.AddArc(2.75f, 3.75f, 2, 2, 0, 90);
            sheet.AddArc(-4.75f, 3.75f, 2, 2, 90, 90);
            sheet.CloseFigure();
            g.FillPath(face, sheet);
            g.FillPolygon(ribbon, new[] { new PointF(-3.1f,-5.75f), new PointF(.3f,-5.75f),
                new PointF(.3f,.75f), new PointF(-1.4f,-.6f), new PointF(-3.1f,.75f) });
            g.DrawPath(edge, sheet);
            g.DrawLines(line, new[] { new PointF(1.25f,-5f), new PointF(1.25f,-2.25f), new PointF(4.1f,-2.25f) });
            g.DrawLine(line, -2.7f, 3, 2.5f, 3);
        }
    }
}

// The Tools caption hosts the picker and the saved Floaties.
internal sealed class FloatieShelf : IDisposable
{
    internal readonly FloatiePicker Picker;
    internal const string PickerId = "Floaties";
    private readonly List<FloatiePageButton> icons = new List<FloatiePageButton>();
    private readonly ContextMenuStrip iconMenu = new ContextMenuStrip();
    private readonly FloatieTitleTip notice = new FloatieTitleTip();
    private readonly Action<SavedPage, Func<Rectangle>> open;
    private readonly Action<SavedPage, string> changeIcon;
    private readonly PageStrip strip;
    private List<SavedPage> references = new List<SavedPage>();

    internal FloatieShelf(PageStrip strip, IPages pages, Action<SavedPage> keep, Action<SavedPage, Func<Rectangle>> open,
        Action<SavedPage> remove, Action<SavedPage, string> changeIcon, Action<bool> showStickyPicker, Action<SavedPage> inTab)
    {
        this.strip = strip;
        this.open = open;
        this.changeIcon = changeIcon;
        // Removing the last Floatie disposes its button while the command is
        // still being dispatched. The shelf owns the menu across button changes.
        SavedPage target = null;
        var openTab = iconMenu.Items.Add("Open in tab", null, delegate { if (target != null) inTab(target); });
        var reset = AddIconCommands(iconMenu.Items, () => target);
        iconMenu.Opening += delegate(object sender, System.ComponentModel.CancelEventArgs e) {
            var icon = iconMenu.SourceControl as FloatiePageButton;
            target = icon == null ? null : icon.Tag as SavedPage;
            if (target == null) { e.Cancel = true; return; }
            openTab.Available = !StickyNotes.IsSticky(target) && !CloudStickyNotes.IsNote(target);
            reset.Enabled = target.FloatieEmoji != null;
            notice.HideTitle(icon);
        };
        iconMenu.Items.Add("Remove Floatie", null, delegate { if (target != null) remove(target); });
        Picker = new FloatiePicker(strip, pages, keep, StickyCommands(showStickyPicker));
        AttachHint(Picker);
    }

    private static ToolStripItem[] StickyCommands(Action<bool> showStickyPicker)
    {
        return new ToolStripItem[] { new ToolStripSeparator(),
            new ToolStripMenuItem("Microsoft Sticky Notes (classic Outlook)", null, delegate { showStickyPicker(false); }),
            new ToolStripMenuItem("Synced Microsoft Sticky Notes…", null, delegate { showStickyPicker(true); }) };
    }

    internal void Style(TabRenderer palette, Font font)
    {
        iconMenu.Renderer = palette;
        Picker.Choices.Renderer = palette.NotebookMenu;
        if (font != null) iconMenu.Font = Picker.Choices.Font = font;
        Picker.Palette = palette;
        Picker.Invalidate();
        foreach (var icon in icons)
        {
            icon.Palette = palette;
            icon.Invalidate();
        }
    }

    internal void SetPages(NotebookTabLabel label, List<SavedPage> pages)
    {
        if (Picker.Parent != label) label.Controls.Add(Picker);
        references = pages;
        while (icons.Count > pages.Count)
        {
            int last = icons.Count - 1;
            icons[last].Dispose();
            icons.RemoveAt(last);
        }
        for (int i = 0; i < pages.Count; i++)
        {
            if (i == icons.Count)
            {
                var icon = new FloatiePageButton { ContextMenuStrip = iconMenu, Palette = Picker.Palette };
                icon.Click += delegate {
                    var page = (SavedPage)icon.Tag;
                    // Another editor may insert or remove references while this preview is open.
                    open(page, () => {
                        var current = icons.Find(b => page.Matches(b.Tag as SavedPage));
                        return current == null ? Rectangle.Empty : ScreenBounds(current);
                    });
                };
                AttachHint(icon);
                label.Controls.Add(icon);
                icons.Add(icon);
            }
            if (icons[i].Tag != pages[i])
            {
                icons[i].Tag = pages[i];
                icons[i].Invalidate();
                notice.RefreshTitle(icons[i]);
            }
            icons[i].AccessibleName = "Show Floatie: " + pages[i].BookmarkTitle;
        }
    }

    private void AttachHint(FloatiePageButton icon)
    {
        icon.MouseHover += delegate {
            if (icon.ContextMenuStrip == null || !icon.ContextMenuStrip.Visible) notice.ShowTitle(icon);
        };
        icon.MouseLeave += delegate { notice.HideTitle(icon); };
        icon.MouseDown += delegate { notice.HideTitle(icon); };
        icon.VisibleChanged += delegate { if (!icon.Visible) notice.HideTitle(icon); };
        icon.Disposed += delegate { notice.HideTitle(icon); };
    }

    private ToolStripMenuItem AddIconCommands(ToolStripItemCollection items, Func<SavedPage> target)
    {
        items.Add("Change icon…", null, delegate {
            var page = target();
            if (page == null) return;
            strip.BeginInvoke((Action)delegate {
                var current = references.Find(page.Matches);
                if (strip.IsDisposed || !strip.Host.Visible || !strip.Host.Enabled || current == null) return;
                using (var picker = new FloatieIconPicker(current, (TabRenderer)strip.Renderer))
                    if (picker.ShowDialog(new OneNoteFrameOwner(NativeLayout.RootOf(strip.Host.Handle))) == DialogResult.OK)
                        changeIcon(current, picker.SelectedEmoji);
            });
        });
        var reset = new ToolStripMenuItem("Use page icon", null, delegate {
            var page = target();
            if (page != null) changeIcon(page, null);
        });
        items.Add(reset);
        return reset;
    }

    private static Rectangle ScreenBounds(Control button)
    {
        return button.Visible && !button.IsDisposed ? button.RectangleToScreen(button.ClientRectangle) : Rectangle.Empty;
    }

    internal static int CellWidth(uint dpi) { return HostChrome.Px(17, dpi); }

    // Reserve a full hit target for each pin before assigning space to notebook tabs.
    private int Count(bool showPicker)
    {
        return icons.Count + (showPicker ? 1 : 0);
    }

    internal int Columns(int availableWidth, uint dpi, bool showPicker)
    {
        int cellWidth = CellWidth(dpi);
        if (cellWidth == 0) return 0;
        return Math.Min(Count(showPicker), Math.Max(1, availableWidth / cellWidth));
    }

    internal int ExtraHeight(int columns, uint dpi, bool showPicker)
    {
        int count = Count(showPicker);
        return columns == 0 || count == 0 ? 0 : ((count - 1) / columns) * HostChrome.CaptionRowHeight(dpi);
    }

    internal void Align(NotebookTabLabel label, uint dpi, bool showPicker, int columns)
    {
        int count = Count(showPicker);
        int cell = CellWidth(dpi), rowHeight = HostChrome.CaptionRowHeight(dpi);
        Picker.Visible = showPicker;
        for (int i = 0; i < count && columns > 0; i++)
        {
            int column = i % columns, row = i / columns;
            int slots = Math.Min(columns, count - row * columns);
            int x = label.Width - label.Padding.Right - (slots - column) * cell;
            var button = i < icons.Count ? icons[i] : Picker;
            button.Bounds = new Rectangle(x, row * rowHeight, cell, Math.Min(label.Height, rowHeight));
        }
        int width = columns * cell;
        if (label.FloatieInset != width)
        {
            label.FloatieInset = width;
            label.Invalidate();
        }
    }

    public void Dispose()
    {
        Picker.Dispose();
        notice.Dispose();
        iconMenu.Dispose();
    }
}
