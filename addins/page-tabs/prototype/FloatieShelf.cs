using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;

internal sealed class FloatiePicker : AnchoredPicker
{
    internal FloatiePicker(IPages pages, Action<SavedPage> keep, Action<bool> showStickyPicker)
    {
        Name = "Floaties";
        Text = AccessibleName = ToolTipText = "Add Floatie";
        AccessibleDescription = "Add a page or Sticky Note as a Floatie";
        AutoToolTip = ShowDropDownArrow = false;
        Enabled = pages != null;
        DisplayStyle = ToolStripItemDisplayStyle.None;
        Overflow = ToolStripItemOverflow.Never;
        AttachSources(this, pages, keep, showStickyPicker);
    }

    internal static void AttachSources(ToolStripDropDownItem root, IPages pages, Action<SavedPage> keep, Action<bool> showStickyPicker)
    {
        var sticky = new ToolStripMenuItem("Microsoft Sticky Notes (classic Outlook)", null, delegate { showStickyPicker(false); });
        var cloud = new ToolStripMenuItem("Synced Microsoft Sticky Notes…", null, delegate { showStickyPicker(true); });
        HierarchyPicker.Attach(root, pages, keep, null, new ToolStripSeparator(), sticky, cloud);
    }
}

internal sealed class FloatiePageButton : Button
{
    internal TabRenderer Palette;
    internal string NoteTitle { get { var page = Tag as SavedPage; return page == null ? AccessibleName : page.BookmarkTitle; } }
    private string cachedEmoji;
    private Size cachedSize;
    private Color cachedInk;
    private Bitmap emojiImage;

    internal FloatiePageButton()
    {
        FlatStyle = FlatStyle.Flat;
        FlatAppearance.BorderSize = 0;
        UseVisualStyleBackColor = false;
        // ButtonBase is opaque by default. Let WinForms paint the parent caption
        // (including its current effect frame) behind the outline of the page.
        SetStyle(ControlStyles.Opaque, false);
        SetStyle(ControlStyles.Selectable, false);
        SetStyle(ControlStyles.SupportsTransparentBackColor | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        BackColor = Color.Transparent;
        TabStop = false;
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        if (Tag == null)
        {
            TextRenderer.DrawText(g, Text, Font, ClientRectangle, ForeColor, TextFormatFlags.NoPadding |
                TextFormatFlags.NoPrefix | TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
            return;
        }
        var page = (SavedPage)Tag;
        if (page.FloatieEmoji != null)
        {
            DrawEmoji(g, page.FloatieEmoji);
            return;
        }
        float dpiScale = Palette == null ? 1f : Palette.Dpi / 96f;
        float scale = Math.Min(dpiScale, Math.Min(Width / 13f, Height / 15f));
        if (scale <= 0) return;
        var state = g.Save();
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.TranslateTransform(Width / 2f, Height / 2f);
        g.ScaleTransform(scale, scale);
        DrawPage(g, page);
        g.Restore(state);
    }

    private void DrawEmoji(Graphics g, string emoji)
    {
        float emSize = Math.Max(1, Math.Min(Width, Height) * .88f);
        if (Palette == null || !Palette.HighContrast)
        {
            if (cachedEmoji != emoji || cachedSize != ClientSize || cachedInk != ForeColor)
            {
                if (emojiImage != null) emojiImage.Dispose();
                emojiImage = FloatieEmojiArt.RenderColor(emoji, ClientSize, emSize, ForeColor);
                cachedEmoji = emoji;
                cachedSize = ClientSize;
                cachedInk = ForeColor;
            }
            if (emojiImage != null) { g.DrawImageUnscaled(emojiImage, 0, 0); return; }
        }
        using (var font = new Font("Segoe UI Emoji", emSize, FontStyle.Regular, GraphicsUnit.Pixel))
            TextRenderer.DrawText(g, emoji, font, ClientRectangle, ForeColor, TextFormatFlags.NoPadding |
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

// Keep the page buttons on the Tools caption. The menu also reaches every
// reference when the window is narrow or notebook captions have been hidden.
internal sealed class FloatieShelf : IDisposable
{
    internal readonly FloatiePicker Picker;
    internal readonly ToolStripMenuItem Menu = new ToolStripMenuItem("Floaties") { Overflow = ToolStripItemOverflow.Always };
    private readonly ToolStripMenuItem add = new ToolStripMenuItem("Add Floatie");
    private readonly List<FloatiePageButton> icons = new List<FloatiePageButton>();
    private readonly ContextMenuStrip iconMenu = new ContextMenuStrip();
    private readonly ContextMenuStrip moreMenu = new ContextMenuStrip();
    private FloatiePageButton more;
    private readonly FloatieTitleTip notice = new FloatieTitleTip();
    private readonly Action<SavedPage, Func<Rectangle>> open;
    private readonly Action<SavedPage> remove;
    private readonly Action<SavedPage, string> changeIcon;
    private readonly PageStrip strip;
    private List<SavedPage> references = new List<SavedPage>();

    internal FloatieShelf(PageStrip strip, IPages pages, Action<SavedPage> keep, Action<SavedPage, Func<Rectangle>> open,
        Action<SavedPage> remove, Action<SavedPage, string> changeIcon, Action<bool> showStickyPicker)
    {
        this.strip = strip;
        this.open = open;
        this.remove = remove;
        this.changeIcon = changeIcon;
        // Removing the last Floatie disposes its button while the command is
        // still being dispatched. The shelf owns the menu across button changes.
        SavedPage target = null;
        var reset = AddIconCommands(iconMenu.Items, () => target);
        iconMenu.Opening += delegate(object sender, System.ComponentModel.CancelEventArgs e) {
            var icon = iconMenu.SourceControl as FloatiePageButton;
            target = icon == null ? null : icon.Tag as SavedPage;
            if (target == null) { e.Cancel = true; return; }
            reset.Enabled = target.FloatieEmoji != null;
            notice.HideTitle(icon);
        };
        iconMenu.Items.Add("Remove Floatie", null, delegate { if (target != null) remove(target); });
        Menu.DropDown.ShowItemToolTips = moreMenu.ShowItemToolTips = true;
        Picker = new FloatiePicker(pages, keep, showStickyPicker);
        FloatiePicker.AttachSources(add, pages, keep, showStickyPicker);
        Menu.DropDownItems.Add(add);
        Menu.DropDownOpening += delegate {
            PageStrip.ClearMenu(Menu.DropDownItems, 1);
            AddRows(Menu.DropDownItems, references, () => strip.RectangleToScreen(strip.OverflowButton.Bounds));
        };
    }

    internal void Style(TabRenderer palette, Font font)
    {
        iconMenu.Renderer = moreMenu.Renderer = Menu.DropDown.Renderer = palette;
        Picker.DropDown.Renderer = add.DropDown.Renderer = palette.NotebookMenu;
        if (font != null) iconMenu.Font = moreMenu.Font = Picker.DropDown.Font = Menu.DropDown.Font = add.DropDown.Font = font;
        if (more != null) { more.Palette = palette; more.Invalidate(); }
        foreach (var icon in icons)
        {
            icon.Palette = palette;
            icon.Invalidate();
        }
    }

    internal void SetPages(NotebookTabLabel label, List<SavedPage> pages)
    {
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
                var icon = new FloatiePageButton { ContextMenuStrip = iconMenu, Palette = moreMenu.Renderer as TabRenderer };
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
        if (more == null)
        {
            more = new FloatiePageButton { AccessibleName = "More Floaties", Visible = false, Palette = moreMenu.Renderer as TabRenderer };
            more.Click += delegate {
                PageStrip.ClearMenu(moreMenu.Items);
                AddRows(moreMenu.Items, references.Skip(icons.Count(icon => icon.Visible)), () => ScreenBounds(more));
                moreMenu.Show(more, new Point(0, strip.AtBottom ? 0 : more.Height),
                    strip.AtBottom ? ToolStripDropDownDirection.AboveRight : ToolStripDropDownDirection.BelowRight);
            };
            AttachHint(more);
            label.Controls.Add(more);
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

    private void AddRows(ToolStripItemCollection items, IEnumerable<SavedPage> pages, Func<Rectangle> anchor)
    {
        foreach (var page in pages)
        {
            var saved = page;
            var row = new ToolStripMenuItem(page.BookmarkTitle.Replace("&", "&&")) { ToolTipText = page.BookmarkTitle };
            row.DropDownItems.Add("Show Floatie", null, delegate {
                strip.BeginInvoke((Action)delegate { open(saved, anchor); });
            });
            AddIconCommands(row.DropDownItems, () => saved).Enabled = page.FloatieEmoji != null;
            row.DropDownItems.Add("Remove Floatie", null, delegate { remove(saved); });
            items.Add(row);
        }
    }

    internal void Align(NotebookTabLabel label, uint dpi)
    {
        if (more == null) return;
        int cell = HostChrome.Px(17, dpi);
        int title = TextRenderer.MeasureText(label.Text, label.Font, Size.Empty, TextFormatFlags.NoPadding).Width;
        int available = Math.Max(0, label.Width - label.Padding.Horizontal - title);
        int visible = Math.Min(icons.Count, available / cell);
        int countWidth = 0;
        if (visible < icons.Count)
        {
            // As icons move into the menu its count can gain a digit. Measure
            // the actual label and reserve enough space to fit it in full.
            for (;;)
            {
                string count = "+" + (icons.Count - visible);
                countWidth = Math.Max(cell, TextRenderer.MeasureText(count, label.Font, Size.Empty,
                    TextFormatFlags.NoPadding).Width + HostChrome.Px(4, dpi));
                int fit = Math.Max(0, available - countWidth) / cell;
                if (fit >= visible) { more.Text = count; break; }
                visible = fit;
            }
            if (countWidth > available) countWidth = 0; // The strip overflow menu still reaches every Floatie.
        }
        int width = visible * cell + countWidth;
        int left = label.Width - label.Padding.Right - width;
        for (int i = 0; i < icons.Count; i++)
        {
            if (i < visible) icons[i].Bounds = new Rectangle(left + i * cell, 0, cell, label.Height);
            icons[i].Visible = i < visible;
        }
        if (countWidth > 0) more.Bounds = new Rectangle(left + visible * cell, 0, countWidth, label.Height);
        more.Visible = countWidth > 0;
        if (label.FloatieInset != width)
        {
            label.FloatieInset = width;
            label.Invalidate();
        }
    }

    public void Dispose()
    {
        notice.Dispose();
        iconMenu.Dispose();
        moreMenu.Dispose();
    }
}
