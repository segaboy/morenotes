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
        AccessibleName = "Add Floatie";
        Available = false;
        Overflow = ToolStripItemOverflow.Never;
        AttachSources(this, pages, keep, showStickyPicker);
    }

    internal static void AttachSources(ToolStripDropDownItem root, IPages pages, Action<SavedPage> keep, Action<bool> showStickyPicker)
    {
        var sticky = new ToolStripMenuItem("Microsoft Sticky Notes (classic Outlook)", null, delegate { showStickyPicker(false); });
        var cloud = new ToolStripMenuItem("Synced Microsoft Sticky Notes…", null, delegate { showStickyPicker(true); });
        HierarchyPicker.Attach(root, pages, () => (page, modifiers) => keep(page), null, new ToolStripSeparator(), sticky, cloud);
    }
}

internal sealed class FloatiePageButton : Button
{
    internal TabRenderer Palette;

    internal FloatiePageButton()
    {
        FlatStyle = FlatStyle.Flat;
        FlatAppearance.BorderSize = 0;
        UseVisualStyleBackColor = false;
        // ButtonBase is opaque by default. Let WinForms paint the parent caption
        // (including its current effect frame) behind the outline of the page.
        SetStyle(ControlStyles.Opaque, false);
        SetStyle(ControlStyles.SupportsTransparentBackColor | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        BackColor = Color.Transparent;
        TabStop = false;
        Cursor = Cursors.Hand;
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        float dpiScale = Palette == null ? 1f : Palette.Dpi / 96f;
        float scale = Math.Min(dpiScale, Math.Min(Width / 13f, Height / 15f));
        if (scale <= 0) return;
        var state = g.Save();
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.TranslateTransform(Width / 2f, Height / 2f);
        g.ScaleTransform(scale, scale);
        var page = Tag as SavedPage;
        if (page == null)
        {
            float radius = ClientRectangle.Contains(PointToClient(Cursor.Position)) ? 1.35f : 1.1f;
            using (var brush = new SolidBrush(ForeColor))
                for (int i = -4; i <= 4; i += 4) g.FillEllipse(brush, i - radius, -radius, 2 * radius, 2 * radius);
        }
        else DrawPage(g, page);
        g.Restore(state);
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

// Keep the page buttons on the Pinned caption. The menu also reaches every
// reference when the window is narrow or notebook captions have been hidden.
internal sealed class FloatieShelf : IDisposable
{
    internal readonly FloatiePicker Picker;
    internal readonly ToolStripMenuItem Menu = new ToolStripMenuItem("Floaties") { Overflow = ToolStripItemOverflow.Always };
    private readonly ToolStripMenuItem add = new ToolStripMenuItem("Add Floatie");
    private readonly List<FloatiePageButton> icons = new List<FloatiePageButton>();
    private readonly ContextMenuStrip moreMenu = new ContextMenuStrip();
    private FloatiePageButton more;
    private readonly ToolTip notice;
    private readonly Action<SavedPage, Func<Rectangle>> open;
    private readonly Action<SavedPage> remove;
    private readonly PageStrip strip;
    private List<SavedPage> references = new List<SavedPage>();

    internal FloatieShelf(PageStrip strip, IPages pages, ToolTip notice, Action<SavedPage> keep,
        Action<SavedPage, Func<Rectangle>> open, Action<SavedPage> remove, Action<bool> showStickyPicker)
    {
        this.strip = strip;
        this.notice = notice;
        this.open = open;
        this.remove = remove;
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
        moreMenu.Renderer = Menu.DropDown.Renderer = palette;
        Picker.DropDown.Renderer = add.DropDown.Renderer = palette.NotebookMenu;
        if (font != null) moreMenu.Font = Picker.DropDown.Font = Menu.DropDown.Font = add.DropDown.Font = font;
        if (more != null) { more.Palette = palette; more.Invalidate(); }
        foreach (var icon in icons)
        {
            icon.Palette = palette;
            icon.Invalidate();
            icon.ContextMenuStrip.Renderer = palette;
            icon.ContextMenuStrip.Font = moreMenu.Font;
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
                var removeMenu = new ContextMenuStrip { Renderer = moreMenu.Renderer, Font = moreMenu.Font };
                var icon = new FloatiePageButton { ContextMenuStrip = removeMenu, Palette = moreMenu.Renderer as TabRenderer };
                SavedPage removeTarget = null;
                removeMenu.Opening += delegate { removeTarget = icon.Tag as SavedPage; };
                removeMenu.Items.Add("Remove Floatie", null, delegate { if (removeTarget != null) remove(removeTarget); });
                icon.Disposed += delegate { removeMenu.Dispose(); };
                icon.Click += delegate {
                    var page = (SavedPage)icon.Tag;
                    // Another editor may insert or remove references while this preview is open.
                    open(page, () => {
                        var current = icons.Find(b => page.Matches(b.Tag as SavedPage));
                        return current == null ? Rectangle.Empty : ScreenBounds(current);
                    });
                };
                label.Controls.Add(icon);
                icons.Add(icon);
            }
            if (icons[i].Tag != pages[i])
            {
                icons[i].Tag = pages[i];
                icons[i].Invalidate();
            }
            icons[i].AccessibleName = "Show Floatie: " + pages[i].BookmarkTitle;
            notice.SetToolTip(icons[i], pages[i].Caption);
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
            notice.SetToolTip(more, more.AccessibleName);
            label.Controls.Add(more);
        }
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
            var row = new ToolStripMenuItem(page.BookmarkTitle.Replace("&", "&&")) { ToolTipText = page.Caption };
            row.DropDownItems.Add("Show Floatie", null, delegate {
                strip.BeginInvoke((Action)delegate { open(saved, anchor); });
            });
            row.DropDownItems.Add("Remove Floatie", null, delegate { remove(saved); });
            items.Add(row);
        }
    }

    internal int DesiredWidth(NotebookTabLabel label, uint dpi, int widthLimit = Int32.MaxValue)
    {
        int title = TextRenderer.MeasureText("Pinned", label.Font, Size.Empty, TextFormatFlags.NoPadding).Width
            + 2 * TabRenderer.CornerRadius(dpi);
        int cell = HostChrome.Px(17, dpi);
        int slots = Math.Min(references.Count, Math.Max(0, widthLimit - title) / cell);
        return title + slots * cell;
    }

    internal void Align(NotebookTabLabel label, uint dpi)
    {
        if (more == null) return;
        int cell = HostChrome.Px(17, dpi);
        int title = TextRenderer.MeasureText("Pinned", label.Font, Size.Empty, TextFormatFlags.NoPadding).Width;
        int available = Math.Max(0, label.Width - label.Padding.Horizontal - title);
        int slots = Math.Min(icons.Count, available / cell);
        bool overflow = slots > 0 && slots < icons.Count;
        int visible = overflow ? slots - 1 : slots;
        int left = label.Width - label.Padding.Right - slots * cell;
        for (int i = 0; i < icons.Count; i++)
        {
            if (i < visible) icons[i].Bounds = new Rectangle(left + i * cell, 0, cell, label.Height);
            icons[i].Visible = i < visible;
        }
        if (overflow) more.Bounds = new Rectangle(left + visible * cell, 0, cell, label.Height);
        more.Visible = overflow;
        if (label.FloatieInset != slots * cell)
        {
            label.FloatieInset = slots * cell;
            label.Invalidate();
        }
    }

    public void Dispose()
    {
        moreMenu.Dispose();
    }
}
