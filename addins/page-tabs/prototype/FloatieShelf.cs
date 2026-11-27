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
        HierarchyPicker.Attach(root, pages, () => keep, null, new ToolStripSeparator(), sticky, cloud);
    }
}

internal sealed class FloatiePageButton : Button
{
    internal FloatiePageButton()
    {
        SetStyle(ControlStyles.SupportsTransparentBackColor | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        FlatStyle = FlatStyle.Flat;
        FlatAppearance.BorderSize = 0;
        UseVisualStyleBackColor = false;
        BackColor = Color.Transparent;
        TabStop = false;
        Cursor = Cursors.Hand;
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        float scale = Math.Min(Width, Height) / 17f;
        if (scale <= 0) return;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.TranslateTransform(Width / 2f, Height / 2f);
        g.ScaleTransform(scale, scale);
        Color ink = ForeColor;
        if (ClientRectangle.Contains(PointToClient(Cursor.Position)))
            using (var hover = new SolidBrush(Color.FromArgb(48, ink))) g.FillEllipse(hover, -8, -8, 16, 16);
        if (Tag == null)
        {
            using (var brush = new SolidBrush(ink))
                for (int i = -4; i <= 4; i += 4) g.FillEllipse(brush, i - 1.1f, -1.1f, 2.2f, 2.2f);
            return;
        }
        using (var pen = new Pen(ink, 1.2f) { LineJoin = LineJoin.Round })
        {
            g.DrawPolygon(pen, new[] { new Point(-4,-6), new Point(1,-6), new Point(5,-2), new Point(5,6), new Point(-4,6) });
            g.DrawLines(pen, new[] { new Point(1,-6), new Point(1,-2), new Point(5,-2) });
            g.DrawLine(pen, -2, 1, 3, 1);
            g.DrawLine(pen, -2, 3, 2, 3);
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
        foreach (var icon in icons)
        {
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
                var icon = new FloatiePageButton { ContextMenuStrip = removeMenu };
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
            icons[i].Tag = pages[i];
            icons[i].AccessibleName = "Show Floatie: " + pages[i].BookmarkTitle;
            notice.SetToolTip(icons[i], pages[i].Caption);
        }
        if (more == null)
        {
            more = new FloatiePageButton { AccessibleName = "More Floaties", Visible = false };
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
