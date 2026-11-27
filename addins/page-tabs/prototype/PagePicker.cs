using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Linq;

// Opening a branch reads just that level of the hierarchy.
internal class AnchoredPicker : StripMenuButton
{
    private Rectangle? groupAnchor;
    private bool openAbove;

    internal void ShowFrom(Control button, bool above)
    {
        if (!Enabled) return;
        var group = button.Parent;
        var bounds = group.RectangleToScreen(new Rectangle(button.Left, 0, button.Width, group.Height));
        if (DropDown.Visible)
        {
            bool sameButton = groupAnchor == bounds;
            HideDropDown();
            if (sameButton) return;
        }
        openAbove = above;
        groupAnchor = bounds;
        try { ShowDropDown(); }
        finally { if (!DropDown.Visible) groupAnchor = null; }
    }

    protected override Point DropDownLocation
    {
        get
        {
            if (groupAnchor.HasValue) return MenuLocation(groupAnchor.Value, openAbove);
            var strip = Owner as PageStrip;
            if (strip == null || strip.Host == null) return base.DropDownLocation;
            var host = strip.Host;
            var anchor = new Rectangle(strip.Left + Bounds.Left, host.Padding.Top, Width, host.ClientSize.Height - host.Padding.Top);
            return MenuLocation(host.RectangleToScreen(anchor), strip.AtBottom);
        }
    }

    protected override void OnDropDownClosed(EventArgs e)
    {
        groupAnchor = null;
        base.OnDropDownClosed(e);
    }
}

internal sealed class PagePicker : AnchoredPicker
{
    internal readonly ToolStripMenuItem QuickNote, KeepCurrent;

    internal PagePicker(IPages pages, Func<string> activeGroup, Action<SavedPage, string> open, Action quickNote, Action keepCurrent)
    {
        Text = "+";
        Enabled = pages != null;
        AccessibleName = "Open a page in a new tab";
        AccessibleDescription = ToolTipText = AccessibleName + ". Hold Shift to open it in its own notebook group.";
        AutoToolTip = false;
        DisplayStyle = ToolStripItemDisplayStyle.None;
        ShowDropDownArrow = false;
        Overflow = ToolStripItemOverflow.Never;
        QuickNote = new ToolStripMenuItem("New Quick Note", null, delegate { quickNote(); });
        KeepCurrent = new ToolStripMenuItem("Keep current page in a tab", null, delegate { keepCurrent(); });
        HierarchyPicker.Attach(this, pages, () => {
            // Bind the group once for this opening. All submenus keep it, even if
            // OneNote pumps messages and dismisses the picker while reading a page link.
            string destination = activeGroup();
            return (page, modifiers) => open(page, (modifiers & Keys.Shift) == 0 ? destination : null);
        }, null, new ToolStripSeparator(), QuickNote, KeepCurrent);
    }
}

internal enum PickerRowKind { Notebook, SectionGroup, Section, Page }

// Keep the native menu item for submenu navigation, keyboard selection and accessibility.
internal sealed class PickerRow : ToolStripMenuItem
{
    private readonly PickerRowKind kind;
    private readonly Color storedColor;
    internal int PageDepth { get; private set; }
    internal PickerRow(PickerRowKind kind, string name, string id, Color color, ToolStripDropDown menu, int depth = 0)
        : base(name.Replace("&", "&&"))
    {
        this.kind = kind;
        storedColor = color;
        PageDepth = depth;
        Tag = id;
        AccessibleName = ToolTipText = name;
        uint dpi = ((TabRenderer)menu.Renderer).Dpi;
        AutoSize = false;
        Size = new Size(menu.MinimumSize.Width - menu.Padding.Horizontal,
            Math.Max(HostChrome.Px(28, dpi), menu.Font.Height + HostChrome.Px(6, dpi)));
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var palette = (TabRenderer)Owner.Renderer;
        bool hot = Selected || Pressed;
        Color background = hot ? palette.Hover : palette.Surface;
        Color ink = hot && palette.HighContrast ? SystemColors.HighlightText : palette.Ink;
        var g = e.Graphics;
        g.Clear(background);

        int left = HostChrome.Px(8, palette.Dpi);
        int textLeft = HostChrome.Px(kind == PickerRowKind.Page ? 12 + 16 * PageDepth : 36, palette.Dpi);
        if (kind != PickerRowKind.Page)
        {
            int height = HostChrome.Px(20, palette.Dpi);
            Color color = kind == PickerRowKind.Notebook ? palette.NotebookCover(storedColor, "id:" + (string)Tag) :
                palette.SectionFill(storedColor, AccessibleName);
            if (palette.HighContrast || (storedColor.IsEmpty && !palette.UsesCustomColors)) color = ink;
            DrawIcon(g, left, height, palette, color, ink, background);
        }
        int right = Math.Min(Width, Owner.ClientSize.Width - Bounds.Left) - left;
        int arrow = HasDropDownItems ? HostChrome.Px(10, palette.Dpi) : 0;
        var title = new Rectangle(textLeft, 0, Math.Max(0, right - arrow - textLeft), Height);
        TextRenderer.DrawText(g, AccessibleName, Font, title, ink, TextFormatFlags.NoPrefix |
            TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        if (hot && arrow > 0)
            palette.DrawArrow(new ToolStripArrowRenderEventArgs(g, this,
                new Rectangle(right - arrow, 0, arrow, Height), ink, ArrowDirection.Right));
    }

    private void DrawIcon(Graphics g, int left, int height, TabRenderer palette, Color color, Color ink, Color background)
    {
        var state = g.Save();
        try
        {
            g.TranslateTransform(left, (Height - height) / 2);
            g.ScaleTransform(height / 20f, height / 20f);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var path = new GraphicsPath())
            using (var brush = new SolidBrush(color))
            {
                if (kind == PickerRowKind.SectionGroup)
                {
                    // A neutral folder distinguishes containers from selectable sections.
                    using (var pen = new Pen(ink, 1.3f) { LineJoin = LineJoin.Round })
                        g.DrawPolygon(pen, new[] { new Point(1, 5), new Point(7, 5), new Point(9, 7),
                            new Point(17, 7), new Point(17, 16), new Point(1, 16) });
                    return;
                }
                if (kind == PickerRowKind.Section)
                {
                    // OneNote's navigation pane uses a vertical section marker with a V notch.
                    path.AddArc(3, 2, 3, 3, 180, 90);
                    path.AddArc(13, 2, 3, 3, 270, 90);
                    path.AddLine(16, 18, 9.5f, 14);
                    path.AddLine(9.5f, 14, 3, 18);
                }
                else
                {
                    path.AddArc(0, 0, 4, 4, 180, 90);
                    path.AddArc(11, 0, 4, 4, 270, 90);
                    path.AddArc(11, 16, 4, 4, 0, 90);
                    path.AddArc(0, 16, 4, 4, 90, 90);
                }
                path.CloseFigure();
                g.FillPath(brush, path);
                if (Math.Abs(color.GetBrightness() - background.GetBrightness()) < .15f)
                    using (var pen = new Pen(ink)) g.DrawPath(pen, path);
                if (kind == PickerRowKind.Notebook)
                {
                    using (var detail = new SolidBrush(palette.HighContrast ? background : palette.NotebookInk(color)))
                        g.FillRectangle(detail, 4, 4, 7, 2);
                    for (int y = 5; y <= 13; y += 4) g.FillRectangle(brush, 16, y, 2, 3);
                }
            }
        }
        finally { g.Restore(state); }
    }
}

// Shared by the new-tab button and both destination pickers in Settings.
internal sealed class HierarchyPicker
{
    private readonly IPages pages;
    private readonly Action<SavedPage, Keys> pickPage;
    private readonly Action<string, string> pickSection;

    private HierarchyPicker(IPages pages, Action<SavedPage, Keys> pickPage, Action<string, string> pickSection)
    {
        this.pages = pages;
        this.pickPage = pickPage;
        this.pickSection = pickSection;
    }

    internal static void Attach(ToolStripDropDownItem root, IPages pages, Func<Action<SavedPage, Keys>> bindPage,
        Action<string, string> pickSection, params ToolStripItem[] footer)
    {
        root.Enabled = pages != null;
        AttachMenu(root, true, delegate {
            var picker = new HierarchyPicker(pages, bindPage == null ? null : bindPage(), pickSection);
            picker.Populate(root, "", null, null, "", footer.Length);
        }, footer);
    }

    private static void AttachMenu(ToolStripDropDownItem parent, bool root, Action populate, params ToolStripItem[] footer)
    {
        // Give the root its own palette. Child menus inherit it and stay owned by their menu item.
        if (root)
        {
            var rootMenu = new ToolStripDropDownMenu();
            parent.DropDown = rootMenu;
            parent.Disposed += delegate { rootMenu.Dispose(); };
        }
        var menu = (ToolStripDropDownMenu)parent.DropDown;
        menu.ShowImageMargin = false;
        menu.ShowItemToolTips = true;
        menu.Items.AddRange(footer);
        if (footer.Length == 0) menu.Items.Add("Loading...");
        parent.DropDownOpening += delegate {
            var palette = (TabRenderer)parent.Owner.Renderer;
            if (root) menu.Renderer = palette = palette.NotebookMenu;
            int width = HostChrome.Px(220, palette.Dpi);
            // The root follows the strip's DPI font. Let child menus inherit it across monitor changes.
            menu.MinimumSize = menu.MaximumSize = new Size(width, 0);
            populate();
        };
    }

    private void Populate(ToolStripDropDownItem parent, string id, BookmarkNotebook notebook, BookmarkLocation section, string path, int footer)
    {
        var menu = parent.DropDown;
        menu.SuspendLayout();
        try
        {
            while (menu.Items.Count > footer)
            {
                int index = menu.Items.Count - footer - 1;
                var old = menu.Items[index];
                menu.Items.RemoveAt(index);
                old.Dispose();
            }
            int count = 0;
            // OneNote returns pages as ordered siblings. pageLevel supplies the parent relationship.
            var ancestors = new string[3];
            string empty = id.Length == 0 ? "No open notebooks" : section == null ? "No sections" : "No pages";
            try
            {
                foreach (var node in pages.PickerChildren(id))
                {
                    var item = MakeItem(node, notebook, section, path, menu, ancestors);
                    if (item != null) menu.Items.Insert(count++, item);
                }
            }
            catch (Exception error)
            {
                if (!(error is COMException || error is UnauthorizedAccessException || error is XmlException)) throw;
                empty = "Could not load this list. Reopen it to retry.";
            }
            if (count == 0) menu.Items.Insert(0, new ToolStripMenuItem(empty) { Enabled = false });
        }
        finally { menu.ResumeLayout(true); }
    }

    private ToolStripMenuItem MakeItem(XElement node, BookmarkNotebook notebook, BookmarkLocation section, string path,
        ToolStripDropDown menu, string[] ancestors)
    {
        string id = (string)node.Attribute("ID"), name = (string)node.Attribute("name");
        if (String.IsNullOrEmpty(id)) return null;
        PickerRowKind kind;
        Color color = Color.Empty;
        switch (node.Name.LocalName)
        {
            case "Notebook":
                notebook = BookmarkNotebook.FromXml(node);
                if (notebook == null) return null;
                name = notebook.Name;
                kind = PickerRowKind.Notebook;
                color = notebook.Color;
                break;
            case "SectionGroup":
                if ((bool?)node.Attribute("isRecycleBin") == true) return null;
                kind = PickerRowKind.SectionGroup;
                break;
            case "Section":
                if ((bool?)node.Attribute("isDeletedPages") == true || notebook == null) return null;
                kind = PickerRowKind.Section;
                color = NotebookPages.ReadSectionColor(node);
                section = new BookmarkLocation(notebook, name, color);
                break;
            case "Page":
                if (section == null || pickPage == null) return null;
                if (String.IsNullOrWhiteSpace(name)) name = "Untitled";
                return MakePageRow(id, name, (string)node.Attribute("pageLevel"), section, menu, ancestors);
            default: return null;
        }
        if (String.IsNullOrWhiteSpace(name)) return null;
        var item = new PickerRow(kind, name, id, color, menu);
        string location = path.Length == 0 ? name : path + " / " + name;
        if (pickSection != null && kind == PickerRowKind.Section)
            item.Click += delegate { pickSection(id, location); };
        else
            AttachMenu(item, false, delegate { Populate(item, id, notebook, section, location, 0); });
        return item;
    }

    private PickerRow MakePageRow(string id, string name, string pageLevel, BookmarkLocation section,
        ToolStripDropDown menu, string[] ancestors)
    {
        int level;
        int depth = Int32.TryParse(pageLevel, out level) && level >= 1 && level <= ancestors.Length ? level - 1 : 0;
        while (depth > 0 && ancestors[depth - 1] == null) depth--;
        ancestors[depth] = name;
        Array.Clear(ancestors, depth + 1, ancestors.Length - depth - 1);
        var item = new PickerRow(PickerRowKind.Page, name, id, Color.Empty, menu, depth);
        if (depth > 0)
            item.AccessibleDescription = item.ToolTipText = String.Join(" / ", ancestors, 0, depth + 1);
        item.Click += delegate {
            // OneNote may pump input while fetching the link. Use the modifiers from the click itself.
            Keys modifiers = Control.ModifierKeys;
            pickPage(new SavedPage(id, name + " / " + section.Notebook.Name, pages.LinkFor(id), section), modifiers);
        };
        return item;
    }
}
