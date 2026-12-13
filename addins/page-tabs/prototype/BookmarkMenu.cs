using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using System.Xml.Linq;

internal sealed class BookmarkNotebook
{
    internal readonly string Id, Name, Path;
    internal readonly Color Color;

    internal BookmarkNotebook(string id, string name, Color color, string path = null)
    {
        Id = id; Name = name; Color = color; Path = NotebookDiscovery.Location(path);
    }
    internal string GroupKey { get { return Id.Length == 0 ? "name:" + Name.ToUpperInvariant() : "id:" + Id; } }
    internal bool SameAs(BookmarkNotebook other)
    {
        return other != null && Id == other.Id && Name == other.Name && Path == other.Path && Color.ToArgb() == other.Color.ToArgb();
    }
    internal XElement ToXml()
    {
        return new XElement("notebook", new XAttribute("id", Id), new XAttribute("name", Name),
            Color.IsEmpty ? null : new XAttribute("color", "#" + (Color.ToArgb() & 0xffffff).ToString("X6")),
            Path.Length == 0 ? null : new XAttribute("path", Path));
    }
    internal static Color ReadColor(string value)
    {
        int rgb;
        return value != null && value.Length == 7 && value[0] == '#' &&
            Int32.TryParse(value.Substring(1), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out rgb)
            ? Color.FromArgb(255, Color.FromArgb(rgb)) : Color.Empty;
    }
    internal static BookmarkNotebook FromXml(XElement node, bool allowNameOnly = false)
    {
        if (node == null) return null;
        string id = (string)node.Attribute("ID") ?? (string)node.Attribute("id");
        string name = (string)node.Attribute("nickname");
        if (String.IsNullOrWhiteSpace(name)) name = (string)node.Attribute("name");
        return id == null || (id.Length == 0 && !allowNameOnly) || String.IsNullOrWhiteSpace(name) ? null :
            new BookmarkNotebook(id, name, ReadColor((string)node.Attribute("color")), (string)node.Attribute("path"));
    }
}

internal sealed class BookmarkLocation
{
    internal readonly BookmarkNotebook Notebook;
    internal readonly string SectionName, SectionId;
    internal readonly Color SectionColor;
    internal readonly bool IsSectionGroup;
    internal readonly bool RetainedAfterPageRemoval;
    internal readonly string[] AncestorIds;
    private static readonly string[] NoAncestors = new string[0];

    internal BookmarkLocation(BookmarkNotebook notebook, string name, Color color, string sectionId = null,
        bool isSectionGroup = false, string[] ancestorIds = null, bool retainedAfterPageRemoval = false)
    {
        Notebook = notebook;
        SectionName = String.IsNullOrWhiteSpace(name) ? null : name;
        SectionColor = color;
        SectionId = sectionId ?? "";
        IsSectionGroup = isSectionGroup;
        AncestorIds = ancestorIds ?? NoAncestors;
        RetainedAfterPageRemoval = retainedAfterPageRemoval;
    }
    internal BookmarkLocation RetainEmptySection()
    {
        return RetainedAfterPageRemoval ? this :
            new BookmarkLocation(Notebook, SectionName, SectionColor, SectionId, IsSectionGroup, AncestorIds, true);
    }
    internal bool SameAs(BookmarkLocation other)
    {
        return other != null && Notebook.SameAs(other.Notebook) && SectionName == other.SectionName &&
            SectionColor.ToArgb() == other.SectionColor.ToArgb() && SectionId == other.SectionId &&
            IsSectionGroup == other.IsSectionGroup && AncestorIds.SequenceEqual(other.AncestorIds);
    }
    internal XElement SectionXml()
    {
        return SectionName == null && SectionId.Length == 0 ? null : new XElement("section",
            SectionName == null ? null : new XAttribute("name", SectionName),
            SectionId.Length == 0 ? null : new XAttribute("id", SectionId),
            IsSectionGroup ? new XAttribute("group", true) : null,
            SectionColor.IsEmpty ? null : new XAttribute("color", "#" + (SectionColor.ToArgb() & 0xffffff).ToString("X6")),
            AncestorIds.Select(id => new XElement("ancestor", new XAttribute("id", id))));
    }
    internal static BookmarkLocation FromXml(XElement page, bool allowNameOnly = false)
    {
        var notebook = BookmarkNotebook.FromXml(page.Element("notebook"), allowNameOnly);
        var section = page.Element("section");
        return notebook == null ? null : new BookmarkLocation(notebook, section == null ? null : (string)section.Attribute("name"),
            section == null ? Color.Empty : BookmarkNotebook.ReadColor((string)section.Attribute("color")),
            section == null ? null : (string)section.Attribute("id"), section != null && (bool?)section.Attribute("group") == true,
            section == null ? null : section.Elements("ancestor").Select(a => (string)a.Attribute("id")).Where(id => !String.IsNullOrEmpty(id)).ToArray(),
            (bool?)page.Attribute("retainedAfterPageRemoval") == true);
    }
    internal static Dictionary<string, BookmarkLocation> IndexSections(XElement hierarchy, bool includeGroups = false)
    {
        var sections = new Dictionary<string, BookmarkLocation>();
        foreach (var node in hierarchy.DescendantsAndSelf().Where(n => n.Name.LocalName == "Notebook"))
        {
            var notebook = BookmarkNotebook.FromXml(node);
            if (notebook == null) continue;
            foreach (var section in node.Descendants().Where(n => n.Name.LocalName == "Section" || (includeGroups && n.Name.LocalName == "SectionGroup")))
            {
                string sectionId = (string)section.Attribute("ID");
                if (String.IsNullOrEmpty(sectionId)) continue;
                if (section.AncestorsAndSelf().Any(n => (bool?)n.Attribute("isRecycleBin") == true ||
                    (bool?)n.Attribute("isDeletedPages") == true)) continue;
                var ancestors = section.Ancestors().Where(n => n.Name.LocalName == "SectionGroup")
                    .Reverse().Select(n => (string)n.Attribute("ID")).Where(id => !String.IsNullOrEmpty(id)).ToArray();
                sections[sectionId] = new BookmarkLocation(notebook, (string)section.Attribute("name"),
                    BookmarkNotebook.ReadColor((string)section.Attribute("color")), sectionId,
                    section.Name.LocalName == "SectionGroup", ancestors);
            }
        }
        return sections;
    }
}

// Notebook headings and page rows share their outer insets and text baseline.
internal sealed class BookmarkHeader : BookmarkScopeItem
{
    internal readonly BookmarkNotebook Notebook;
    internal BookmarkScopeItem LastItem;
    private readonly Color color;
    internal Color CoverColor { get { return color; } }
    private readonly Action detach;
    private Action remove;
    private PageMenuAction hovered;
    private const TextFormatFlags Measure = TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding;

    internal BookmarkHeader(string name, Color fill, BookmarkNotebook notebook = null, Action detach = null)
    {
        Notebook = notebook;
        color = fill;
        this.detach = detach;
        Text = AccessibleName = name;
        Enabled = detach != null;
        AccessibleRole = Enabled ? AccessibleRole.MenuItem : AccessibleRole.StaticText;
        if (Enabled)
        {
            AccessibleName = "Separate " + name + " from group";
            AccessibleDescription = "Move this notebook and its tabs into their own group.";
            AutoToolTip = false;
            ToolTipText = AccessibleName + ". Click the arrow beside the notebook name.";
            Click += delegate { detach(); };
        }
    }
    internal void EnableBookmarkActions(Action removeNotebook)
    {
        HasScopedPicker = true;
        remove = removeNotebook;
        Enabled = true;
        AccessibleRole = AccessibleRole.MenuItem;
        AccessibleDescription = "Right browses this notebook. Right-click or press Shift+F10 to apply an effect. Delete removes this notebook and its bookmarks.";
        AutoToolTip = false;
        ToolTipText = AccessibleDescription;
    }
    public override bool CanSelect { get { return HasScopedPicker || detach != null; } }
    // Notebook names may contain ampersands. Typing a menu mnemonic must never split a group.
    protected override bool ProcessMnemonic(char charCode) { return false; }
    internal void Detach() { if (detach != null) detach(); }
    internal Rectangle CloseBounds
    {
        get
        {
            var palette = Owner == null ? null : Owner.Renderer as TabRenderer;
            if (remove == null || palette == null) return Rectangle.Empty;
            var face = PageMenuRow.FaceBounds(this, palette.Dpi);
            return new Rectangle(face.Left, face.Top, Math.Min(face.Width, HostChrome.Px(22, palette.Dpi)), face.Height);
        }
    }
    internal PageMenuAction ActionAt(Point point)
    {
        if (CloseBounds.Contains(point)) return PageMenuAction.Close;
        if (PickerBounds.Contains(point)) return PageMenuAction.Browse;
        return DetachBounds.Contains(point) ? PageMenuAction.Detach : PageMenuAction.None;
    }
    internal bool InvokeAction(PageMenuAction action)
    {
        if (action == PageMenuAction.Browse && HasScopedPicker) OpenPicker(false);
        else if (action == PageMenuAction.Close && remove != null) remove();
        else if (action == PageMenuAction.Detach && detach != null) detach();
        else return false;
        return true;
    }
    private int NameWidth { get { return TextRenderer.MeasureText(Text, Font, Size.Empty, Measure).Width; } }
    internal Rectangle DetachBounds
    {
        get
        {
            var palette = Owner == null ? null : Owner.Renderer as TabRenderer;
            if (detach == null || palette == null) return Rectangle.Empty;
            uint dpi = palette.Dpi;
            var face = PageMenuRow.FaceBounds(this, dpi);
            int start = face.Left + HostChrome.Px(22, dpi), right = face.Right - HostChrome.Px(7, dpi);
            int width = Math.Min(HostChrome.Px(22, dpi), right - start);
            if (width <= 0) return Rectangle.Empty;
            int left = Math.Min(start + NameWidth + HostChrome.Px(4, dpi), right - width);
            return new Rectangle(left, face.Top, width, face.Height);
        }
    }
    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        SetHover(ActionAt(e.Location));
    }
    protected override void OnMouseLeave(EventArgs e)
    {
        SetHover(PageMenuAction.None);
        base.OnMouseLeave(e);
    }
    private void SetHover(PageMenuAction action)
    {
        if (hovered == action) return;
        hovered = action;
        if (HasScopedPicker)
            ToolTipText = action == PageMenuAction.Browse ? "Browse " + Text : action == PageMenuAction.Close ?
                "Remove " + Text + " and its bookmarks" : AccessibleDescription;
        Invalidate();
    }
    public override Size GetPreferredSize(Size constrainingSize)
    {
        var palette = Owner == null ? null : Owner.Renderer as TabRenderer;
        if (palette == null) return base.GetPreferredSize(constrainingSize);
        return new Size(NameWidth + HostChrome.Px(HasScopedPicker ? 84 : detach == null ? 40 : 66, palette.Dpi),
            RowHeight(palette.Dpi));
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var palette = (TabRenderer)Owner.Renderer;
        var g = e.Graphics;
        g.Clear(palette.Surface);
        var face = PageMenuRow.FaceBounds(this, palette.Dpi);
        if (face.Width < 3 || face.Height < 3) return;
        Color fill = palette.NotebookFill(color), ink = palette.NotebookInk(fill);
        int edge = HostChrome.Px(1, palette.Dpi);
        var saved = g.Save();
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.PixelOffsetMode = PixelOffsetMode.Half;
        using (var outline = FaceOutline(face, palette.Dpi))
        using (var border = new SolidBrush(palette.HighContrast ? ink : palette.GroupButtonFill(fill)))
            g.FillPath(border, outline);
        using (var interior = FaceOutline(face, palette.Dpi, edge))
        using (var body = new SolidBrush(fill))
        {
            g.FillPath(body, interior);
            g.SetClip(interior, CombineMode.Intersect);
            PaintGroupDecorations(g, face, palette.Dpi, fill);
        }
        g.Restore(saved);
        int notebookLeft = face.Left + (HasScopedPicker ? HostChrome.Px(22, palette.Dpi) : 0);
        int size = HostChrome.Px(14, palette.Dpi), x = notebookLeft + HostChrome.Px(4, palette.Dpi), y = face.Top + (face.Height - size) / 2;
        if (Notebook != null) using (var pen = new Pen(ink, edge))
        {
            g.DrawRectangle(pen, x, y, size * 3 / 4, size - 1);
            g.DrawLine(pen, x + size / 4, y, x + size / 4, y + size - 1);
            for (int i = 1; i <= 3; i++)
                g.DrawLine(pen, x + size * 3 / 4, y + i * size / 5, x + size - 1, y + i * size / 5);
        }
        int textLeft = notebookLeft + HostChrome.Px(22, palette.Dpi);
        var button = DetachBounds;
        int textRight = button.IsEmpty ? face.Right - HostChrome.Px(7, palette.Dpi) : button.Left - HostChrome.Px(4, palette.Dpi);
        if (HasScopedPicker)
        {
            textRight = PickerBounds.Left - HostChrome.Px(7, palette.Dpi);
            if (remove != null) palette.PaintCloseGlyph(g, CloseBounds, ink, fill, hovered == PageMenuAction.Close, removeBookmark: true);
            bool keyboardFocus = Selected && !Bounds.Contains(Owner.PointToClient(Control.MousePosition));
            palette.PaintGroupGlyph(g, PickerBounds, GroupGlyph.Expand, ink, fill, hovered == PageMenuAction.Browse || keyboardFocus);
        }
        TextRenderer.DrawText(g, Text, Font, new Rectangle(textLeft, face.Top, Math.Max(0, textRight - textLeft), face.Height), ink,
            Measure | TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        if (!button.IsEmpty)
        {
            bool keyboardFocus = Selected && !Bounds.Contains(Owner.PointToClient(Control.MousePosition));
            palette.PaintGroupGlyph(g, button, GroupGlyph.Separate, ink, fill, hovered == PageMenuAction.Detach || keyboardFocus);
        }
    }
}
