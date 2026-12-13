using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

// Reuse the notebook picker's section bands, scrolling, monitor limits and keyboard navigation.
internal sealed class ThemeMenu : HierarchyPickerMenu
{
    internal Font TitleFont { get; private set; }
    internal Font DetailFont { get; private set; }

    internal void Prepare(ToolStripItem parent, Font title, Font detail)
    {
        var owner = parent.GetCurrentParent() ?? parent.Owner;
        var palette = (TabRenderer)Renderer;
        TitleFont = title;
        DetailFont = detail;
        SuspendLayout();
        try
        {
            SetAnchor(owner, owner.RectangleToScreen(parent.Bounds), null);
            Configure(358, palette.StartBand, false, 610);
            foreach (ToolStripItem item in Items)
            {
                var label = item as NotebookGroupLabel;
                if (label != null) label.SetMetrics(this);
                else item.Height = item.Tag is ThemeDefinition
                    ? Math.Max(HostChrome.Px(46, palette.Dpi), title.Height + detail.Height + HostChrome.Px(10, palette.Dpi))
                    : Math.Max(HostChrome.Px(28, palette.Dpi), Font.Height + HostChrome.Px(8, palette.Dpi));
            }
        }
        finally { ResumeLayout(true); }
        PerformLayout();
    }
}

internal enum ThemeCommand { Choice, Toggle, Restore, Create, Install, Uninstall }

internal sealed class ThemeMenuItem : ToolStripMenuItem
{
    private readonly ThemeCommand command;
    private const TextFormatFlags Flags = TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding |
        TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine |
        TextFormatFlags.PreserveGraphicsTranslateTransform | TextFormatFlags.PreserveGraphicsClipping;

    internal ThemeMenuItem(string name, ThemeCommand command) : base(name.Replace("&", "&&"))
    {
        this.command = command;
        AutoSize = false;
        Margin = Padding.Empty;
        AccessibleName = name;
    }

    internal ThemeMenuItem(ThemeDefinition theme) : this(theme.Name, ThemeCommand.Choice)
    {
        Tag = theme;
        AccessibleDescription = ThemeDescriptions.For(theme);
        ToolTipText = theme.Name + " · " + GroupPatternArt.DisplayName(theme.Suite.Pattern.Slot)
            + " + " + GroupAnimation.DisplayName(theme.Suite.Effect.Slot);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        var menu = (ThemeMenu)Owner;
        var palette = (TabRenderer)menu.Renderer;
        var g = e.Graphics;
        uint dpi = palette.Dpi;
        bool hot = Enabled && (Selected || Pressed);
        bool current = command == ThemeCommand.Choice && Checked;
        Color face = hot ? palette.Hover : current && !palette.HighContrast
            ? TabRenderer.Blend(palette.Surface, menu.Accent, 13) : palette.Surface;
        Color ink = !Enabled ? (palette.HighContrast ? SystemColors.GrayText : TabRenderer.Blend(palette.Ink, face, 46)) :
            palette.HighContrast ? (hot ? SystemColors.HighlightText : palette.Ink) : palette.NotebookInk(face);
        Color accent = palette.HighContrast || !Enabled ? ink : palette.Artwork.WordmarkInk(face);
        using (var brush = new SolidBrush(face)) g.FillRectangle(brush, 0, 0, Width, Height);
        var state = g.Save();
        g.SmoothingMode = SmoothingMode.AntiAlias;
        int inset = HostChrome.Px(10, dpi), tile = HostChrome.Px(34, dpi), mark = HostChrome.Px(16, dpi);
        if (command == ThemeCommand.Choice)
        {
            var theme = (ThemeDefinition)Tag;
            var box = new Rectangle(inset, (Height - tile) / 2, tile, tile);
            using (var path = BookmarkScopeItem.FaceOutline(box, HostChrome.Px(6, dpi), true, true))
            using (var fill = new SolidBrush(palette.HighContrast ? SystemColors.Window : TabRenderer.Blend(face, ink, 7)))
                g.FillPath(fill, path);
            int pad = HostChrome.Px(3, dpi);
            ThemeSprites.DrawIcon(g, theme.Icon, Rectangle.Inflate(box, -pad, -pad));
            int left = box.Right + inset;
            int y = (Height - menu.TitleFont.Height - menu.DetailFont.Height) / 2;
            var line = new Rectangle(left, y, Math.Max(0, Width - left - 2 * inset - mark), menu.TitleFont.Height);
            TextRenderer.DrawText(g, theme.Name, menu.TitleFont, line, ink, Flags);
            line.Y += line.Height;
            line.Height = menu.DetailFont.Height;
            var muted = palette.HighContrast || !Enabled ? ink : TabRenderer.Blend(ink, face, 36);
            TextRenderer.DrawText(g, AccessibleDescription, menu.DetailFont, line, muted, Flags);
            if (current) PaintMark(g, Width - mark - inset, mark, accent, face);
        }
        else
        {
            int left = inset + mark + inset;
            var bounds = new Rectangle(left, 0, Math.Max(0, Width - left - inset - mark), Height);
            TextRenderer.DrawText(g, AccessibleName, menu.Font, bounds, ink, Flags);
            PaintMark(g, inset, mark, accent, face);
            if (HasDropDownItems)
                palette.DrawArrow(new ToolStripArrowRenderEventArgs(g, this,
                    new Rectangle(Width - inset - mark, 0, mark, Height), ink, ArrowDirection.Right));
        }
        g.Restore(state);
    }

    private void PaintMark(Graphics g, int left, int size, Color color, Color face)
    {
        var state = g.Save();
        g.TranslateTransform(left, (Height - size) / 2f);
        g.ScaleTransform(size / 16f, size / 16f);
        using (var pen = new Pen(color, 1.5f) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round })
        {
            if (command == ThemeCommand.Install || command == ThemeCommand.Uninstall)
            {
                g.DrawLine(pen, 3, 8, 13, 8);
                if (command == ThemeCommand.Install) g.DrawLine(pen, 8, 3, 8, 13);
            }
            else if (command == ThemeCommand.Create)
            {
                g.DrawPolygon(pen, new[] { new Point(2, 14), new Point(3, 10), new Point(11, 2),
                    new Point(14, 5), new Point(6, 13) });
                g.DrawLine(pen, 9, 4, 12, 7);
                g.DrawLine(pen, 2, 4, 6, 4);
                g.DrawLine(pen, 4, 2, 4, 6);
            }
            else if (command == ThemeCommand.Restore)
            {
                g.DrawArc(pen, 2, 2, 12, 12, 200, 302);
                g.DrawLines(pen, new[] { new Point(2, 1), new Point(2, 6), new Point(7, 6) });
            }
            else if (Checked)
            {
                using (var brush = new SolidBrush(color)) g.FillEllipse(brush, 0, 0, 16, 16);
                pen.Color = face;
                g.DrawLines(pen, new[] { new Point(4, 8), new Point(7, 11), new Point(12, 5) });
            }
            else g.DrawEllipse(pen, 1, 1, 14, 14);
        }
        g.Restore(state);
    }
}
