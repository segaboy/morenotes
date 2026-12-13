using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

internal enum SettingsIcon { Appearance, Tabs, Toolbar, Destinations }

// Keep the native check and shortcut columns for the standard settings menus.
internal sealed class SettingsMenu : ToolStripDropDownMenu
{
    private readonly PickerCorners corners;
    private SettingsMenu() { corners = new PickerCorners(this, base.WndProc); }

    internal static void Attach(ToolStripDropDownItem owner, ToolStripDropDown menu = null)
    {
        menu = menu ?? new SettingsMenu();
        owner.DropDown = menu;
        owner.Disposed += delegate { menu.Dispose(); };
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
}

// Keep native menu navigation and accessibility. The root rows add a compact
// summary so you can see your settings without opening every submenu.
internal sealed class SettingsCategory : ToolStripMenuItem
{
    private readonly SettingsIcon icon;
    private Font titleFont, detailFont;
    internal SettingsCategory(string title, SettingsIcon icon) : base(title)
    {
        this.icon = icon;
        AccessibleName = title;
        AutoSize = false;
    }
    internal void SetFonts(Font title, Font detail, uint dpi)
    {
        titleFont = title;
        detailFont = detail;
        Size = new Size(HostChrome.Px(246, dpi), Math.Max(HostChrome.Px(43, dpi), title.Height + detail.Height + HostChrome.Px(10, dpi)));
    }
    internal void SetSummary(string value)
    {
        if (AccessibleDescription == value) return;
        AccessibleDescription = value;
        Invalidate();
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var palette = Owner.Renderer as TabRenderer;
        if (palette == null || titleFont == null) { base.OnPaint(e); return; }
        bool hot = Selected || Pressed;
        var ink = hot && palette.HighContrast ? SystemColors.HighlightText : palette.Ink;
        var g = e.Graphics;
        g.Clear(hot ? palette.Hover : palette.Surface);
        uint dpi = palette.Dpi;
        int inset = HostChrome.Px(11, dpi), glyph = HostChrome.Px(19, dpi);
        var saved = g.Save();
        g.TranslateTransform(inset, (Height - glyph) / 2f);
        g.ScaleTransform(glyph / 20f, glyph / 20f);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        using (var pen = new Pen(ink, 1.35f) { LineJoin = LineJoin.Round, StartCap = LineCap.Round, EndCap = LineCap.Round })
            DrawIcon(g, pen);
        g.Restore(saved);
        int left = inset + glyph + inset, right = Math.Min(Width, Owner.ClientSize.Width - Bounds.Left) - inset;
        int y = (Height - titleFont.Height - detailFont.Height) / 2;
        var line = new Rectangle(left, y, Math.Max(0, right - left - glyph), titleFont.Height);
        const TextFormatFlags flags = TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding | TextFormatFlags.VerticalCenter |
            TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis;
        TextRenderer.DrawText(g, Text, titleFont, line, ink, flags);
        line.Y += titleFont.Height;
        line.Height = detailFont.Height;
        TextRenderer.DrawText(g, AccessibleDescription, detailFont, line, hot ? ink : palette.MutedInk, flags);
        palette.DrawArrow(new ToolStripArrowRenderEventArgs(g, this,
            new Rectangle(right - glyph, 0, glyph, Height), ink, ArrowDirection.Right));
    }
    private void DrawIcon(Graphics g, Pen pen)
    {
        switch (icon)
        {
            case SettingsIcon.Appearance:
                for (int i = 0; i < 3; i++)
                {
                    int y = 4 + 6 * i, knob = i == 1 ? 13 : 6;
                    g.DrawLine(pen, 2, y, knob - 2, y);
                    g.DrawEllipse(pen, knob - 2, y - 2, 4, 4);
                    g.DrawLine(pen, knob + 2, y, 18, y);
                }
                break;
            case SettingsIcon.Tabs:
                g.DrawRectangle(pen, 2, 4, 16, 12);
                g.DrawLine(pen, 2, 8, 18, 8);
                g.DrawLine(pen, 8, 4, 8, 8);
                break;
            case SettingsIcon.Toolbar:
                g.DrawRectangle(pen, 1, 5, 18, 10);
                for (int x = 4; x <= 14; x += 5) g.DrawRectangle(pen, x, 9, 2, 2);
                break;
            case SettingsIcon.Destinations:
                g.DrawLine(pen, 4, 3, 4, 18);
                g.DrawLines(pen, new[] { new Point(4, 4), new Point(10, 3), new Point(16, 5),
                    new Point(16, 12), new Point(10, 10), new Point(4, 11) });
                break;
        }
    }
}
