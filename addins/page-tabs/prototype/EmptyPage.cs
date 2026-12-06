using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using System.Windows.Forms;

// One opaque child owns the whole start screen, including both button guides.
internal sealed class EmptyPage : Control
{
    internal readonly IntPtr Canvas;
    private readonly Action focusPicker;
    private Font titleFont, labelFont;
    private Bitmap guides;
    private TabRenderer palette;
    private Color accent;
    private bool inlineBand;
    private uint dpi;
    private bool bottom;
    private int? pickerX, menuX;

    internal EmptyPage(IntPtr canvas, Action focusPicker)
    {
        Canvas = canvas;
        this.focusPicker = focusPicker;
        SetStyle(ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint |
            ControlStyles.Opaque | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
        AccessibleRole = AccessibleRole.Pane;
        AccessibleName = "MoreTabs: No tabs open";
        AccessibleDescription = "Choose the notebook button to pick a page, or open a bookmark in the MoreTabs menu. Press Tab to focus the page picker.";
        Visible = false;
    }
    protected override CreateParams CreateParams
    {
        get { var cp = base.CreateParams; cp.Parent = Canvas; cp.Style |= 0x44000000; return cp; } // CHILD | CLIPSIBLINGS
    }
    internal void Place(NativeLayout layout, Rectangle picker, Rectangle menu, Color paper, Color ink, TabRenderer renderer, bool drawBand)
    {
        var canvas = NativeLayout.ClientScreenBounds(Canvas);
        if (canvas.Width <= 0 || canvas.Height <= 0) { Hide(); return; }
        var scale = layout.Dpi == 0 ? 96u : layout.Dpi;
        bool rescale = dpi != scale;
        if (rescale)
        {
            dpi = scale;
            if (titleFont != null) titleFont.Dispose();
            if (labelFont != null) labelFont.Dispose();
            titleFont = new Font("Segoe UI", Px(26), FontStyle.Bold, GraphicsUnit.Pixel);
            labelFont = new Font("Segoe UI", Px(16), FontStyle.Regular, GraphicsUnit.Pixel);
        }
        Color guideInk = renderer.HighContrast ? SystemColors.WindowText : renderer.Artwork.WordmarkInk(paper);
        bool artChanged = renderer != palette || guideInk != accent;
        if (artChanged)
        {
            var sheet = TintGuides(renderer.Artwork.StartGuides, guideInk);
            if (guides != null) guides.Dispose();
            guides = sheet;
            palette = renderer;
        }
        int? nextPicker = picker.IsEmpty ? (int?)null : picker.Left + picker.Width / 2 - canvas.Left;
        int? nextMenu = menu.IsEmpty ? (int?)null : menu.Left + menu.Width / 2 - canvas.Left;
        bool repaint = rescale || bottom != layout.AtBottom || nextPicker != pickerX || nextMenu != menuX ||
            paper != BackColor || ink != ForeColor || artChanged || inlineBand != drawBand;
        inlineBand = drawBand;
        bottom = layout.AtBottom;
        pickerX = nextPicker;
        menuX = nextMenu;
        BackColor = paper; ForeColor = ink; accent = guideInk;
        var client = new Rectangle(Point.Empty, canvas.Size);
        if (NativeLayout.Bounds(Handle, Canvas) != client) NativeLayout.Move(Handle, client);
        if (repaint) Invalidate();
        if (!Visible) Show();
        RaiseAboveSiblings(Handle, Canvas);
    }
    private int Px(int value) { return HostChrome.Px(value, dpi); }
    private static Bitmap TintGuides(Bitmap source, Color ink)
    {
        var sheet = new Bitmap(source.Width, source.Height, PixelFormat.Format32bppPArgb);
        using (var g = Graphics.FromImage(sheet))
        using (var tint = new ImageAttributes())
        {
            tint.SetColorMatrix(new ColorMatrix { Matrix00 = 0, Matrix11 = 0, Matrix22 = 0,
                Matrix40 = ink.R / 255f, Matrix41 = ink.G / 255f, Matrix42 = ink.B / 255f });
            g.DrawImage(source, new Rectangle(Point.Empty, sheet.Size), 0, 0, source.Width, source.Height, GraphicsUnit.Pixel, tint);
        }
        return sheet;
    }
    private void PaintScene(Graphics g, int protectedRight, int top)
    {
        int available = ClientSize.Width - protectedRight;
        if (palette.HighContrast || available < Px(64) || ClientSize.Height <= top) return;
        var art = palette.Artwork.StartScene;
        double scale = Math.Min(Math.Min(available, Px(1080)) / (double)art.Width,
            (ClientSize.Height - top) / (double)art.Height);
        int w = Math.Max(1, (int)Math.Round(scale * art.Width)), h = Math.Max(1, (int)Math.Round(scale * art.Height));
        var area = new Rectangle(ClientSize.Width - w, top, w, h);
        ThemeSprites.Draw(g, art, area, InterpolationMode.HighQualityBilinear);
        var clear = Color.FromArgb(0, BackColor);
        var left = new Rectangle(area.Left, area.Top, Math.Max(1, w / 4), h);
        var foot = new Rectangle(area.Left, area.Bottom - Math.Max(1, h / 4), w, Math.Max(1, h / 4));
        using (var fade = new LinearGradientBrush(left, BackColor, clear, LinearGradientMode.Horizontal))
        { fade.WrapMode = WrapMode.TileFlipXY; g.FillRectangle(fade, left); }
        using (var fade = new LinearGradientBrush(foot, clear, BackColor, LinearGradientMode.Vertical))
        { fade.WrapMode = WrapMode.TileFlipXY; g.FillRectangle(fade, foot); }
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        var g = e.Graphics;
        g.Clear(BackColor);
        int width = ClientSize.Width, height = ClientSize.Height;
        if (palette == null || width < 2 || height < 2) return;
        int band = inlineBand ? Math.Min(height, TabRenderer.CornerRadius(dpi)) : 0;

        // When native navigation sits between the tools and the paper, keep the
        // two tips on the paper edge in the same order and at their original spacing.
        int margin = Math.Min(Px(8), (width - 1) / 2);
        int right = width - 1 - margin;
        int p = pickerX ?? menuX ?? margin, m = menuX ?? p;
        int spread = Math.Min(Math.Abs(p - m), right - margin);
        int left = Math.Max(margin, Math.Min(Math.Min(p, m), right - spread));
        int picker = p < m ? left : left + spread, menu = m < p ? left : left + spread;
        int x = Math.Min(width / 3, Math.Max(Px(48), left + spread + Px(36)));
        // Reserve the same left-hand footprint for every theme at either dock.
        PaintScene(g, Math.Min(width, x + Px(190)), band);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        if (band > 0)
        {
            var state = g.Save();
            g.SetClip(new Rectangle(0, 0, width, band), CombineMode.Intersect);
            using (var outline = TabRenderer.TabOutline(width, band, Math.Min(band, width / 2), true))
            using (var brush = new SolidBrush(palette.StartBand)) g.FillPath(brush, outline);
            g.Restore(state);
        }
        int row = Math.Min(Px(34), (height - band) / 5);
        if (row <= 0) return;
        int brandHeight = Math.Min(Math.Min(Px(28), row), (width - x) / 5);
        int gap = Math.Min(Px(10), row / 3);
        int groupHeight = brandHeight + gap + row * 3 + gap;
        int inset = Math.Max(0, Math.Min(Px(54), (height - band - groupHeight) / 3));
        int top = bottom ? height - inset - groupHeight : band + inset;
        var heading = new Rectangle(x, top + brandHeight + gap, width - x, row + gap);
        var first = new Rectangle(x, heading.Bottom, heading.Width, row);
        var second = new Rectangle(x, first.Bottom, heading.Width, row);
        var pick = bottom ? second : first;
        var bookmark = bottom ? first : second;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        using (var pen = new Pen(accent, Math.Max(1.5f, dpi / 60f)) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
        {
            if (pickerX.HasValue) DrawArrow(g, pen, picker, pick, band);
            if (menuX.HasValue) DrawArrow(g, pen, menu, bookmark, band);
        }
        if (brandHeight > 0)
            MenuLogo.Draw(g, new Rectangle(x, top, MenuLogo.WidthForHeight(brandHeight), brandHeight), BackColor, palette);
        int size = Math.Min(Px(16), row);
        DrawGlyph(g, 1, new Rectangle(x, pick.Top + (row - size) / 2, size, size));
        DrawGlyph(g, 2, new Rectangle(x, bookmark.Top + (row - size) / 2, size, size));
        int indent = Math.Min(heading.Width, size + Px(5));
        pick = Rectangle.FromLTRB(x + indent, pick.Top, pick.Right, pick.Bottom);
        bookmark = Rectangle.FromLTRB(x + indent, bookmark.Top, bookmark.Right, bookmark.Bottom);
        const TextFormatFlags flags = TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine |
            TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix;
        TextRenderer.DrawText(g, "No tabs open", titleFont, heading, ForeColor, flags);
        TextRenderer.DrawText(g, "Pick a page", labelFont, pick, ForeColor, flags);
        TextRenderer.DrawText(g, "Open a bookmark", labelFont, bookmark, ForeColor, flags);
    }
    private void DrawGlyph(Graphics g, int cell, Rectangle bounds)
    {
        g.DrawImage(guides, bounds, 32 * cell, 0, 32, 32, GraphicsUnit.Pixel);
    }
    private void DrawArrow(Graphics g, Pen pen, int x, Rectangle label, int band)
    {
        int direction = bottom ? -1 : 1;
        int edge = bottom ? ClientSize.Height - 1 : band;
        int y = label.Top + label.Height / 2;
        int start = Math.Max(0, label.Left - Px(9));
        int bend = Math.Min(Px(15), Math.Abs(y - edge) / 3);
        int turn = Math.Sign(start - x) * Math.Min(bend, Math.Abs(start - x));
        int head = Math.Max(1, Math.Min(Px(12), Math.Abs(edge - y)));
        using (var path = new GraphicsPath())
        {
            path.AddLine(start, y, x + turn, y);
            path.AddBezier(x + turn, y, x, y, x, y, x, y - direction * bend);
            path.AddLine(x, y - direction * bend, x, edge + direction * head / 2);
            g.DrawPath(pen, path);
        }
        var saved = g.Save();
        g.TranslateTransform(x, bottom ? edge + 1 : edge);
        if (bottom) g.ScaleTransform(1, -1);
        DrawGlyph(g, 0, new Rectangle(-head / 2, 0, head, head));
        g.Restore(saved);
    }
    internal void GuardEditorFocus(IntPtr focused)
    {
        if (focused != Handle && (focused == Canvas || IsChild(Canvas, focused))) Focus();
    }
    protected override void OnMouseDown(MouseEventArgs e) { Focus(); base.OnMouseDown(e); }
    protected override void WndProc(ref Message message)
    {
        // These messages normally fall through to a Win32 parent. Our native parent
        // is the real paper, including its editing context menu and wheel scrolling.
        switch (message.Msg)
        {
            case 0x007B: // WM_CONTEXTMENU
            case 0x0102: // WM_CHAR
            case 0x020A: // WM_MOUSEWHEEL
            case 0x020E: // WM_MOUSEHWHEEL
            case 0x0300: // WM_CUT
            case 0x0301: // WM_COPY
            case 0x0302: // WM_PASTE
            case 0x0303: // WM_CLEAR
            case 0x0304: // WM_UNDO
                message.Result = IntPtr.Zero;
                return;
        }
        base.WndProc(ref message);
    }
    protected override bool ProcessCmdKey(ref Message msg, Keys keys)
    {
        if (keys == Keys.Tab || keys == (Keys.Shift | Keys.Tab)) { focusPicker(); return true; }
        return base.ProcessCmdKey(ref msg, keys);
    }
    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            if (guides != null) guides.Dispose();
            if (titleFont != null) titleFont.Dispose();
            if (labelFont != null) labelFont.Dispose();
        }
        base.Dispose(disposing);
    }
    private static void RaiseAboveSiblings(IntPtr handle, IntPtr parent)
    {
        if (GetWindow(parent, 5) != handle) SetWindowPos(handle, IntPtr.Zero, 0, 0, 0, 0, 0x0013);
    }
    [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr window, uint command);
    [DllImport("user32.dll")] private static extern bool IsChild(IntPtr window, IntPtr child);
    [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr window, IntPtr after, int x, int y, int w, int h, uint flags);
}
