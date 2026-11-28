using System;
using System.Drawing;
using System.Windows.Forms;

// MoreTabs and its owning OneNote frame run on different UI threads. Keep
// one nonactivating title window and hide it when the mouse opens a menu.
internal sealed class FloatieTitleTip : Form
{
    private const TextFormatFlags Flags = TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding |
        TextFormatFlags.WordBreak | TextFormatFlags.EndEllipsis;
    private FloatiePageButton source;

    internal FloatieTitleTip()
    {
        AutoScaleMode = AutoScaleMode.None;
        FormBorderStyle = FormBorderStyle.None;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.Manual;
        BackColor = SystemColors.Info;
        ForeColor = SystemColors.InfoText;
        Font = SystemFonts.StatusFont;
        AccessibleRole = AccessibleRole.ToolTip;
        DoubleBuffered = true;
    }

    protected override bool ShowWithoutActivation { get { return true; } }
    protected override CreateParams CreateParams
    {
        get
        {
            var cp = base.CreateParams;
            cp.ExStyle |= 0x08000000 | 0x00000080 | 0x00000020; // NOACTIVATE, TOOLWINDOW, TRANSPARENT
            return cp;
        }
    }

    internal void ShowTitle(FloatiePageButton icon)
    {
        if (IsDisposed || icon.IsDisposed || !icon.Visible || String.IsNullOrEmpty(icon.NoteTitle)) return;
        if (Visible && source == icon && Text == icon.NoteTitle) return;
        source = icon;
        Text = AccessibleName = icon.NoteTitle;
        uint dpi = icon.Palette == null ? 96u : icon.Palette.Dpi;
        var anchor = icon.RectangleToScreen(icon.ClientRectangle);
        var work = Screen.FromRectangle(anchor).WorkingArea;
        Padding = new Padding(HostChrome.Px(5, dpi), HostChrome.Px(3, dpi), HostChrome.Px(5, dpi), HostChrome.Px(3, dpi));
        int maxWidth = Math.Min(work.Width, HostChrome.Px(420, dpi));
        Size measured;
        using (var graphics = icon.CreateGraphics())
            measured = TextRenderer.MeasureText(graphics, Text, Font, new Size(Math.Max(1, maxWidth - Padding.Horizontal), 0), Flags);
        var size = new Size(Math.Min(maxWidth, measured.Width + Padding.Horizontal),
            Math.Min(work.Height, measured.Height + Padding.Vertical));
        var point = new Point(anchor.Left, anchor.Bottom);
        if (work.IntersectsWith(anchor))
        {
            point.X = Math.Max(work.Left, Math.Min(point.X, work.Right - size.Width));
            if (point.Y + size.Height > work.Bottom) point.Y = Math.Max(work.Top, anchor.Top - size.Height);
        }
        Bounds = new Rectangle(point, size);
        if (!Visible) Show(new OneNoteFrameOwner(NativeLayout.RootOf(icon.Handle)));
        Invalidate();
    }

    internal void RefreshTitle(FloatiePageButton icon) { if (source == icon) ShowTitle(icon); }

    internal void HideTitle(FloatiePageButton icon)
    {
        if (source != icon) return;
        source = null;
        if (!IsDisposed && Visible) Hide();
    }

    protected override void WndProc(ref Message m)
    {
        if (m.Msg == 0x0084) { m.Result = (IntPtr)(-1); return; } // HTTRANSPARENT
        if (m.Msg == 0x0021) { m.Result = (IntPtr)3; return; } // MA_NOACTIVATE
        base.WndProc(ref m);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        ControlPaint.DrawBorder(e.Graphics, ClientRectangle, SystemColors.WindowFrame, ButtonBorderStyle.Solid);
        TextRenderer.DrawText(e.Graphics, Text, Font, DisplayRectangle, ForeColor, Flags);
    }
}
