using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

// Checked stays native for accessibility. Paint the unchecked box and the
// one-shot sync action in the same reserved column, using the menu's text ink.
internal sealed class CloudMenuItem : ToolStripMenuItem
{
    internal readonly bool Toggle;
    internal CloudMenuItem(string text, bool? value, EventHandler click) : base(text,null,click)
    {
        Toggle = value.HasValue;
        Checked = value == true;
        if (Toggle) AccessibleRole = AccessibleRole.CheckButton;
    }

    internal void DrawGlyph(Graphics g, Rectangle text, uint dpi, Color ink)
    {
        bool rtl = RightToLeft == RightToLeft.Yes;
        int column = rtl ? Width - text.Right : text.Left;
        int size = Math.Min(HostChrome.Px(16,dpi),Math.Min(Height-2,column-2));
        if (size < 1) return;
        float center = rtl ? Width-column/2f : column/2f;
        var state = g.Save();
        try
        {
            g.TranslateTransform(center-size/2f,(Height-size)/2f);
            g.ScaleTransform(size/16f,size/16f);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var pen = new Pen(ink,1.35f) { LineJoin=LineJoin.Round, StartCap=LineCap.Round, EndCap=LineCap.Round })
            {
                if (Toggle)
                {
                    using (var box = new GraphicsPath())
                    {
                        box.AddArc(1.5f,1.5f,4,4,180,90);
                        box.AddArc(10.5f,1.5f,4,4,270,90);
                        box.AddArc(10.5f,10.5f,4,4,0,90);
                        box.AddArc(1.5f,10.5f,4,4,90,90);
                        box.CloseFigure();
                        g.DrawPath(pen,box);
                    }
                    pen.Width=1.75f;
                    if (Checked) g.DrawLines(pen,new[]{new PointF(4,8),new PointF(7,11),new PointF(12,5)});
                }
                else
                {
                    // Two clockwise arcs with arrowheads at opposing corners.
                    for (int i=0;i<2;i++)
                    {
                        g.DrawArc(pen,2,2,12,12,195,137);
                        g.DrawLines(pen,new[]{new PointF(10,5.3f),new PointF(13.5f,5.3f),new PointF(13.5f,1.8f)});
                        g.TranslateTransform(16,16);
                        g.RotateTransform(180);
                    }
                }
            }
        }
        finally { g.Restore(state); }
    }
}
