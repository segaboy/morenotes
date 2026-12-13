using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Controls;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using System.Windows.Input;
using Wpf = System.Windows;
using WpfButton = System.Windows.Controls.Button;

// The popup and its native window region use physical screen pixels.
// The document and header inside the region use WPF device-independent units.
internal sealed class FloatieViewer : Form
{
    internal ScrollViewer Viewport { get; private set; }
    internal FloatieArchiveView Archive { get; private set; }
    private Wpf.FrameworkElement documentView;
    private FloatieXpsExport native;
    internal readonly WpfButton OpenTabButton;
    internal readonly TextBlock RenderMode;
    internal Rectangle CalloutBody { get; private set; }
    internal Rectangle PageBounds { get { return host.Bounds; } }
    internal Point PointerTip { get; private set; }

    private const int Inset = 4;
    private readonly ElementHost host;
    private Wpf.Size documentSize;
    private readonly Wpf.Size headerSize;
    private readonly uint dpi;
    private readonly Color outline, paper;
    private GraphicsPath silhouette;
    private PointF[] pointer;
    private uint shapeDpi;
    private bool closing, changingView;

    internal FloatieViewer(string pageXml, string fallbackTitle, TabRenderer palette,
        BookmarkLocation sourceLocation = null, Action openInTab = null, Func<string, Color, Color> readPaper = null,
        Action<string> publishLayout = null, Func<string> readBinary = null, Action<string> publishArchive = null,
        Func<Color, FloatieWebArchive> captureCanvas = null)
    {
        var page = new FloatieContent(pageXml, fallbackTitle, palette, readPaper: readPaper,
            readBinary: readBinary);
        dpi = palette.Dpi;
        paper = page.Background;
        outline = palette.HighContrast ? palette.Ink : Color.FromArgb(140, palette.Ink);
        var content = new Grid { Background = FloatieContent.Brush(paper) };
        // The paper is a visible rounded surface beside the pill. Its padding and radius
        // are independent so both keep the shared tab profile at every monitor scale.
        double pageRadius = TabRenderer.CornerRadius(96);
        content.SizeChanged += delegate {
            content.Clip = new Wpf.Media.RectangleGeometry(new Wpf.Rect(content.RenderSize), pageRadius, pageRadius);
        };
        content.RowDefinitions.Add(new RowDefinition { Height = Wpf.GridLength.Auto });
        content.RowDefinitions.Add(new RowDefinition());
        if (openInTab != null)
        {
            OpenTabButton = new FloatieTabButton(sourceLocation, page.Title, palette) { Margin = new Wpf.Thickness(Inset) };
            OpenTabButton.Click += delegate {
                if (IsDisposed || Disposing) return;
                Close();
                if (IsDisposed) openInTab();
            };
            OpenTabButton.Measure(new Wpf.Size(Double.PositiveInfinity, Double.PositiveInfinity));
            if (captureCanvas == null)
            {
                headerSize = OpenTabButton.DesiredSize;
                content.Children.Add(OpenTabButton);
            }
            else
            {
                var header = new DockPanel();
                RenderMode = new TextBlock { Text = "Loading page…", Foreground = FloatieContent.Brush(page.Foreground),
                    FontSize = 11, VerticalAlignment = Wpf.VerticalAlignment.Center, Margin = new Wpf.Thickness(8,0,4,0) };
                header.Children.Add(RenderMode);
                header.Children.Add(OpenTabButton);
                header.Measure(new Wpf.Size(Double.PositiveInfinity, Double.PositiveInfinity));
                headerSize = header.DesiredSize;
                content.Children.Add(header);
            }
        }
        content.PreviewKeyDown += delegate(object sender, System.Windows.Input.KeyEventArgs args) {
            if (args.Key == Key.Escape) { args.Handled = true; Close(); }
        };

        AccessibleName = Text = page.Title;
        FormBorderStyle = FormBorderStyle.None;
        StartPosition = FormStartPosition.Manual;
        AutoScaleMode = AutoScaleMode.None;
        ShowInTaskbar = false;
        BackColor = palette.Surface;
        DoubleBuffered = true;
        var pageFrame = new Grid { Background = FloatieContent.Brush(BackColor) };
        pageFrame.Children.Add(content);
        host = new ElementHost { Child = pageFrame, BackColor = BackColor, AccessibleName = page.Title };
        Controls.Add(host);
        try
        {
            // Only a layout-only source can use the fixed document viewer.
            if (publishArchive == null && publishLayout != null)
                native = FloatieXpsExport.Open(publishLayout, paper, page.Foreground);
            if (native != null)
            {
                documentView = native.Page.View;
                documentSize = native.Page.ContentSize;
            }
            else if (publishArchive != null)
            {
                documentSize = new Wpf.Size(600, 400);
                Archive = new FloatieArchiveView(publishArchive, paper, page.Foreground, () => {
                    if (IsDisposed || Disposing || Archive == null) return;
                    if (RenderMode != null) RenderMode.Text = "Text preview";
                    var previous = Archive;
                    Archive = null;
                    changingView = true;
                    try
                    {
                        content.Children.Remove(previous);
                        previous.Dispose();
                        try
                        {
                            ShowText(content, page);
                        }
                        catch (Exception)
                        {
                            documentView = new TextBlock { Text = "OneNote could not read this page. Reopen the Floatie to try again.",
                                Margin = new Wpf.Thickness(8), TextWrapping = Wpf.TextWrapping.Wrap,
                                Foreground = FloatieContent.Brush(page.Foreground) };
                        }
                        Grid.SetRow(documentView, 1);
                        content.Children.Add(documentView);
                        content.UpdateLayout();
                        documentView.Focus();
                    }
                    finally { changingView = false; }
                }, captureCanvas == null ? (Func<FloatieWebArchive>)null : () => captureCanvas(paper),
                    isCanvas => { if (RenderMode != null) RenderMode.Text = isCanvas ? "OneNote canvas" : "HTML fallback"; });
                documentView = Archive;
            }
            else ShowText(content, page);
            Grid.SetRow(documentView, 1);
            content.Children.Add(documentView);
        }
        catch { Dispose(); throw; }
    }

    private void ShowText(Grid content, FloatieContent page)
    {
        var body = page.Body;
        body.Measure(new Wpf.Size(Double.PositiveInfinity, Double.PositiveInfinity));
        documentSize = body.DesiredSize;
        Viewport = new ScrollViewer {
            Background = content.Background, HorizontalScrollBarVisibility = ScrollBarVisibility.Auto,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto, CanContentScroll = false, Focusable = true
        };
        new FloatieSelection(Viewport, body);
        documentView = Viewport;
    }

    internal bool ShowAnchored(IntPtr frame, Rectangle hostClientScreen, Rectangle iconScreen, bool atBottom)
    {
        if (frame == IntPtr.Zero || !Place(hostClientScreen, iconScreen, atBottom)) return false;
        Show(new OneNoteFrameOwner(frame));
        // The HWND now identifies its monitor and WPF's effective DPI.
        Reanchor(hostClientScreen, iconScreen, atBottom);
        if (IsDisposed) return false;
        documentView.Focus();
        return true;
    }

    internal void Reanchor(Rectangle hostClientScreen, Rectangle iconScreen, bool atBottom)
    {
        if (!IsDisposed && !Place(hostClientScreen, iconScreen, atBottom)) Close();
    }

    private bool Place(Rectangle owner, Rectangle icon, bool atBottom)
    {
        var source = Wpf.PresentationSource.FromVisual(documentView);
        double scale = source == null || source.CompositionTarget == null ? dpi / 96.0 :
            source.CompositionTarget.TransformToDevice.M11;
        uint screenDpi = (uint)Math.Round(96 * scale);
        int radius = TabRenderer.CornerRadius(screenDpi);
        int inset = HostChrome.Px(Inset, screenDpi);
        int tail = HostChrome.Px(8, screenDpi);
        var content = new Size(2 * inset + (int)Math.Ceiling(Math.Max(documentSize.Width, headerSize.Width) * scale),
            tail + 2 * inset + (int)Math.Ceiling((documentSize.Height + headerSize.Height) * scale));
        var bars = new Size((int)Math.Ceiling(Wpf.SystemParameters.VerticalScrollBarWidth * scale),
            (int)Math.Ceiling(Wpf.SystemParameters.HorizontalScrollBarHeight * scale));
        var bounds = Fit(owner, icon, atBottom, content, bars, tail);
        if (bounds.Width <= 2 * inset || bounds.Height <= tail + 2 * inset) return false;
        var body = new Rectangle(0, atBottom ? 0 : tail, bounds.Width, bounds.Height - tail);
        var tip = new Point(Math.Max(0, Math.Min(bounds.Width - 1, icon.Left + icon.Width / 2 - bounds.Left)),
            atBottom ? bounds.Height - 1 : 0);
        if (Bounds != bounds) Bounds = bounds;
        if (body == CalloutBody && tip == PointerTip && screenDpi == shapeDpi) return true;

        CalloutBody = body;
        PointerTip = tip;
        shapeDpi = screenDpi;
        var shape = CalloutShape(body, tip, radius, out pointer);
        if (silhouette != null) silhouette.Dispose();
        silhouette = shape;
        // Clipping the HWND makes the rounded corners and the space alongside the tip
        // transparent to both painting and mouse input over the underlying OneNote editor.
        Region = new Region(shape);
        host.Bounds = Rectangle.Inflate(body, -inset, -inset);
        Invalidate();
        return true;
    }

    private static GraphicsPath CalloutShape(Rectangle body, Point tip, int radius, out PointF[] pointer)
    {
        float left = body.Left, right = body.Right;
        float top = body.Top, bottom = body.Bottom;
        float r = Math.Min(radius, Math.Min((right - left) / 2, (bottom - top) / 2));
        float d = 2 * r;
        float half = Math.Min(radius, (right - left - d) / 2);
        float baseX = Math.Max(left + r + half, Math.Min(tip.X, right - r - half));
        bool above = tip.Y < top;
        float shoulder = above ? top : bottom;
        pointer = new[] {
            new PointF(baseX - half, shoulder), new PointF(tip.X, tip.Y + .5f), new PointF(baseX + half, shoulder)
        };
        var path = new GraphicsPath();
        path.AddArc(left, top, d, d, 180, 90);
        if (above) path.AddLines(pointer);
        path.AddArc(right - d, top, d, d, 270, 90);
        path.AddArc(right - d, bottom - d, d, d, 0, 90);
        if (!above) path.AddLines(new[] { pointer[2], pointer[1], pointer[0] });
        path.AddArc(left, bottom - d, d, d, 90, 90);
        path.CloseFigure();
        return path;
    }

    internal static Rectangle Fit(Rectangle host, Rectangle icon, bool atBottom, Size contentSize, Size scrollbarSize, int tailHeight)
    {
        if (!host.IntersectsWith(icon) || icon.Width <= 0 || icon.Height <= 0) return Rectangle.Empty;
        // The pointer touches the icon. Mirror the distance from the icon to the
        // flat edge of the card at the far edge of the OneNote client area.
        int heightLimit = (atBottom ? icon.Top - host.Top : host.Bottom - icon.Bottom) - tailHeight;
        if (heightLimit <= 0) return Rectangle.Empty;
        bool vertical = contentSize.Height > heightLimit;
        bool horizontal = contentSize.Width + (vertical ? scrollbarSize.Width : 0) > host.Width;
        vertical = contentSize.Height + (horizontal ? scrollbarSize.Height : 0) > heightLimit;
        int width = Math.Min(host.Width, contentSize.Width + (vertical ? scrollbarSize.Width : 0));
        int height = Math.Min(heightLimit, contentSize.Height + (horizontal ? scrollbarSize.Height : 0));
        // Start the card a little left of its icon so the pointer usually falls on a flat edge.
        int preferredLeft = icon.Left - Math.Min(icon.Width, width / 4);
        return new Rectangle(Math.Max(host.Left, Math.Min(preferredLeft, host.Right - width)),
            atBottom ? icon.Top - height : icon.Bottom, width, height);
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        if (silhouette == null) return;
        e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
        using (var fill = new SolidBrush(paper)) e.Graphics.FillPolygon(fill, pointer);
        // A native window region discards the outside half of a centered stroke.
        // Paint a full one-DIP outline inside the region, just like the pill border.
        using (var pen = new Pen(outline, shapeDpi / 96f) { Alignment = PenAlignment.Inset, LineJoin = LineJoin.Round })
            e.Graphics.DrawPath(pen, silhouette);
    }

    protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
    {
        if (keyData != Keys.Escape) return base.ProcessCmdKey(ref msg, keyData);
        Close();
        return true;
    }

    protected override void OnFormClosing(FormClosingEventArgs e)
    {
        closing = true;
        base.OnFormClosing(e);
        if (e.Cancel) closing = false;
    }

    protected override void OnDeactivate(EventArgs e)
    {
        base.OnDeactivate(e);
        if (Visible && !Disposing && !closing && !changingView) Close();
    }

    protected override void Dispose(bool disposing)
    {
        closing = true;
        var archive = Archive;
        Archive = null;
        if (disposing && archive != null)
        {
            var parent = archive.Parent as Grid;
            if (parent != null) parent.Children.Remove(archive);
            archive.Dispose();
        }
        if (disposing && silhouette != null) { silhouette.Dispose(); silhouette = null; }
        try { base.Dispose(disposing); }
        finally
        {
            if (disposing && native != null) { native.Dispose(); native = null; }
        }
    }
}
