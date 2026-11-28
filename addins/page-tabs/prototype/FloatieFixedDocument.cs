using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Xps.Packaging;
using GdiColor = System.Drawing.Color;
using XpsPath = System.Windows.Shapes.Path;

// Keep OneNote's own glyph runs, vector shapes and pictures together. The fixed
// document retains its text model, so selection follows the original glyph positions.
internal sealed class FloatieFixedDocument : IDisposable
{
    private XpsDocument package;
    private readonly DocumentViewer viewer;
    internal FrameworkElement View { get { return viewer; } }
    internal Size ContentSize { get; private set; }

    internal static FloatieFixedDocument TryOpen(string path, GdiColor paper, GdiColor ink)
    {
        if (String.IsNullOrEmpty(path)) return null;
        XpsDocument source = null;
        try
        {
            source = new XpsDocument(path, FileAccess.Read);
            var document = new FloatieFixedDocument(source, paper, ink);
            source = null;
            return document;
        }
        catch (Exception e)
        {
            if (!(e is IOException || e is UnauthorizedAccessException || e is FormatException ||
                e is InvalidOperationException || e is ArgumentException || e is NotSupportedException ||
                e is XamlParseException || e is System.Xml.XmlException || e is ExternalException ||
                e is System.Windows.Xps.XpsException)) throw;
            return null;
        }
        finally { if (source != null) source.Close(); }
    }

    private FloatieFixedDocument(XpsDocument source, GdiColor paper, GdiColor ink)
    {
        package = source;
        var sequence = source.GetFixedDocumentSequence();
        if (sequence == null) throw new InvalidDataException("The export has no fixed pages.");
        var background = new SolidColorBrush(Color.FromRgb(paper.R, paper.G, paper.B));
        var foreground = new SolidColorBrush(Color.FromRgb(ink.R, ink.G, ink.B));
        var bounds = new List<Rect>();
        var pages = new List<FixedPage>();
        Rect extent = Rect.Empty;
        foreach (DocumentReference reference in sequence.References)
            foreach (PageContent pageContent in reference.GetDocument(false).Pages)
            {
                var page = pageContent.GetPageRoot(false);
                // Keep the cropped page inline. A URI-backed PageContent can queue
                // its own reload that runs after the viewer and export are closed.
                pageContent.Source = null;
                pageContent.Child = page;
                var sheet = new Rect(0, 0, page.Width, page.Height);
                page.Measure(sheet.Size);
                page.Arrange(sheet);
                bool first = true;
                var used = InkBounds(page, page, sheet, foreground, ref first);
                used.Intersect(sheet);
                extent.Union(used);
                pages.Add(page);
                bounds.Add(used);
            }
        if (extent.IsEmpty) throw new InvalidDataException("The export has no visible content.");

        // Preserve the left edge between sheets, including continuation indents.
        const int inset = 8;
        double left = Math.Floor(extent.Left) - inset, width = Math.Ceiling(extent.Right) - left + inset;
        double total = 0;
        for (int i = 0; i < pages.Count; i++)
        {
            var page = pages[i];
            var used = bounds[i];
            double top = used.IsEmpty ? 0 : Math.Floor(used.Top) - inset;
            double height = used.IsEmpty ? 2 * inset : Math.Ceiling(used.Bottom) - top + inset;
            foreach (UIElement child in page.Children)
            {
                var offsets = new TransformGroup();
                if (child.RenderTransform != null) offsets.Children.Add(child.RenderTransform);
                offsets.Children.Add(new TranslateTransform(-left, -top));
                child.RenderTransform = offsets;
            }
            page.Background = background;
            page.ClipToBounds = true;
            page.Width = width;
            page.Height = height;
            total += height;
        }
        ContentSize = new Size(width, total);
        var scroll = new FrameworkElementFactory(typeof(ScrollViewer), "PART_ContentHost");
        scroll.SetValue(ScrollViewer.CanContentScrollProperty, true);
        scroll.SetValue(Control.BackgroundProperty, background);
        scroll.SetValue(ScrollViewer.HorizontalScrollBarVisibilityProperty, ScrollBarVisibility.Hidden);
        scroll.SetValue(ScrollViewer.VerticalScrollBarVisibilityProperty, ScrollBarVisibility.Hidden);
        viewer = new DocumentViewer {
            Background = background, Document = sequence, ShowPageBorders = false,
            HorizontalPageSpacing = 0, VerticalPageSpacing = 0, MaxPagesAcross = 1,
            Template = new ControlTemplate(typeof(DocumentViewer)) { VisualTree = scroll },
            BorderThickness = new Thickness(0), Focusable = true
        };
        viewer.SizeChanged += (s, e) => {
            // A small document can initially report the print paper's extent
            // while loading. Base scrollbars on the known cropped dimensions.
            var viewport = viewer.Template.FindName("PART_ContentHost", viewer) as ScrollViewer;
            if (viewport == null) return;
            bool vertical = ContentSize.Height > e.NewSize.Height + .01;
            bool horizontal = ContentSize.Width + (vertical ? SystemParameters.VerticalScrollBarWidth : 0) > e.NewSize.Width + .01;
            vertical = ContentSize.Height + (horizontal ? SystemParameters.HorizontalScrollBarHeight : 0) > e.NewSize.Height + .01;
            viewport.HorizontalScrollBarVisibility = horizontal ? ScrollBarVisibility.Visible : ScrollBarVisibility.Hidden;
            viewport.VerticalScrollBarVisibility = vertical ? ScrollBarVisibility.Visible : ScrollBarVisibility.Hidden;
        };
        viewer.AddHandler(Hyperlink.RequestNavigateEvent, new RequestNavigateEventHandler((s, e) => e.Handled = true), true);
        InstallCopyMenu();
    }

    private static Rect InkBounds(Visual visual, FixedPage page, Rect sheet, Brush foreground, ref bool first)
    {
        var shape = visual as XpsPath;
        var glyphs = visual as Glyphs;
        if (glyphs != null || shape != null || visual is Image)
        {
            var element = (UIElement)visual;
            var local = VisualTreeHelper.GetContentBounds(element);
            if (local.IsEmpty) return Rect.Empty;
            var rect = element.TransformToAncestor(page).TransformBounds(local);
            // Some publishers paint an explicit sheet-sized solid rectangle ahead
            // of the content. It sets paper color and must not set the crop.
            if (first && shape != null && shape.Fill is SolidColorBrush && shape.Stroke == null &&
                rect.Contains(Rect.Inflate(sheet, -1, -1)) && shape.Data != null &&
                shape.Data.FillContainsWithDetail(new RectangleGeometry(Rect.Inflate(local, -.5, -.5))) == IntersectionDetail.FullyContains)
            {
                shape.Fill = null; // FixedPage.Background supplies the resolved paper.
                return Rect.Empty;
            }
            first = false;
            if (glyphs != null && IsPrintBlack(glyphs.Fill)) glyphs.Fill = foreground;
            if (shape != null)
            {
                if (IsPrintBlack(shape.Stroke)) shape.Stroke = foreground;
                if (IsPrintBlack(shape.Fill)) shape.Fill = foreground;
            }
            return rect;
        }
        var result = Rect.Empty;
        for (int i = 0; i < VisualTreeHelper.GetChildrenCount(visual); i++)
            result.Union(InkBounds((Visual)VisualTreeHelper.GetChild(visual, i), page, sheet, foreground, ref first));
        var clip = VisualTreeHelper.GetClip(visual);
        if (clip != null && visual != page) result.Intersect(visual.TransformToAncestor(page).TransformBounds(clip.Bounds));
        return result;
    }

    private static bool IsPrintBlack(Brush brush)
    {
        var solid = brush as SolidColorBrush;
        return solid != null && solid.Color == Colors.Black;
    }

    private void InstallCopyMenu()
    {
        var menu = new ContextMenu();
        menu.Items.Add(new MenuItem { Header = "_Copy", Command = ApplicationCommands.Copy, CommandTarget = viewer });
        var copyImage = new MenuItem { Header = "Copy _image", Visibility = Visibility.Collapsed };
        menu.Items.Add(copyImage);
        menu.Items.Add(new MenuItem { Header = "Select _all", Command = ApplicationCommands.SelectAll, CommandTarget = viewer });
        BitmapSource image = null;
        viewer.ContextMenu = menu;
        viewer.ContextMenuOpening += (sender, e) => {
            image = null;
            for (var node = Mouse.DirectlyOver as Visual; node != null && node != viewer; node = VisualTreeHelper.GetParent(node) as Visual)
            {
                var raster = node as Image;
                var path = node as XpsPath;
                var brush = path == null ? null : path.Fill as ImageBrush;
                image = raster != null ? raster.Source as BitmapSource : brush == null ? null : brush.ImageSource as BitmapSource;
                if (image != null) break;
            }
            copyImage.Visibility = image == null ? Visibility.Collapsed : Visibility.Visible;
        };
        copyImage.Click += delegate {
            if (image == null) return;
            var data = new DataObject();
            data.SetImage(image);
            var copying = new DataObjectCopyingEventArgs(data, false);
            viewer.RaiseEvent(copying);
            if (copying.CommandCancelled) return;
            try { Clipboard.SetDataObject(data, true); }
            catch (ExternalException) { System.Media.SystemSounds.Beep.Play(); }
        };
    }

    public void Dispose()
    {
        if (package == null) return;
        viewer.Document = null;
        package.Close();
        package = null;
    }
}
