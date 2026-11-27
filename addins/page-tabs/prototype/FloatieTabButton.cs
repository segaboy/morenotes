using System;
using System.Drawing.Imaging;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Gdi = System.Drawing;
using GdiPixelFormat = System.Drawing.Imaging.PixelFormat;

// Notebook, page and section share one keyboard focus stop and one open-in-tab action.
internal sealed class FloatieTabButton : Button
{
    internal FloatieTabButton(BookmarkLocation location, string pageTitle, TabRenderer palette)
    {
        var book = location == null ? null : location.Notebook;
        string bookName = book == null ? "Unknown notebook" : book.Name;
        string sectionName = location == null || location.SectionName == null ? "Unknown section" : location.SectionName;
        var stored = location == null ? Gdi.Color.Empty : location.SectionColor;
        var bookColor = palette.NotebookFill(palette.NotebookCover(book == null ? Gdi.Color.Empty : book.Color,
            book == null ? bookName : book.GroupKey));
        var sectionColor = palette.SectionFill(stored, sectionName);
        var normal = palette.HighContrast ? Gdi.SystemColors.Window : palette.PageFill(stored, sectionName, false, false, false);
        var hover = palette.HighContrast ? Gdi.SystemColors.Highlight : palette.PageFill(stored, sectionName, false, true, false);
        var ink = palette.HighContrast ? Gdi.SystemColors.WindowText : palette.NotebookInk(normal);
        var hoverInk = palette.HighContrast ? Gdi.SystemColors.HighlightText : palette.NotebookInk(hover);
        var normalGlyph = OpenGlyph(palette, ink, normal, false);
        var hoverGlyph = OpenGlyph(palette, hoverInk, hover, true);
        int radius = TabRenderer.CornerRadius(96);

        var bookText = Label(bookName, palette.NotebookInk(bookColor));
        var title = Label(pageTitle, ink);
        title.Padding = new Thickness(7, 4, 1, 3);
        var sectionText = Label(sectionName, palette.NotebookInk(sectionColor));
        var bookCell = new Border { Child = bookText, Background = FloatieContent.Brush(bookColor),
            CornerRadius = new CornerRadius(radius - 1, 0, 0, radius - 1) };
        var sectionCell = new Border { Child = sectionText, Background = FloatieContent.Brush(sectionColor),
            CornerRadius = new CornerRadius(0, radius - 1, radius - 1, 0) };
        var glyph = new Image { Source = normalGlyph, Width = 18, Height = 18, Margin = new Thickness(0, 2, 4, 0),
            VerticalAlignment = VerticalAlignment.Center };
        var stripe = new Border { Height = 3, VerticalAlignment = VerticalAlignment.Top,
            Background = FloatieContent.Brush(sectionColor), IsHitTestVisible = false };
        var cells = new Grid { ClipToBounds = true };
        cells.ColumnDefinitions.Add(TextColumn(bookText, 196));
        cells.ColumnDefinitions.Add(TextColumn(title, 320));
        cells.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
        cells.ColumnDefinitions.Add(TextColumn(sectionText, 196));
        Grid.SetColumn(title, 1);
        Grid.SetColumn(glyph, 2);
        Grid.SetColumn(sectionCell, 3);
        Grid.SetColumn(stripe, 1);
        Grid.SetColumnSpan(stripe, 2);
        cells.Children.Add(bookCell);
        cells.Children.Add(title);
        cells.Children.Add(glyph);
        cells.Children.Add(sectionCell);
        cells.Children.Add(stripe);

        var frame = new Border { Child = cells, CornerRadius = new CornerRadius(radius), BorderThickness = new Thickness(1) };
        Content = frame;
        Template = new ControlTemplate(typeof(Button)) { VisualTree = new FrameworkElementFactory(typeof(ContentPresenter)) };
        HorizontalAlignment = HorizontalAlignment.Right;
        UseLayoutRounding = SnapsToDevicePixels = true;
        Cursor = Cursors.Hand;
        ToolTip = "Open " + pageTitle + " in a new tab" + Environment.NewLine + bookName + " / " + sectionName;
        AutomationProperties.SetName(this, "Open " + pageTitle + " in a new tab");
        AutomationProperties.SetHelpText(this, "Open this Floatie for editing in OneNote.");
        Action refresh = delegate {
            bool hot = IsKeyboardFocused || IsMouseOver;
            frame.Background = FloatieContent.Brush(hot ? hover : normal);
            frame.BorderBrush = FloatieContent.Brush(hot ? hoverInk : palette.HighContrast ? ink : palette.GroupButtonFill(normal));
            title.Foreground = FloatieContent.Brush(hot ? hoverInk : ink);
            glyph.Source = hot ? hoverGlyph : normalGlyph;
        };
        MouseEnter += delegate { refresh(); };
        MouseLeave += delegate { refresh(); };
        IsKeyboardFocusedChanged += delegate { refresh(); };
        refresh();
    }

    private static TextBlock Label(string text, Gdi.Color ink)
    {
        return new TextBlock { Text = text.Replace('\r', ' ').Replace('\n', ' '), Foreground = FloatieContent.Brush(ink),
            FontFamily = new FontFamily("Segoe UI"), FontSize = 12, Padding = new Thickness(7, 3, 7, 3),
            VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis };
    }

    // Short labels take only their natural width. In a narrow window the labels share the
    // available space proportionally, while the separate auto column keeps the action visible.
    private static ColumnDefinition TextColumn(TextBlock label, double limit)
    {
        label.Measure(new Size(Double.PositiveInfinity, Double.PositiveInfinity));
        double width = Math.Min(Math.Ceiling(label.DesiredSize.Width), limit);
        return new ColumnDefinition { Width = new GridLength(width, GridUnitType.Star), MaxWidth = width };
    }

    private static BitmapSource OpenGlyph(TabRenderer palette, Gdi.Color ink, Gdi.Color face, bool hovered)
    {
        int size = HostChrome.Px(18, palette.Dpi);
        var bounds = new Gdi.Rectangle(0, 0, size, size);
        using (var bitmap = new Gdi.Bitmap(size, size, GdiPixelFormat.Format32bppPArgb))
        {
            using (var graphics = Gdi.Graphics.FromImage(bitmap))
                palette.PaintGroupGlyph(graphics, bounds, GroupGlyph.Separate, ink, face, hovered);
            var pixels = bitmap.LockBits(bounds, ImageLockMode.ReadOnly, GdiPixelFormat.Format32bppPArgb);
            try
            {
                var image = BitmapSource.Create(size, size, palette.Dpi, palette.Dpi, PixelFormats.Pbgra32, null,
                    pixels.Scan0, size * pixels.Stride, pixels.Stride);
                image.Freeze();
                return image;
            }
            finally { bitmap.UnlockBits(pixels); }
        }
    }
}
