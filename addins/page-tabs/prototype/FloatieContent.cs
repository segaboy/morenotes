using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Security;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Ink;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Xml;
using System.Xml.Linq;
using Microsoft.Win32;
using GdiColor = System.Drawing.Color;
using GdiSystemColors = System.Drawing.SystemColors;

// Project OneNote objects into inert visual elements. Page HTML is text markup only:
// no web engine, XAML loader, external image source or attachment activation.
internal sealed class FloatieContent
{
    private readonly Lazy<FrameworkElement> body;
    internal FrameworkElement Body { get { return body.Value; } }
    internal readonly string Title;
    internal readonly GdiColor Background, Foreground;
    private readonly TabRenderer palette;
    private readonly XNamespace ns;
    private const double PointsToDip = 96.0 / 72;

    internal FloatieContent(string xml, string fallbackTitle, TabRenderer palette, bool? darkCanvas = null,
        Func<string, GdiColor, GdiColor> readPaper = null, Func<string> readBinary = null)
    {
        this.palette = palette;
        var page = ParseXml(xml);
        if (page.Name.LocalName != "Page") throw new InvalidDataException("Expected a OneNote page.");
        ns = page.Name.Namespace;
        // The OneNote COM schema stores authored paper on PageSettings, independently of section and text colors.
        string paperColor = (string)page.Elements(ns + "PageSettings").Attributes("color").FirstOrDefault();
        var paper = ReadPaperColor(paperColor);
        if (readPaper != null) paper = readPaper((string)page.Attribute("lastModifiedTime"), paper);
        if (!paper.IsEmpty)
        {
            Background = paper;
            Foreground = TabRenderer.Luminance(paper) > .179 ? GdiColor.Black : GdiColor.White;
        }
        else if (palette.HighContrast)
        {
            Background = GdiSystemColors.Window;
            Foreground = GdiSystemColors.WindowText;
        }
        else
        {
            bool dark = darkCanvas ?? UsesDarkPaper(palette.DarkSections);
            Background = dark ? GdiColor.FromArgb(32, 31, 30) : GdiColor.White;
            Foreground = dark ? GdiColor.FromArgb(237, 235, 233) : GdiColor.Black;
        }
        var title = new TextBlock { FontSize = 18, FontWeight = FontWeights.SemiBold };
        var titleNode = page.Element(ns + "Title");
        if (titleNode != null)
            foreach (var t in titleNode.Descendants(ns + "T")) AddText(title.Inlines, t.Value);
        string caption = new TextRange(title.ContentStart, title.ContentEnd).Text.Trim();
        if (String.IsNullOrWhiteSpace(caption))
        {
            caption = (string)page.Attribute("name") ?? fallbackTitle;
            title.Text = String.IsNullOrWhiteSpace(caption) ? "Untitled page" : caption;
            caption = title.Text;
        }
        Title = caption;
        // An available fixed-layout export supplies its own glyphs, images and ink.
        // Fetch and decode binary XML only when the fallback is actually displayed.
        body = new Lazy<FrameworkElement>(() => BuildBody(readBinary == null ? page : ParseXml(readBinary()), title));
    }

    private FrameworkElement BuildBody(XElement page, TextBlock title)
    {
        var body = new StackPanel { Margin = new Thickness(10, 8, 10, 8), Background = Brush(Background) };
        TextElement.SetForeground(body, Brush(Foreground));
        TextElement.SetFontFamily(body, new FontFamily("Segoe UI"));
        TextElement.SetFontSize(body, 14);
        body.Children.Add(title);
        var positioned = new Grid { HorizontalAlignment = HorizontalAlignment.Left };
        var sequential = new StackPanel { HorizontalAlignment = HorizontalAlignment.Left };
        var objects = page.Elements().Where(e => IsPageObject(e.Name.LocalName)).ToList();
        var positions = objects.Select(e => e.Element(ns + "Position")).Where(e => e != null).ToList();
        double left = positions.Count == 0 ? 0 : positions.Min(e => Points(e, "x"));
        double top = positions.Count == 0 ? 0 : positions.Min(e => Points(e, "y"));
        foreach (var item in objects)
        {
            var visual = Draw(item);
            var position = item.Element(ns + "Position");
            if (position == null) sequential.Children.Add(visual);
            else
            {
                visual.Margin = new Thickness(Points(position, "x") - left, Points(position, "y") - top, 0, 0);
                visual.HorizontalAlignment = HorizontalAlignment.Left;
                visual.VerticalAlignment = VerticalAlignment.Top;
                positioned.Children.Add(visual);
            }
        }
        if (objects.Count > 0) title.Margin = new Thickness(0, 0, 0, 6);
        body.Children.Add(positioned);
        body.Children.Add(sequential);
        return body;
    }

    internal static GdiColor ReadPaperColor(string value)
    {
        if (String.IsNullOrWhiteSpace(value)) return GdiColor.Empty;
        value = value.Trim();
        if (value.Length == 4 && value[0] == '#')
            value = String.Format("#{0}{0}{1}{1}{2}{2}", value[1], value[2], value[3]);
        if (value[0] == '#') return BookmarkNotebook.ReadColor(value);
        var named = GdiColor.FromName(value);
        return named.IsKnownColor && !named.IsSystemColor && named.A == 255 ? named : GdiColor.Empty;
    }

    private static bool UsesDarkPaper(bool dark)
    {
        // OneNote's Dark Gray theme has a light page. Its Black theme can also use
        // light paper when View > Switch Background is on. Navigation tint alone
        // cannot distinguish these choices. Re-read when an automatic page opens.
        const string office = @"HKEY_CURRENT_USER\Software\Microsoft\Office\16.0";
        const string windows = @"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize";
        try
        {
            var theme = Registry.GetValue(office + @"\Common", "UI Theme", null) as int?;
            switch (theme)
            {
                case 0: case 3: case 5: case 7: return false; // Colorful, Dark Gray, White
                case 4: dark = true; break; // Black
                case 6: // Use system setting
                    var light = Registry.GetValue(windows, "AppsUseLightTheme", null) as int?;
                    if (light.HasValue) dark = light.Value == 0;
                    break;
            }
            if (dark && Object.Equals(Registry.GetValue(office + @"\OneNote\General", "DarkModeCanvasLightsOn", null), 1))
                dark = false;
        }
        catch (SecurityException) { }
        catch (UnauthorizedAccessException) { }
        catch (IOException) { }
        return dark;
    }

    private static XElement ParseXml(string xml)
    {
        using (var input = new StringReader(xml))
        using (var reader = XmlReader.Create(input, new XmlReaderSettings {
            DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null
        })) return XElement.Load(reader, LoadOptions.PreserveWhitespace);
    }

    internal static SolidColorBrush Brush(GdiColor color)
    {
        var brush = new SolidColorBrush(Color.FromArgb(color.A, color.R, color.G, color.B));
        brush.Freeze();
        return brush;
    }

    private static bool IsPageObject(string kind)
    {
        switch (kind) {
            case "Outline": case "Image": case "InkDrawing": case "InsertedFile":
            case "MediaFile": case "FutureObject": return true;
            default: return false;
        }
    }

    private static double Number(string value)
    {
        double result;
        return Double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out result) &&
            !Double.IsNaN(result) && !Double.IsInfinity(result) ? Math.Min(1000000, Math.Max(-1000000, result)) : 0;
    }

    private static double Points(XElement element, string attribute)
    {
        return element == null ? 0 : Number((string)element.Attribute(attribute)) * PointsToDip;
    }

    private FrameworkElement Draw(XElement item)
    {
        switch (item.Name.LocalName) {
            case "Outline":
                var outline = Paragraphs(item);
                double width = Points(item.Element(ns + "Size"), "width");
                if (width > 0) outline.MaxWidth = width;
                return outline;
            case "Image": case "InkDrawing": case "InkWord": return Illustration(item);
            case "Table": return Table(item);
            case "InsertedFile": return new TextBlock { Text = (string)item.Attribute("preferredName") ?? "Attachment" };
            case "MediaFile": return new TextBlock { Text = (string)item.Attribute("preferredName") ?? "Media attachment" };
            default: return new TextBlock { Text = "Embedded OneNote object" };
        }
    }

    private StackPanel Paragraphs(XElement parent)
    {
        var stack = new StackPanel();
        foreach (var container in parent.Elements(ns + "OEChildren"))
        {
            int number = 0;
            foreach (var item in container.Elements())
            {
                if (item.Name == ns + "HTMLBlock")
                {
                    var html = new TextBlock { TextWrapping = TextWrapping.Wrap };
                    AddText(html.Inlines, item.Value);
                    stack.Children.Add(html);
                    continue;
                }
                if (item.Name != ns + "OE") continue;
                var line = new TextBlock { TextWrapping = TextWrapping.Wrap };
                var list = item.Element(ns + "List");
                if (list != null && list.Element(ns + "Number") != null)
                {
                    var start = (int?)list.Element(ns + "Number").Attribute("startNumber");
                    number = start ?? number + 1;
                    line.Inlines.Add(new Run(number.ToString(CultureInfo.InvariantCulture) + ". "));
                }
                else
                {
                    number = 0;
                    if (list != null) line.Inlines.Add(new Run("\u2022 "));
                }
                foreach (var child in item.Elements())
                {
                    string kind = child.Name.LocalName;
                    if (kind == "T")
                    {
                        var span = new Span();
                        Style(span, (string)item.Attribute("style"));
                        AddText(span.Inlines, child.Value);
                        line.Inlines.Add(span);
                    }
                    else if (kind == "InkWord")
                        line.Inlines.Add(new InlineUIContainer(Illustration(child)));
                }
                if (line.Inlines.Count != 0) stack.Children.Add(line);
                foreach (var child in item.Elements().Where(e => IsPageObject(e.Name.LocalName) || e.Name == ns + "Table"))
                    stack.Children.Add(Draw(child));
                if (item.Element(ns + "OEChildren") != null)
                {
                    var nested = Paragraphs(item);
                    nested.Margin = new Thickness(18, 0, 0, 0);
                    stack.Children.Add(nested);
                }
            }
        }
        return stack;
    }

    private Grid Table(XElement table)
    {
        var grid = new Grid { HorizontalAlignment = HorizontalAlignment.Left, Margin = new Thickness(0, 2, 0, 2) };
        var columns = table.Element(ns + "Columns");
        if (columns != null)
            foreach (var column in columns.Elements(ns + "Column"))
            {
                double width = Points(column, "width");
                grid.ColumnDefinitions.Add(new ColumnDefinition { Width = width > 0 ? new GridLength(width) : GridLength.Auto });
            }
        bool borders = (string)table.Attribute("bordersVisible") != "false";
        foreach (var row in table.Elements(ns + "Row"))
        {
            int index = 0, y = grid.RowDefinitions.Count;
            grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            foreach (var cell in row.Elements(ns + "Cell"))
            {
                if (index >= grid.ColumnDefinitions.Count)
                    grid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
                var box = new Border {
                    BorderBrush = Brush(palette.HighContrast ? Foreground : GdiColor.FromArgb(128, Foreground)), BorderThickness = borders ?
                        new Thickness(index == 0 ? 1 : 0, y == 0 ? 1 : 0, 1, 1) : new Thickness(0),
                    Padding = new Thickness(4, 2, 4, 2), Child = Paragraphs(cell)
                };
                Grid.SetRow(box, y);
                Grid.SetColumn(box, index++);
                grid.Children.Add(box);
            }
        }
        return grid;
    }

    private FrameworkElement Illustration(XElement item)
    {
        string name = item.Name.LocalName;
        string description = (string)item.Attribute("alt") ?? (name == "Image" ? "Image" : "Handwriting");
        string data = (string)item.Element(ns + "Data");
        if (!String.IsNullOrEmpty(data))
        {
            try
            {
                using (var stream = new MemoryStream(Convert.FromBase64String(data), false))
                {
                    FrameworkElement result;
                    if (name == "Image")
                    {
                        var bitmap = new BitmapImage();
                        bitmap.BeginInit();
                        bitmap.CacheOption = BitmapCacheOption.OnLoad;
                        bitmap.StreamSource = stream;
                        bitmap.EndInit();
                        bitmap.Freeze();
                        result = new Image { Source = bitmap, Stretch = Stretch.Uniform };
                    }
                    else
                    {
                        var strokes = new StrokeCollection(stream);
                        var bounds = strokes.GetBounds();
                        if (bounds.IsEmpty) return new TextBlock { Text = description };
                        strokes.Transform(new Matrix(1, 0, 0, 1, -bounds.X, -bounds.Y), false);
                        result = new Viewbox { Child = new InkPresenter {
                            Strokes = strokes, Width = bounds.Width, Height = bounds.Height
                        }};
                    }
                    var size = item.Element(ns + "Size");
                    double width = Points(size, "width"), height = Points(size, "height");
                    if (width > 0) result.Width = width;
                    if (height > 0) result.Height = height;
                    result.HorizontalAlignment = HorizontalAlignment.Left;
                    AutomationProperties.SetName(result, description);
                    return result;
                }
            }
            catch (FormatException) { }
            catch (IOException) { }
            catch (NotSupportedException) { }
            catch (ArgumentException) { }
            catch (System.Runtime.InteropServices.COMException) { }
        }
        return new TextBlock { Text = description };
    }

    private void AddText(InlineCollection inlines, string markup)
    {
        if (markup.IndexOf('<') < 0)
        {
            inlines.Add(new Run(WebUtility.HtmlDecode(markup)));
            return;
        }
        try
        {
            // HTML in <one:T> can use named entities and unclosed break tags.
            string xml = Regex.Replace(markup, @"&(?:[a-zA-Z][a-zA-Z0-9]+|#[0-9]+|#[xX][a-fA-F0-9]+);|&",
                match => SecurityElement.Escape(WebUtility.HtmlDecode(match.Value)));
            xml = Regex.Replace(xml, @"<br\s*/?\s*>", "<br/>", RegexOptions.IgnoreCase);
            var fragment = ParseXml("<fragment>" + xml + "</fragment>");
            AddNodes(inlines, fragment);
        }
        catch (XmlException)
        {
            string stripped = Regex.Replace(markup, @"<(script|style)\b[^>]*>.*?(?:</\1\s*>|$)", "",
                RegexOptions.IgnoreCase | RegexOptions.Singleline);
            stripped = Regex.Replace(stripped, @"<br\s*/?\s*>", "\n", RegexOptions.IgnoreCase);
            inlines.Add(new Run(WebUtility.HtmlDecode(Regex.Replace(stripped, @"</?[A-Za-z][^<>]*>", ""))));
        }
    }

    private void AddNodes(InlineCollection inlines, XElement parent)
    {
        foreach (var node in parent.Nodes())
        {
            var text = node as XText;
            if (text != null) { inlines.Add(new Run(text.Value)); continue; }
            var tag = node as XElement;
            if (tag == null) continue;
            string kind = tag.Name.LocalName.ToLowerInvariant();
            if (kind == "br") { inlines.Add(new LineBreak()); continue; }
            var span = new Span();
            switch (kind) {
                case "b": case "strong": span.FontWeight = FontWeights.Bold; break;
                case "i": case "em": span.FontStyle = FontStyles.Italic; break;
                case "u": case "a": span.TextDecorations = TextDecorations.Underline; break;
                case "s": case "strike": span.TextDecorations = TextDecorations.Strikethrough; break;
                case "sup": span.BaselineAlignment = BaselineAlignment.Superscript; break;
                case "sub": span.BaselineAlignment = BaselineAlignment.Subscript; break;
                case "p": case "div": case "tr": case "li": case "h1": case "h2":
                case "h3": case "h4": case "h5": case "h6":
                    if (inlines.Count > 0) inlines.Add(new LineBreak());
                    if (kind == "li") span.Inlines.Add(new Run("\u2022 "));
                    if (kind[0] == 'h') span.FontWeight = FontWeights.Bold;
                    break;
                case "td": case "th":
                    if (inlines.Count > 0) inlines.Add(new Run("\t"));
                    break;
                case "head": case "script": case "style": case "object": case "iframe":
                case "svg": case "img": case "input": case "embed": continue;
            }
            Style(span, (string)tag.Attribute("style"));
            AddNodes(span.Inlines, tag);
            inlines.Add(span);
        }
    }

    private void Style(Span span, string css)
    {
        if (String.IsNullOrEmpty(css)) return;
        foreach (string rule in css.Split(';'))
        {
            int colon = rule.IndexOf(':');
            if (colon < 0) continue;
            string value = rule.Substring(colon + 1).Trim().ToLowerInvariant();
            switch (rule.Substring(0, colon).Trim().ToLowerInvariant()) {
                case "font-weight":
                    if (value == "bold" || Number(value) >= 600) span.FontWeight = FontWeights.Bold;
                    break;
                case "font-style":
                    if (value == "italic") span.FontStyle = FontStyles.Italic;
                    break;
                case "text-decoration":
                    if (value.Contains("underline")) span.TextDecorations = TextDecorations.Underline;
                    else if (value.Contains("line-through")) span.TextDecorations = TextDecorations.Strikethrough;
                    break;
                case "font-size":
                    if (!value.EndsWith("pt") && !value.EndsWith("px")) break;
                    double size = Number(value.Substring(0, value.Length - 2)) * (value.EndsWith("pt") ? PointsToDip : 1);
                    if (size >= 1 && size <= 1024) span.FontSize = size;
                    break;
                case "color":
                    var color = BookmarkNotebook.ReadColor(value);
                    if (!palette.HighContrast && !color.IsEmpty)
                    {
                        double ink = TabRenderer.Luminance(color), paper = TabRenderer.Luminance(Background);
                        if ((Math.Max(ink, paper) + .05) / (Math.Min(ink, paper) + .05) >= 4.5)
                            span.Foreground = Brush(color);
                    }
                    break;
            }
        }
    }
}
