using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Automation;
using System.Windows.Automation.Text;
using System.Xml.Linq;

// The screen renderer belongs to OneNote's window. Capture only a verified page
// in that window. Recent captures can be reopened without navigating the editor.
internal sealed class FloatieCanvas
{
    internal const int MaxXmlLength = 128 * 1024;
    private sealed class CaptureEntry
    {
        internal string Id, Content;
        internal Color Paper;
        internal uint Dpi;
        internal FloatieWebArchive Archive;
        internal long Bytes;
    }
    private readonly List<CaptureEntry> recent = new List<CaptureEntry>();

    [DllImport("user32.dll")] private static extern bool PrintWindow(IntPtr window, IntPtr dc, uint flags);
    [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr window);

    internal FloatieWebArchive Read(string id, string xml, Color paper, IntPtr frame, Func<string> current, Func<string> readXml)
    {
        try
        {
            uint dpi = GetDpiForWindow(frame);
            bool active = current() == id;
            var saved = recent.Find(entry => entry.Id == id);
            if (!active && saved == null) return null;
            if (String.IsNullOrEmpty(xml) || xml.Length > MaxXmlLength) return null;
            var page = XElement.Parse(xml);
            string content = ContentKey(page);
            if (saved != null)
            {
                recent.Remove(saved);
                if (saved.Content == content && saved.Paper.ToArgb() == paper.ToArgb() && saved.Dpi == dpi)
                {
                    recent.Add(saved);
                    if (!active) return saved.Archive;
                }
                else if (!active) return null;
                else saved = null;
            }
            var labels = Labels(page);
            if (labels == null || dpi == 0) return null;
            var canvas = NativePaper.FindCanvas(frame);
            if (canvas == IntPtr.Zero) return null;
            // Initialize OneNote's frame-level accessibility provider before
            // binding to its child. A cold canvas can otherwise expose no text.
            var frameElement = AutomationElement.FromHandle(frame);
            var canvasElement = frameElement.FindFirst(TreeScope.Descendants, new PropertyCondition(
                AutomationElement.NativeWindowHandleProperty, unchecked((int)canvas.ToInt64()))) ?? AutomationElement.FromHandle(canvas);
            var bounds = NativeLayout.ClientScreenBounds(canvas);
            var lines = Locate(canvasElement, bounds, labels);
            if (current() != id) return null;
            // Scrolling away from the title need not discard an earlier complete drawing.
            if (lines == null) return saved == null ? null : saved.Archive;
            var capture = Capture(frame, bounds, lines, labels, paper, dpi);
            if (capture == null || NativeLayout.ClientScreenBounds(canvas) != bounds ||
                current() != id || ContentKey(XElement.Parse(readXml())) != content || current() != id) return null;
            recent.RemoveAll(entry => entry.Id == id);
            recent.Add(new CaptureEntry { Id = id, Content = content, Dpi = dpi, Paper = paper, Archive = capture,
                Bytes = 2L * content.Length + capture.Parts.Values.Sum(part => part.Bytes.LongLength) });
            while (recent.Count > 8 || recent.Sum(entry => entry.Bytes) > 16L * 1024 * 1024)
                recent.RemoveAt(0);
            return capture;
        }
        catch (Exception e)
        {
            if (!(e is ElementNotAvailableException || e is ElementNotEnabledException || e is ExternalException ||
                e is InvalidOperationException || e is ArgumentException || e is NotSupportedException ||
                e is System.Xml.XmlException || e is TimeoutException)) throw;
            return null;
        }
    }

    internal static string ContentKey(XElement page)
    {
        // OneNote toggles this root attribute when the user switches tabs.
        // Content, layout, and modification timestamps still invalidate the image.
        page.SetAttributeValue("isCurrentlyViewed", null);
        return page.ToString(SaveOptions.DisableFormatting);
    }

    internal static List<string> Labels(XElement page)
    {
        var ns = page.Name.Namespace;
        // Use the full page export for content we cannot faithfully capture and select.
        var supported = new HashSet<string> { "T", "OE", "OEChildren", "List", "Bullet", "Number",
            "Position", "Size", "Indents", "Indent", "Meta", "Tag" };
        if (page.Elements().Any(e => e.Name.LocalName != "Title" && e.Name.LocalName != "Outline" &&
            e.Name.LocalName != "QuickStyleDef" && e.Name.LocalName != "PageSettings" && e.Name.LocalName != "Meta" &&
            e.Name.LocalName != "TagDef")) return null;
        if (page.Elements(ns + "Outline").Descendants().Any(e => !supported.Contains(e.Name.LocalName))) return null;
        var result = new List<string>();
        foreach (var oe in page.Descendants(ns + "OE"))
        {
            string markup = String.Concat(oe.Elements(ns + "T").Select(t => t.Value));
            if (Regex.IsMatch(markup, @"<\s*(br|img|object)\b", RegexOptions.IgnoreCase)) return null;
            string label = WebUtility.HtmlDecode(Regex.Replace(markup, @"</?[a-zA-Z][^>]*>", "")).Trim();
            if (label.Length == 0) continue;
            if (label.Length > 300 || label.Contains("\n") || result.Contains(label) || result.Count >= 48) return null;
            result.Add(label);
        }
        return result.Count == 0 ? null : result;
    }

    private static Rectangle[] Locate(AutomationElement root, Rectangle bounds, List<string> labels)
    {
        var lines = new Rectangle[labels.Count];
        var providers = root.FindAll(TreeScope.Subtree, new PropertyCondition(AutomationElement.IsTextPatternAvailableProperty, true));
        var elapsed = System.Diagnostics.Stopwatch.StartNew();
        foreach (AutomationElement provider in providers)
        {
            if (elapsed.ElapsedMilliseconds > 1500) return null;
            var area = provider.Current.BoundingRectangle;
            if (area.IsEmpty || !area.IntersectsWith(new System.Windows.Rect(bounds.X,bounds.Y,bounds.Width,bounds.Height))) continue;
            object value;
            if (!provider.TryGetCurrentPattern(TextPattern.Pattern, out value)) continue;
            var pattern = (TextPattern)value;
            var range = pattern.DocumentRange;
            var visible = pattern.GetVisibleRanges();
            string text = range.GetText(16384);
            for (int i = 0; i < labels.Count; i++)
            {
                if (!lines[i].IsEmpty || text.IndexOf(labels[i], StringComparison.Ordinal) < 0) continue;
                var hit = range.FindText(labels[i], false, false);
                if (hit == null || !visible.Any(v =>
                    v.CompareEndpoints(TextPatternRangeEndpoint.Start, hit, TextPatternRangeEndpoint.Start) <= 0 &&
                    v.CompareEndpoints(TextPatternRangeEndpoint.End, hit, TextPatternRangeEndpoint.End) >= 0)) continue;
                // Some providers expose the entire page as well as each outline.
                // A substring of another paragraph is not a reliable location.
                var wholeLine = hit.Clone();
                wholeLine.ExpandToEnclosingUnit(TextUnit.Line);
                if (wholeLine.GetText(320).Trim() != labels[i]) continue;
                var boxes = hit.GetBoundingRectangles();
                if (boxes.Length != 1 || boxes[0].IsEmpty) continue;
                var b = boxes[0];
                var line = Rectangle.FromLTRB((int)Math.Floor(b.Left), (int)Math.Floor(b.Top),
                    (int)Math.Ceiling(b.Right), (int)Math.Ceiling(b.Bottom));
                if (line.Width > 1 && line.Height > 2 && Rectangle.Inflate(bounds, -1, -1).Contains(line)) lines[i] = line;
            }
            if (lines.All(b => !b.IsEmpty)) return lines;
        }
        return null;
    }

    private static FloatieWebArchive Capture(IntPtr frame, Rectangle canvas, Rectangle[] lines, List<string> labels, Color paper, uint dpi)
    {
        var client = NativeLayout.ClientScreenBounds(frame);
        // The editor HWND can extend beyond the frame when navigation panes are hidden.
        // Only the text and the pixels used for the snapshot need to fit inside the frame.
        var visible = Rectangle.Intersect(client, canvas);
        var crop = lines.Aggregate(Rectangle.Union);
        if (!visible.Contains(crop) || client.Width <= 0 || client.Height <= 0 ||
            (long)client.Width * client.Height > 16000000) return null;
        int inset = (int)Math.Ceiling(24 * dpi / 96.0);
        crop.Inflate(inset, inset);
        crop.Intersect(visible);
        using (var framePixels = new Bitmap(client.Width, client.Height, PixelFormat.Format32bppRgb))
        {
            using (var g = Graphics.FromImage(framePixels))
            {
                g.Clear(Color.Magenta);
                var dc = g.GetHdc();
                try { if (!PrintWindow(frame, dc, 3)) return null; } // client area, with composed content
                finally { g.ReleaseHdc(dc); }
            }
            var local = crop;
            local.Offset(-client.X, -client.Y);
            using (var image = framePixels.Clone(local, PixelFormat.Format24bppRgb))
            {
                var boxes = lines.Select(r => new Rectangle(r.X-crop.X, r.Y-crop.Y, r.Width, r.Height)).ToArray();
                if (!boxes.All(r => HasInk(image, r))) return null;
                using (var png = new MemoryStream())
                {
                    image.Save(png, ImageFormat.Png);
                    return MakeArchive(png.ToArray(), image.Size, boxes, labels, paper, dpi);
                }
            }
        }
    }

    private static bool HasInk(Bitmap image, Rectangle r)
    {
        int low = 765, high = 0;
        for (int y = r.Top; y < r.Bottom; y += 2)
            for (int x = r.Left; x < r.Right; x += 2)
            {
                var pixel = image.GetPixel(x,y);
                int light = pixel.R + pixel.G + pixel.B;
                low = Math.Min(low, light);
                high = Math.Max(high, light);
                if (high-low > 60) return true;
            }
        return false;
    }

    internal static FloatieWebArchive MakeArchive(byte[] png, Size size, Rectangle[] boxes, IList<string> labels, Color paper, uint dpi)
    {
        double scale = 96.0 / dpi;
        var html = new StringBuilder("<!doctype html><meta charset=utf-8><style>html,body{margin:0}main{position:relative}img{position:absolute;width:100%;height:100%;pointer-events:none;user-select:none}p{position:absolute;margin:0;white-space:pre;transform-origin:top left;color:transparent;font-family:sans-serif}p::selection{color:HighlightText;background:Highlight}</style>");
        html.AppendFormat(CultureInfo.InvariantCulture, "<body style='background:#{0:X6};color-scheme:only {1}'><main style='width:{2:F2}px;height:{3:F2}px'>",
            paper.ToArgb() & 0xffffff, TabRenderer.Luminance(paper) < .179 ? "dark" : "light", size.Width*scale, size.Height*scale);
        html.Append("<img src='canvas.png' alt='' draggable='false'>");
        for (int i=0; i<boxes.Length; i++)
        {
            var r = boxes[i];
            html.AppendFormat(CultureInfo.InvariantCulture, "<p data-width='{0:F2}' style='left:{1:F2}px;top:{2:F2}px;font-size:{3:F2}px;line-height:{4:F2}px'>{5}</p>",
                r.Width*scale, r.X*scale, r.Y*scale, r.Height*scale*.8, r.Height*scale, WebUtility.HtmlEncode(labels[i]));
        }
        return new FloatieWebArchive(html.Append("</main></body>").ToString(), png);
    }

    // The PNG supplies all visible ink. The transparent text follows the native
    // accessibility rectangles and provides ordinary keyboard and mouse selection.
    internal const string SelectionScript = @"(()=>{
        if(!document.images[0].naturalWidth)return false;
        for(const p of document.querySelectorAll('p')) {
            const w=p.getBoundingClientRect().width;if(!w)return false;
            p.style.transform='scaleX('+Number(p.dataset.width)/w+')';
        }
        document.addEventListener('copy',e=>{
            const text=getSelection().toString();if(!text)return;
            e.clipboardData.setData('text/plain',text);e.preventDefault();
        });
        return true;
    })()";
}
