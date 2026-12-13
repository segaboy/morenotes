using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net.Mime;
using System.Text;
using System.Text.RegularExpressions;

// Serve OneNote's HTML and embedded pictures from memory. Its synthetic file://
// Content-Locations describe relationships between parts, never paths to open.
internal sealed class FloatieWebArchive
{
    internal sealed class Part
    {
        internal string Location, Type;
        internal byte[] Bytes;
    }
    internal readonly Uri Page = new Uri("https://" + Guid.NewGuid().ToString("N") + ".invalid/page.htm");
    internal readonly Dictionary<string, Part> Parts = new Dictionary<string, Part>(StringComparer.Ordinal);
    internal readonly bool IsCanvas;

    internal FloatieWebArchive(string selectionLayer, byte[] canvasPng)
    {
        IsCanvas = true;
        Parts.Add(Page.AbsoluteUri, new Part { Type = "text/html; charset=utf-8", Bytes = Encoding.UTF8.GetBytes(selectionLayer) });
        Parts.Add(new Uri(Page, "canvas.png").AbsoluteUri, new Part { Type = "image/png", Bytes = canvasPng });
    }

    internal FloatieWebArchive(string path)
    {
        string archive;
        using (var file = FloatiePaperExport.OpenPublishedFile(path))
        {
            if (file.Length > 64L * 1024 * 1024) throw new IOException("Archive exceeds the viewer's memory limit.");
            using (var reader = new StreamReader(file, Encoding.GetEncoding(28591))) archive = reader.ReadToEnd();
        }
        int offset = 0;
        var headers = FloatiePaperExport.Headers(archive, ref offset);
        var type = new ContentType(FloatiePaperExport.Header(headers, "Content-Type"));
        var parts = new List<Part>();
        if (String.Equals(type.MediaType, "multipart/related", StringComparison.OrdinalIgnoreCase))
        {
            if (String.IsNullOrEmpty(type.Boundary) || type.Boundary.Length > 70) throw new FormatException("Invalid MIME boundary.");
            var delimiter = new Regex("^--" + Regex.Escape(type.Boundary) + "(?<end>--)?[ \\t]*\\r?$", RegexOptions.Multiline);
            for (var match = delimiter.Match(archive, offset); match.Success && !match.Groups["end"].Success;)
            {
                offset = match.Index + match.Length + 1;
                headers = FloatiePaperExport.Headers(archive, ref offset);
                var next = match.NextMatch();
                if (!next.Success) throw new FormatException("Incomplete OneNote web archive.");
                AddPart(parts, headers, archive, offset, next.Index);
                match = next;
            }
        }
        else AddPart(parts, headers, archive, offset, archive.Length);
        var html = parts.FirstOrDefault(p => p.Type.StartsWith("text/html", StringComparison.Ordinal));
        if (html == null) throw new FormatException("Missing OneNote HTML document.");
        Parts.Add(Page.AbsoluteUri, html);
        var source = new Uri(new Uri("file:///export/page.htm"), html.Location);
        var folder = new Uri(source, ".");
        foreach (var part in parts.Where(p => p != html && p.Type.StartsWith("image/", StringComparison.Ordinal)))
        {
            Uri location;
            if (!Uri.TryCreate(source, part.Location, out location) || !folder.IsBaseOf(location)) continue;
            Parts[new Uri(Page, folder.MakeRelativeUri(location)).AbsoluteUri] = part;
        }
    }

    private static void AddPart(List<Part> parts, Dictionary<string, string> headers, string archive, int start, int end)
    {
        var type = new ContentType(FloatiePaperExport.Header(headers, "Content-Type"));
        if (FloatiePaperExport.Header(headers, "Content-Disposition").StartsWith("attachment", StringComparison.OrdinalIgnoreCase)) return;
        string media = type.MediaType.ToLowerInvariant();
        if (media != "text/html" && media != "image/png" && media != "image/jpeg" && media != "image/gif" &&
            media != "image/webp" && media != "image/bmp") return;
        if (media == "text/html" && !String.IsNullOrEmpty(type.CharSet))
            media += "; charset=" + Encoding.GetEncoding(type.CharSet).WebName;
        parts.Add(new Part { Location = FloatiePaperExport.Header(headers, "Content-Location"), Type = media,
            Bytes = FloatiePaperExport.DecodePart(archive.Substring(start, end - start), headers) });
    }
}
