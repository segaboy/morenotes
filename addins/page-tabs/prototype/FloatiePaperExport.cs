using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Mime;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using One = Microsoft.Office.Interop.OneNote;

// Publish the requested page without navigating the editor. A native .one preserves
// authored paper even when the XML and HTML projections omit it.
internal static class FloatiePaperExport
{
    private const int MaxHeaderBytes = 1024 * 1024;
    private static readonly Encoding Latin1 = Encoding.GetEncoding(28591);

    internal static Color? Read(Action<string, One.PublishFormat> publish)
    {
        var native = ReadFile(publish, One.PublishFormat.pfOneNote, ".one", stream => {
            Color paper;
            return FloatieOneStore.TryRead(stream, out paper) ? (Color?)paper : null;
        });
        if (native.HasValue) return native;
        return ReadFile(publish, One.PublishFormat.pfMHTML, ".mht", stream => {
            using (var reader = new BinaryReader(stream))
            {
                var raw = reader.ReadBytes((int)Math.Min(stream.Length, MaxHeaderBytes));
                Color paper = ReadArchive(Latin1.GetString(raw));
                return paper.IsEmpty ? (Color?)null : paper;
            }
        });
    }

    private static Color? ReadFile(Action<string, One.PublishFormat> publish, One.PublishFormat format,
        string extension, Func<Stream, Color?> read)
    {
        string path = Path.Combine(Path.GetTempPath(), "MoreTabs-paper-" + Guid.NewGuid().ToString("N") + extension);
        try
        {
            publish(path, format);
            using (var stream = OpenPublishedFile(path, FileOptions.DeleteOnClose))
                return read(stream);
        }
        catch (COMException) { return null; }
        catch (UnauthorizedAccessException) { return null; }
        catch (IOException) { return null; }
        finally
        {
            try { File.Delete(path); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    internal static FileStream OpenPublishedFile(string path, FileOptions options = FileOptions.None)
    {
        // Publish can return just before OneNote releases its writer. Retry only
        // sharing/lock violations, for at most 150 ms, without reading partial data.
        for (int delay = 10; ; delay *= 2)
        {
            try
            {
                return new FileStream(path, FileMode.Open, FileAccess.Read,
                    FileShare.Read | FileShare.Delete, 4096, options);
            }
            catch (IOException error)
            {
                if (delay > 80 || (error.HResult != unchecked((int)0x80070020) &&
                    error.HResult != unchecked((int)0x80070021))) throw;
                System.Threading.Thread.Sleep(delay);
            }
        }
    }

    internal static string Header(Dictionary<string, string> headers, string key)
    {
        string value;
        return headers.TryGetValue(key, out value) ? value : "";
    }

    internal static Dictionary<string, string> Headers(string part, ref int offset)
    {
        var headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        string key = null;
        int start = offset;
        while (offset - start < 32768)
        {
            int end = part.IndexOf('\n', offset);
            if (end < 0) break;
            string line = part.Substring(offset, end - offset).TrimEnd('\r');
            offset = end + 1;
            if (line.Length == 0) return headers;
            if (line[0] == ' ' || line[0] == '\t')
            {
                if (key != null) headers[key] += " " + line.Trim();
                continue;
            }
            int colon = line.IndexOf(':');
            if (colon < 1) break;
            key = line.Substring(0, colon);
            headers[key] = line.Substring(colon + 1).Trim();
        }
        throw new FormatException("Incomplete archive headers.");
    }

    internal static Color ReadArchive(string archive)
    {
        try
        {
            int offset = 0;
            var headers = Headers(archive, ref offset);
            var type = new ContentType(Header(headers, "Content-Type"));
            if (type.MediaType.Equals("multipart/related", StringComparison.OrdinalIgnoreCase))
            {
                string boundary = type.Boundary;
                if (String.IsNullOrEmpty(boundary) || boundary.Length > 70) return Color.Empty;
                var delimiter = new Regex("^--" + Regex.Escape(boundary) + "(?<end>--)?[ \\t]*\\r?$", RegexOptions.Multiline);
                string start = type.Parameters["start"];
                for (var match = delimiter.Match(archive, offset); match.Success && !match.Groups["end"].Success;)
                {
                    offset = Math.Min(archive.Length, match.Index + match.Length + 1);
                    headers = Headers(archive, ref offset);
                    var next = match.NextMatch();
                    if (String.IsNullOrEmpty(start) || Header(headers, "Content-ID").Equals(start, StringComparison.Ordinal))
                    {
                        type = new ContentType(Header(headers, "Content-Type"));
                        return HtmlPart(archive, offset, next.Success ? next.Index : archive.Length, headers, type);
                    }
                    match = next;
                }
                return Color.Empty;
            }
            return HtmlPart(archive, offset, archive.Length, headers, type);
        }
        catch (FormatException) { return Color.Empty; }
        catch (ArgumentException) { return Color.Empty; }
        catch (NotSupportedException) { return Color.Empty; }
    }

    private static Color HtmlPart(string archive, int offset, int end, Dictionary<string, string> headers, ContentType type)
    {
        if (!type.MediaType.Equals("text/html", StringComparison.OrdinalIgnoreCase) ||
            Header(headers, "Content-Disposition").StartsWith("attachment", StringComparison.OrdinalIgnoreCase)) return Color.Empty;
        var bytes = DecodePart(archive.Substring(offset, end - offset), headers);
        using (var decoded = new StreamReader(new MemoryStream(bytes), String.IsNullOrEmpty(type.CharSet) ?
            Latin1 : Encoding.GetEncoding(type.CharSet), true))
            return BodyPaper(decoded.ReadToEnd());
    }

    internal static byte[] DecodePart(string text, Dictionary<string, string> headers)
    {
        switch (Header(headers, "Content-Transfer-Encoding").ToLowerInvariant())
        {
            case "quoted-printable":
                using (var buffer = new MemoryStream())
                {
                    for (int i = 0; i < text.Length; i++)
                    {
                        if (text[i] == '=' && i + 1 < text.Length)
                        {
                            if (text[i + 1] == '\n') { i++; continue; }
                            if (i + 2 < text.Length)
                            {
                                if (text[i + 1] == '\r' && text[i + 2] == '\n') { i += 2; continue; }
                                byte value;
                                if (Byte.TryParse(text.Substring(i + 1, 2), NumberStyles.AllowHexSpecifier,
                                    CultureInfo.InvariantCulture, out value)) { buffer.WriteByte(value); i += 2; continue; }
                            }
                        }
                        buffer.WriteByte((byte)text[i]);
                    }
                    return buffer.ToArray();
                }
            case "base64":
                string encoded = String.Concat(text.Split((char[])null, StringSplitOptions.RemoveEmptyEntries));
                return Convert.FromBase64String(encoded.Substring(0, encoded.Length - encoded.Length % 4));
            case "": case "7bit": case "8bit": case "binary":
                return Latin1.GetBytes(text);
            default: throw new FormatException("Unknown archive transfer encoding.");
        }
    }

    // Office exports HTML with unquoted attributes and conditional comments. Reading tokens
    // keeps quoted metadata, scripts, styles and embedded HTML out of the document-body lookup.
    private static readonly Regex Tag = new Regex(@"\G<(?<close>/)?(?<name>[a-z][a-z0-9:_-]*)(?=[\s/>])(?<attrs>(?:[^'""<>]|'[^']*'|""[^""]*"")*)>",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex Attribute = new Regex(@"\G\s+(?<key>[^\s=/>]+)(?:\s*=\s*(?:'(?<value>[^']*)'|""(?<value>[^""]*)""|(?<value>[^\s>]+)))?");

    private static Color BodyPaper(string html)
    {
        bool root = false, inHead = false;
        for (int offset = 0; (offset = html.IndexOf('<', offset)) >= 0;)
        {
            if (String.CompareOrdinal(html, offset, "<!--", 0, 4) == 0)
            {
                int end = html.IndexOf("-->", offset + 4, StringComparison.Ordinal);
                if (end < 0) break;
                offset = end + 3;
                continue;
            }
            if (offset + 1 < html.Length && (html[offset + 1] == '!' || html[offset + 1] == '?'))
            {
                int end = html.IndexOf('>', offset + 2);
                if (end < 0) break;
                offset = end + 1;
                continue;
            }
            var tag = Tag.Match(html, offset);
            if (!tag.Success) return Color.Empty;
            offset += tag.Length;
            string name = tag.Groups["name"].Value.ToLowerInvariant();
            bool closing = tag.Groups["close"].Success;
            if (name == "html") { if (closing || root) break; root = true; continue; }
            if (!root) return Color.Empty;
            if (name == "head") { inHead = !closing; continue; }
            if (!closing && name == "body" && !inHead) return BodyAttributes(tag.Groups["attrs"].Value);
            if (!inHead) return Color.Empty;
            if (!closing && (name == "script" || name == "style" || name == "title" || name == "textarea" ||
                name == "template" || name == "noscript"))
            {
                var close = new Regex("</" + name + @"\s*>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant).Match(html, offset);
                if (!close.Success) break;
                offset = close.Index + close.Length;
            }
        }
        return Color.Empty;
    }

    private static Color BodyAttributes(string attrs)
    {
        string css = "", legacy = "";
        for (var attr = Attribute.Match(attrs); attr.Success; attr = attr.NextMatch())
        {
            var key = attr.Groups["key"].Value;
            var value = WebUtility.HtmlDecode(attr.Groups["value"].Value);
            if (key.Equals("style", StringComparison.OrdinalIgnoreCase)) css = value;
            if (key.Equals("bgcolor", StringComparison.OrdinalIgnoreCase)) legacy = value;
        }
        // Do not let a commented declaration stand in for the body's authored background.
        if (css.Contains("/*")) return Color.Empty;
        // A quoted CSS string or URL can contain semicolons of its own.
        char quote = '\0';
        int depth = 0, start = 0;
        string chosen = legacy;
        for (int i = 0; i <= css.Length; i++)
        {
            char c = i == css.Length ? ';' : css[i];
            if (quote != '\0') { if (c == '\\') i++; else if (c == quote) quote = '\0'; }
            else if (c == '\'' || c == '"') quote = c;
            else if (c == '(') depth++;
            else if (c == ')' && depth > 0) depth--;
            else if (c == ';' && depth == 0)
            {
                string rule = css.Substring(start, i - start);
                start = i + 1;
                int colon = rule.IndexOf(':');
                if (colon < 1) continue;
                string key = rule.Substring(0, colon).Trim().ToLowerInvariant();
                if (key == "background" || key == "background-color") chosen = rule.Substring(colon + 1).Trim();
            }
        }
        chosen = chosen.Trim();
        Color color;
        var rgb = Regex.Match(chosen, @"^rgb\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})\s*\)$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        if (rgb.Success)
        {
            byte r, g, b;
            if (!Byte.TryParse(rgb.Groups[1].Value, out r) || !Byte.TryParse(rgb.Groups[2].Value, out g) ||
                !Byte.TryParse(rgb.Groups[3].Value, out b)) return Color.Empty;
            color = Color.FromArgb(r, g, b);
        }
        else if (Regex.IsMatch(chosen, @"^#(?:[a-fA-F0-9]{3}|[a-fA-F0-9]{6})$")) color = ColorTranslator.FromHtml(chosen);
        else
        {
            color = Color.FromName(chosen);
            if (!color.IsKnownColor || color.IsSystemColor) return Color.Empty;
        }
        // The exporter can write white for automatic paper. Only the COM PageSettings value
        // can establish that white was authored, so leave this fallback to the Office theme.
        return color.A == 255 && color.ToArgb() != Color.White.ToArgb() ? color : Color.Empty;
    }
}
