using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Media.Imaging;
using System.Xml;
using System.Xml.Linq;

// Never extract archive paths. Only the named manifest and artwork entries reach the parsers.
internal static class ThemePackage
{
    internal const int MaxArchiveBytes = 16 * 1024 * 1024;
    private static readonly string[] required = { "theme.xml", "icon.png", "fallback.png", "menu.jpg", "strip.jpg" };
    private static readonly string[] optional = { "pattern.png", "effect.png" };

    private static readonly string[] startArt = { "start.jpg", "guides.png" };

    internal static ThemeDefinition Read(string path) { return Read(path, false); }

    internal static ThemeDefinition Read(string path, bool existingWinterPack, bool catalogOnly = false)
    {
        try
        {
            using (var input = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete))
            {
                Require(input.Length <= MaxArchiveBytes, "The package exceeds 16 MiB.");
                using (var zip = new ZipArchive(input, ZipArchiveMode.Read))
                    return Read(zip, existingWinterPack, catalogOnly);
            }
        }
        catch (XmlException ex) { throw new InvalidDataException("Invalid theme.xml: " + ex.Message, ex); }
    }

    private static void Require(bool valid, string message)
    {
        if (!valid) throw new InvalidDataException(message);
    }

    internal static ThemeDefinition Read(ZipArchive zip, bool existingWinterPack = false, bool catalogOnly = false)
    {
        var parts = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        long total = 0;
        Require(zip.Entries.Count >= required.Length && zip.Entries.Count <= required.Length + optional.Length + startArt.Length, "Invalid number of package entries.");
        foreach (var entry in zip.Entries)
        {
            var name = entry.FullName;
            Require((required.Contains(name) || optional.Contains(name) || startArt.Contains(name)) && !parts.ContainsKey(name), "Unexpected or duplicate package entry: " + name);
            long length = entry.Length;
            Require(length > 0 && length <= (name == "theme.xml" ? 16384 : MaxArchiveBytes) &&
                (total += length) <= 24 * 1024 * 1024, "Invalid package entry size: " + name);
            var bytes = new byte[(int)length];
            using (var stream = entry.Open())
            {
                int offset = 0;
                while (offset < bytes.Length)
                {
                    int count = stream.Read(bytes, offset, bytes.Length - offset);
                    Require(count > 0, "Truncated package entry: " + name);
                    offset += count;
                }
                Require(stream.ReadByte() == -1, "Incorrect entry length: " + name);
            }
            parts.Add(name, bytes);
        }
        foreach (string name in required) Require(parts.ContainsKey(name), "Missing " + name);
        XElement root;
        using (var stream = new MemoryStream(parts["theme.xml"]))
        using (var reader = XmlReader.Create(stream, new XmlReaderSettings { XmlResolver = null, DtdProcessing = DtdProcessing.Prohibit, MaxCharactersInDocument = 16384 }))
            root = XElement.Load(reader);
        string format = (string)root.Attribute("format");
        Require(root.Name == "moreTabsTheme" && (format == "1" || format == "2"), "Expected MoreTabs theme format 1 or 2.");
        if (format == "2")
            foreach (string name in optional.Concat(startArt)) Require(parts.ContainsKey(name), "Missing " + name);
        else Require(!startArt.Any(parts.ContainsKey), "Start-page assets require theme format 2.");
        string id = (string)root.Attribute("id") ?? "", title = ((string)root.Attribute("name") ?? "").Trim();
        Require(Regex.IsMatch(id, @"\A[a-z][a-z0-9-]{0,47}\z") &&
            ((existingWinterPack && id == "winter") || !ThemeDefinition.BuiltIns.Any(t => String.Equals(t.Id, id, StringComparison.OrdinalIgnoreCase))),
            "Choose a unique lowercase theme ID (1–48 letters, digits or hyphens, starting with a letter).");
        Require(title.Length > 0 && title.Length <= 64 && !title.Any(Char.IsControl), "The display name must contain 1–64 printable characters.");
        var palette = Child(root, "palette");
        var suiteNode = Child(root, "suite");
        var suite = new ThemeSuite(Choice<GroupPattern>(suiteNode, "pattern"), Choice<GroupEffect>(suiteNode, "effect"));
        var imageEffect = Choice<GroupEffect>(suiteNode, "imageEffect");
        var light = Colors(palette, "light");
        var dark = Colors(palette, "dark");
        Color inkLight = Color.FromArgb(unchecked((int)0xff000000) | Rgb((string)palette.Attribute("wordmarkOnLight")));
        Color inkDark = Color.FromArgb(unchecked((int)0xff000000) | Rgb((string)palette.Attribute("wordmarkOnDark")));
        foreach (var part in parts.Where(p => p.Key != "theme.xml")) ValidateImage(part.Key, part.Value, catalogOnly);
        Require(!parts.ContainsKey("pattern.png") || suite.Pattern != GroupPattern.None, "Choose a suite pattern for pattern.png.");
        Require(!parts.ContainsKey("effect.png") || suite.Effect != GroupEffect.None, "Choose a suite effect for effect.png.");
        bool hasPattern = parts.ContainsKey("pattern.png"), hasEffect = parts.ContainsKey("effect.png");
        // Browsing the theme picker needs only the emblem. Share it with the full theme once selected.
        var icon = new Lazy<Bitmap>(() => ReadEmblem(id, parts["icon.png"]));
        var description = ((string)root.Attribute("description") ?? "").Trim();
        if (format != "2" || description.Length == 0 || description.Length > 64 ||
            description.Any(c => Char.IsControl(c) || c == '\u2028' || c == '\u2029')) description = null;
        return new ThemeDefinition(id, title, suite, imageEffect, () => new ThemeSprites(icon.Value,
            BitmapOf(parts["fallback.png"]), Scene(parts["menu.jpg"], () => ThemeSprites.For(MoreTabsTheme.NotebookColors).Panorama),
            Scene(parts["strip.jpg"], () => ThemeSprites.For(MoreTabsTheme.NotebookColors).StripPanorama), inkLight, inkDark, light, dark,
            hasPattern ? Pattern(parts["pattern.png"]) : null, hasEffect ? BitmapOf(parts["effect.png"]) : null,
            format == "2" ? Scene(parts["start.jpg"], () => ThemeSprites.For(MoreTabsTheme.NotebookColors).StartScene) : null,
            format == "2" ? BitmapOf(parts["guides.png"]) : null),
            hasPattern, hasEffect, icon: icon, paletteDescription: ThemeDescriptions.FromPalette(light), description: description);
    }

    // Profiles keep their installed theme archives across app upgrades. Update only the
    // exact icon originally shipped with each named pack, even in a customized archive.
    private static Bitmap ReadEmblem(string id, byte[] png)
    {
        string original, replacement;
        switch (id)
        {
            case "alf": original = "xM9DeSTRW+wKmGa3SYhUy+e+y2AL3cdx6nhcFeCREwo="; replacement = "alf-gordon.png"; break;
            case "dream-theater": original = "Jlm7Xv30JGSjD6x2eU7FgeC0/NWy9qnx0Q2ZAIfrC+o="; replacement = "dream-theater-clock.png"; break;
            case "marillion": original = "g/HdwtD6rVwrRU6vTBpyPM/EClJ/rt/iPfGGVKAqsvg="; replacement = "marillion-jester.png"; break;
            case "racecar": original = "iNt4uQtne0b4AEVGxZCrVlKtCh6TkSYqxIo5VQnugd0="; replacement = "racecar-flag.png"; break;
            case "robocop": original = "QFW9C/cDJVAi2spzDe2ldOvxlfKdoD1Dcqzk2MErCG4="; replacement = "robocop-visor.png"; break;
            case "zappa": original = "/zMU2NBzyiIA25rftlWM9P6DquhBqvATA/ogWxavCXQ="; replacement = "zappa-guitar.png"; break;
            case "summer-postcard": original = "2uy/gbR7NVWqCuESdpMiJzTJh6iWkscKkQUWDPSHTCY="; replacement = "summer-sail.png"; break;
            default: return BitmapOf(png);
        }
        using (var sha = System.Security.Cryptography.SHA256.Create())
            return Convert.ToBase64String(sha.ComputeHash(png)) == original ? ThemeSprites.Load(replacement) : BitmapOf(png);
    }

    private static XElement Child(XElement root, string name)
    {
        var nodes = root.Elements(name).Take(2).ToArray();
        Require(nodes.Length == 1, "Expected one " + name + " element.");
        return nodes[0];
    }
    private static T Choice<T>(XElement element, string key) where T : struct
    {
        string value = (string)element.Attribute(key);
        Require(value != null && Enum.IsDefined(typeof(T), value), "Unknown or missing " + key + ": " + value);
        return (T)Enum.Parse(typeof(T), value);
    }
    private static int Rgb(string value)
    {
        Require(value != null && Regex.IsMatch(value, @"\A#[0-9a-fA-F]{6}\z"), "Expected a #RRGGBB color.");
        return Int32.Parse(value.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
    }
    private static int[] Colors(XElement element, string key)
    {
        var values = ((string)element.Attribute(key) ?? "").Split((char[])null, StringSplitOptions.RemoveEmptyEntries);
        Require(values.Length == 6, "The " + key + " palette needs six colors.");
        return values.Select(Rgb).ToArray();
    }
    private static Bitmap BitmapOf(byte[] bytes)
    {
        using (var stream = new MemoryStream(bytes))
        using (var original = new Bitmap(stream)) return new Bitmap(original);
    }
    private static bool InvalidImage(Exception ex)
    {
        return ex is ArgumentException || ex is IOException || ex is FormatException || ex is NotSupportedException ||
            ex is System.Runtime.InteropServices.ExternalException || ex is OutOfMemoryException;
    }
    // A damaged installed JPEG may have a readable header but fail on first use.
    // Keep the rest of the pack and its saved selections available in this case.
    internal static Bitmap Scene(byte[] bytes, Func<Bitmap> fallback)
    {
        try { return BitmapOf(bytes); }
        catch (Exception ex)
        {
            if (!InvalidImage(ex)) throw;
            return fallback();
        }
    }
    private static Rectangle[] Pattern(byte[] bytes)
    {
        var spans = new List<Rectangle>();
        using (var tile = BitmapOf(bytes))
            for (int y = 0; y < 16; y++)
                for (int x = 0; x < 16;)
                {
                    int start = x;
                    while (x < 16 && tile.GetPixel(x, y).A >= 128) x++;
                    if (x == start) x++;
                    else spans.Add(new Rectangle(start, y, x - start, 1));
                }
        return spans.ToArray();
    }
    private static void ValidateImage(string name, byte[] bytes, bool catalogOnly)
    {
        try
        {
            using (var stream = new MemoryStream(bytes))
            {
                var decoder = BitmapDecoder.Create(stream, BitmapCreateOptions.DelayCreation | BitmapCreateOptions.IgnoreColorProfile, BitmapCacheOption.None);
                Require(decoder.Frames.Count == 1 && (name.EndsWith(".png") ? decoder is PngBitmapDecoder : decoder is JpegBitmapDecoder),
                    "Unexpected image format: " + name);
                int w = decoder.Frames[0].PixelWidth, h = decoder.Frames[0].PixelHeight;
                bool valid;
                switch (name)
                {
                    case "icon.png": valid = w == h && w >= 12 && w <= 128; break;
                    case "fallback.png": valid = w >= 32 && w <= 1024 && h >= 8 && h <= 256 && w >= 2 * h; break;
                    case "menu.jpg": valid = w >= 1024 && w <= 8192 && h >= 64 && h <= 1024 && w >= 5 * h; break;
                    case "strip.jpg": valid = w >= 4096 && w <= 12288 && h >= 96 && h <= 256 && w >= 40 * h; break;
                    case "start.jpg": valid = w >= 480 && w <= 2560 && h >= 300 && h <= 1600 && 4*w >= 5*h && 5*w <= 12*h; break;
                    case "guides.png": valid = w == 96 && h == 32; break;
                    case "pattern.png": valid = w == 16 && h == 16; break;
                    default: valid = w == 896 && h == 40; break;
                }
                Require(valid, "Unsupported dimensions for " + name + ": " + w + " x " + h);
                // Each OneNote window scans the catalog. Avoid rasterizing every installed
                // panorama here. The lazy artwork factory uses this same in-memory snapshot.
                // Installation and sync still fully decode every image before accepting it.
                if (catalogOnly && decoder is JpegBitmapDecoder) return;
                using (var decoded = BitmapOf(bytes))
                {
                    if (name == "guides.png")
                    {
                        bool tip = false;
                        for (int y = 0; y < 3; y++) for (int x = 13; x < 19; x++)
                            tip |= decoded.GetPixel(x, y).A >= 128;
                        Require(tip, "The guides.png arrow tip must meet the top center of its cell.");
                        for (int cell = 0; cell < 3; cell++)
                        {
                            bool ink = false, space = false;
                            for (int y = 0; y < 32; y++) for (int x = cell * 32; x < (cell + 1) * 32; x++)
                                if (decoded.GetPixel(x, y).A >= 128) ink = true; else space = true;
                            Require(ink && space, "Each guides.png cell needs visible ink and transparent space.");
                        }
                    }
                }
            }
        }
        catch (InvalidDataException) { throw; }
        catch (Exception ex)
        {
            if (!InvalidImage(ex)) throw;
            throw new InvalidDataException("Unreadable image: " + name, ex);
        }
    }
}
