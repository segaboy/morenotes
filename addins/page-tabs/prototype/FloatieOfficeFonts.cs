using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Media;

// Office can use a cached copy of Aptos that isn't installed as a Windows
// font. Give this in-private viewer a local face without installing a font.
internal static class FloatieOfficeFonts
{
    internal static string Prepare(FloatieWebArchive archive)
    {
        var bytes = archive.Parts[archive.Page.AbsoluteUri].Bytes;
        var markup = Encoding.ASCII.GetString(bytes, 0, Math.Min(bytes.Length, 65536));
        var css = new StringBuilder();
        // Neither file names nor CSS identifiers come from notebook content.
        foreach (var family in new[] { "Aptos", "Aptos Display", "Aptos Narrow" })
        {
            if (markup.IndexOf(family, StringComparison.OrdinalIgnoreCase) < 0) continue;
            var dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                @"Microsoft\FontCache\4\CloudFonts", family);
            if (!Directory.Exists(dir)) continue;
            try
            {
                foreach (var file in new DirectoryInfo(dir).EnumerateFiles("*.ttf").Take(8))
                {
                    if (file.Length > 1024 * 1024 || (file.Attributes & FileAttributes.ReparsePoint) != 0) continue;
                    var face = new GlyphTypeface(new Uri(file.FullName));
                    if (!face.FamilyNames.Values.Any(n => n == family || n == "Aptos")) continue;
                    var uri = new Uri(archive.Page, Guid.NewGuid().ToString("N") + ".ttf");
                    archive.Parts.Add(uri.AbsoluteUri, new FloatieWebArchive.Part {
                        Type = "font/ttf", Bytes = File.ReadAllBytes(file.FullName)
                    });
                    css.Append("@font-face{font-family:\"").Append(family)
                        .Append("\";font-weight:").Append(face.Weight.ToOpenTypeWeight())
                        .Append(";font-style:").Append(face.Style == System.Windows.FontStyles.Normal ? "normal" : "italic")
                        .Append(";src:url(\"").Append(uri.AbsoluteUri).Append("\") format(\"truetype\")}");
                }
            }
            catch (Exception e)
            {
                // The cache may be inaccessible or changing during an Office update.
                if (!(e is IOException || e is UnauthorizedAccessException || e is FormatException ||
                    e is ArgumentException || e is InvalidOperationException || e is NotSupportedException)) throw;
            }
        }
        return css.Length == 0 ? "" : "document.head.appendChild(document.createElement('style')).textContent='" + css + "';\n";
    }
}
