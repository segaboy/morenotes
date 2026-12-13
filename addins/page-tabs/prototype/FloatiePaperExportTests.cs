using System;
using System.Drawing;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using One = Microsoft.Office.Interop.OneNote;

internal static class FloatiePaperExportTests
{
    internal static void Run()
    {
        CheckLateWriter();
        const string html = "Content-Type: text/html; charset=windows-1252\r\n";
        const string related = "MIME-Version: 1.0\r\nContent-Type: multipart/related;\r\n" +
            " boundary=\"----=_NextPart_000_1234\";\r\n type=\"text/html\"";
        const string part = "------=_NextPart_000_1234";
        const string ignored = "<html><body bgcolor=red></body></html>";
        const string resource = "Content-Type: text/html\r\nContent-ID: <resource>\r\n\r\n" + ignored + "\r\n";
        const string start = "<!DOCTYPE html><html><head><meta name='Generator' content='Microsoft OneNote 16'>" +
            "<!-- <body bgcolor=red> --><style>table {background: red}</style>" +
            "<script>var sample = '<body bgcolor=red>';</script></head>";
        string green = start + "<body bgcolor='pink' style=\"font-family:Calibri; background-color:#32CD32\">" +
            "<table bgcolor=red><tr><td>Cell</td></tr></table></body></html>";
        string qp = green.Replace("=", "=3D").Replace("background-color", "backgro=\r\nund-color");
        string first = related + "\r\n\r\nThis is a multi-part message in MIME format.\r\n\r\n" + part + "\r\n" +
            html + "Content-Transfer-Encoding: quoted-printable\r\n\r\n" + qp + "\r\n" + part + "\r\n" + resource + part + "--\r\n";
        Check(Color.LimeGreen, first, "quoted-printable body, soft breaks and folded MIME headers");
        string base64 = Convert.ToBase64String(Encoding.Unicode.GetBytes(green), Base64FormattingOptions.InsertLineBreaks);
        string alternate = related + ";\r\n start=\"<page>\"\r\n\r\n" + part + "\r\n" + resource + part + "\r\n" +
            "Content-Type: text/html; charset=utf-16\r\nContent-ID: <page>\r\nContent-Transfer-Encoding: base64\r\n\r\n" +
            base64 + "\r\n" + part + "--\r\n";
        Check(Color.LimeGreen, alternate, "root Content-ID, base64, charset and unrelated resources");
        Check(Color.Empty, alternate.Replace("start=\"<page>\"", "start=\"<absent>\""), "missing root");
        Check(Color.Empty, first.Replace(qp, start + "<body><table bgcolor='red'></table></body></html>"), "table and attachment colors");
        string single = html + "\r\n";
        foreach (string attrs in new[] { "bgcolor=LimeGreen", "style='background:rgb(50, 205, 50)'", "bgcolor='&#35;32CD32'" })
            Check(Color.LimeGreen, single + start + "<body " + attrs + "><span>Text</span></body></html>", attrs);
        foreach (string attrs in new[] { "bgcolor='#fff'", "bgcolor=white", "bgcolor=automatic", "bgcolor=transparent",
            "style=\"font-family:'a;background:#32CD32;'\"", "bgcolor=red style='background-color:white'",
            "style='/* ;background:red; */'", "style='background-image:url(data:image/png;base64,AAAA)'",
            "title=\"Anything > <body bgcolor=red>\"" })
            Check(Color.Empty, single + start + "<body " + attrs + "></body></html>", attrs);
        Check(Color.Empty, single + "<html><head><title>&lt;body bgcolor=red&gt;</title></head><div>" + ignored, "embedded body");
        Check(Color.Empty, "Content-Type: image/png\r\n\r\n" + ignored, "non-HTML content");
        Check(Color.Empty, html + "Content-Disposition: attachment\r\n\r\n" + ignored, "attachment");
        var paths = new List<string>();
        var formats = new List<One.PublishFormat>();
        Color? recovered = FloatiePaperExport.Read((file, format) => {
            paths.Add(file);
            formats.Add(format);
            File.WriteAllText(file, format == One.PublishFormat.pfOneNote ? "Incomplete native export" : first, Encoding.ASCII);
        });
        if (!recovered.HasValue || recovered.Value.ToArgb() != Color.LimeGreen.ToArgb() ||
            !formats.SequenceEqual(new[] { One.PublishFormat.pfOneNote, One.PublishFormat.pfMHTML }) ||
            paths.Any(File.Exists)) throw new InvalidOperationException("An unsupported native export lost the web archive fallback or left a temporary file.");
        Console.WriteLine("PASS OneNote MHTML paper: document-only colors, MIME roots, transfer encodings and theme fallback.");
    }

    private static void CheckLateWriter()
    {
        string temporary = null;
        System.Threading.Thread release = null;
        var green = Color.FromArgb(51, 204, 51);
        try
        {
            var paper = FloatiePaperExport.Read((path, format) => {
                if (format != One.PublishFormat.pfOneNote)
                    throw new InvalidOperationException("The native paper lookup gave up while the writer was closing.");
                temporary = path;
                File.WriteAllBytes(path, FloatieOneStoreTests.TaggedPageExport(green, 0xFE));
                var writer = new FileStream(path, FileMode.Open, FileAccess.Write, FileShare.None);
                release = new System.Threading.Thread(() => {
                    using (writer) System.Threading.Thread.Sleep(25);
                });
                release.Start();
            });
            if (!paper.HasValue || paper.Value.ToArgb() != green.ToArgb() || File.Exists(temporary))
                throw new InvalidOperationException("Delayed native export lost the page color or left a file.");
            Console.WriteLine("PASS delayed OneNote export releases its writer, preserves FE paper and cleans up.");
        }
        finally
        {
            if (release != null) release.Join();
            if (temporary != null) File.Delete(temporary);
        }
    }

    private static void Check(Color expected, string data, string scenario)
    {
        Color actual = FloatiePaperExport.ReadArchive(data);
        if (actual.ToArgb() != expected.ToArgb() || actual.IsEmpty != expected.IsEmpty)
            throw new InvalidOperationException("Incorrect exported Floatie paper for " + scenario + ".");
    }
}
