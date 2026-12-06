using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Linq;

internal static class CloudStickyNotes
{
    private const string Prefix = "cloud-sticky:";

    internal static bool IsNote(SavedPage page)
    {
        return page != null && page.Id.StartsWith(Prefix, StringComparison.Ordinal);
    }

    internal static Task<List<SavedPage>> ListAsync(CancellationToken cancel)
    {
        return Task.Run(() => {
            var listing = Request("list", "", "", cancel);
            string owner = (string)listing.Attribute("account");
            if (!ValidOwner(owner)) throw Failure(null);
            var notes = new List<SavedPage>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            foreach (var note in listing.Elements("note"))
            {
                string id = (string)note.Attribute("id");
                if (String.IsNullOrEmpty(id) || !seen.Add(id)) continue;
                string caption = note.Value.Replace('\r', ' ').Replace('\n', ' ').Trim();
                if (caption.Length == 0) caption = "Untitled Sticky Note";
                notes.Add(new SavedPage(Prefix + owner + ":" + id, caption + " / Microsoft Sticky Notes", ""));
            }
            return notes;
        }, cancel);
    }

    internal static Task<string> ReadAsync(SavedPage page, CancellationToken cancel)
    {
        return Task.Run(() => {
            if (!IsNote(page)) throw Failure("missing");
            string[] key = page.Id.Substring(Prefix.Length).Split(new[] { ':' }, 2);
            if (key.Length != 2 || !ValidOwner(key[0]) || key[1].Length == 0) throw Failure("missing");
            var result = Request("read", key[0], key[1], cancel);
            if ((string)result.Attribute("account") != key[0]) throw Failure("account");
            XNamespace one = "http://schemas.microsoft.com/office/onenote/2013/onenote";
            var children = new XElement(one + "OEChildren");
            var body = result.Element("body");
            if (body != null)
            {
                if (String.Equals((string)body.Attribute("type"), "html", StringComparison.OrdinalIgnoreCase))
                    children.Add(new XElement(one + "OE", new XElement(one + "T", body.Value)));
                else
                    foreach (string line in body.Value.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n'))
                        children.Add(new XElement(one + "OE", new XElement(one + "T", WebUtility.HtmlEncode(line))));
            }
            foreach (var image in result.Elements("image"))
            {
                if (String.IsNullOrWhiteSpace(image.Value))
                    children.Add(new XElement(one + "OE", new XElement(one + "T", "[Image unavailable]")));
                else
                    children.Add(new XElement(one + "OE", new XElement(one + "Image", new XElement(one + "Data", image.Value))));
            }
            var title = (string)result.Element("title");
            return new XElement(one + "Page", new XAttribute("name", String.IsNullOrWhiteSpace(title) ? page.BookmarkTitle : title),
                new XElement(one + "Outline", children)).ToString(SaveOptions.DisableFormatting);
        }, cancel);
    }

    private static bool ValidOwner(string value)
    {
        return value != null && Regex.IsMatch(value, @"\A[0-9A-F]{64}\z");
    }

    private static XElement Request(string operation, string owner, string id, CancellationToken cancel)
    {
        return GraphReader.Request("Read-MoreTabsStickyNotes.ps1", new Dictionary<string, string> {
            { "MORETABS_STICKY_OPERATION", operation }, { "MORETABS_STICKY_OWNER", owner }, { "MORETABS_STICKY_NOTE", id }
        }, cancel, Failure);
    }

    private static InvalidOperationException Failure(string code)
    {
        switch (code)
        {
            case "module": return new InvalidOperationException("Install Microsoft.Graph.Authentication in Windows PowerShell with Install-Module Microsoft.Graph.Authentication -Scope CurrentUser.");
            case "signIn": return new InvalidOperationException("Microsoft sign-in did not complete. In Windows PowerShell run Connect-MgGraph -Scopes ShortNotes.Read -ContextScope CurrentUser -UseDeviceAuthentication, then try again.");
            case "account": return new InvalidOperationException("This Floatie belongs to a different Microsoft account.");
            case "missing": return new InvalidOperationException("This Sticky Note is no longer available.");
            case "denied": return new InvalidOperationException("Microsoft Graph denied access to this account's Sticky Notes.");
            case "timeout": return new InvalidOperationException("Microsoft Sticky Notes timed out. Try again from the float ring.");
            default: return new InvalidOperationException("Microsoft Sticky Notes could not be reached. Check your connection and try again.");
        }
    }
}

internal static class GraphReader
{
    internal static XElement Request(string resourceName, Dictionary<string, string> environment, CancellationToken cancel,
        Func<string, InvalidOperationException> failure, bool notebookAuth = false, bool interactive = false)
    {
        cancel.ThrowIfCancellationRequested();
        try
        {
            var start = new ProcessStartInfo {
                FileName = Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe"),
                Arguments = "-NoLogo -NoProfile -EncodedCommand " + EmbeddedCommand(resourceName, notebookAuth),
                UseShellExecute = false, WindowStyle = ProcessWindowStyle.Hidden,
                CreateNoWindow = true,
                RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true,
                StandardOutputEncoding = Encoding.UTF8
            };
            foreach (var pair in environment) start.EnvironmentVariables[pair.Key] = pair.Value;
            using (var child = Process.Start(start))
            using (cancel.Register(() => Stop(child)))
            {
                child.StandardInput.Close();
                var output = child.StandardOutput.ReadToEndAsync();
                var errors = child.StandardError.BaseStream.CopyToAsync(Stream.Null);
                if (!child.WaitForExit(interactive ? 600000 : 180000))
                {
                    Stop(child);
                    throw failure("timeout");
                }
                cancel.ThrowIfCancellationRequested();
                Task.WaitAll(output, errors);
                if (child.ExitCode != 0) throw failure(null);
                using (var reader = XmlReader.Create(new StringReader(output.Result),
                    new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
                {
                    var result = XElement.Load(reader);
                    if (result.Name == "error") throw failure((string)result.Attribute("code"));
                    if (result.Name != "result") throw failure(null);
                    return result;
                }
            }
        }
        catch (OperationCanceledException) { throw; }
        catch (InvalidOperationException) { cancel.ThrowIfCancellationRequested(); throw; }
        catch (Exception) { cancel.ThrowIfCancellationRequested(); throw failure(null); }
    }

    private static string EmbeddedScript(string resourceName)
    {
        using (var resource = Assembly.GetExecutingAssembly().GetManifestResourceStream(resourceName))
        {
            if (resource == null) throw new IOException("Missing Graph reader resource.");
            using (var reader = new StreamReader(resource))
                return reader.ReadToEnd();
        }
    }

    private static string EmbeddedCommand(string resourceName, bool notebookAuth)
    {
        string script = EmbeddedScript(resourceName);
        if (notebookAuth) script = EmbeddedScript("NotebookGraphAuth.ps1") + "\n& {\n" + script + "\n}";
        return Convert.ToBase64String(Encoding.Unicode.GetBytes(script));
    }

    private static void Stop(Process child)
    {
        try { if (!child.HasExited) child.Kill(); }
        catch (InvalidOperationException) { }
        catch (Win32Exception) { }
    }

}
