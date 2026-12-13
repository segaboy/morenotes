using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;
using One = Microsoft.Office.Interop.OneNote;

internal interface INotebookDiscovery
{
    Task<XElement[]> LocalNotebooks(string[] openPaths, CancellationToken cancel);
    Task<XElement> CloudNotebooks(bool connect, CancellationToken cancel);
    BookmarkNotebook OpenExistingNotebook(string path);
}

internal interface INotebookSync
{
    void SyncNotebook(string id);
}

internal sealed partial class NotebookPages : INotebookDiscovery, INotebookSync
{
    public void SyncNotebook(string id)
    {
        if (String.IsNullOrWhiteSpace(id) || id.StartsWith(NotebookDiscovery.PathId, StringComparison.Ordinal))
            throw new InvalidOperationException("OneNote has not opened this notebook.");
        App.SyncHierarchy(id);
    }
    public Task<XElement[]> LocalNotebooks(string[] openPaths, CancellationToken cancel)
    {
        // OneNote COM belongs to the editor's STA. Only filesystem work goes to the worker.
        string configured = null;
        try { App.GetSpecialLocation(One.SpecialLocation.slDefaultNotebookFolder, out configured); }
        catch (COMException) { }
        string standard = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "OneNote Notebooks");
        return Task.Run(() => {
            var known = NotebookStorage.KnownLocal(openPaths);
            return NotebookDiscovery.LocalFolders(new[] { configured, standard }, cancel)
                .Concat(known.Where(p => { cancel.ThrowIfCancellationRequested(); return NotebookDiscovery.HasContents(p); })
                    .Select(NotebookDiscovery.LocalNode)).ToArray();
        }, cancel);
    }

    public Task<XElement> CloudNotebooks(bool connect, CancellationToken cancel)
    {
        return CloudRequest(connect ? "connect" : "list", cancel);
    }

    internal static volatile bool NeedsLogin;
    internal static volatile string NotebookStatus;
    internal static async Task<XElement> CloudRequest(string operation, CancellationToken cancel)
    {
        bool connect = operation != "list";
        try {
            var result = await Task.Run(() => GraphReader.Request("Read-MoreTabsNotebooks.ps1",
                new Dictionary<string, string> { { "MORETABS_NOTEBOOK_OPERATION", operation } },
                cancel, code => {
                    if (!connect && (code == "signIn" || code == "denied" || (code ?? "").StartsWith("AADSTS")))
                        NeedsLogin = true;
                    return new InvalidOperationException(code == "module" ? "MoreTabs could not load Microsoft Graph Authentication. Check that Windows PowerShell can install and load the module." :
                    code == "denied" ? "Microsoft denied permission to read OneNote notebooks for this account." :
                    code == "network" ? "MoreTabs could not reach Microsoft sign-in. Check your internet connection." :
                    code != null && System.Text.RegularExpressions.Regex.IsMatch(code, @"\AAADSTS[0-9]{4,12}\z") ? "Microsoft sign-in returned " + code + ". Check the message in your browser." :
                    code == "timeout" && connect ? "The Microsoft sign-in window timed out." :
                    code == "signIn" ? (connect ? "Microsoft sign-in did not finish in your browser." :
                    "Right-click the MoreTabs cloud icon to sign in again.") : "OneDrive could not refresh its notebook list."); }, true, connect), cancel);
            NeedsLogin = (string)result.Attribute("status") == "connect";
            NotebookStatus = null;
            return result;
        } catch (InvalidOperationException ex) { NotebookStatus = ex.Message; throw; }
    }

    public BookmarkNotebook OpenExistingNotebook(string path)
    {
        string id;
        App.OpenHierarchy(path, "", out id, One.CreateFileType.cftNone);
        var node = String.IsNullOrEmpty(id) ? null : HierarchyObject(id);
        if (node == null || node.Name.LocalName != "Notebook") return null;
        return BookmarkNotebook.FromXml(node);
    }
}

internal static class NotebookDiscovery
{
    internal const string PathId = "notebook-path:";

    internal static string Location(string path)
    {
        if (String.IsNullOrWhiteSpace(path)) return "";
        if (path.StartsWith("onenote:", StringComparison.OrdinalIgnoreCase)) path = path.Substring(8);
        Uri uri;
        if (!Uri.TryCreate(path, UriKind.Absolute, out uri)) return "";
        if (uri.IsFile) return uri.LocalPath.TrimEnd('\\', '/');
        if (!String.IsNullOrEmpty(uri.UserInfo) || (uri.Scheme != Uri.UriSchemeHttps && uri.Scheme != Uri.UriSchemeHttp)) return "";
        // OneNote's identifier fragment refers to a selection inside the notebook.
        return uri.GetLeftPart(UriPartial.Path).TrimEnd('/') + uri.Query;
    }

    internal static bool Cloud(string path)
    {
        Uri uri;
        return Uri.TryCreate(path, UriKind.Absolute, out uri) && !uri.IsFile &&
            (uri.Scheme == Uri.UriSchemeHttps || uri.Scheme == Uri.UriSchemeHttp);
    }

    internal static bool SameLocation(string left, string right)
    {
        return !String.IsNullOrEmpty(left) && !String.IsNullOrEmpty(right) &&
            String.Equals(left, right, StringComparison.OrdinalIgnoreCase);
    }

    internal static IEnumerable<XElement> LocalFolders(IEnumerable<string> roots, CancellationToken cancel)
    {
        foreach (string root in roots.Select(Location).Where(p => p.Length != 0 && !Cloud(p)).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            cancel.ThrowIfCancellationRequested();
            if (!Directory.Exists(root)) continue;
            // Confirm the notebook's own table of contents. Loose sections and ordinary folders are not notebooks.
            if (HasContents(root)) { yield return LocalNode(root); continue; }
            foreach (string path in Directory.GetDirectories(root))
            {
                cancel.ThrowIfCancellationRequested();
                if (HasContents(path)) yield return LocalNode(path);
            }
        }
    }

    internal static bool HasContents(string folder)
    {
        return File.Exists(Path.Combine(folder, "Open Notebook.onetoc2"));
    }

    internal static XElement LocalNode(string path)
    {
        var folder = new DirectoryInfo(path);
        return new XElement("Notebook", new XAttribute("name", folder.Name), new XAttribute("path", path),
            new XAttribute("folderCreated", folder.CreationTimeUtc.Ticks));
    }
}
