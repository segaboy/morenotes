using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;

internal interface IPickerTrash
{
    Task DeleteItem(string parentId, XElement selected, bool permanently);
}

internal sealed partial class NotebookPages : IPickerTrash
{
    public async Task DeleteItem(string parentId, XElement selected, bool permanently)
    {
        string id = (string)selected.Attribute("ID");
        if (selected.Name.LocalName == "Notebook")
        {
            var book = BookmarkNotebook.FromXml(selected);
            if (book == null || book.Path.Length == 0) throw new InvalidOperationException("The notebook's storage location is unavailable.");
            bool cloud = NotebookDiscovery.Cloud(book.Path);
            XElement remote = null;
            DateTime localIdentity = default(DateTime);
            if (cloud) remote = await CloudDeleteRequest("resolve", book.Path, null, (string)selected.Attribute("cloudNotebookId"));
            else
            {
                localIdentity = NotebookStorage.ValidateLocal(book.Path);
                long? listed = (long?)selected.Attribute("folderCreated");
                if (listed.HasValue && listed.Value != localIdentity.Ticks) throw new InvalidOperationException("The notebook folder was replaced.");
            }

            // The picker may have been open while another window closed or reopened the notebook.
            var matches = PickerChildren("").Select(n => BookmarkNotebook.FromXml(n)).Where(n =>
                n != null && (n.Id == book.Id || NotebookDiscovery.SameLocation(n.Path, book.Path))).ToList();
            if (matches.Count > 1 || matches.Any(n => !NotebookDiscovery.SameLocation(n.Path, book.Path) ||
                (!book.Id.StartsWith(NotebookDiscovery.PathId, StringComparison.Ordinal) && n.Id != book.Id)))
                throw new InvalidOperationException("The notebook changed. Reopen the picker to select it again.");
            if (matches.Count == 1) App.CloseNotebook(matches[0].Id, false);
            try
            {
                if (cloud) await CloudDeleteRequest(permanently ? "permanent" : "recycle", book.Path, remote);
                else NotebookStorage.DeleteLocal(book.Path, localIdentity, permanently);
            }
            catch
            {
                // Reattach only an existing notebook if storage refused the operation.
                if (matches.Count == 1)
                    try { OpenExistingNotebook(book.Path); } catch (System.Runtime.InteropServices.COMException) { }
                throw;
            }
            return;
        }
        var live = PickerChildren(parentId).FirstOrDefault(n => (string)n.Attribute("ID") == id);
        if (!CanDeleteItem(selected, live)) throw new InvalidOperationException("The item changed. Reopen the picker to select it again.");
        var ancestors = new HashSet<string>(StringComparer.Ordinal);
        string parent = parentId;
        while (true)
        {
            var branch = ancestors.Add(parent) ? HierarchyObject(parent) : null;
            if (branch == null || (bool?)branch.Attribute("isRecycleBin") == true || (bool?)branch.Attribute("isDeletedPages") == true)
                throw new InvalidOperationException("This item is no longer in the active notebook hierarchy.");
            if (branch.Name.LocalName == "Notebook") break;
            App.GetHierarchyParent(parent, out parent);
        }
        DateTime revision;
        if (!DateTime.TryParse((string)selected.Attribute("lastModifiedTime"), CultureInfo.InvariantCulture,
            DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out revision))
            revision = DateTime.FromOADate(0);
        App.DeleteHierarchy(id, revision, permanently);
    }

    internal static bool CanDeleteItem(XElement selected, XElement live)
    {
        string kind = selected.Name.LocalName;
        return live != null && (kind == "Page" || kind == "Section" || kind == "SectionGroup") && live.Name.LocalName == kind &&
            !String.IsNullOrEmpty((string)selected.Attribute("ID")) && (string)live.Attribute("ID") == (string)selected.Attribute("ID") &&
            (string)live.Attribute("name") == (string)selected.Attribute("name") &&
            !new[] { selected, live }.Any(n => (bool?)n.Attribute("isRecycleBin") == true || (bool?)n.Attribute("isDeletedPages") == true);
    }

    private static Task<XElement> CloudDeleteRequest(string operation, string path, XElement receipt, string graphId = null)
    {
        var env = new Dictionary<string, string> { { "MORETABS_NOTEBOOK_OPERATION", operation }, { "MORETABS_NOTEBOOK_PATH", path } };
        if (graphId != null) env.Add("MORETABS_NOTEBOOK_GRAPHID", graphId);
        if (receipt != null)
            foreach (string key in new[] { "drive", "item", "tag", "account", "tenant" })
                env.Add("MORETABS_NOTEBOOK_" + key.ToUpperInvariant(), (string)receipt.Attribute(key));
        return Task.Run(() => GraphReader.Request("Delete-MoreTabsNotebook.ps1", env, CancellationToken.None,
            code => new InvalidOperationException(code == "connect" ? "Right-click the cloud in MoreTabs and sign in first." :
                code == "permission" ? "Enable Allow notebook deletion in the MoreTabs cloud menu. If already checked, turn it off and back on to renew permission." :
                code == "target" ? "OneDrive could not verify the selected notebook. Refresh the picker and check the connected account." :
                "OneDrive could not confirm the operation. Refresh the picker to check the notebook."), true, operation == "resolve"));
    }
}
