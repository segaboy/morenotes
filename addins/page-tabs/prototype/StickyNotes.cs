using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Xml;
using System.Xml.Linq;
using Microsoft.Win32;

// Signed-in Sticky Notes sync to the mailbox Notes folder. Bind to classic Outlook
// on demand so the other Floaties work without Outlook installed or configured.
internal static class StickyNotes
{
    private const string IdPrefix = "sticky:outlook:";
    private const string SourceName = "Microsoft Sticky Notes";
    private const int NotesFolder = 12; // olFolderNotes
    internal const string UnavailableMessage = "Open classic Outlook with the account used for Sticky Notes.";
    private const string MissingMessage = "This sticky note is unavailable in the current Outlook profile.";

    internal static bool IsSticky(SavedPage page)
    {
        return page != null && page.Id != null && page.Id.StartsWith(IdPrefix, StringComparison.Ordinal);
    }

    internal static List<SavedPage> List()
    {
        return WithSession(List);
    }

    internal static string Read(SavedPage page)
    {
        return WithSession(session => Read(session, page));
    }

    internal static Task<T> RunAsync<T>(Func<T> read, CancellationToken cancel)
    {
        var result = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
        if (cancel.IsCancellationRequested) { result.SetCanceled(); return result.Task; }
        var registration = cancel.Register(() => result.TrySetCanceled());
        // Create and release all Outlook objects inside the same STA. An in-flight
        // COM request can finish after its menu closes without holding the UI open.
        var worker = new Thread(delegate()
        {
            try
            {
                cancel.ThrowIfCancellationRequested();
                T value = read();
                cancel.ThrowIfCancellationRequested();
                result.TrySetResult(value);
            }
            catch (OperationCanceledException) { result.TrySetCanceled(); }
            catch (Exception error)
            {
                string message = error is InvalidOperationException && error.Message == MissingMessage ?
                    MissingMessage : UnavailableMessage;
                result.TrySetException(new InvalidOperationException(message));
            }
            finally { registration.Dispose(); }
        });
        worker.IsBackground = true;
        worker.SetApartmentState(ApartmentState.STA);
        worker.Start();
        return result.Task;
    }

    private static T WithSession<T>(Func<object, T> use)
    {
        object app = null, session = null;
        try
        {
            try { app = Marshal.GetActiveObject("Outlook.Application"); }
            catch (COMException)
            {
                var outlook = Type.GetTypeFromProgID("Outlook.Application");
                if (outlook == null || !HasProfile()) throw new InvalidOperationException(UnavailableMessage);
                app = Activator.CreateInstance(outlook);
            }
            session = ((dynamic)app).GetNamespace("MAPI");
            return use(session);
        }
        catch (COMException) { throw new InvalidOperationException(UnavailableMessage); }
        catch (UnauthorizedAccessException) { throw new InvalidOperationException(UnavailableMessage); }
        finally { Release(session); Release(app); }
    }

    private static bool HasProfile()
    {
        foreach (string version in new[] { "16.0", "15.0" })
            using (var profiles = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\" + version + @"\Outlook\Profiles"))
                if (profiles != null && profiles.SubKeyCount != 0) return true;
        return false;
    }

    // Only inspect Notes folders in account delivery stores. A profile may also
    // contain public folders, shared mailboxes or archives unrelated to Sticky Notes.
    internal static List<SavedPage> List(object mapi)
    {
        var result = new List<SavedPage>();
        var visited = new HashSet<string>(StringComparer.Ordinal);
        dynamic accounts = null;
        bool readFolder = false;
        try
        {
            accounts = ((dynamic)mapi).Accounts;
            int count = accounts.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic account = null, store = null, folder = null, table = null;
                try
                {
                    account = accounts[i];
                    store = account.DeliveryStore;
                    if (store == null) continue;
                    string storeId = store.StoreID;
                    if (String.IsNullOrEmpty(storeId) || !visited.Add(storeId)) continue;
                    folder = store.GetDefaultFolder(NotesFolder);
                    if (folder == null) continue;
                    table = folder.GetTable();
                    ReadRows((object)table, storeId, result);
                    readFolder = true;
                }
                catch (COMException) { /* This account may have no accessible Notes folder. */ }
                finally { Release((object)table); Release((object)folder); Release((object)store); Release((object)account); }
            }
        }
        finally { Release((object)accounts); }
        if (!readFolder) throw new InvalidOperationException(UnavailableMessage);
        result.Sort((a, b) => StringComparer.CurrentCultureIgnoreCase.Compare(a.Caption, b.Caption));
        return result;
    }

    private static void ReadRows(dynamic table, string storeId, List<SavedPage> result)
    {
        // Outlook's default table columns include EntryID, Subject and MessageClass.
        // A table enumerates metadata without opening each individual item's body.
        while (!table.EndOfTable)
        {
            dynamic row = null;
            try
            {
                row = table.GetNextRow();
                if (!IsNoteClass((string)row["MessageClass"])) continue;
                string entryId = row["EntryID"];
                if (!String.IsNullOrEmpty(entryId))
                    result.Add(new SavedPage(IdPrefix + storeId + ":" + entryId, Title((string)row["Subject"]) + " / " + SourceName, ""));
            }
            finally { Release((object)row); }
        }
    }

    private static bool IsNoteClass(string value)
    {
        return String.Equals(value, "IPM.StickyNote", StringComparison.OrdinalIgnoreCase) ||
            (value != null && value.StartsWith("IPM.StickyNote.", StringComparison.OrdinalIgnoreCase));
    }

    internal static string Read(object mapi, SavedPage page)
    {
        if (!IsSticky(page)) throw new InvalidOperationException(MissingMessage);
        // Outlook represents StoreID and EntryID as hexadecimal strings.
        string[] ids = page.Id.Substring(IdPrefix.Length).Split(':');
        if (ids.Length != 2 || ids.Any(String.IsNullOrEmpty)) throw new InvalidOperationException(MissingMessage);
        dynamic item = null;
        try
        {
            item = ((dynamic)mapi).GetItemFromID(ids[1], ids[0]);
            if (item == null || !IsNoteClass((string)item.MessageClass)) throw new InvalidOperationException(MissingMessage);
            return ToPageXml((string)item.Subject, (string)item.Body);
        }
        catch (COMException) { throw new InvalidOperationException(MissingMessage); }
        finally { Release((object)item); }
    }

    private static string Title(string subject)
    {
        string title = XmlText(subject ?? "").Trim();
        return title.Length == 0 ? "Untitled sticky note" : title;
    }

    private static string ToPageXml(string subject, string body)
    {
        XNamespace one = "http://schemas.microsoft.com/office/onenote/2013/onenote";
        string title = Title(subject);
        string[] lines = XmlText(body ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
        // Outlook calculates Subject from the note's first line. Display it just once.
        int first = String.Equals(lines[0].Trim(), title, StringComparison.Ordinal) ? 1 : 0;
        Func<string, XElement> paragraph = line => new XElement(one + "OE", new XElement(one + "T", WebUtility.HtmlEncode(line)));
        return new XElement(one + "Page", new XAttribute("name", title),
            new XElement(one + "Title", paragraph(title)), new XElement(one + "Outline",
                new XElement(one + "OEChildren", lines.Skip(first).Select(paragraph)))).ToString(SaveOptions.DisableFormatting);
    }

    private static string XmlText(string value)
    {
        var text = new StringBuilder(value.Length);
        for (int i = 0; i < value.Length; i++)
        {
            if (XmlConvert.IsXmlChar(value[i])) text.Append(value[i]);
            else if (Char.IsSurrogatePair(value, i)) { text.Append(value[i]); text.Append(value[++i]); }
        }
        return text.ToString();
    }

    private static void Release(object value)
    {
        if (value != null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);
    }
}
