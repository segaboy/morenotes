using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Threading;
using System.Xml.Linq;

internal static class StickyNotesTests
{
    internal sealed class Note
    {
        public string MessageClass { get; set; }
        public string Subject { get; set; }
        public string Body { get; set; }
    }

    internal sealed class Table
    {
        private int index;
        public bool EndOfTable { get { return index == 2; } }
        public Dictionary<string, string> GetNextRow()
        {
            bool sticky = index++ == 0;
            return new Dictionary<string, string> {
                { "MessageClass", sticky ? "IPM.StickyNote" : "IPM.Note" },
                { "EntryID", sticky ? "001A" : "001B" }, { "Subject", "Trip / supplies" }
            };
        }
    }

    internal sealed class Folder
    {
        public Table GetTable() { return new Table(); }
    }

    internal sealed class Store
    {
        public string StoreID { get { return "ABCD"; } }
        public Folder GetDefaultFolder(int type) { return type == 12 ? new Folder() : null; }
    }

    internal sealed class Account
    {
        public Store DeliveryStore { get { return new Store(); } }
    }

    internal sealed class Accounts
    {
        public int Count { get { return 2; } }
        public Account this[int index] { get { return index == 1 || index == 2 ? new Account() : null; } }
    }

    internal sealed class Session
    {
        public Accounts Accounts { get { return new Accounts(); } }
        public int Reads;
        public readonly Note Note = new Note { MessageClass = "IPM.StickyNote",
            Subject = "New & improved", Body = "New & improved\r\n<b>3 < 4</b>\r\n\r\n\u0001🎵" };
        public Note GetItemFromID(string entry, string store)
        {
            Reads++;
            return entry == "001A" && store == "ABCD" ? Note : null;
        }
    }

    internal static void Run()
    {
        VerifySta();
        var session = new Session();
        var references = StickyNotes.List(session);
        if (references.Count != 1 || session.Reads != 0) throw new InvalidOperationException("Sticky Notes picker read item bodies or listed unrelated items.");
        var page = references[0];
        if (page.BookmarkTitle != "Trip / supplies" || !StickyNotes.IsSticky(page) || page.Link.Length != 0 ||
            StickyNotes.IsSticky(new SavedPage("page-001A", "Trip", "")) ||
            page.ToXml().ToString().Contains("improved"))
            throw new InvalidOperationException("Sticky Notes picker reference lost its source or title.");
        var xml = XElement.Parse(StickyNotes.Read(session, page));
        var lines = xml.Descendants().Where(e => e.Name.LocalName == "T").Select(e => WebUtility.HtmlDecode(e.Value));
        if (session.Reads != 1 || (string)xml.Attribute("name") != "New & improved" ||
            !lines.SequenceEqual(new[] { "New & improved", "<b>3 < 4</b>", "", "🎵" }))
            throw new InvalidOperationException("Sticky note content or source identity changed.");
        session.Note.MessageClass = "IPM.Note";
        try { StickyNotes.Read(session, page); }
        catch (InvalidOperationException)
        {
            Console.WriteLine("PASS classic Outlook Sticky Notes metadata picker, saved reference, literal multiline text and item-type checks (fixture).");
            return;
        }
        throw new InvalidOperationException("Sticky Notes displayed a non-note item.");
    }

    private static void VerifySta()
    {
        if (StickyNotes.RunAsync(() => Thread.CurrentThread.GetApartmentState(), CancellationToken.None)
            .GetAwaiter().GetResult() != ApartmentState.STA)
            throw new InvalidOperationException("Outlook provider did not use an STA.");
        using (var started = new ManualResetEvent(false))
        using (var finish = new ManualResetEvent(false))
        using (var returned = new ManualResetEvent(false))
        using (var cancel = new CancellationTokenSource())
        {
            var task = StickyNotes.RunAsync(() => {
                started.Set();
                finish.WaitOne();
                returned.Set();
                return 1;
            }, cancel.Token);
            try
            {
                if (!started.WaitOne(5000)) throw new InvalidOperationException("Outlook worker did not start.");
                cancel.Cancel();
                if (!task.IsCanceled) throw new InvalidOperationException("Closing the picker waited for Outlook.");
            }
            finally { finish.Set(); returned.WaitOne(5000); }
        }
    }
}
