using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Xml.Linq;

namespace MoreMarkdown
{
    internal static class ClipboardInputTests
    {
        private sealed class Clipboard : ITextClipboard
        {
            internal readonly Dictionary<uint, byte[]> Data = new Dictionary<uint, byte[]>();
            private readonly Dictionary<string, uint> names = new Dictionary<string, uint>();
            internal int LockedAttempts, Waits, Closes, Opens, Reads;
            internal bool ChangeOnOpen, DelayedRender;
            public uint Sequence { get; set; }
            public int Count { get { return Data.Count; } }
            internal Clipboard() { Sequence = 42; }
            public bool TryOpen()
            {
                Opens++;
                if (ChangeOnOpen) Sequence++;
                return Opens > LockedAttempts;
            }
            public void Close() { Closes++; }
            public bool Contains(uint format) { return Data.ContainsKey(format); }
            public uint Registered(string name)
            {
                if (!names.ContainsKey(name)) names[name] = (uint)(49152 + names.Count);
                return names[name];
            }
            public byte[] Bytes(uint format)
            {
                Reads++;
                if (DelayedRender) Sequence++;
                return Data[format];
            }
            internal string Paste() { return ClipboardInput.Read(42, this, delegate { Waits++; }); }
        }

        private static void Check(bool pass, string name)
        {
            RoundTrip.Assert(pass, name);
            Console.WriteLine("PASS " + name);
        }

        private static bool Fails(Clipboard clip, string phrase)
        {
            try { clip.Paste(); }
            catch (InvalidOperationException error)
            {
                return error.Message.IndexOf(phrase, StringComparison.OrdinalIgnoreCase) >= 0;
            }
            return false;
        }

        private sealed class OutlineWrite
        {
            internal const string Original = "2026-12-06T13:12:11.123-05:00";
            internal const string Refreshed = "2026-12-06T18:12:12.456Z";
            internal const int Conflict = unchecked((int)0x80042010);
            internal readonly List<DateTime> Dates = new List<DateTime>();
            internal int Refreshes;
            internal Exception Run(params Exception[] writeErrors)
            {
                return RunWithRefresh(() => Refreshed, writeErrors);
            }
            internal Exception RunWithRefresh(Func<string> read, params Exception[] writeErrors)
            {
                try
                {
                    Commands.WriteOutline(Original, delegate(DateTime date)
                    {
                        Dates.Add(date);
                        if (Dates.Count <= writeErrors.Length) throw writeErrors[Dates.Count - 1];
                    }, delegate
                    {
                        if (Dates.Count != 1) throw new InvalidOperationException("Refresh was out of order.");
                        Refreshes++;
                        return read();
                    });
                }
                catch (Exception e) { return e; }
                return null;
            }
        }

        private static void CheckOutlineWrites()
        {
            var original = new DateTime(2026, 12, 6, 18, 12, 11, 123, DateTimeKind.Utc);
            var refreshed = new DateTime(2026, 12, 6, 18, 12, 12, 456, DateTimeKind.Utc);
            var conflict = new COMException("fixture conflict", OutlineWrite.Conflict);
            var attempt = new OutlineWrite();
            Check(attempt.Run() == null && attempt.Refreshes == 0 && attempt.Dates.SequenceEqual(new[] { original }) &&
                attempt.Dates[0].Kind == DateTimeKind.Utc, "first successful write uses the UTC revision once");

            attempt = new OutlineWrite();
            Check(attempt.Run(conflict) == null && attempt.Refreshes == 1 &&
                attempt.Dates.SequenceEqual(new[] { original, refreshed }) && attempt.Dates.All(d => d.Kind == DateTimeKind.Utc),
                "date conflict revalidates and retries with the refreshed UTC revision");

            attempt = new OutlineWrite();
            Check(attempt.RunWithRefresh(() => OutlineWrite.Original, conflict) == null && attempt.Refreshes == 1 &&
                attempt.Dates.SequenceEqual(new[] { original, original }), "revalidated unchanged revision gets one guarded retry");

            attempt = new OutlineWrite();
            var edited = new InvalidOperationException("fixture destination was edited");
            Check(ReferenceEquals(attempt.RunWithRefresh(delegate { throw edited; }, conflict), edited) &&
                attempt.Refreshes == 1 && attempt.Dates.SequenceEqual(new[] { original }),
                "an edit detected during revalidation aborts before the second write");

            attempt = new OutlineWrite();
            var other = new COMException("fixture unrelated error", unchecked((int)0x80042001));
            Check(ReferenceEquals(attempt.Run(other), other) && attempt.Refreshes == 0 &&
                attempt.Dates.SequenceEqual(new[] { original }), "an unrelated COM error is returned without retrying");

            attempt = new OutlineWrite();
            var final = attempt.Run(conflict, conflict) as COMException;
            Check(final != null && final.ErrorCode == OutlineWrite.Conflict && final.Message != conflict.Message &&
                final.Message.IndexOf("HRESULT", StringComparison.OrdinalIgnoreCase) < 0 && !String.IsNullOrWhiteSpace(final.Message) &&
                attempt.Refreshes == 1 && attempt.Dates.SequenceEqual(new[] { original, refreshed }),
                "second conflict reports a readable message and original HRESULT after two guarded writes");
        }

        private static void CheckPasteCaret(string description, string source, string left, string selected,
            string right, string expectedAfterTyping)
        {
            const string next = "NEXTKEY";
            XNamespace one = "http://schemas.microsoft.com/office/onenote/2013/onenote";
            var paragraph = new XElement(one + "OE", new XAttribute("selected", "partial"),
                new XElement(one + "T", left),
                new XElement(one + "T", new XAttribute("selected", "all"), selected),
                new XElement(one + "T", right));
            var page = new XElement(one + "Page", new XElement(one + "Outline", new XAttribute("selected", "partial"),
                new XElement(one + "OEChildren", paragraph)));
            Commands.PasteSelection(page, source, null, null, true);
            var caret = page.Descendants().Single(x => (string)x.Attribute("selected") == "all");
            bool onlyCaret = caret.Name == one + "T" && caret.Parent.Name == one + "OE" &&
                InlineMarkup.Export(caret.Value).Length == 0 && page.Descendants().All(e => e.Attribute("selected") == null ||
                e == caret || ((string)e.Attribute("selected") == "partial" && caret.Ancestors().Contains(e)));
            string clean = PageConverter.Export(page).TrimEnd();
            // Model the next keystroke at the proposed XML boundary. The desktop test exercises actual typing.
            caret.ReplaceNodes(new XCData(next));
            string typed = PageConverter.Export(page).TrimEnd();
            Check(onlyCaret && typed == expectedAfterTyping && clean == expectedAfterTyping.Replace(next, "").TrimEnd(),
                "paste caret: " + description);
        }

        private static void CheckPasteCarets()
        {
            CheckPasteCaret("repeated text and replacement", "same", "same", "remove", "same", "samesameNEXTKEYsame");
            CheckPasteCaret("styled Unicode text at a collapsed caret", "**caf\u00e9 \U0001F4A1**", "left ", "", " right",
                "left **caf\u00e9 \U0001F4A1**NEXTKEY right");
            const string math = "The result is $x^2$.";
            CheckPasteCaret("native inline equation", math, "before ", "", " after",
                "before " + InlineMarkup.Export(InlineMarkup.Import(math)) + "NEXTKEY after");
            CheckPasteCaret("last paragraph merges with suffix", "first\n\nlast", "A", "", "Z", "Afirst\n\nlastNEXTKEYZ");
            CheckPasteCaret("last heading precedes preserved suffix", "first\n\n## Last", "A", "", "Z", "Afirst\n\n## LastNEXTKEY\n\nZ");
            CheckPasteCaret("last nested list item", "- parent\n  - child", "A", "", "Z",
                "A\n\n- parent\n  - childNEXTKEY\n\nZ");
            const string diagram = "```mermaid\nflowchart TD\n    A --> B\n```";
            CheckPasteCaret("trailing diagram has an editable paragraph", diagram, "A", "", "", "A\n\n" + diagram + "\n\nNEXTKEY");
            CheckPasteCaret("diagram before a suffix reuses its paragraph", diagram, "A", "", "Z", "A\n\n" + diagram + "\n\nNEXTKEYZ");
        }

        internal static void Run()
        {
            CheckOutlineWrites();
            CheckPasteCarets();
            var clip = new Clipboard();
            const string input = "The result is $x^2$.";
            clip.Data[13] = Encoding.Unicode.GetBytes(input + "\0padding");
            string markdown = clip.Paste();
            Check(markdown == input, "CF_UNICODETEXT excludes storage beyond the terminator");
            XNamespace ns = "http://schemas.microsoft.com/office/onenote/2013/onenote";
            var page = new XElement(ns + "Page", new XElement(ns + "Outline", new XElement(ns + "OEChildren",
                new XElement(ns + "OE", new XAttribute("objectID", "fixture-paragraph"), new XElement(ns + "T", new XCData("Keep this sentence. ")),
                    new XElement(ns + "T", new XAttribute("selected", "all"), new XCData(""))),
                new XElement(ns + "OE", new XElement(ns + "T", "Neighbor")))));
            var before = new XElement(page);
            Commands.ParagraphReadback readback = null;
            Commands.PasteSelection(page, markdown, null, proof => readback = proof);
            var paragraphs = page.Descendants(ns + "OE").ToArray();
            string content = paragraphs[0].Value;
            int start = content.IndexOf("<math", StringComparison.Ordinal);
            int end = content.IndexOf("</math>", StringComparison.Ordinal);
            XNamespace math = "http://www.w3.org/1998/Math/MathML";
            string desktopMath = "<math xmlns='" + math + "' display='block'><mtext>change&nbsp;due &amp; &lt; &amp;nbsp;</mtext></math>";
            Check(InlineMarkup.Export("<!--[if mathML]>" + desktopMath + "<![endif]-->") ==
                "$$\n" + @"\text{change due \& < \&nbsp;}" + "\n$$", "desktop display equation exports HTML spacing without decoding XML entities twice");
            string unknownEntity = desktopMath.Replace("&nbsp;", "&unknown;");
            Check(InlineMarkup.Export("<!--[if mathML]>" + unknownEntity + "<![endif]-->") == unknownEntity,
                "unknown MathML entities preserve the raw source");
            var superscript = XElement.Parse(content.Substring(start, end + 7 - start)).Descendants(math + "msup").Single();
            Check(content.StartsWith("Keep this sentence. The result is ") && content.EndsWith(".") &&
                superscript.Element(math + "mi").Value == "x" && superscript.Element(math + "mn").Value == "2" &&
                paragraphs[1].Value == "Neighbor", "reported paste inserts x squared as native equation at the existing caret");
            Check(readback != null && readback.Check(() => before) == "paragraph-unchanged" &&
                readback.Check(() => page) == "paragraph-confirmed", "readback distinguishes the original and intended existing paragraph");
            var normalized = new XElement(page);
            var para = normalized.Descendants(ns + "OE").First();
            para.ReplaceNodes(new XElement(ns + "T", new XCData("<span>" + content + "</span>")));
            Check(readback.Check(() => normalized) == "paragraph-confirmed", "native equation survives OneNote text-run consolidation");
            para.ReplaceNodes(new XElement(ns + "T", new XCData(InlineMarkup.Export(content, true))));
            Check(readback.Check(() => normalized) == "readback-inconclusive", "literal equation text does not confirm a native equation");
            string recorded = null, observed = null;
            int proofReads = 0, quietNotices = 0;
            using (var shown = new System.Threading.ManualResetEvent(false))
            using (var dispatcher = new CommandDispatcher(delegate(IntPtr owner, string message, Func<bool> dismissed)
            {
                if (!dismissed()) { observed = message; shown.Set(); }
            }))
            {
                dispatcher.Queue(IntPtr.Zero, delegate
                {
                    readback.Report(delegate { proofReads++; return before; }, s => recorded = s, dispatcher.NotifyOnCompletion);
                });
                Check(shown.WaitOne(4000) && dispatcher.IsIdle && recorded == "paragraph-unchanged" && proofReads == 1 &&
                    observed.Contains("original paragraph"), "unchanged paragraph gives a completion notice without retrying or overwriting its phase");
            }
            readback.Report(() => page, s => recorded = s, s => quietNotices++);
            Check(recorded == "paragraph-confirmed" && quietNotices == 0, "confirmed paste is quiet");
            readback.Report(() => normalized, s => recorded = s, s => quietNotices++);
            Check(recorded == "readback-inconclusive" && quietNotices == 0, "inconclusive readback does not raise a false alarm");
            para.Attribute("objectID").Remove();
            Check(readback.Check(() => normalized) == "readback-inconclusive" &&
                readback.Check(delegate { throw new InvalidOperationException(); }) == "readback-inconclusive",
                "missing target or unavailable readback leaves the completed write alone");
            var equivalent = new XElement(before);
            var first = equivalent.Descendants(ns + "OE").First();
            first.ReplaceNodes(new XElement(ns + "T", new XAttribute("selected", "all"), "same text"));
            Commands.ParagraphReadback same = null;
            Commands.PasteSelection(equivalent, "same text", null, proof => same = proof);
            Check(same != null && same.Check(() => equivalent) == "readback-inconclusive",
                "equivalent original and intended text never reports a no-op");
            bool tracked = false;
            Commands.PasteSelection(new XElement(before), "# Heading\n\nBody", null, proof => tracked = true);
            Check(!tracked, "block paste does not claim inline paragraph verification");
            // The prior paste consumed the synthetic selection. A fresh invocation must
            // report the missing caret without modifying any text or guessing another target.
            string stage = null;
            var original = new XElement(page);
            bool rejected = false;
            try { Commands.PasteSelection(page, input, value => stage = value); }
            catch (InvalidOperationException error) { rejected = error.Message.Contains("caret"); }
            Check(rejected && stage == "no-selection" && XNode.DeepEquals(page, original),
                "missing body selection has an explicit diagnostic and preserves the page");

            clip.Data[clip.Registered("text/markdown")] = Encoding.UTF8.GetBytes("**café**");
            Check(clip.Paste() == "**café**", "Markdown MIME source takes precedence over ordinary text");
            clip = new Clipboard();
            clip.Data[clip.Registered("text/plain;charset=utf-8")] = Encoding.UTF8.GetBytes("π and π\0");
            Check(clip.Paste() == "π and π", "registered UTF-8 plain text");
            clip = new Clipboard();
            clip.Data[1] = new byte[] { 0x96, 0 };
            clip.Data[16] = BitConverter.GetBytes(1033);
            Check(clip.Paste() == "–", "CF_TEXT uses the source clipboard locale");
            clip.Data.Remove(1);
            clip.Data[7] = new byte[] { 0x80, 0 };
            Check(clip.Paste() == "Ç", "CF_OEMTEXT uses the OEM code page");
            clip = new Clipboard { LockedAttempts = 2 };
            clip.Data[13] = Encoding.Unicode.GetBytes(input);
            Check(clip.Paste() == input && clip.Waits == 2 && clip.Closes == 1, "brief clipboard lock is retried and released");
            clip = new Clipboard { LockedAttempts = 100 };
            Check(Fails(clip, "could not open") && clip.Closes == 0 && clip.Waits == 19, "persistent lock reports contention");
            clip = new Clipboard { Sequence = 43 };
            Check(Fails(clip, "changed") && clip.Opens == 0, "clipboard replacement before open aborts");
            clip = new Clipboard { ChangeOnOpen = true };
            Check(Fails(clip, "changed") && clip.Reads == 0 && clip.Closes == 1, "clipboard race on open aborts and releases");
            clip = new Clipboard { DelayedRender = true };
            clip.Data[13] = Encoding.Unicode.GetBytes(input);
            Check(clip.Paste() == input, "delayed rendering while the clipboard is held succeeds");
            clip = new Clipboard();
            Check(Fails(clip, "empty"), "empty clipboard has a distinct explanation");
            clip.Data[15] = new byte[0];
            Check(Fails(clip, "contains a file"), "file-only selection explains how to copy source");
            clip.Data.Clear();
            clip.Data[clip.Registered("HTML Format")] = Encoding.UTF8.GetBytes("<strong>x</strong>");
            Check(Fails(clip, "no Markdown or plain-text"), "HTML-only clipboard is not parsed as Markdown");
            clip.Data[13] = null;
            Check(Fails(clip, "did not provide readable text"), "unreadable text differs from an empty clipboard");
        }
    }
}
