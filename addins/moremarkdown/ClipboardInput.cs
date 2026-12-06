using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

namespace MoreMarkdown
{
    internal interface ITextClipboard
    {
        uint Sequence { get; }
        int Count { get; }
        bool TryOpen();
        void Close();
        bool Contains(uint format);
        uint Registered(string name);
        byte[] Bytes(uint format);
    }

    internal static class ClipboardInput
    {
        private const uint Ansi = 1, Oem = 7, Unicode = 13, Files = 15, Locale = 16;
        private static readonly string[] Markdown = {
            "text/markdown", "text/markdown;charset=utf-8", "text/markdown; charset=utf-8", "text/x-markdown"
        };
        private static readonly string[] Plain = { "text/plain;charset=utf-8", "text/plain; charset=utf-8", "text/plain" };
        private static readonly Encoding Utf8 = new UTF8Encoding(false, true);

        internal static string Read(uint expectedSequence)
        {
            return Read(expectedSequence, new NativeTextClipboard(), delegate { Thread.Sleep(40); });
        }

        internal static string Read(uint expectedSequence, ITextClipboard clipboard, Action wait)
        {
            for (int attempt = 0; attempt < 20; attempt++)
            {
                CheckSequence(expectedSequence, clipboard);
                if (!clipboard.TryOpen())
                {
                    if (attempt < 19) wait();
                    continue;
                }
                try
                {
                    CheckSequence(expectedSequence, clipboard);
                    // Another application cannot replace our input while we hold the clipboard open.
                    // A delayed-rendering owner can materialize its own data during GetClipboardData.
                    return ReadOpenClipboard(clipboard);
                }
                finally { clipboard.Close(); }
            }
            throw new InvalidOperationException("MoreMarkdown could not open the Windows clipboard. Another application may be using it. Try Paste Markdown again.");
        }

        private static void CheckSequence(uint expected, ITextClipboard clipboard)
        {
            if (expected != clipboard.Sequence)
                throw new InvalidOperationException("The clipboard changed after you chose Paste Markdown. Paste again to use the new contents.");
        }

        private static string ReadOpenClipboard(ITextClipboard clipboard)
        {
            bool offeredText = false;
            string text = ReadMime(clipboard, Markdown, ref offeredText);
            if (!String.IsNullOrEmpty(text)) return text;
            if (clipboard.Contains(Unicode))
            {
                offeredText = true;
                text = Wide(clipboard.Bytes(Unicode), Encoding.Unicode, 0);
                if (!String.IsNullOrEmpty(text)) return text;
            }
            text = ReadMime(clipboard, Plain, ref offeredText);
            if (!String.IsNullOrEmpty(text)) return text;
            foreach (uint format in new[] { Ansi, Oem })
            {
                if (!clipboard.Contains(format)) continue;
                offeredText = true;
                byte[] bytes = clipboard.Bytes(format);
                if (bytes == null || bytes.Length == 0) continue;
                CultureInfo culture = CultureInfo.CurrentCulture;
                if (clipboard.Contains(Locale))
                {
                    byte[] locale = clipboard.Bytes(Locale);
                    if (locale != null && locale.Length >= 4)
                        try { culture = CultureInfo.GetCultureInfo(BitConverter.ToInt32(locale, 0)); }
                        catch (CultureNotFoundException) { }
                }
                int cp = format == Ansi ? culture.TextInfo.ANSICodePage : culture.TextInfo.OEMCodePage;
                text = SingleByte(bytes, cp > 0 ? Encoding.GetEncoding(cp) : Encoding.Default, 0);
                if (!String.IsNullOrEmpty(text)) return text;
            }
            if (clipboard.Contains(Files))
                throw new InvalidOperationException("The clipboard contains a file. Open the .md file and copy its text, then paste again.");
            if (clipboard.Count == 0)
                throw new InvalidOperationException("The Windows clipboard is empty. Copy the Markdown text and paste again.");
            if (offeredText)
                throw new InvalidOperationException("The clipboard offers text, but the source application did not provide readable text. Copy it again from the source editor.");
            throw new InvalidOperationException("The clipboard contains no Markdown or plain-text format. Copy the text from the source editor. In Obsidian, use Source mode.");
        }

        private static string ReadMime(ITextClipboard clipboard, string[] names, ref bool offered)
        {
            foreach (string name in names)
            {
                uint fmt = clipboard.Registered(name);
                if (fmt == 0 || !clipboard.Contains(fmt)) continue;
                offered = true;
                var bytes = clipboard.Bytes(fmt);
                if (bytes == null || bytes.Length == 0) continue;
                string text;
                if (bytes.Length >= 2 && bytes[0] == 255 && bytes[1] == 254) text = Wide(bytes, Encoding.Unicode, 2);
                else if (bytes.Length >= 2 && bytes[0] == 254 && bytes[1] == 255) text = Wide(bytes, Encoding.BigEndianUnicode, 2);
                else if (bytes.Length >= 4 && bytes[0] != 0 && bytes[1] == 0 && bytes[3] == 0) text = Wide(bytes, Encoding.Unicode, 0);
                else
                {
                    int skip = bytes.Length >= 3 && bytes[0] == 239 && bytes[1] == 187 && bytes[2] == 191 ? 3 : 0;
                    try { text = SingleByte(bytes, Utf8, skip); }
                    catch (DecoderFallbackException) { continue; }
                }
                if (!String.IsNullOrEmpty(text)) return text;
            }
            return null;
        }

        private static string SingleByte(byte[] bytes, Encoding encoding, int start)
        {
            int end = Array.IndexOf(bytes, (byte)0, start);
            return encoding.GetString(bytes, start, (end < 0 ? bytes.Length : end) - start);
        }

        private static string Wide(byte[] bytes, Encoding encoding, int start)
        {
            if (bytes == null || bytes.Length <= start) return null;
            int end = start;
            while (end + 1 < bytes.Length && (bytes[end] != 0 || bytes[end + 1] != 0)) end += 2;
            string value = encoding.GetString(bytes, start, end - start);
            return value.Length > 0 && value[0] == '\uFEFF' ? value.Substring(1) : value;
        }

        private sealed class NativeTextClipboard : ITextClipboard
        {
            [DllImport("user32.dll")] private static extern bool OpenClipboard(IntPtr owner);
            [DllImport("user32.dll")] private static extern bool CloseClipboard();
            [DllImport("user32.dll")] private static extern uint GetClipboardSequenceNumber();
            [DllImport("user32.dll")] private static extern int CountClipboardFormats();
            [DllImport("user32.dll")] private static extern bool IsClipboardFormatAvailable(uint format);
            [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern uint RegisterClipboardFormat(string name);
            [DllImport("user32.dll")] private static extern IntPtr GetClipboardData(uint format);
            [DllImport("kernel32.dll")] private static extern UIntPtr GlobalSize(IntPtr handle);
            [DllImport("kernel32.dll")] private static extern IntPtr GlobalLock(IntPtr handle);
            [DllImport("kernel32.dll")] private static extern bool GlobalUnlock(IntPtr handle);

            public uint Sequence { get { return GetClipboardSequenceNumber(); } }
            public int Count { get { return CountClipboardFormats(); } }
            public bool TryOpen() { return OpenClipboard(IntPtr.Zero); }
            public void Close() { CloseClipboard(); }
            public bool Contains(uint format) { return IsClipboardFormatAvailable(format); }
            public uint Registered(string name) { return RegisterClipboardFormat(name); }
            public byte[] Bytes(uint format)
            {
                var handle = GetClipboardData(format);
                if (handle == IntPtr.Zero) return null;
                ulong size = GlobalSize(handle).ToUInt64();
                if (size == 0) return null;
                if (size > Int32.MaxValue) throw new InvalidOperationException("The clipboard text exceeds the Windows buffer size MoreMarkdown can read.");
                var ptr = GlobalLock(handle);
                if (ptr == IntPtr.Zero) return null;
                try
                {
                    var bytes = new byte[(int)size];
                    Marshal.Copy(ptr, bytes, 0, bytes.Length);
                    return bytes;
                }
                finally { GlobalUnlock(handle); }
            }
        }
    }
}
