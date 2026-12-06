using System;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Xml.Linq;

namespace MoreMarkdown.Tests
{
    // Run as a dedicated process. No clipboard API is called until the process station
    // and the calling thread's desktop both match the new, noninteractive objects.
    internal static class ClipboardDesktop
    {
        const int Skip = 77;
        const uint GenericAll = 0x10000000;
        const int CreateNewStationOnly = 1;
        const int UserObjectFlags = 1;
        const int UserObjectName = 2;
        const uint StationVisible = 1;
        static string stationName, desktopName;

        [StructLayout(LayoutKind.Sequential)]
        struct ObjectFlags { public int Inherit, Reserved; public uint Flags; }

        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern IntPtr CreateWindowStation(string name, int flags, uint access, IntPtr security);
        [DllImport("user32.dll", SetLastError = true)]
        static extern bool SetProcessWindowStation(IntPtr station);
        [DllImport("user32.dll")]
        static extern IntPtr GetProcessWindowStation();
        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern IntPtr CreateDesktop(string name, IntPtr device, IntPtr devmode, uint flags, uint access, IntPtr security);
        [DllImport("user32.dll", SetLastError = true)]
        static extern bool SetThreadDesktop(IntPtr desktop);
        [DllImport("user32.dll")]
        static extern IntPtr GetThreadDesktop(uint thread);
        [DllImport("kernel32.dll")]
        static extern uint GetCurrentThreadId();
        [DllImport("user32.dll", EntryPoint = "GetUserObjectInformationW", SetLastError = true, CharSet = CharSet.Unicode)]
        static extern bool ReadName(IntPtr handle, int index, StringBuilder name, int size, out int used);
        [DllImport("user32.dll", EntryPoint = "GetUserObjectInformationW", SetLastError = true)]
        static extern bool ReadFlags(IntPtr handle, int index, out ObjectFlags flags, int size, out int used);

        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern IntPtr CreateWindowEx(int exStyle, string className, string name, int style,
            int x, int y, int width, int height, IntPtr parent, IntPtr menu, IntPtr instance, IntPtr param);
        [DllImport("user32.dll", SetLastError = true)]
        static extern bool OpenClipboard(IntPtr owner);
        [DllImport("user32.dll", SetLastError = true)]
        static extern bool EmptyClipboard();
        [DllImport("user32.dll", SetLastError = true)]
        static extern bool CloseClipboard();
        [DllImport("user32.dll", SetLastError = true)]
        static extern IntPtr SetClipboardData(uint format, IntPtr data);
        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern uint RegisterClipboardFormat(string name);
        [DllImport("user32.dll")]
        static extern uint GetClipboardSequenceNumber();
        [DllImport("kernel32.dll", SetLastError = true)]
        static extern IntPtr GlobalAlloc(uint flags, UIntPtr bytes);
        [DllImport("kernel32.dll", SetLastError = true)]
        static extern IntPtr GlobalLock(IntPtr memory);
        [DllImport("kernel32.dll")]
        static extern bool GlobalUnlock(IntPtr memory);
        [DllImport("kernel32.dll")]
        static extern IntPtr GlobalFree(IntPtr memory);

        static Win32Exception Win32(string operation)
        {
            int code = Marshal.GetLastWin32Error();
            return new Win32Exception(code, operation + " failed (Win32 " + code + ").");
        }

        static string Name(IntPtr handle)
        {
            int used;
            var name = new StringBuilder(128);
            if (handle == IntPtr.Zero || !ReadName(handle, UserObjectName, name, name.Capacity * 2, out used))
                throw Win32("Read private object name");
            return name.ToString();
        }

        static void EnsureIsolated()
        {
            var station = GetProcessWindowStation();
            ObjectFlags flags;
            int used;
            if (Name(station) != stationName || !ReadFlags(station, UserObjectFlags, out flags, Marshal.SizeOf(typeof(ObjectFlags)), out used)
                || (flags.Flags & StationVisible) != 0 || Name(GetThreadDesktop(GetCurrentThreadId())) != desktopName)
                throw new InvalidOperationException("Could not verify both private object identities and noninteractive status.");
        }

        static void CreateIsolatedDesktop()
        {
            stationName = "MoreMarkdownTest" + Guid.NewGuid().ToString("N");
            desktopName = "TestDesktop" + Guid.NewGuid().ToString("N");
            IntPtr station = CreateWindowStation(stationName, CreateNewStationOnly, GenericAll, IntPtr.Zero);
            if (station == IntPtr.Zero) throw Win32("Create private window station");
            if (!SetProcessWindowStation(station)) throw Win32("Assign private window station");
            IntPtr desktop = CreateDesktop(desktopName, IntPtr.Zero, IntPtr.Zero, 0, GenericAll, IntPtr.Zero);
            if (desktop == IntPtr.Zero) throw Win32("Create private desktop");
            if (!SetThreadDesktop(desktop)) throw Win32("Assign private desktop");
            EnsureIsolated();
            // Exit releases these process-owned handles. Do not switch back while OLE
            // or a clipboard-owning window can still be alive.
        }

        static void Publish(IntPtr owner, uint format, byte[] bytes)
        {
            EnsureIsolated();
            if (!OpenClipboard(owner)) throw Win32("Open private clipboard");
            try
            {
                if (!EmptyClipboard()) throw Win32("Empty private clipboard");
                IntPtr memory = GlobalAlloc(2 /* GMEM_MOVEABLE */, (UIntPtr)bytes.Length);
                if (memory == IntPtr.Zero) throw Win32("Allocate test data");
                try
                {
                    IntPtr buffer = GlobalLock(memory);
                    if (buffer == IntPtr.Zero) throw Win32("Lock test data");
                    try { Marshal.Copy(bytes, 0, buffer, bytes.Length); }
                    finally { GlobalUnlock(memory); }
                    if (SetClipboardData(format, memory) == IntPtr.Zero) throw Win32("Publish private clipboard data");
                    memory = IntPtr.Zero; // Clipboard owns the handle on success.
                }
                finally { if (memory != IntPtr.Zero) GlobalFree(memory); }
            }
            finally { if (!CloseClipboard()) throw Win32("Close private clipboard"); }
        }

        [STAThread]
        static int Main(string[] args)
        {
            try
            {
                try { CreateIsolatedDesktop(); }
                catch (Exception e)
                {
                    Console.WriteLine("SKIP private clipboard test. " + e.Message);
                    return Skip;
                }
                var owner = CreateWindowEx(0, "STATIC", "Clipboard test owner", 0, 0, 0, 0, 0,
                    IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
                if (owner == IntPtr.Zero)
                {
                    Console.WriteLine("SKIP private clipboard test. " + Win32("Create private owner window").Message);
                    return Skip;
                }
                var assembly = Assembly.LoadFrom(Path.GetFullPath(args[0]));
                const BindingFlags flags = BindingFlags.NonPublic | BindingFlags.Public | BindingFlags.Static;
                var reader = assembly.GetType("MoreMarkdown.ClipboardInput", true).GetMethod("Read", flags, null, new[] { typeof(uint) }, null);
                var paste = assembly.GetType("MoreMarkdown.Commands", true).GetMethod("PasteSelection", flags);
                if (reader == null || paste == null) throw new MissingMethodException("Rebuild the add-in before running this regression.");
                const string math = "$x^2$";
                Publish(owner, 13, Encoding.Unicode.GetBytes(math + "\0"));
                EnsureIsolated();
                string copied = (string)reader.Invoke(null, new object[] { GetClipboardSequenceNumber() });
                if (copied != math) throw new InvalidDataException("CF_UNICODETEXT did not round-trip.");
                XNamespace one = "http://schemas.microsoft.com/office/onenote/2013/onenote";
                var textRun = new XElement(one + "T", new XAttribute("selected", "all"), new XCData(""));
                var model = new XElement(one + "Page", new XElement(one + "Outline", new XElement(one + "OEChildren", new XElement(one + "OE", textRun))));
                paste.Invoke(null, new object[] { model, copied });
                if (!model.Descendants(one + "T").Any(t => t.Value.Contains("[if mathML]") && t.Value.Contains("<msup>")))
                    throw new InvalidDataException("Private clipboard text did not produce a native OneNote superscript.");
                EnsureIsolated();
                uint markdownFormat = RegisterClipboardFormat("text/markdown");
                if (markdownFormat == 0) throw Win32("Register private Markdown format");
                string md = "## M\u00e9rida\n\n$x^3$";
                Publish(owner, markdownFormat, Encoding.UTF8.GetBytes(md + "\0"));
                EnsureIsolated();
                copied = (string)reader.Invoke(null, new object[] { GetClipboardSequenceNumber() });
                if (copied != md) throw new InvalidDataException("UTF-8 text/markdown did not round-trip.");
                Console.WriteLine("PASS on an isolated, noninteractive Windows clipboard: CF_UNICODETEXT $x^2$, native superscript insertion into a synthetic page, and UTF-8 text/markdown.");
                return 0;
            }
            catch (Exception e)
            {
                Console.Error.WriteLine("FAIL private clipboard test: " + e.GetBaseException().Message);
                return 1;
            }
        }
    }
}
