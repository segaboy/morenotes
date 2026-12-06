using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.IO.MemoryMappedFiles;
using System.Threading;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;

namespace MoreMarkdown
{
    // The shim samples the editor once, while Office is still in the ribbon callback.
    // No OneNote automation object or clipboard payload crosses the process boundary.
    internal sealed class Invocation
    {
        internal readonly IntPtr Frame;
        internal readonly uint ClipboardSequence;
        private readonly uint processId;
        private readonly byte[] caption;
        private readonly GuiThreadInfo caret;

        [StructLayout(LayoutKind.Sequential)]
        private struct GuiThreadInfo
        {
            internal int Size, Flags;
            internal IntPtr Active, Focus, Capture, MenuOwner, MoveSize, Caret;
            internal int Left, Top, Right, Bottom;
        }
        [DllImport("user32.dll")] private static extern bool GetGUIThreadInfo(uint thread, ref GuiThreadInfo info);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetWindowText(IntPtr window, StringBuilder caption, int length);
        [DllImport("user32.dll")] private static extern uint GetClipboardSequenceNumber();
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr hwnd, uint flag);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);

        internal Invocation()
        {
            uint pid;
            Frame = EditorFrame(out pid);
            processId = pid;
            caption = Caption(Frame);
            caret = NativeCaret(Frame);
            ClipboardSequence = GetClipboardSequenceNumber();
        }

        // Empty snapshots are used only for a read-only probe or isolated process tests.
        internal Invocation(IntPtr frame, uint sequence)
        {
            Frame = frame;
            ClipboardSequence = sequence;
            caption = new byte[32];
        }

        private static byte[] Caption(IntPtr frame)
        {
            var text = new StringBuilder(1024);
            if (frame == IntPtr.Zero || GetWindowText(frame, text, text.Capacity) <= 0) return new byte[32];
            using (var hash = SHA256.Create()) return hash.ComputeHash(Encoding.UTF8.GetBytes(text.ToString()));
        }

        private static GuiThreadInfo NativeCaret(IntPtr frame)
        {
            var info = new GuiThreadInfo { Size = Marshal.SizeOf(typeof(GuiThreadInfo)) };
            uint pid;
            uint thread = GetWindowThreadProcessId(frame, out pid);
            if (thread != 0) GetGUIThreadInfo(thread, ref info);
            return info;
        }

        private static IntPtr EditorFrame(out uint pid)
        {
            pid = 0;
            IntPtr frame = GetAncestor(GetForegroundWindow(), 3);
            if (frame == IntPtr.Zero || GetWindowThreadProcessId(frame, out pid) == 0) return IntPtr.Zero;
            try
            {
                using (var process = Process.GetProcessById((int)pid))
                    return String.Equals(process.ProcessName, "ONENOTE", StringComparison.OrdinalIgnoreCase) ? frame : IntPtr.Zero;
            }
            catch (ArgumentException) { return IntPtr.Zero; }
            catch (Win32Exception) { return IntPtr.Zero; }
        }

        internal void Verify()
        {
            uint pid;
            if (Frame == IntPtr.Zero || EditorFrame(out pid) != Frame || pid != processId)
                throw new InvalidOperationException("Return to the OneNote window where you invoked the command and try again.");
            var current = NativeCaret(Frame);
            if ((Array.Exists(caption, b => b != 0) && !System.Linq.Enumerable.SequenceEqual(caption, Caption(Frame))) ||
                (caret.Caret != IntPtr.Zero && caret.Caret == current.Caret &&
                (caret.Left != current.Left || caret.Top != current.Top || caret.Right != current.Right || caret.Bottom != current.Bottom)))
                throw new InvalidOperationException("The OneNote page or caret changed before the selection was available. Try the command again.");
        }

        internal void Write(BinaryWriter writer)
        {
            writer.Write(Frame.ToInt64());
            writer.Write(ClipboardSequence);
            writer.Write(processId);
            writer.Write(caret.Caret.ToInt64());
            writer.Write(caret.Left); writer.Write(caret.Top); writer.Write(caret.Right); writer.Write(caret.Bottom);
            writer.Write(caption);
        }

        internal Invocation(BinaryReader reader)
        {
            Frame = new IntPtr(reader.ReadInt64());
            ClipboardSequence = reader.ReadUInt32();
            processId = reader.ReadUInt32();
            caret = new GuiThreadInfo { Caret = new IntPtr(reader.ReadInt64()), Left = reader.ReadInt32(),
                Top = reader.ReadInt32(), Right = reader.ReadInt32(), Bottom = reader.ReadInt32() };
            caption = reader.ReadBytes(32);
            if (caption.Length != 32) throw new EndOfStreamException();
        }
    }

    internal sealed class WorkerReceipt
    {
        internal int ProcessId;
        internal Guid Engine;
        internal long Frame;
        internal uint ClipboardSequence;
        internal byte ActionCode;
        internal bool PageTab;
    }

    internal static class CommandChannel
    {
        internal const string Production = "MoreMarkdown";
        private const int Magic = 0x31434D4D; // MMC1, a fixed-width protocol for the stable ribbon.
        private const int TimeoutMs = 1500;
        private static readonly string[] Actions = { "Probe", "Paste", "Copy", "Export", "EditMermaid" };

        internal static string TestModule(string id)
        {
            Guid parsed;
            if (!Guid.TryParseExact(id, "N", out parsed)) throw new ArgumentException("Expected a private test identifier.");
            return Production + ".Test." + parsed.ToString("N");
        }

        // Only fixed-size invocation data crosses this private, session-local mailbox.
        // The sender mutex serializes exchanges. The gate protects short memory copies
        // only, so the listener never waits for a sender that is waiting for its reply.
        internal sealed class Endpoint : IDisposable
        {
            private const int Slot = 16, Timestamp = 20, Ticket = 24, Packet = 40, Reply = 128;
            private const int Empty = 0, Posted = 1, Processing = 2, Answered = 3;
            private MemoryMappedFile map;
            private MemoryMappedViewAccessor view;
            private Mutex sender, gate;
            private EventWaitHandle posted, answered;
            private readonly Guid instance;
            private readonly bool server;

            internal Endpoint(string module, bool create)
            {
                server = create;
                if (module != Production && (!module.StartsWith(Production + ".Test.", StringComparison.Ordinal) ||
                    module != TestModule(module.Substring((Production + ".Test.").Length)))) throw new ArgumentException("Unknown module.");
                using (var identity = WindowsIdentity.GetCurrent())
                {
                    string prefix = @"Local\MoreNotes." + module + ".Commands.v1." + identity.User.Value;
                    try
                    {
                        if (create)
                        {
                            var ms = new MemoryMappedFileSecurity();
                            ms.AddAccessRule(new AccessRule<MemoryMappedFileRights>(identity.User, MemoryMappedFileRights.FullControl, AccessControlType.Allow));
                            var gs = new MutexSecurity();
                            gs.AddAccessRule(new MutexAccessRule(identity.User, MutexRights.FullControl, AccessControlType.Allow));
                            var es = new EventWaitHandleSecurity();
                            es.AddAccessRule(new EventWaitHandleAccessRule(identity.User, EventWaitHandleRights.FullControl, AccessControlType.Allow));
                            bool fresh;
                            map = MemoryMappedFile.CreateOrOpen(prefix, 256, MemoryMappedFileAccess.ReadWrite,
                                MemoryMappedFileOptions.None, ms, HandleInheritability.None);
                            gate = new Mutex(false, prefix + ".Gate", out fresh, gs);
                            sender = new Mutex(false, prefix + ".Sender", out fresh, gs);
                            posted = new EventWaitHandle(false, EventResetMode.AutoReset, prefix + ".Post", out fresh, es);
                            answered = new EventWaitHandle(false, EventResetMode.AutoReset, prefix + ".Answer", out fresh, es);
                        }
                        else
                        {
                            map = MemoryMappedFile.OpenExisting(prefix, MemoryMappedFileRights.ReadWrite);
                            gate = Mutex.OpenExisting(prefix + ".Gate", MutexRights.Synchronize | MutexRights.Modify);
                            sender = Mutex.OpenExisting(prefix + ".Sender", MutexRights.Synchronize | MutexRights.Modify);
                            posted = EventWaitHandle.OpenExisting(prefix + ".Post", EventWaitHandleRights.Modify | EventWaitHandleRights.Synchronize);
                            answered = EventWaitHandle.OpenExisting(prefix + ".Answer", EventWaitHandleRights.Modify | EventWaitHandleRights.Synchronize);
                        }
                        view = map.CreateViewAccessor(0, 256, MemoryMappedFileAccess.ReadWrite);
                        Enter(gate, Stopwatch.StartNew());
                        try
                        {
                            if (create)
                            {
                                instance = Guid.NewGuid();
                                view.WriteArray(0, instance.ToByteArray(), 0, 16);
                                view.Write(Slot, Empty);
                                posted.Reset(); answered.Reset();
                            }
                            else instance = ReadGuid(0);
                        }
                        finally { gate.ReleaseMutex(); }
                    }
                    catch { Dispose(); throw; }
                }
            }

            private Guid ReadGuid(int offset)
            {
                var bytes = new byte[16]; view.ReadArray(offset, bytes, 0, bytes.Length);
                return new Guid(bytes);
            }

            private static int Remaining(Stopwatch watch)
            {
                return Math.Max(0, TimeoutMs - (int)watch.ElapsedMilliseconds);
            }

            private static void Enter(Mutex mutex, Stopwatch watch)
            {
                try
                {
                    if (!mutex.WaitOne(Remaining(watch))) throw new IOException("The MoreMarkdown worker is busy.");
                }
                catch (AbandonedMutexException) { }
            }

            internal byte[] Request(byte[] packet)
            {
                var watch = Stopwatch.StartNew();
                Guid ticket = Guid.NewGuid();
                Enter(sender, watch);
                try
                {
                    Enter(gate, watch);
                    try
                    {
                        if (instance == Guid.Empty || ReadGuid(0) != instance) throw new IOException("MoreMarkdown restarted before receiving the command.");
                        int state = view.ReadInt32(Slot);
                        if (state == Posted || state == Processing) throw new IOException("The MoreMarkdown worker is still handling the previous request.");
                        answered.Reset();
                        view.WriteArray(Packet, packet, 0, packet.Length);
                        view.WriteArray(Ticket, ticket.ToByteArray(), 0, 16);
                        view.Write(Timestamp, Environment.TickCount);
                        view.Write(Slot, Posted);
                        posted.Set();
                    }
                    finally { gate.ReleaseMutex(); }
                    if (!answered.WaitOne(Remaining(watch))) throw new IOException("Could not confirm the MoreMarkdown worker received the command.");
                    Enter(gate, watch);
                    try
                    {
                        if (ReadGuid(0) != instance || ReadGuid(Ticket) != ticket || view.ReadInt32(Slot) != Answered)
                            throw new IOException("The MoreMarkdown worker receipt did not match this request.");
                        var bytes = new byte[39];
                        view.ReadArray(Reply, bytes, 0, bytes.Length);
                        view.Write(Slot, Empty);
                        return bytes;
                    }
                    finally { gate.ReleaseMutex(); }
                }
                finally { sender.ReleaseMutex(); }
            }

            internal bool WaitRequest(WaitHandle stop)
            {
                return WaitHandle.WaitAny(new WaitHandle[] { stop, posted }) == 1;
            }

            internal void Receive(Guid build, int pid, Func<string, bool, Invocation, bool> accept)
            {
                byte[] bytes = new byte[78];
                Guid ticket;
                bool expired;
                var watch = Stopwatch.StartNew();
                Enter(gate, watch);
                try
                {
                    if (ReadGuid(0) != instance || view.ReadInt32(Slot) != Posted) return;
                    expired = unchecked((uint)(Environment.TickCount - view.ReadInt32(Timestamp))) > TimeoutMs;
                    ticket = ReadGuid(Ticket);
                    view.ReadArray(Packet, bytes, 0, bytes.Length);
                    view.Write(Slot, Processing);
                }
                finally { gate.ReleaseMutex(); }
                byte[] response = Respond(bytes, build, pid, expired ? (a, p, i) => false : accept);
                Enter(gate, watch);
                try
                {
                    if (ReadGuid(0) != instance || ReadGuid(Ticket) != ticket) return;
                    view.WriteArray(Reply, response, 0, response.Length);
                    view.Write(Slot, Answered);
                    answered.Set();
                }
                finally { gate.ReleaseMutex(); }
            }

            public void Dispose()
            {
                if (server && view != null && instance != Guid.Empty)
                {
                    try
                    {
                        Enter(gate, Stopwatch.StartNew());
                        try { if (ReadGuid(0) == instance) { view.WriteArray(0, new byte[16], 0, 16); answered.Set(); } }
                        finally { gate.ReleaseMutex(); }
                    }
                    catch (IOException) { }
                }
                if (view != null) view.Dispose();
                if (map != null) map.Dispose();
                if (posted != null) posted.Dispose();
                if (answered != null) answered.Dispose();
                if (sender != null) sender.Dispose();
                if (gate != null) gate.Dispose();
            }
        }

        internal static void Send(string action, bool pageTab, Invocation click) { Exchange(Production, action, pageTab, click); }

        internal static WorkerReceipt Exchange(string module, string action, bool pageTab, Invocation click)
        {
            int code = Array.IndexOf(Actions, action);
            if (code < 0 || (pageTab && action != "Export")) throw new ArgumentException("Unknown MoreMarkdown command.");
            Endpoint endpoint;
            try { endpoint = new Endpoint(module, false); }
            catch (FileNotFoundException) { throw Unavailable(); }
            catch (WaitHandleCannotBeOpenedException) { throw Unavailable(); }
            using (endpoint)
            using (var stream = new MemoryStream())
            using (var writer = new BinaryWriter(stream))
            {
                writer.Write(Magic); writer.Write((byte)code); writer.Write(pageTab); click.Write(writer);
                using (var reader = new BinaryReader(new MemoryStream(endpoint.Request(stream.ToArray()))))
                {
                    if (reader.ReadInt32() != Magic) throw new IOException("Unrecognized MoreMarkdown worker receipt.");
                    byte result = reader.ReadByte();
                    var receipt = new WorkerReceipt { ProcessId = reader.ReadInt32(), Engine = new Guid(reader.ReadBytes(16)),
                        Frame = reader.ReadInt64(), ClipboardSequence = reader.ReadUInt32(), ActionCode = reader.ReadByte(),
                        PageTab = reader.ReadBoolean() };
                    if (receipt.Frame != click.Frame.ToInt64() || receipt.ClipboardSequence != click.ClipboardSequence ||
                        receipt.ActionCode != code || receipt.PageTab != pageTab || receipt.ProcessId <= 0 || receipt.Engine == Guid.Empty)
                        throw new IOException("The MoreMarkdown worker receipt did not match the request.");
                    if (result == 1) throw new IOException("MoreMarkdown closed or the request expired before delivery.");
                    if (result != 0) throw new IOException("The MoreMarkdown worker could not confirm the command.");
                    return receipt;
                }
            }
        }

        private static IOException Unavailable()
        {
            return new IOException("The MoreMarkdown worker is unavailable. Start MoreMarkdown from the tray.");
        }

        private static byte[] Respond(byte[] bytes, Guid engine, int pid, Func<string, bool, Invocation, bool> accept)
        {
            using (var reader = new BinaryReader(new MemoryStream(bytes)))
            using (var stream = new MemoryStream())
            using (var writer = new BinaryWriter(stream))
            {
                if (reader.ReadInt32() != Magic) return new byte[39];
                byte code = reader.ReadByte(), flags = reader.ReadByte();
                if (code >= Actions.Length || flags > 1 || (flags == 1 && Actions[code] != "Export")) return new byte[39];
                Invocation click;
                try { click = new Invocation(reader); }
                catch (OverflowException) { return new byte[39]; }
                byte result;
                try { result = accept(Actions[code], flags == 1, click) ? (byte)0 : (byte)1; }
                catch (Exception) { result = 2; }
                writer.Write(Magic); writer.Write(result); writer.Write(pid); writer.Write(engine.ToByteArray());
                writer.Write(click.Frame.ToInt64()); writer.Write(click.ClipboardSequence); writer.Write(code); writer.Write(flags);
                return stream.ToArray();
            }
        }
    }
}

