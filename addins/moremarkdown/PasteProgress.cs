using System;
using System.IO;
using System.IO.MemoryMappedFiles;
using System.Threading;

namespace MoreMarkdown
{
    // One transient record per loaded build. The map stores numeric stages, never
    // clipboard text, exception messages, page IDs or notebook contents.
    internal sealed class PasteProgress : IDisposable
    {
        private static readonly string[] Phases = {
            "unknown", "received", "queued", "worker-started", "activating-onenote", "selecting-page",
            "checking-window", "reading-revision", "reading-selection", "reading-clipboard", "converting",
            "no-selection", "checking-target", "writing-page", "write-returned", "busy", "disconnected",
            "checking-write", "paragraph-confirmed", "paragraph-unchanged", "readback-inconclusive", "checking-foreground"
        };
        private readonly string name;
        private readonly object sync = new object();
        private MemoryMappedFile map;
        private Mutex mutex;
        private bool closed;

        internal PasteProgress(Guid build) { name = Name(build); }
        private static string Name(Guid build) { return @"Local\MoreNotes.MoreMarkdown.Progress." + build.ToString("N"); }

        internal long Begin()
        {
            long click = BitConverter.ToInt64(Guid.NewGuid().ToByteArray(), 0);
            Write(click, "received", null, true);
            return click;
        }

        internal void Step(long click, string phase) { Write(click, phase, null, false); }
        internal void Fail(long click, Exception error) { Write(click, null, error.HResult, false); }

        private static bool Enter(Mutex gate)
        {
            try { return gate.WaitOne(30); }
            catch (AbandonedMutexException) { return true; }
        }

        private void Write(long click, string phase, int? error, bool start)
        {
            lock (sync)
            {
                if (closed) return;
                try
                {
                    if (mutex == null) mutex = new Mutex(false, name + ".Lock");
                    if (!Enter(mutex)) return;
                    try
                    {
                        if (map == null) map = MemoryMappedFile.CreateOrOpen(name, 32);
                        using (var view = map.CreateViewAccessor())
                        {
                            if (!start && view.ReadInt64(0) != click) return; // A later click superseded this one.
                            if (start) view.Write(0, click);
                            if (phase != null) view.Write(8, Math.Max(0, Array.IndexOf(Phases, phase)));
                            view.Write(12, error.HasValue ? 1 : 0);
                            view.Write(16, error.GetValueOrDefault());
                        }
                    }
                    finally { mutex.ReleaseMutex(); }
                }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
                catch (WaitHandleCannotBeOpenedException) { }
            }
        }

        internal static string Read(Guid build)
        {
            string name = Name(build);
            try
            {
                using (var gate = Mutex.OpenExisting(name + ".Lock"))
                using (var map = MemoryMappedFile.OpenExisting(name, MemoryMappedFileRights.Read))
                {
                    if (!Enter(gate)) return null;
                    try
                    {
                        using (var view = map.CreateViewAccessor(0, 32, MemoryMappedFileAccess.Read))
                        {
                            int phase = view.ReadInt32(8);
                            if (phase < 0 || phase >= Phases.Length || view.ReadInt64(0) == 0) return null;
                            string result = "phase=" + Phases[phase];
                            if (view.ReadInt32(12) != 0)
                                result += " result=failed hresult=0x" + view.ReadInt32(16).ToString("X8");
                            return result;
                        }
                    }
                    finally { gate.ReleaseMutex(); }
                }
            }
            catch (IOException) { return null; }
            catch (UnauthorizedAccessException) { return null; }
            catch (WaitHandleCannotBeOpenedException) { return null; }
        }

        public void Dispose()
        {
            lock (sync)
            {
                closed = true;
                if (map != null) map.Dispose();
                if (mutex != null) mutex.Dispose();
                map = null;
                mutex = null;
            }
        }
    }
}
