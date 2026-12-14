using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using System.ComponentModel;
using One = Microsoft.Office.Interop.OneNote;

internal static class Program
{
    private const int WaitForEditor = 10;
    internal static System.Threading.EventWaitHandle InstalledStop;
    [STAThread]
    private static int Main(string[] args)
    {
#if !MORETABS_DEVELOPMENT
        if (args.Length == 0) args = new[] { "--installed" };
#endif
        bool testing = args.Length > 0 && (String.Equals(args[0], "selftest", StringComparison.OrdinalIgnoreCase) ||
            String.Equals(args[0], "sessiontest", StringComparison.OrdinalIgnoreCase) ||
            String.Equals(args[0], "consoletest", StringComparison.OrdinalIgnoreCase));
        try
        {
            if (testing)
            {
                // A WinForms callback failure must fail the unattended test, even inside a nested menu loop.
                Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
                Application.ThreadException += delegate(object sender, System.Threading.ThreadExceptionEventArgs error) {
                    Console.Error.WriteLine(error.Exception);
                    Environment.Exit(1);
                };
            }
            bool installed = args.Length == 1 && args[0] == "--installed";
            if (args.Length > 0 && args[0] == "--editor-session") return InstalledEditor.RunWorker(args);
            bool first = true;
            using (var owner = installed ? new System.Threading.Mutex(false, @"Local\MoreNotes.MoreTabs.Running", out first) : null)
            using (InstalledStop = installed ? new System.Threading.EventWaitHandle(false, System.Threading.EventResetMode.ManualReset, @"Local\MoreNotes.MoreTabs.Stop") : null)
            {
                if (!first) return 0;
                if (installed) return InstalledEditor.Run(InstalledStop);
                if (args.Length == 1 && String.Equals(args[0], "run", StringComparison.OrdinalIgnoreCase))
                {
                    using (var console = new ConsoleCloseRequest())
                    using (var stop = new System.Threading.EventWaitHandle(false, System.Threading.EventResetMode.ManualReset))
                        return InstalledEditor.Run(stop, console);
                }
                return RunLoop(args);
            }
        }
        catch (Exception ex)
        {
            if (testing) { Console.Error.WriteLine(ex); return 1; }
            var native = ex as Win32Exception;
            if (native != null) Console.Error.WriteLine("Win32 error {0}: {1}", native.NativeErrorCode, native.Message);
            else Console.Error.WriteLine("{0}: {1} (0x{2:X8})", ex.GetType().Name, ex.Message, ex.HResult);
            return 1;
        }
    }

    internal static int RunLoop(string[] args, int hostPid = 0)
    {
        bool reconnect = false;
        IntPtr previousFrame = IntPtr.Zero;
        string previousTab = null;
        int retry = 50;
        for (;;)
        {
            if (InstalledStop != null && InstalledStop.WaitOne(0)) return 0;
            int result;
            try { result = RunOnce(args, reconnect, ref previousFrame, ref previousTab, hostPid); }
            catch (Win32Exception e)
            {
                if (hostPid == 0 || e.NativeErrorCode != 1400) throw;
                result = WaitForEditor; // The native window disappeared during discovery or attachment.
            }
            if (result != WaitForEditor) return result;
            if (!reconnect) Console.WriteLine("Waiting for a compatible OneNote editor. Ctrl+C stops MoreTabs.");
            reconnect = true;
            if (InstalledStop == null) System.Threading.Thread.Sleep(retry);
            else if (InstalledStop.WaitOne(retry)) return 0;
            retry = Math.Min(500, retry * 2);
        }
    }

    private static int RunOnce(string[] args, bool reconnect, ref IntPtr previousFrame, ref string previousTab, int hostPid)
    {
        string mode = args.Length > 0 ? args[0].ToLowerInvariant() : "measure";
        if (mode == "recoverytest" && args.Length == 2) return EditorRecoveryTests.Wait(Guid.Parse(args[1]));
        if (mode == "selftest")
        {
            if (args.Length > 1) PrototypeTests.CheckNativePageMenu(args[1]);
            PrototypeTests.ControlledWindow();
            SavedSessionTests.Run();
            return 0;
        }
        if (mode == "sessiontest" && args.Length == 3) { SavedSessionTests.ProcessPhase(Guid.Parse(args[1]), args[2]); return 0; }
        if (mode == "consoletest" && args.Length <= 2)
        {
            if (args.Length == 1) ConsoleCloseTests.Run();
            else ConsoleCloseTests.RunWorker(Guid.Parse(args[1]));
            return 0;
        }
        if (mode == "com")
        {
            var app = new One.Application();
            var window = app.Windows.CurrentWindow;
            Console.WriteLine("OneNote COM window and page readable: " + (window != null && !String.IsNullOrEmpty(window.CurrentPageId)));
            return 0;
        }
        if (mode != "measure" && mode != "placement" && mode != "run" && mode != "verify" && mode != "handson" && mode != "bind")
            throw new ArgumentException("Use Measure, Placement, Com, Bind, Run, Verify, HandsOn or SelfTest.");
        // A reconnect may replace the document or ribbon, never the assigned frame.
        IntPtr frame = args.Length == 2 ? new IntPtr(long.Parse(args[1])) : IntPtr.Zero;
        if (mode == "run" && frame != IntPtr.Zero && !NativeLayout.IsWindow(frame)) return 0;
        var layouts = NativeLayout.Discover(mode != "run", hostPid, frame);
        if (layouts.Count == 0) return WaitForEditor;
        if (mode == "run")
        {
            // Verify the actual HWNDs just before binding. A ready editor need
            // not pay a startup delay for another editor that is still loading.
            if (InstalledStop != null && InstalledStop.WaitOne(0)) return 0;
            layouts.RemoveAll(candidate => !candidate.ReadyForAutomation);
            if (layouts.Count != 1) return WaitForEditor;
        }
        foreach (var candidate in layouts)
        {
            NativeLayout.MatchDpi(candidate.Frame);
            Console.WriteLine("Frame {0}, DPI {1}; ribbon {2}; {3} {4}; document {5}", candidate.Frame,
                candidate.Dpi, candidate.RibbonBounds, candidate.VerticalTabs ? "vertical page editor" : "horizontal navigation",
                candidate.LandmarkBounds, candidate.DocumentBounds);
            if (mode == "measure")
            {
                Console.WriteLine("Bottom strip horizontal bounds for this ribbon: {0}", candidate.RibbonFaceBounds);
                var chrome = candidate.Appearance();
                Console.WriteLine("Strip appearance: {0}, center #{1:X6}, bookmark icon inset {2}px ({3}).",
                    chrome.HighContrast ? "Windows high contrast" : !chrome.Measured ? "Office fallback" :
                    chrome.Backdrop == null ? "sampled solid navigation background" : "sampled navigation gradient",
                    chrome.Surface.ToArgb() & 0xffffff, chrome.Inset, chrome.InsetMeasured ? "measured" : "default");
                if (!chrome.SectionBand.IsEmpty)
                    Console.WriteLine("Native navigation section band: #{0:X6}.", chrome.SectionBand.ToArgb() & 0xffffff);
                try
                {
                    candidate.CheckHitTargets(IntPtr.Zero, Rectangle.Empty);
                    Console.WriteLine("Native hit test matched the ribbon and {0} at left, center and right.",
                        candidate.VerticalTabs ? "page editor" : "navigation row");
                }
                catch (InvalidOperationException error) { Console.WriteLine(error.Message); }
            }
        }
        if (mode == "measure") return 0;
        if (frame != IntPtr.Zero && !layouts.Exists(candidate => candidate.Frame == frame))
        {
            if (reconnect) return WaitForEditor;
            throw new InvalidOperationException("Requested frame " + frame + " was not among the measured frames above.");
        }
        NotebookPages source = null;
        string fixtureDirectory = mode == "verify" || mode == "handson" ?
            Path.Combine(Path.GetTempPath(), "MoreTabs-" + Guid.NewGuid().ToString("N")) : null;
        if (mode != "placement")
        {
            try { source = NotebookPages.Bind(layouts, frame, fixtureDirectory == null ? null : Path.Combine(fixtureDirectory, "MoreTabs B", "Test.one")); }
            catch (System.Runtime.InteropServices.COMException error)
            {
                if (reconnect || (mode == "run" && (hostPid != 0 || EditorBusy(error) || ServerClosed(error)))) return WaitForEditor;
                throw;
            }
            catch (InvalidOperationException) { if (mode == "run" && (hostPid != 0 || frame != IntPtr.Zero || layouts.Count == 1)) return WaitForEditor; throw; }
        }
        using (source)
        {
            try { return RunBound(mode, source, layouts, frame, fixtureDirectory, ref previousFrame, ref previousTab); }
            catch (System.Runtime.InteropServices.COMException error)
            {
                if (mode == "run" && ServerClosed(error)) return WaitForEditor;
                throw;
            }
        }
    }

    private static int RunBound(string mode, NotebookPages source, System.Collections.Generic.List<NativeLayout> layouts,
        IntPtr frame, string fixtureDirectory, ref IntPtr previousFrame, ref string previousTab)
    {
        if (source != null)
        {
            frame = source.Frame;
            if (frame == IntPtr.Zero)
            {
                if (mode == "run") return WaitForEditor;
                throw new InvalidOperationException("The bound COM window closed.");
            }
        }
        if (frame != IntPtr.Zero) layouts = layouts.FindAll(candidate => candidate.Frame == frame);
        if (layouts.Count != 1) throw new InvalidOperationException("Expected one candidate row. Select a frame with exactly one measured row using -WindowHandle.");
        NativeLayout.MatchDpi(layouts[0].Frame);
        Console.WriteLine("Selected measured frame {0}.", layouts[0].Frame);
        if (mode == "bind") return 0;
        bool firstAttachment;
        using (var owner = new System.Threading.Mutex(false, @"Local\MoreTabs.Layout." + layouts[0].Frame.ToInt64(), out firstAttachment))
        using (var consoleClose = mode == "run" ? new ConsoleCloseRequest() : null)
        using (var layout = layouts[0])
        {
            if (!firstAttachment)
            {
                if (mode != "run") throw new InvalidOperationException("MoreTabs is already attached to this OneNote window.");
                Console.WriteLine("MoreTabs is already attached to this OneNote window.");
                return InstalledStop == null ? 0 : WaitForEditor;
            }
            var initial = layout.DocumentBounds;
            Exception failure = null;
            Action<Exception> stop = delegate(Exception e) { failure = e; Application.ExitThread(); };
            bool closeRequested = false;
            Action close = delegate { closeRequested = true; Application.ExitThread(); };
            if (mode == "run") SessionStore.PrepareNavigation(layout);
            var store = mode == "run" ? SessionStore.ForUser() : null;
            using (var strip = new PageStrip(layout.Frame, source, close, stop, store))
            {
                if (consoleClose != null && consoleClose.Requested) return 0;
                layout.ShowCaptions = strip.WantsCaptionRow;
                layout.ExtraCaptionHeight = strip.ExtraFloatieHeight;
                Rectangle slot = layout.Reserve(mode == "run");
                if (slot.IsEmpty)
                {
                    // Keep the COM binding during a temporary layout change. Only rebind when the window is replaced.
                    string reported = null;
                    while (slot.IsEmpty && layout.Alive)
                    {
                        if (!layout.FrameVisible && mode == "run") return WaitForEditor;
                        if (reported != layout.WaitReason)
                        {
                            reported = layout.WaitReason;
                            Console.WriteLine("Waiting for the editor: " + reported);
                        }
                        layout.ReleaseForDialog();
                        if (consoleClose != null && consoleClose.Requested) return 0;
                        if (InstalledStop != null)
                        {
                            if (InstalledStop.WaitOne(100)) return 0;
                        }
                        else System.Threading.Thread.Sleep(100);
                        if (!NativeLayout.IsIconic(layout.Frame)) slot = layout.Reserve(true);
                    }
                    if (slot.IsEmpty) return WaitForEditor;
                }
                if (consoleClose != null && consoleClose.Requested) return 0;
                strip.Attach(slot, layout);
                layout.CheckHitTargets(strip.Host.Handle, slot);
                Console.WriteLine("Child strip {0}; document now starts at {1}", slot, layout.DocumentBounds.Top);
                if (mode == "placement" || mode == "verify" || mode == "handson")
                {
                    strip.Host.Enabled = false;
                    // Observe without repositioning. Reapplying the reservation here would
                    // hide a OneNote layout pass which took the space back from the strip.
                    for (int i = 0; i < 12; i++)
                    {
                        Application.DoEvents();
                        System.Threading.Thread.Sleep(100);
                        if (!layout.StillReserved(slot) || NativeLayout.Bounds(strip.Host.Handle, layout.Frame) != layout.RowBounds)
                            throw new InvalidOperationException("The host reclaimed or moved the strip during the idle placement test.");
                    }
                    strip.Host.Enabled = true;
                    layout.CheckHitTargets(strip.Host.Handle, slot);
                    Console.WriteLine("PASS reserved row survived the idle placement test with all three rows reachable.");
                    if (mode == "placement")
                    {
                        strip.MoveButton.PerformClick();
                        Application.DoEvents();
                        if (!strip.AtBottom) throw new InvalidOperationException("The move to the bottom was declined.");
                        Rectangle bottom = strip.Host.StripBounds;
                        for (int i = 0; i < 12; i++)
                        {
                            Application.DoEvents();
                            System.Threading.Thread.Sleep(100);
                            if (!layout.StillReserved(bottom)) throw new InvalidOperationException("The host reclaimed the bottom row.");
                        }
                        layout.CheckHitTargets(strip.Host.Handle, bottom);
                        strip.MoveButton.PerformClick();
                        Application.DoEvents();
                        if (strip.AtBottom || strip.Host.Bounds != slot || !layout.StillReserved(slot))
                            throw new InvalidOperationException("The up arrow did not restore the top row.");
                        Console.WriteLine("PASS bottom row {0} aligned to the ribbon and return to the original top slot.", bottom);
                    }
                }
                if (mode == "verify" || mode == "handson")
                {
                    PrototypeTests.DisposableNotebooks(source, strip, layout, slot, mode == "handson", fixtureDirectory);
                }
                else if (mode == "run")
                {
                    if (consoleClose.Requested) return 0;
                    // Paint saved controls before asking OneNote for the opening page's metadata.
                    strip.Host.Refresh();
                    strip.RestoreOrSeed(previousFrame == frame ? previousTab : null);
                    if (consoleClose.Requested) return 0;
                    strip.ConnectNativePageMenu(source.App);
                    previousFrame = frame;
                    Console.WriteLine("Tabs restored. Click + to pick a page or create a Quick Note.");
                    bool detached = RunInteractive(layout, strip, null, consoleClose);
                    if (closeRequested && InstalledStop != null) return InstalledEditor.ExitAll;
                    if (consoleClose.Requested) return 0;
                    previousTab = strip.ActiveTabKey;
                    if (!closeRequested && failure == null && detached) return WaitForEditor;
                }
                if (failure != null) throw failure;
            }
            layout.Dispose();
            if (mode == "placement" && layout.DocumentBounds != initial)
                throw new InvalidOperationException("The final document bounds differ from the original measurement.");
            Console.WriteLine("Prototype closed and reserved row released.");
        }
        return 0;
    }

    internal static bool RunInteractive(NativeLayout layout, PageStrip strip, Action<Rectangle> observe,
        ConsoleCloseRequest consoleClose = null)
    {
        int cancel = 0;
        bool detached = false;
        Exception failure = null;
        ConsoleCancelEventHandler cancelHandler = delegate(object sender, ConsoleCancelEventArgs e)
        {
            e.Cancel = true;
            System.Threading.Interlocked.Exchange(ref cancel, 1);
        };
        const int idleInterval = 250, resizeInterval = 16, resizeQuietPeriod = 80;
        Size lastSize = layout.ClientBounds.Size;
        DateTime? commitResize = null;
        DateTime? retryEditorUntil = null;
        DateTime nextPageRead = DateTime.MinValue;
        using (var timer = new Timer { Interval = idleInterval })
        using (var activity = new NativeEditorActivity(layout, strip.MarkPageMenuGesture, delegate { timer.Interval = resizeInterval; }, strip.GuardEmptyPageFocus, strip.TabSectionMenu))
        {
            timer.Tick += delegate
            {
                try
                {
                    if (System.Threading.Volatile.Read(ref cancel) != 0 || (consoleClose != null && consoleClose.Requested))
                    {
                        Application.ExitThread();
                        return;
                    }
                    // OneNote can hide its final frame long before its background shutdown finishes.
                    // Drop the strip and automation references instead of polling a departing editor.
                    if (observe == null && !layout.FrameVisible)
                    {
                        detached = true;
                        Application.ExitThread();
                        return;
                    }
                    if (NativeLayout.IsIconic(layout.Frame))
                    {
                        strip.UpdateFocusShortcut();
                        return;
                    }
                    Rectangle fileRow, fileSlot;
                    if (!layout.Alive)
                    {
                        // File can replace an editor child before opening its owned Options dialog.
                        // Keep the dock on the same frame until an editor is ready for reattachment.
                        if (layout.HoldFileRow(out fileRow, out fileSlot, paneOnly: layout.FrameEnabled))
                        {
                            strip.ShowReadOnlyRow(fileRow, fileSlot);
                            return;
                        }
                        if (observe != null) throw new InvalidOperationException("OneNote closed or replaced the measured layout during the test.");
                        detached = true;
                        Application.ExitThread(); return;
                    }
                    if ((!layout.FrameEnabled || layout.HasFilePane) && layout.HoldFileRow(out fileRow, out fileSlot, paneOnly: layout.FrameEnabled))
                    {
                        strip.ShowReadOnlyRow(fileRow, fileSlot);
                        return;
                    }
                    Size clientSize = layout.ClientBounds.Size;
                    bool resizing = activity.TrackingResize(clientSize);
                    timer.Interval = resizing ? resizeInterval : idleInterval;
                    if (resizing && layout.HasReservation && layout.FrameEnabled)
                    {
                        if (clientSize != lastSize)
                        {
                            lastSize = clientSize;
                            commitResize = DateTime.UtcNow.AddMilliseconds(resizeQuietPeriod);
                            Rectangle preview = layout.PreviewResize(clientSize);
                            if (!preview.IsEmpty) strip.FollowResize(preview, layout, preview: true);
                        }
                        else if (commitResize.HasValue && DateTime.UtcNow >= commitResize.Value)
                        {
                            // The user paused with the border held. Give OneNote a single
                            // reservation for this size; it owns all intermediate page layouts.
                            commitResize = null;
                            Rectangle slotAtRest = layout.Reserve(true, resizing: true);
                            if (!slotAtRest.IsEmpty) strip.FollowResize(slotAtRest, layout);
                        }
                        return;
                    }
                    lastSize = clientSize;
                    commitResize = null;
                    // OneNote COM reads share the animation's UI thread and can take longer than the entire hold.
                    if ((strip.DraggingGroup || activity.Pending) && layout.FrameEnabled && strip.Host.Enabled && layout.StillReserved(strip.Host.StripBounds)) return;
                    Rectangle slot = layout.Reserve(true);
                    bool partialLayout = false;
                    if (slot.IsEmpty && layout.HidingSectionTabs && layout.FrameEnabled && layout.HasReservation &&
                        strip.Host.Enabled && strip.Host.Visible)
                    {
                        // Office updates the ribbon and document in separate messages.
                        // Keep a verified dock and its clips through a partial layout pass.
                        DateTime now = DateTime.UtcNow;
                        if (!retryEditorUntil.HasValue) retryEditorUntil = now.AddMilliseconds(200);
                        partialLayout = now < retryEditorUntil.Value;
                    }
                    else retryEditorUntil = null;
                    // A visible Backstage pane takes precedence immediately. Once a
                    // transition settles, the saved read-only row also covers the
                    // interval between the native navigation disappearing and File opening.
                    if (slot.IsEmpty && layout.HoldFileRow(out fileRow, out fileSlot, paneOnly: partialLayout))
                    {
                        strip.ShowReadOnlyRow(fileRow, fileSlot);
                        return;
                    }
                    if (partialLayout)
                    {
                        timer.Interval = 40;
                        return;
                    }
                    if (slot.IsEmpty && layout.AtBottom)
                    {
                        // A newly opened frame pane can take the bottom edge.
                        slot = layout.Reserve(true, false);
                        if (!slot.IsEmpty)
                        {
                            strip.Attach(slot, layout);
                            strip.ExplainTopPlacement();
                        }
                    }
                    if (slot.IsEmpty)
                    {
                        if (strip.Visible)
                        {
                            strip.PauseForDialog();
                            layout.ReleaseForDialog();
                            Console.WriteLine("Editor unavailable. Waiting for the page view to return.");
                        }
                        return;
                    }
                    layout.ReleaseFilePane();
                    strip.Attach(slot, layout);
                    strip.UpdateFocusShortcut();
                    // The layout event hook can also wake this timer for native pane resets.
                    // Keep those fast repairs from issuing additional synchronous OneNote reads.
                    if (!strip.DraggingGroup && DateTime.UtcNow >= nextPageRead)
                    {
                        nextPageRead = DateTime.UtcNow.AddMilliseconds(idleInterval - resizeInterval);
                        if (!strip.ProcessMenuRequest()) strip.RefreshActive();
                    }
                    if (observe != null) observe(slot);
                }
                catch (Exception e)
                {
                    // OneNote can briefly reject automation while entering or leaving a modal dialog.
                    if (EditorBusy(e)) return;
                    if (observe == null && (!layout.Alive || ServerClosed(e))) detached = true;
                    else failure = e;
                    Application.ExitThread();
                }
            };
            strip.UpdateFocusShortcut();
            timer.Start();
            // The production console handler already owns Ctrl+C and Ctrl+Break.
            // Registering/unregistering another handler during CTRL_CLOSE_EVENT
            // can wait on Windows' console dispatch while it waits for cleanup.
            if (consoleClose == null) Console.CancelKeyPress += cancelHandler;
            try { Application.Run(); }
            finally { if (consoleClose == null) Console.CancelKeyPress -= cancelHandler; }
        }
        if (failure != null) throw failure;
        return cancel == 0 && (detached || !layout.Alive);
    }
    internal static bool EditorBusy(Exception error)
    {
        return error.HResult == unchecked((int)0x80010001) || error.HResult == unchecked((int)0x8001010A);
    }
    private static bool ServerClosed(Exception error)
    {
        return error.HResult == unchecked((int)0x80010108) || error.HResult == unchecked((int)0x800706BA) ||
            error.HResult == unchecked((int)0x800401FD);
    }
}
