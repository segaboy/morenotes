# Run in 64-bit Windows PowerShell. The probe queries OneNote's desktop objects
# without navigating, editing a page, or requesting a new OneNote window.
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$pia = Join-Path $env:WINDIR 'assembly\GAC_MSIL\Microsoft.Office.Interop.OneNote\15.0.0.0__71e9bce111e9429c\Microsoft.Office.Interop.OneNote.dll'
Add-Type -ReferencedAssemblies $pia,System.Windows.Forms,System.Drawing -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using One = Microsoft.Office.Interop.OneNote;

public static class NativeFloatieHostProbe
{
    sealed class TestHost : AxHost
    {
        internal TestHost(Guid classId) : base(classId.ToString("B")) { }
    }

    static void TryHostingApplication()
    {
        // Force in-place activation on a real child window before displaying any UI.
        // Use the installed server's CLSID; the automation interface has a different IID.
        var server = Type.GetTypeFromProgID("OneNote.Application", true);
        using (var balloon = new Form { ShowInTaskbar = false, FormBorderStyle = FormBorderStyle.None })
        using (var host = new TestHost(server.GUID))
        {
            balloon.Controls.Add(host);
            var parent = balloon.Handle;
            try
            {
                var child = host.Handle;
                Console.WriteLine("ActiveX hosting created a child handle: {0}", child != IntPtr.Zero);
            }
            catch (Exception error)
            {
                var cause = error.GetBaseException();
                Console.WriteLine("ActiveX hosting: {0} (0x{1:X8}): {2}",
                    cause.GetType().Name, cause.HResult, cause.Message);
            }
        }
    }

    [DllImport("user32.dll")]
    static extern IntPtr GetAncestor(IntPtr window, uint flag);

    delegate bool EnumChildProc(IntPtr window, IntPtr parameter);
    [DllImport("user32.dll")]
    static extern bool EnumChildWindows(IntPtr parent, EnumChildProc visit, IntPtr parameter);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    static extern int GetClassName(IntPtr window, System.Text.StringBuilder name, int capacity);

    [DllImport("user32.dll")]
    static extern uint GetDpiForWindow(IntPtr window);

    [DllImport("oleacc.dll")]
    static extern int AccessibleObjectFromWindow(IntPtr window, uint objectId, ref Guid iid,
        [MarshalAs(UnmanagedType.Interface)] out object result);

    static void Query(string name, object target)
    {
        IntPtr unknown = Marshal.GetIUnknownForObject(target);
        try
        {
            foreach (var item in new Dictionary<string, Guid> {
                { "IUnknown (control)", new Guid("00000000-0000-0000-C000-000000000046") },
                { "IOleObject", new Guid("00000112-0000-0000-C000-000000000046") },
                { "IOleInPlaceObject", new Guid("00000113-0000-0000-C000-000000000046") },
                { "IOleDocument", new Guid("b722bcc5-4e68-101b-a2bc-00aa00404770") }
            })
            {
                Guid iid = item.Value;
                IntPtr pointer;
                int hr = Marshal.QueryInterface(unknown, ref iid, out pointer);
                if (pointer != IntPtr.Zero) Marshal.Release(pointer);
                Console.WriteLine("{0} / {1}: 0x{2:X8}", name, item.Key, hr);
            }
        }
        finally { Marshal.Release(unknown); }
    }

    public static void Run()
    {
        var app = new One.Application();
        try
        {
            Query("Application", app);
            var windows = app.Windows;
            try
            {
                uint count = windows.Count;
                Console.WriteLine("OneNote windows before: {0}", count);
                var initial = count == 0 ? null : windows.CurrentWindow;
                try
                {
                    string prior = initial == null ? null : initial.CurrentPageId;
                    TryHostingApplication();
                    if (initial != null)
                        Console.WriteLine("Active page preserved during activation attempt: {0}",
                            !String.IsNullOrEmpty(prior) && prior == initial.CurrentPageId);
                }
                finally { if (initial != null) Marshal.ReleaseComObject(initial); }
                for (uint i = 0; i < count; i++)
                {
                    var window = windows[i];
                    try
                    {
                        string page = window.CurrentPageId;
                        Query("Window", window);
                        IntPtr frame = GetAncestor(new IntPtr(unchecked((long)window.WindowHandle)), 2);
                        if (frame == IntPtr.Zero) throw new InvalidOperationException("OneNote frame unavailable.");
                        Console.WriteLine("Frame DPI: {0}", GetDpiForWindow(frame));
                        var canvases = new List<IntPtr>();
                        EnumChildWindows(frame, delegate(IntPtr child, IntPtr unused) {
                            var name = new System.Text.StringBuilder(256);
                            GetClassName(child, name, name.Capacity);
                            if (name.ToString() == "OneNote::DocumentCanvas") canvases.Add(child);
                            return true;
                        }, IntPtr.Zero);
                        Console.WriteLine("Native page canvases in frame: {0}", canvases.Count);
                        foreach (var canvas in canvases)
                        {
                            var dispatch = new Guid("00020400-0000-0000-C000-000000000046");
                            object model;
                            int hr = AccessibleObjectFromWindow(canvas, 0xFFFFFFF0, ref dispatch, out model);
                            Console.WriteLine("Canvas / OBJID_NATIVEOM (IDispatch): 0x{0:X8}", hr);
                            if (model != null)
                            {
                                try { Query("Canvas object model", model); }
                                finally { Marshal.ReleaseComObject(model); }
                            }
                        }
                        Console.WriteLine("Page selected and preserved: {0}",
                            !String.IsNullOrEmpty(page) && page == window.CurrentPageId);
                    }
                    finally { Marshal.ReleaseComObject(window); }
                }
                Console.WriteLine("OneNote windows after: {0}", windows.Count);
            }
            finally { Marshal.ReleaseComObject(windows); }
        }
        finally { Marshal.ReleaseComObject(app); }
    }
}
'@

$section = (Get-Item -LiteralPath 'Registry::HKEY_CLASSES_ROOT\.one').GetValue('')
$registration = Get-Item -LiteralPath "Registry::HKEY_CLASSES_ROOT\$section"
Write-Output "Section file class: $section"
Write-Output ("Section class registrations: " + ($registration.GetSubKeyNames() -join ', '))
[NativeFloatieHostProbe]::Run()
