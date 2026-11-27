using System;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Win32;

internal static class PageMenuSetup
{
    private static readonly Type Menu = typeof(NativePageMenu);
    private static readonly string Id = Menu.GUID.ToString("B"), ProgId = Marshal.GenerateProgIdForType(Menu);
    private static readonly string ClassKey = @"Software\Classes\CLSID\" + Id, AppKey = @"Software\Classes\AppID\" + Id;
    private static readonly string ProgKey = @"Software\Classes\" + ProgId, OfficeKey = @"Software\Microsoft\Office\OneNote\AddIns\" + ProgId;
    private static readonly string CodeBase = new Uri(Menu.Assembly.Location).AbsoluteUri;

    private static void SetValues(RegistryKey user, string path, params object[] pairs)
    {
        using (var key = user.CreateSubKey(path))
            for (int i = 0; i < pairs.Length; i += 2) key.SetValue((string)pairs[i], pairs[i + 1]);
    }
    private static string RegisteredClass(RegistryKey user)
    {
        using (var link = user.OpenSubKey(ProgKey + @"\CLSID"))
        {
            Guid clsid;
            return link != null && Guid.TryParse(link.GetValue("") as string, out clsid) ? clsid.ToString("B") : null;
        }
    }
    private static void RemoveClass(RegistryKey user, string id)
    {
        if (id == null) return;
        string cls = @"Software\Classes\CLSID\" + id;
        using (var owner = user.OpenSubKey(cls + @"\ProgID"))
            if (owner == null || !Object.Equals(owner.GetValue(""), ProgId)) return;
        using (var registration = user.OpenSubKey(cls))
            if (String.Equals(registration.GetValue("AppID") as string, id, StringComparison.OrdinalIgnoreCase))
                user.DeleteSubKeyTree(@"Software\Classes\AppID\" + id, false);
        user.DeleteSubKeyTree(cls, false);
    }
    private static void Register(RegistryKey user)
    {
        string previous = RegisteredClass(user);
        bool replacing = previous != null && previous != Id;
        SetValues(user, AppKey, "DllSurrogate", "");
        SetValues(user, ClassKey, "", Menu.FullName, "AppID", Id);
        SetValues(user, ClassKey + @"\ProgID", "", ProgId);
        SetValues(user, ClassKey + @"\InprocServer32", "", "mscoree.dll", "ThreadingModel", "Both",
            "Class", Menu.FullName, "Assembly", Menu.Assembly.FullName, "RuntimeVersion", Menu.Assembly.ImageRuntimeVersion, "CodeBase", CodeBase);
        SetValues(user, ProgKey + @"\CLSID", "", Id);
        using (var office = user.CreateSubKey(OfficeKey))
        {
            office.SetValue("FriendlyName", "MoreTabs page menu");
            office.SetValue("Description", "Open a OneNote page in a new MoreTabs tab or pin it.");
            office.SetValue("CommandLineSafe", 0);
            office.SetValue("MoreTabsRibbonSignal", NativePageMenu.RibbonSignal);
            object load = office.GetValue("LoadBehavior");
            if (load == null || (replacing && Object.Equals(load, 2))) office.SetValue("LoadBehavior", 3);
        }
        if (replacing) RemoveClass(user, previous);
    }
    private static int Status(RegistryKey user)
    {
        using (var prog = user.OpenSubKey(ProgKey + @"\CLSID"))
        using (var cls = user.OpenSubKey(ClassKey))
        using (var legacy = user.OpenSubKey(ClassKey + @"\LocalServer32"))
        using (var server = user.OpenSubKey(ClassKey + @"\InprocServer32"))
        using (var office = user.OpenSubKey(OfficeKey))
        using (var app = user.OpenSubKey(AppKey))
        {
            if (prog == null || cls == null || server == null || office == null || app == null || legacy != null ||
                !Object.Equals(prog.GetValue(""), Id) || !Object.Equals(cls.GetValue("AppID"), Id) ||
                !Object.Equals(server.GetValue("CodeBase"), CodeBase) || !Object.Equals(server.GetValue("Assembly"), Menu.Assembly.FullName) ||
                !Object.Equals(office.GetValue("MoreTabsRibbonSignal"), NativePageMenu.RibbonSignal) ||
                !Object.Equals(app.GetValue("DllSurrogate"), ""))
            {
                Console.WriteLine("The current MoreTabs page-menu DLL is not registered for this user."); return 1;
            }
            object load = office.GetValue("LoadBehavior");
            Console.WriteLine("OneNote page menu LoadBehavior = {0}.", load);
            if (!Object.Equals(load, 2) && !Object.Equals(load, 3))
            {
                Console.WriteLine("Check MoreTabs page menu in OneNote File > Options > Add-ins > Manage COM Add-ins > Go.");
                return 1;
            }
            try
            {
                using (EventWaitHandle.OpenExisting(NativePageMenu.RibbonSignal, System.Security.AccessControl.EventWaitHandleRights.Synchronize))
                    Console.WriteLine("OneNote initialized this build's ribbon customization.");
            }
            catch (WaitHandleCannotBeOpenedException)
            {
                Console.WriteLine("Registered. Start MoreTabs to connect the menu and check this build's ribbon initialization.");
            }
            catch (UnauthorizedAccessException)
            {
                Console.WriteLine("Registered. This process cannot verify OneNote's ribbon initialization.");
            }
            return 0;
        }
    }
    private static int Main(string[] args)
    {
        try
        {
            using (var gate = new Mutex(false, @"Local\MoreNotes.MoreTabs.PageMenu.Setup"))
            using (var user = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            {
                if (args.Length != 1) return 2;
                bool acquired;
                try { acquired = gate.WaitOne(TimeSpan.FromSeconds(15)); }
                catch (AbandonedMutexException) { acquired = true; }
                if (!acquired) { Console.Error.WriteLine("Another MoreTabs page-menu setup is still running."); return 1; }
                try
                {
                    if (args[0] == "--unregister")
                    {
                        string current = RegisteredClass(user);
                        user.DeleteSubKeyTree(OfficeKey, false);
                        user.DeleteSubKeyTree(ProgKey, false);
                        RemoveClass(user, current);
                        return 0;
                    }
                    if (args[0] == "--register") Register(user);
                    else if (args[0] != "--status") return 2;
                    return Status(user);
                }
                finally { gate.ReleaseMutex(); }
            }
        }
        catch (UnauthorizedAccessException e) { Console.Error.WriteLine(e.Message); return 1; }
        catch (System.Security.SecurityException e) { Console.Error.WriteLine(e.Message); return 1; }
        catch (System.IO.IOException e) { Console.Error.WriteLine(e.Message); return 1; }
    }
}
