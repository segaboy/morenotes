using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Windows.Forms;
using System.Xml.Linq;
using Microsoft.Win32;

internal static class FeedTests
{
    private static void Require(bool ok, string message)
    {
        if (!ok) throw new InvalidDataException(message);
        Console.WriteLine("PASS " + message);
    }

    private static void Reject(Action test, string message)
    {
        try { test(); }
        catch (IOException) { Console.WriteLine("PASS " + message); return; }
        catch (InvalidDataException) { Console.WriteLine("PASS " + message); return; }
        catch (CryptographicException) { Console.WriteLine("PASS " + message); return; }
        throw new Exception("Expected rejection: " + message);
    }

    [STAThread]
    private static int Main(string[] args)
    {
        // Setup reads HKCU at construction. Run these read-only checks against a
        // known unrelated subtree so a developer's saved preferences are never read.
        using (var fixture = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion"))
        {
            IntPtr currentUser = new IntPtr(unchecked((int)0x80000001));
            int error = RegOverridePredefKey(currentUser, fixture.Handle.DangerousGetHandle());
            if (error != 0) throw new System.ComponentModel.Win32Exception(error);
            try { return Verify(args); }
            finally { RegOverridePredefKey(currentUser, IntPtr.Zero); }
        }
    }

    [DllImport("advapi32.dll")]
    private static extern int RegOverridePredefKey(IntPtr predefined, IntPtr replacement);

    private static int Verify(string[] args)
    {
        string source = args[0], key = File.ReadAllText(args[1]).Trim(), test = args[2];
        Release last = null;
        foreach (string c in new[] { "Stable", "Dev" })
        {
            var r = Release.Read(source, c, key);
            string staged = r.Stage(source, Path.Combine(test, c, "staged"));
            var exe = Assembly.Load(File.ReadAllBytes(staged));
            if (r.Tabs >= new Version(0, 2, 14))
            {
                var policy = exe.GetType("Setup", true).GetMethod("ShouldStartAfterInstall", BindingFlags.Static | BindingFlags.NonPublic);
                Func<bool, bool, bool> start = (installed, running) => (bool)policy.Invoke(null, new object[] { installed, running });
                Require(start(false, false) && start(true, true) && !start(true, false),
                    c + " setup starts new modules, resumes a running strip and preserves an explicit exit");
            }
            if (r.Tabs >= new Version(0, 2, 12))
            {
                var probe = exe.GetType("MenuPayload", true).GetMethod("InUse", BindingFlags.Static | BindingFlags.NonPublic);
                string packageDir = Directory.CreateDirectory(Path.Combine(test, c, "legacy")).FullName;
                string dll = Path.Combine(packageDir, "MoreTabs.PageMenu." + Guid.NewGuid().ToString("N") + ".dll");
                File.WriteAllBytes(dll, new byte[0]);
                object[] launcher = { Path.Combine(packageDir, "MoreTabs.exe") };
                using (File.OpenRead(dll))
                    Require((bool)probe.Invoke(null, launcher), c + " setup detects a loaded legacy menu before running MSI");
                Require(!(bool)probe.Invoke(null, launcher), c + " setup recognizes a normal menu release without retrying MSI");
                string cache = Directory.CreateDirectory(Path.Combine(test, c, "PageMenu", new string('a', 64))).FullName;
                string active = Path.Combine(cache, Path.GetFileName(dll));
                File.Copy(dll, active);
                using (File.OpenRead(active))
                    Require(!(bool)probe.Invoke(null, launcher), c + " update proceeds while the previous Office menu is loaded from its runtime copy");
            }
            using (var setup = (Form)Activator.CreateInstance(exe.GetType("Setup", true),
                BindingFlags.Instance | BindingFlags.NonPublic, null, new object[] { false }, null))
            {
                var controls = setup.Controls.OfType<TableLayoutPanel>().Single().Controls;
                Require(setup.AcceptButton != null && controls.OfType<TextBox>().Single().Text.Length > 0 &&
                    controls.OfType<ComboBox>().Single().Items.Cast<string>().SequenceEqual(new[] { "Stable", "Dev" }),
                    c + " setup opens with a configured feed, install button and both release channels");
            }
            XElement meta;
            using (var stream = exe.GetManifestResourceStream("build.xml")) meta = XElement.Load(stream);
            Require(r.Tray.ToString() == (string)meta.Attribute("tray") && r.Tabs.ToString() == (string)meta.Attribute("tabs"), c + " signed versions match setup");
            using (var input = File.OpenRead(Path.Combine(source, c, "MoreNotesSetup.exe")))
                Require(Release.Hash(input) == r.Digest, c + " first-install path matches the signed installer");
            foreach (string id in Release.Modules)
            {
                using (var input = exe.GetManifestResourceStream(id + ".msi"))
                using (var output = File.Create(Path.Combine(test, c, id + ".msi"))) input.CopyTo(output);
            }
            if (last != null) Require(last.Tray < r.Tray || last.Tabs < r.Tabs, "Dev offers an update to the Stable baseline");
            last = r;
        }
        var dev = last;
        string manifest = Path.Combine(test, "Dev", "release.xml");
        string actual = Path.Combine(source, "Dev", "release.xml");
        File.Copy(actual, manifest);
        using (var wrong = Release.Rsa()) Reject(() => Release.Read(test, "Dev", wrong.ToXmlString(false)), "untrusted publisher rejected");
        var xml = XElement.Load(actual);
        xml.SetAttributeValue("tray", "240.240.240");
        xml.Save(manifest);
        Reject(() => Release.Read(test, "Dev", key), "changed signed metadata rejected");
        File.Copy(actual, Path.Combine(test, "Stable", "release.xml"));
        Reject(() => Release.Read(test, "Stable", key), "channel substitution rejected");
        Reject(() => Release.Read(Path.Combine(test, "offline"), "Dev", key), "offline feed reported");
        string storage = Directory.CreateDirectory(Path.Combine(test, "builds", dev.Folder)).FullName;
        string package = Path.Combine(storage, "MoreNotesSetup.exe");
        File.Copy(Path.Combine(source, "builds", dev.Folder, "MoreNotesSetup.exe"), package);
        using (var f = File.Open(package, FileMode.Open, FileAccess.ReadWrite)) { int b = f.ReadByte(); f.Position = 0; f.WriteByte((byte)(b ^ 1)); }
        string failed = Path.Combine(test, "invalid-cache");
        Reject(() => dev.Stage(test, failed), "altered executable rejected");
        Require(!File.Exists(Path.Combine(failed, "MoreNotesSetup.exe")), "invalid cache discarded");
        return 0;
    }
}

