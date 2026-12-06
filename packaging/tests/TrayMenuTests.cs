using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

// Pass the extracted MoreNotes.Tray.exe. Load its menu logic without creating
// the Tray application, showing an icon, starting workers, or accessing HKCU.
internal static class TrayMenuTests
{
    private delegate ProcessStartInfo Discover(Func<string, Version> installed, Func<string, ProcessStartInfo> launcher);
    private delegate void Update(string module, bool visible, bool installed, bool available, bool running,
        ToolStripMenuItem start, ToolStripMenuItem exit);

    private static void Check(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }

    private static void TestDiscovery(Discover discover, string directory)
    {
        string worker = Path.Combine(directory, "MoreMarkdown.Worker.exe");
        Func<string, Version> installed = module => {
            Check(module == "MoreMarkdown", "Version discovery queried the wrong module.");
            return new Version(0, 1, 0);
        };
        Func<string, ProcessStartInfo> launcher = module => {
            Check(module == "MoreMarkdown", "Launcher discovery queried the wrong module.");
            return File.Exists(worker) ? new ProcessStartInfo(worker) : null;
        };
        Check(discover(module => null, module => { throw new Exception("Uninstalled module queried its executable."); }) == null, "Missing version was accepted.");
        Check(discover(installed, launcher) == null, "Missing executable was accepted.");
        File.WriteAllBytes(worker, new byte[0]); // Discovery fixture only; never executed.
        Check(discover(installed, launcher).FileName == worker, "Registered worker did not appear.");
        Check(discover(module => { throw new InvalidDataException("bad version"); }, launcher) == null, "Invalid version broke discovery.");
        Check(discover(module => { throw new InvalidCastException("wrong registry type"); }, launcher) == null, "Malformed registry value broke discovery.");
        Check(discover(installed, module => { throw new UnauthorizedAccessException(); }) == null, "Unreadable registration broke discovery.");
        Check(discover(installed, module => new ProcessStartInfo("MoreMarkdown.Worker.exe")) == null, "Relative worker path was accepted.");
        Check(discover(installed, module => new ProcessStartInfo(Path.Combine(directory, "MoreTabs.exe"))) == null, "Wrong worker was accepted.");
    }

    private static void TestState(Update update)
    {
        using (var tabs = new ToolStripMenuItem())
        using (var exitTabs = new ToolStripMenuItem("Exit MoreTabs"))
        using (var markdown = new ToolStripMenuItem())
        using (var exitMarkdown = new ToolStripMenuItem("Exit MoreMarkdown"))
        {
            update("MoreTabs", true, true, true, true, tabs, exitTabs);
            update("MoreMarkdown", true, true, true, false, markdown, exitMarkdown);
            Check(tabs.Available && tabs.Enabled && tabs.Text == "Reload MoreTabs" && tabs.Tag.ToString() == "Reload" && exitTabs.Enabled,
                "Running MoreTabs acquired the stopped Markdown state.");
            Check(markdown.Available && markdown.Enabled && markdown.Text == "Start MoreMarkdown" &&
                markdown.Tag.ToString() == "Start" && exitMarkdown.Available && !exitMarkdown.Enabled, "Stopped Markdown has incorrect controls.");

            update("MoreTabs", true, true, true, false, tabs, exitTabs);
            update("MoreMarkdown", true, true, true, true, markdown, exitMarkdown);
            Check(tabs.Text == "Start MoreTabs" && !exitTabs.Enabled && markdown.Text == "Reload MoreMarkdown" &&
                markdown.Tag.ToString() == "Reload" && exitMarkdown.Enabled, "Running states were coupled.");

            update("MoreMarkdown", true, true, false, true, markdown, exitMarkdown);
            Check(markdown.Available && exitMarkdown.Available && !markdown.Enabled && !exitMarkdown.Enabled, "Setup did not disable both Markdown commands.");
            update("MoreMarkdown", false, false, true, false, markdown, exitMarkdown);
            Check(!markdown.Available && !exitMarkdown.Available && !markdown.Enabled && !exitMarkdown.Enabled, "Unregistered Markdown commands remain available.");
            Check(tabs.Available && tabs.Enabled && tabs.Text == "Start MoreTabs" && exitTabs.Text == "Exit MoreTabs", "Hiding Markdown changed MoreTabs controls.");
            update("MoreTabs", true, false, true, false, tabs, exitTabs);
            Check(tabs.Available && !tabs.Enabled && exitTabs.Available && !exitTabs.Enabled, "Uninstalled MoreTabs changed its original visibility.");
        }
    }

    [STAThread]
    private static int Main(string[] args)
    {
        if (args.Length != 1) { Console.Error.WriteLine("Usage: TrayMenuTests.exe <extracted MoreNotes.Tray.exe>"); return 2; }
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))).FullName;
        try
        {
            var tray = Assembly.LoadFrom(args[0]).GetType("Tray", true);
            const BindingFlags flags = BindingFlags.NonPublic | BindingFlags.Static;
            TestDiscovery((Discover)Delegate.CreateDelegate(typeof(Discover), tray.GetMethod("MarkdownLauncher", flags)), directory);
            TestState((Update)Delegate.CreateDelegate(typeof(Update), tray.GetMethod("SetModuleControls", flags)));
            Console.WriteLine("PASS tray module discovery, malformed registrations, independent menu states, and setup exclusion.");
            return 0;
        }
        catch (Exception e) { Console.Error.WriteLine(e); return 1; }
        finally
        {
            File.Delete(Path.Combine(directory, "MoreMarkdown.Worker.exe"));
            Directory.Delete(directory);
        }
    }
}
