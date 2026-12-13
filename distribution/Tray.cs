using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Win32;

internal sealed class Tray : ApplicationContext
{
    private readonly NotifyIcon icon;
    private readonly ContextMenuStrip menu = new ContextMenuStrip();
    private readonly ToolStripMenuItem check = new ToolStripMenuItem("Check for updates…");
    private readonly ToolStripMenuItem channels = new ToolStripMenuItem("Release channel");
    private readonly ToolStripMenuItem info = new ToolStripMenuItem();
    private readonly ToolStripMenuItem startOrReload = new ToolStripMenuItem();
    private readonly ToolStripMenuItem exitTabs = new ToolStripMenuItem("Exit MoreTabs");
    private readonly ToolStripMenuItem startMarkdown = new ToolStripMenuItem();
    private readonly ToolStripMenuItem exitMarkdown = new ToolStripMenuItem("Exit MoreMarkdown");
    private readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer { Interval = 250 };
    private bool working;
    private bool changingModule;
    private string Channel { get { return Release.Setting("Channel", "Stable"); } }

    private Tray(EventWaitHandle stop)
    {
        info.Enabled = false;
        menu.Items.Add(info);
        menu.Items.Add(startOrReload);
        menu.Items.Add(exitTabs);
        startOrReload.Click += async delegate { await ChangeModule("MoreTabs", (ModuleCommand)startOrReload.Tag); };
        exitTabs.Click += async delegate { await ChangeModule("MoreTabs", ModuleCommand.Exit); };
        menu.Items.Add(startMarkdown);
        menu.Items.Add(exitMarkdown);
        startMarkdown.Click += async delegate { await ChangeModule("MoreMarkdown", (ModuleCommand)startMarkdown.Tag); };
        exitMarkdown.Click += async delegate { await ChangeModule("MoreMarkdown", ModuleCommand.Exit); };
        menu.Items.Add(new ToolStripSeparator());
        menu.Items.Add(channels);
        foreach (string name in new[] { "Stable", "Dev" })
        {
            string value = name;
            channels.DropDownItems.Add(value, null, delegate { Release.Save("Channel", value); });
        }
        menu.Items.Add(check);
        check.Click += async delegate { await Check(); };
        menu.Items.Add(new ToolStripSeparator());
        var uninstall = new ToolStripMenuItem("Uninstall");
        var removeTabs = uninstall.DropDownItems.Add("MoreTabs…", null, delegate { Uninstall("MoreTabs"); });
        uninstall.DropDownItems.Add("MoreNotes Tray…", null, delegate { Uninstall("MoreNotes.Tray"); });
        menu.Items.Add(uninstall);
        var exitTray = menu.Items.Add("Exit MoreNotes Tray", null, delegate { ExitThread(); });
        menu.Opening += delegate {
            var tabs = Release.Installed("MoreTabs");
            bool available = !working && !changingModule && !ModuleControl.IsRunning("Setup");
            uninstall.Enabled = available;
            removeTabs.Enabled = tabs != null;
            SetModuleControls("MoreTabs", true, tabs != null, available, ModuleControl.IsRunning("MoreTabs"), startOrReload, exitTabs);
            bool markdown = MarkdownLauncher(Release.Installed, Release.InstalledLauncher) != null;
            SetModuleControls("MoreMarkdown", markdown, markdown, available,
                markdown && ModuleControl.IsRunning("MoreMarkdown"), startMarkdown, exitMarkdown);
            exitTray.Enabled = !changingModule;
            channels.Enabled = check.Enabled = !working && !changingModule;
            info.Text = "MoreNotes Tray " + Release.Installed("MoreNotes.Tray") + "   ·   MoreTabs " +
                (tabs == null ? "uninstalled" : tabs.ToString());
            foreach (ToolStripMenuItem item in channels.DropDownItems) item.Checked = item.Text == Channel;
        };
        icon = new NotifyIcon { Text = "MoreNotes", Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath),
            ContextMenuStrip = menu, Visible = true };
        icon.MouseClick += delegate(object sender, MouseEventArgs e) {
            if (e.Button == MouseButtons.Left) menu.Show(Cursor.Position);
        };
        timer.Tick += delegate { if (stop.WaitOne(0)) ExitThread(); };
        timer.Start();
        Task.Run((Action)CleanOldInstallers);
    }

    private static void Uninstall(string module)
    {
        try
        {
            using (var key = Registry.CurrentUser.OpenSubKey(@"Software\MoreNotes\Modules\" + module))
            {
                Guid product;
                if (key == null || !Guid.TryParse(key.GetValue("ProductCode") as string, out product) || product == Guid.Empty)
                    throw new InvalidDataException("Windows Installer registration is missing. Open Installed apps to check the installation.");
                // Windows Installer provides the confirmation dialog and can stop this tray itself.
                var start = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "msiexec.exe"),
                    "/x " + product.ToString("B") + " /norestart") { UseShellExecute = false };
                using (Process.Start(start)) { }
            }
        }
        catch (Exception ex) { MessageBox.Show(ex.Message, "Uninstall " + module, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
    }

    private static string CacheRoot()
    {
        return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MoreNotes", "Updates", "Cache");
    }

    internal static ProcessStartInfo MarkdownLauncher(Func<string, Version> installed, Func<string, ProcessStartInfo> launcher)
    {
        try
        {
            if (installed("MoreMarkdown") == null) return null;
            var app = launcher("MoreMarkdown");
            return app != null && Path.IsPathRooted(app.FileName) &&
                String.Equals(Path.GetFileName(app.FileName), "MoreMarkdown.Worker.exe", StringComparison.OrdinalIgnoreCase) ? app : null;
        }
        catch (InvalidDataException) { return null; }
        catch (InvalidCastException) { return null; }
        catch (ArgumentException) { return null; }
        catch (IOException) { return null; }
        catch (UnauthorizedAccessException) { return null; }
        catch (System.Security.SecurityException) { return null; }
    }

    internal static void SetModuleControls(string module, bool visible, bool installed, bool available, bool running,
        ToolStripMenuItem start, ToolStripMenuItem exit)
    {
        start.Available = exit.Available = visible;
        start.Text = (running ? "Reload " : "Start ") + module;
        start.Tag = running ? ModuleCommand.Reload : ModuleCommand.Start;
        start.Enabled = visible && available && installed;
        exit.Enabled = visible && available && running;
    }

    private async Task ChangeModule(string module, ModuleCommand command)
    {
        if (working || changingModule) return;
        changingModule = true;
        try
        {
            if (ModuleControl.IsRunning("Setup"))
                throw new InvalidOperationException("Close MoreNotes Setup before controlling " + module + ".");
            await Task.Run(() => {
                ProcessStartInfo launch = null;
                if (module == "MoreMarkdown")
                {
                    launch = MarkdownLauncher(Release.Installed, Release.InstalledLauncher);
                    if (launch == null) throw new InvalidOperationException("The MoreMarkdown worker is no longer installed.");
                }
                else if (command != ModuleCommand.Exit) launch = Release.InstalledLauncher(module);
                ModuleControl.Apply(module, command, command == ModuleCommand.Exit ? null : launch);
            });
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, module, MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally { changingModule = false; }
    }

    private static void CleanOldInstallers()
    {
        string cache = CacheRoot();
        try
        {
            if (!Directory.Exists(cache)) return;
            foreach (var folder in new DirectoryInfo(cache).GetDirectories())
            {
                Guid id;
                if (!Guid.TryParseExact(folder.Name, "N", out id) || (folder.Attributes & FileAttributes.ReparsePoint) != 0 ||
                    folder.LastWriteTimeUtc > DateTime.UtcNow.AddDays(-2)) continue;
                try
                {
                    File.Delete(Path.Combine(folder.FullName, "MoreNotesSetup.exe"));
                    folder.Delete(false);
                }
                catch (IOException) { }
            }
        }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }

    private async Task Check()
    {
        if (working || changingModule) return;
        working = true;
        channels.Enabled = check.Enabled = false;
        check.Text = "Checking for updates…";
        try
        {
            string channel = Channel, feed = Release.Setting("Feed", "");
            if (String.IsNullOrEmpty(feed)) { MessageBox.Show("Run MoreNotesSetup.exe to configure your update share.", "MoreNotes"); return; }
            var r = await Task.Run(() => Release.Read(feed, channel, Release.Resource("publisher.xml")));
            Version tray = Release.Installed("MoreNotes.Tray"), tabs = Release.Installed("MoreTabs");
            if ((tray == null || tray == r.Tray) && (tabs == null || tabs == r.Tabs))
            { MessageBox.Show("Your installed modules are current on " + channel + ".", "MoreNotes"); return; }
            string changes = Changes("MoreNotes Tray", tray, r.Tray) + Changes("MoreTabs", tabs, r.Tabs);
            if (MessageBox.Show("Install the " + channel + " release?\n\n" + changes, "MoreNotes updates",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            check.Text = "Verifying installer…";
            string cache = Path.Combine(CacheRoot(), Guid.NewGuid().ToString("N"));
            string exe = await Task.Run(() => r.Stage(feed, cache));
            // Keep the verified file closed to writers until Windows maps the executable.
            using (var held = new FileStream(exe, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                if (Release.Hash(held) != r.Digest) throw new InvalidDataException("The staged installer has changed.");
                Process.Start(new ProcessStartInfo(exe, "--update") { UseShellExecute = false });
            }
        }
        catch (Exception ex) { MessageBox.Show("Could not update from " + Channel + ".\n\n" + ex.Message, "MoreNotes updates", MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        finally { working = false; channels.Enabled = check.Enabled = true; check.Text = "Check for updates…"; }
    }

    private static string Changes(string name, Version old, Version next)
    {
        return old == null || old == next ? "" : name + "    " + old + " → " + next + "\n";
    }

    protected override void ExitThreadCore()
    {
        timer.Stop();
        icon.Visible = false;
        icon.Dispose();
        menu.Dispose();
        timer.Dispose();
        base.ExitThreadCore();
    }

    [STAThread]
    private static void Main()
    {
        bool first;
        using (var owner = new Mutex(false, @"Local\MoreNotes.MoreNotes.Tray.Running", out first))
        using (var stop = new EventWaitHandle(false, EventResetMode.ManualReset, @"Local\MoreNotes.MoreNotes.Tray.Stop"))
        {
            if (!first) return;
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new Tray(stop));
        }
    }
}

