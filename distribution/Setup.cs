using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;

internal sealed class Setup : Form
{
    private readonly bool update;
    private readonly XElement build = XElement.Parse(Release.Resource("build.xml"));
    private readonly TextBox feed = new TextBox { Dock = DockStyle.Fill };
    private readonly ComboBox channel = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
    private readonly Button install = new Button { Text = "Install", AutoSize = true };
    private readonly Label status = new Label { AutoSize = true, MaximumSize = new Size(520, 0) };
    private bool working;
    private bool waitingForMenu;
    private bool needsRestart;
    private readonly string logs = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MoreNotes", "Installer", "Logs");

    internal Setup(bool isUpdate)
    {
        update = isUpdate;
        Text = isUpdate ? "MoreNotes Update" : "MoreNotes Setup";
        Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = SystemFonts.MessageBoxFont;
        StartPosition = FormStartPosition.CenterScreen;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = MinimizeBox = false;
        var grid = new TableLayoutPanel { ColumnCount = 1, Padding = new Padding(18), AutoSize = true, Dock = DockStyle.Fill };
        Controls.Add(grid);
        Add(grid, new Label { Text = "MoreNotes for OneNote", AutoSize = true, Font = new Font(Font.FontFamily, 16) });
        Add(grid, new Label { Text = "MoreTabs " + Target("MoreTabs") + "     •     MoreNotes Tray " + Target("MoreNotes.Tray"), AutoSize = true });
        Add(grid, new Label { Text = "Update share", AutoSize = true, Margin = new Padding(3, 14, 3, 2) });
        feed.Width = 480;
        feed.Text = Release.Setting("Feed", (string)build.Attribute("feed"));
        Add(grid, feed);
        Add(grid, new Label { Text = "Release channel", AutoSize = true });
        channel.Items.AddRange(new object[] { "Stable", "Dev" });
        string origin = new DirectoryInfo(Path.GetDirectoryName(Application.ExecutablePath)).Name;
        string defaultChannel = origin == "Dev" || origin == "Stable" ? origin : (string)build.Attribute("channel");
        channel.SelectedItem = Release.Setting("Channel", defaultChannel);
        if (channel.SelectedIndex < 0) channel.SelectedIndex = 0;
        Add(grid, channel);
        if (update) { feed.ReadOnly = true; channel.Enabled = false; }
        status.Text = isUpdate ? "Updating installed modules for this Windows account." : "Installs for this Windows account. Requires 64-bit desktop OneNote for MoreTabs.";
        Add(grid, status);
        Add(grid, install);
        AcceptButton = install;
        install.Click += async delegate { if (completed) Close(); else await Install(); };
        if (isUpdate) Shown += async delegate { await Install(); };
        FormClosing += delegate(object sender, FormClosingEventArgs e) { if (working && !waitingForMenu) e.Cancel = true; };
    }

    private static void Add(TableLayoutPanel grid, Control control)
    {
        grid.Controls.Add(control, 0, grid.RowCount++);
    }

    private Version Target(string id)
    {
        return Release.ParseVersion((string)build.Attribute(id == "MoreTabs" ? "tabs" : "tray"));
    }

    private async Task Install()
    {
        if (working || completed) return;
        string root = feed.Text.Trim();
        if (String.IsNullOrEmpty(root) || !Path.IsPathRooted(root) || (!root.StartsWith(@"\\") && !System.Text.RegularExpressions.Regex.IsMatch(root, @"^[A-Za-z]:[\\/]")))
        { MessageBox.Show(this, "Enter a full update folder or UNC share path.", Text); return; }
        var changes = new List<string>();
        var downgrades = new List<string>();
        foreach (string id in Release.Modules)
        {
            Version current = Release.Installed(id);
            if ((update && current == null) || current == Target(id)) continue;
            changes.Add(id);
            if (current != null && current > Target(id)) downgrades.Add(id + "   " + current + " → " + Target(id));
        }
        if (downgrades.Count != 0 && MessageBox.Show(this, "Install these older versions?\n\n" + String.Join("\n", downgrades),
            "Confirm downgrade", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
        { if (update) Close(); return; }
        working = true;
        feed.Enabled = channel.Enabled = install.Enabled = false;
        var resume = new List<string>();
        try
        {
            if (changes.Contains("MoreTabs"))
            {
                var launcher = Release.InstalledLauncher("MoreTabs");
                while (launcher != null && MenuPayload.InUse(launcher.FileName))
                {
                    waitingForMenu = true;
                    status.Text = "OneNote is using the previous MoreTabs page menu. Setup will continue after you close OneNote normally. You can also close Setup and update later.";
                    await Task.Delay(1000);
                    if (IsDisposed || Disposing) return;
                }
                waitingForMenu = false;
            }
            foreach (string id in changes)
            {
                if (ShouldStartAfterInstall(Release.Installed(id) != null, ModuleControl.IsRunning(id))) resume.Add(id);
                status.Text = "Installing " + id + " " + Target(id) + "…";
                await Task.Run(() => InstallModule(id, downgrades.Count > 0));
            }
            if (!update) { Release.Save("Feed", root); Release.Save("Channel", (string)channel.SelectedItem); }
            status.Text = needsRestart ? "Installed. Restart Windows when convenient to finish replacing files." : "MoreNotes is ready. Click its notification-area icon to check for updates.";
            install.Text = "Close";
            install.Enabled = true;
            completed = true;
        }
        catch (Exception e)
        {
            status.Text = e.Message;
            feed.Enabled = channel.Enabled = !update;
            install.Enabled = true;
            install.Text = "Retry";
        }
        finally
        {
            working = false;
            waitingForMenu = false;
            foreach (string id in resume)
            {
                try { Release.StartInstalled(id); }
                catch (System.ComponentModel.Win32Exception e) { status.Text += "\n" + id + ": " + e.Message; }
            }
        }
    }

    private bool completed;
    internal static bool ShouldStartAfterInstall(bool installed, bool running) { return !installed || running; }
    private void InstallModule(string id, bool allowDowngrade)
    {
        Directory.CreateDirectory(logs);
        string work = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "MoreNotes-" + Guid.NewGuid().ToString("N"))).FullName;
        string msi = Path.Combine(work, id + ".msi");
        string log = Path.Combine(logs, id + "-" + DateTime.Now.ToString("yyyyMMdd-HHmmss-fff") + ".log");
        try
        {
            using (var input = Assembly.GetExecutingAssembly().GetManifestResourceStream(id + ".msi"))
            using (var output = File.Create(msi)) input.CopyTo(output);
            string args = "/i \"" + msi + "\" /qn /norestart MSIRESTARTMANAGERCONTROL=Disable MORENOTES_NOSTART=1 /L*v \"" + log + "\"";
            if (allowDowngrade) args += " MORENOTES_ALLOW_DOWNGRADE=1";
            using (var p = Process.Start(new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "msiexec.exe"), args) { UseShellExecute = false }))
            {
                p.WaitForExit();
                if (p.ExitCode == 3010) needsRestart = true;
                else if (p.ExitCode != 0) throw new IOException(id + " installation returned " + p.ExitCode +
                    ". See the installer log for details.\nLog: " + log);
            }
        }
        finally { if (File.Exists(msi)) File.Delete(msi); Directory.Delete(work); }
    }

    [STAThread]
    private static void Main(string[] args)
    {
        bool first;
        using (var owner = new Mutex(false, @"Local\MoreNotes.Setup.Running", out first))
        {
            if (!first) { MessageBox.Show("Another MoreNotes setup is open.", "MoreNotes"); return; }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new Setup(args.Length == 1 && args[0] == "--update"));
        }
    }
}

