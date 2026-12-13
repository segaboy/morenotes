using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

internal sealed class BetaUninstaller : Form
{
    private const string Title = "Uninstall MoreTabs Beta";
    private const string TabsFamily = "{8EFD5DDA-56B8-5174-B4B0-98F482FF3CE2}";
    private const string TrayFamily = "{D3AE9F9D-D4A6-5703-AD67-3B98F82C3EC3}";
    private const int UserUnmanaged = 2;
    private readonly CheckBox tabs = new CheckBox { Text = "MoreTabs Private Beta", AutoSize = true };
    private readonly CheckBox tray = new CheckBox { Text = "MoreNotes Tray", AutoSize = true };
    private readonly Button remove = new Button { Text = "Uninstall", AutoSize = true };
    private readonly Button cancel = new Button { Text = "Cancel", AutoSize = true, DialogResult = DialogResult.Cancel };
    private readonly Guid? tabsCode, trayCode;
    private bool busy;

    [DllImport("msi.dll", CharSet = CharSet.Unicode)]
    private static extern int MsiEnumRelatedProducts(string upgradeCode, int reserved, int index, StringBuilder product);
    [DllImport("msi.dll", CharSet = CharSet.Unicode)]
    private static extern int MsiGetProductInfoEx(string product, string sid, int context, string property,
        StringBuilder value, ref int length);

    internal static Guid? FindInstalled(string family, string productName)
    {
        var code = new StringBuilder(39);
        for (int index = 0; ; index++)
        {
            int error = MsiEnumRelatedProducts(family, 0, index, code);
            if (error == 259) return null; // ERROR_NO_MORE_ITEMS
            if (error != 0) throw new Win32Exception(error);
            int length = 256;
            var name = new StringBuilder(length);
            error = MsiGetProductInfoEx(code.ToString(), null, UserUnmanaged, "InstalledProductName", name, ref length);
            if (error == 1605 || error == 1608) continue; // Different install context or advertised only.
            if (error != 0) throw new Win32Exception(error);
            // Stable and Dev use the same upgrade family. An old USB kit must leave them alone.
            if (name.ToString() == productName) return new Guid(code.ToString());
        }
    }

    internal BetaUninstaller(Guid? tabsCode, Guid? trayCode)
    {
        this.tabsCode = tabsCode;
        this.trayCode = trayCode;
        Text = Title;
        Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
        Font = SystemFonts.MessageBoxFont;
        AutoScaleMode = AutoScaleMode.Dpi;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MinimizeBox = MaximizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        var panel = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, Padding = new Padding(16) };
        Controls.Add(panel);
        panel.Controls.Add(new Label { AutoSize = true, Text = "Choose what to remove from this Windows account." });
        tabs.Visible = tabs.Checked = tabsCode.HasValue;
        tray.Visible = trayCode.HasValue;
        tray.Checked = !tabsCode.HasValue && trayCode.HasValue;
        panel.Controls.Add(tabs);
        panel.Controls.Add(tray);
        panel.Controls.Add(new Label { AutoSize = true, Margin = new Padding(3, 8, 3, 12),
            Text = "Your OneNote notebooks and saved MoreTabs settings are kept." });
        var buttons = new FlowLayoutPanel { AutoSize = true, Anchor = AnchorStyles.Right, WrapContents = false };
        buttons.Controls.Add(remove);
        buttons.Controls.Add(cancel);
        panel.Controls.Add(buttons);
        tabs.CheckedChanged += delegate { remove.Enabled = tabs.Checked || tray.Checked; };
        tray.CheckedChanged += delegate { remove.Enabled = tabs.Checked || tray.Checked; };
        remove.Click += async delegate { await RemoveSelected(); };
        cancel.Click += delegate { Close(); };
        CancelButton = cancel;
        ActiveControl = cancel;
        FormClosing += delegate(object sender, FormClosingEventArgs e) { if (busy) e.Cancel = true; };
    }

    private static Process StartRemoval(Guid product, bool last)
    {
        return Process.Start(new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "msiexec.exe"),
            "/x " + product.ToString("B") + (last ? " /qb+" : " /qb") + " /norestart") { UseShellExecute = false });
    }

    private async Task RemoveSelected()
    {
        if (busy || (!tabs.Checked && !tray.Checked)) return;
        busy = true;
        tabs.Enabled = tray.Enabled = remove.Enabled = cancel.Enabled = false;
        try
        {
            if (tabs.Checked && tray.Checked)
            {
                using (var first = StartRemoval(trayCode.Value, false))
                {
                    await Task.Run((Action)first.WaitForExit);
                    int code = first.ExitCode;
                    if (code == 1602) return; // User cancelled in Windows Installer.
                    if (code != 0 && code != 1605 && code != 3010) throw new Win32Exception(code);
                    if (code == 3010) MessageBox.Show(this, "Restart Windows after removal finishes.", Title);
                }
                tray.Checked = tray.Visible = false;
            }
            // Windows Installer owns the final progress/result dialog. Exit so it can
            // remove this executable and the Start menu shortcut without a file lock.
            using (StartRemoval(tabs.Checked ? tabsCode.Value : trayCode.Value, true)) { }
            busy = false;
            Close();
        }
        catch (Exception e) { MessageBox.Show(this, e.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error); }
        finally
        {
            busy = false;
            if (!IsDisposed) tabs.Enabled = tray.Enabled = cancel.Enabled = remove.Enabled = true;
        }
    }

    [STAThread]
    private static void Main()
    {
        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);
        try
        {
            Guid? tabs = FindInstalled(TabsFamily, "MoreTabs - Private Beta 1");
            Guid? tray = FindInstalled(TrayFamily, "MoreNotes Tray");
            if (!tabs.HasValue && !tray.HasValue)
            {
                MessageBox.Show("MoreTabs Private Beta and MoreNotes Tray are already absent from this Windows account.",
                    Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            using (var window = new BetaUninstaller(tabs, tray)) Application.Run(window);
        }
        catch (Exception e) { MessageBox.Show(e.Message, Title, MessageBoxButtons.OK, MessageBoxIcon.Error); }
    }
}
