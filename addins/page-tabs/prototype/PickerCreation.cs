using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;
using One = Microsoft.Office.Interop.OneNote;

internal interface INotebookCreation
{
    XElement CreateSection(string parentId, string name);
    // A null folder means the user's OneDrive account.
    Task<XElement> CreateNotebook(string name, string folder);
}

internal sealed partial class NotebookPages : INotebookCreation
{
    public XElement CreateSection(string parentId, string name)
    {
        PickerCreateCommand.ValidateName(name, false);
        if (String.IsNullOrEmpty(parentId)) throw new InvalidOperationException("Select a notebook or section group first.");
        if (PickerChildren(parentId).Any(n => (n.Name.LocalName == "Section" || n.Name.LocalName == "SectionGroup") &&
            String.Equals((string)n.Attribute("name"), name, StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException("That name is already in use here. Choose another section name.");
        string id;
        App.OpenHierarchy(name + ".one", parentId, out id, One.CreateFileType.cftSection);
        nextHierarchyRead = DateTime.MinValue;
        XElement section = null;
        try { section = HierarchyObject(id); }
        catch (COMException) { } // The section exists even if a busy editor cannot return its color yet.
        return section ?? new XElement("Section", new XAttribute("ID", id), new XAttribute("name", name));
    }

    public async Task<XElement> CreateNotebook(string name, string folder)
    {
        PickerCreateCommand.ValidateName(name, folder == null);
        if (folder != null)
        {
            if (!Path.IsPathRooted(folder) || !Directory.Exists(folder))
                throw new InvalidOperationException("Choose an existing folder for the notebook.");
            string path = Path.Combine(Path.GetFullPath(folder), name);
            if (Directory.Exists(path) || File.Exists(path))
                throw new InvalidOperationException("A file or folder already has that name. Choose another notebook name.");
            string id;
            App.OpenHierarchy(path, "", out id, One.CreateFileType.cftNotebook);
            nextHierarchyRead = DateTime.MinValue;
            return new XElement("Notebook", new XAttribute("ID", id), new XAttribute("name", name), new XAttribute("path", path));
        }
        var result = await Task.Run(() => GraphReader.Request("Read-MoreTabsNotebooks.ps1",
            new Dictionary<string, string> { { "MORETABS_NOTEBOOK_OPERATION", "create" }, { "MORETABS_NOTEBOOK_NAME", name } },
            CancellationToken.None, code => new InvalidOperationException(
                code == "signIn" || code == "denied" ? "Sign in with the MoreTabs OneDrive account and allow notebook creation." :
                code == "conflict" ? "OneDrive already has a notebook with that name." :
                code == "name" ? "OneDrive could not use this notebook name." :
                "Could not confirm creation. Check the OneDrive notebook list before trying again."), true, true));
        if ((string)result.Attribute("status") != "created")
            throw new InvalidOperationException("OneDrive did not confirm creation. Check the notebook list before trying again.");
        var node = result.Element("Notebook");
        if (node == null) return null; // The service confirmed creation without a usable desktop link.
        try
        {
            var opened = OpenExistingNotebook((string)node.Attribute("path"));
            if (opened != null) node.SetAttributeValue("ID", opened.Id);
        }
        catch (COMException) { } // Keep the cloud row so it can be opened when desktop OneNote is ready.
        nextHierarchyRead = DateTime.MinValue;
        return node;
    }
}

internal sealed class PickerCreateCommand : PickerCommandItem
{
    private readonly string parentName;
    private readonly Func<string, string, Task<XElement>> save;
    private readonly Action<XElement> add;

    internal PickerCreateCommand(ToolStripDropDown menu, string text, string parentName, Func<string, string, Task<XElement>> save, Action<XElement> add)
        : base(menu, text)
    {
        this.parentName = parentName;
        this.save = save;
        this.add = add;
    }

    internal static void ValidateName(string name, bool cloud)
    {
        if (String.IsNullOrWhiteSpace(name) || name != name.Trim() || name.EndsWith(".", StringComparison.Ordinal) ||
            name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
            throw new ArgumentException("Enter a name without a path, trailing period, or reserved filename characters.");
        if (cloud && (name.Length > 128 || name.Contains("'")))
            throw new ArgumentException("OneDrive notebook names can have up to 128 characters and cannot contain an apostrophe.");
        string stem = name.Split('.')[0].TrimEnd();
        if (!cloud && System.Text.RegularExpressions.Regex.IsMatch(stem, @"^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])$",
            System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant))
            throw new ArgumentException("Windows reserves this filename. Choose another name.");
    }

    protected override void OnClick(EventArgs e)
    {
        var menu = Owner as ToolStripDropDown;
        if (menu == null) return;
        var held = new List<ToolStripDropDown>();
        ToolStripDropDownClosingEventHandler keepOpen = delegate(object sender, ToolStripDropDownClosingEventArgs closing) {
            if (closing.CloseReason != ToolStripDropDownCloseReason.CloseCalled) closing.Cancel = true;
        };
        for (var branch = menu; branch != null; branch = branch.OwnerItem == null ? null : branch.OwnerItem.Owner as ToolStripDropDown)
        {
            branch.Closing += keepOpen;
            held.Add(branch);
        }
        try { ShowCreationDialog(menu); }
        finally { foreach (var branch in held) branch.Closing -= keepOpen; }
    }

    private void ShowCreationDialog(ToolStripDropDown menu)
    {
        bool notebook = parentName == null;
        using (var dialog = new Form {
            Text = notebook ? "New notebook" : "New section", Font = SystemFonts.MessageBoxFont,
            AutoScaleMode = AutoScaleMode.Font, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink,
            FormBorderStyle = FormBorderStyle.FixedDialog, MinimizeBox = false, MaximizeBox = false,
            ShowInTaskbar = false, StartPosition = FormStartPosition.CenterParent
        })
        {
            var body = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown,
                WrapContents = false, Padding = new Padding(12) };
            var name = new TextBox { Width = 345, AccessibleName = notebook ? "Notebook name" : "Section name" };
            body.Controls.Add(new Label { AutoSize = true, Text = notebook ? "Notebook name" : "Section name in " + parentName,
                MaximumSize = new Size(345, 0), UseMnemonic = false });
            body.Controls.Add(name);
            var location = new ComboBox { Width = 345, DropDownStyle = ComboBoxStyle.DropDownList, AccessibleName = "Location" };
            var folders = new FlowLayoutPanel { AutoSize = true, WrapContents = false };
            var folder = new TextBox { Width = 250, ReadOnly = true, AccessibleName = "Notebook folder",
                Text = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments) };
            string standard = Path.Combine(folder.Text, "OneNote Notebooks");
            if (Directory.Exists(standard)) folder.Text = standard;
            var browse = new Button { Text = "Browse...", AutoSize = true };
            folders.Controls.AddRange(new Control[] { folder, browse });
            body.Controls.Add(location);
            body.Controls.Add(folders);
            var cloudHelp = new Label { AutoSize = true, MaximumSize = new Size(345, 0),
                Text = "Uses your MoreTabs OneDrive account. If needed, Create installs Microsoft's Graph Authentication module for this Windows user and opens Microsoft sign-in." };
            body.Controls.Add(cloudHelp);
            location.Items.AddRange(new object[] { "On this PC", "OneDrive" });
            location.SelectedIndexChanged += delegate {
                folders.Visible = notebook && location.SelectedIndex == 0;
                cloudHelp.Visible = notebook && location.SelectedIndex == 1;
            };
            location.SelectedIndex = 0;
            location.Visible = notebook;
            browse.Click += delegate {
                using (var choose = new FolderBrowserDialog { Description = "Choose where to create the notebook", SelectedPath = folder.Text })
                    if (choose.ShowDialog(dialog) == DialogResult.OK) folder.Text = choose.SelectedPath;
            };
            var status = new Label { AutoSize = true, MaximumSize = new Size(345, 0), UseMnemonic = false, Visible = false };
            body.Controls.Add(status);
            var buttons = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Width = 345 };
            var cancel = new Button { Text = "Cancel", AutoSize = true, DialogResult = DialogResult.Cancel };
            var create = new Button { Text = "Create", AutoSize = true, Enabled = false };
            buttons.Controls.AddRange(new Control[] { cancel, create });
            body.Controls.Add(buttons);
            dialog.Controls.Add(body);
            dialog.CancelButton = cancel;
            dialog.AcceptButton = create;
            dialog.ActiveControl = name;
            bool busy = false;
            XElement created = null;
            name.TextChanged += delegate { create.Enabled = !busy && !String.IsNullOrWhiteSpace(name.Text); };
            dialog.FormClosing += delegate(object sender, FormClosingEventArgs e) { if (busy && e.CloseReason == CloseReason.UserClosing) e.Cancel = true; };
            create.Click += async delegate {
                if (busy) return;
                string entered = name.Text.Trim();
                string destination = notebook && location.SelectedIndex == 0 ? folder.Text : null;
                busy = true;
                name.Enabled = location.Enabled = folders.Enabled = create.Enabled = cancel.Enabled = false;
                try
                {
                    ValidateName(entered, notebook && destination == null);
                    status.Text = "Creating " + (notebook ? "notebook..." : "section...");
                    status.Visible = true;
                    created = await save(entered, destination);
                    busy = false;
                    dialog.DialogResult = DialogResult.OK;
                }
                catch (Exception ex)
                {
                    if (!(ex is ArgumentException || ex is COMException || ex is IOException || ex is UnauthorizedAccessException ||
                        ex is InvalidOperationException || ex is System.Security.SecurityException || ex is System.Xml.XmlException)) throw;
                    status.Text = ex is COMException ? "OneNote could not create this item. Check the name and write access." : ex.Message;
                    status.Visible = true;
                    busy = false;
                    name.Enabled = location.Enabled = folders.Enabled = create.Enabled = cancel.Enabled = true;
                    name.Focus();
                }
            };
            if (dialog.ShowDialog(menu) != DialogResult.OK) return;
            if (created == null) MessageBox.Show("Notebook created in OneDrive. Reopen the picker to refresh its list.", "MoreTabs");
            else if (!IsDisposed && Owner == menu) add(created);
        }
    }
}
