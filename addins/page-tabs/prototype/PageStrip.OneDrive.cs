using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;

internal static class CloudGlyph
{
    internal static void Paint(Graphics g, Rectangle cell, int size, Color ink, bool on, bool contrast)
    {
        var state = g.Save();
        try
        {
            g.TranslateTransform(cell.Left+(cell.Width-size)/2f, cell.Top+(cell.Height-size)/2f);
            g.ScaleTransform(size/20f,size/20f);
            g.SmoothingMode=SmoothingMode.AntiAlias;
            using (var p=new GraphicsPath())
            using (var fill=new SolidBrush(contrast ? SystemColors.Window : on ? Color.FromArgb(16,112,204) : Color.FromArgb(106,110,118)))
            using (var edge=new Pen(ink,1))
            using (var mark=new Pen(contrast ? SystemColors.WindowText : Color.White,1.65f))
            {
                p.AddBezier(5,16,0,16,0,8,5,8);
                p.AddBezier(5,8,6,1,15,2,15,9);
                p.AddBezier(15,9,20,9,20,16,15,16);
                p.CloseFigure();
                g.FillPath(fill,p);
                g.DrawPath(edge,p);
                if (on) g.DrawLines(mark,new[]{new Point(6,11),new Point(9,13),new Point(14,8)});
                else g.DrawLine(mark,7,11,13,11);
            }
        } finally { g.Restore(state); }
    }
}

internal sealed class CloudAccount
{
    internal readonly string Email, Key;
    internal readonly bool Personal, CanDelete;
    internal CloudAccount(XElement record)
    {
        Email=(string)record.Attribute("name");
        CanDelete=(string)record.Attribute("allowDelete")=="true";
        string tenant=(string)record.Attribute("tenant");
        if (String.IsNullOrWhiteSpace(Email) || String.IsNullOrWhiteSpace(tenant) || String.IsNullOrWhiteSpace((string)record.Element("browserRecord")))
            throw new InvalidDataException("Sign in again from the MoreTabs cloud.");
        Personal=String.Equals(tenant,"9188040d-6c67-4c5b-b112-36a304b66dad",StringComparison.OrdinalIgnoreCase);
        Key=SettingsSync.Hash((tenant+"\n"+Email).ToLowerInvariant());
    }
    internal string Folder()
    {
        var roots=new List<string>();
        using (var accounts=Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\OneDrive\Accounts"))
            if (accounts!=null) foreach (var name in accounts.GetSubKeyNames())
            {
                if (Personal ? name!="Personal" : !name.StartsWith("Business",StringComparison.Ordinal)) continue;
                using (var item=accounts.OpenSubKey(name))
                {
                    if (item==null || !String.Equals(Email,item.GetValue("UserEmail") as string,StringComparison.OrdinalIgnoreCase)) continue;
                    var folder=item.GetValue("UserFolder") as string;
                    if (Directory.Exists(folder)) roots.Add(folder);
                }
            }
        if (roots.Count!=1) throw new IOException("Set up Windows OneDrive with the same account ("+Email+") and include Apps\\MoreTabs in synced folders.");
        return Path.Combine(roots[0],"Apps","MoreTabs","Settings-v1",Key.Substring(0,16));
    }
}

internal sealed partial class PageStrip
{
    System.Windows.Forms.Timer cloudTimer;
    readonly SettingsWatch settingsWatch = new SettingsWatch();
    Func<CloudAccount,string> syncFolder = a=>a.Folder();
    readonly CancellationTokenSource cloudStop=new CancellationTokenSource();
    SettingsSync settingsSync;
    string syncLocation, syncResult;
    bool cloudBusy;
    static bool checkedConnection;
    string AccountFile { get { return Path.Combine(store.ProfileDirectory,"notebook-account.xml"); } }
    string SyncPreference { get { return Path.Combine(store.ProfileDirectory,"onedrive-sync.xml"); } }
    CloudAccount Account()
    {
        if (store.ProfileDirectory==null || !File.Exists(AccountFile)) return null;
        try { return new CloudAccount(SettingsSync.Read(AccountFile)); }
        catch (Exception) { return null; }
    }
    bool CloudConnected { get { return !NotebookPages.NeedsLogin && Account()!=null; } }
    string CloudLabel()
    {
        return !CloudConnected ? "OneDrive - sign in" : "OneDrive - " + (NotebookPages.NotebookStatus ?? syncResult ?? "connected");
    }
    bool SyncEnabled(CloudAccount account)
    {
        return account!=null && File.Exists(SyncPreference) && (string)SettingsSync.Read(SyncPreference).Attribute("account")==account.Key;
    }
    void StartCloud()
    {
        if (!(pages is NotebookPages) || store.ProfileDirectory==null) return;
        StartCloudMonitor(syncFolder);
    }
    internal void StartCloudMonitor(Func<CloudAccount,string> locate)
    {
        syncFolder=locate;
        cloudTimer=new System.Windows.Forms.Timer { Interval=400 };
        cloudTimer.Tick += delegate {
            if (cloudBusy || !settingsWatch.Due()) return;
            if (pages is NotebookPages && !checkedConnection && Account()!=null) CheckConnection();
            CheckSettings(null,false);
            RefreshCloud();
        };
        cloudTimer.Start();
    }
    async void CheckConnection()
    {
        checkedConnection=true;
        try { await NotebookPages.CloudRequest("list",cloudStop.Token); }
        catch (OperationCanceledException) { checkedConnection=false; }
        catch (Exception ex) { NotebookPages.NotebookStatus=ex.Message; }
        RefreshCloud();
    }
    void StopCloud()
    {
        cloudStop.Cancel();
        settingsWatch.Dispose();
        if (cloudTimer!=null) cloudTimer.Dispose();
    }
    void RefreshCloud()
    {
        if (cloudStop.IsCancellationRequested || !bookmarks.DropDown.Visible) return;
        var row=bookmarks.DropDown.Items.OfType<MenuToolsRow>().FirstOrDefault();
        if (row!=null) { row.CloudConnected=CloudConnected; row.UpdateCloudLabel(CloudLabel()); }
    }
    static bool CloudConfirm(string question)
    {
        return MessageBox.Show(question,"MoreTabs - OneDrive",MessageBoxButtons.OKCancel,MessageBoxIcon.Question,MessageBoxDefaultButton.Button2)==DialogResult.OK;
    }
    void CloudItem(ToolStripItemCollection items,string name,Action action)
    {
        items.Add(new ToolStripMenuItem(name,null,delegate { Perform(action); }));
    }
    internal void AddCloudCommands(ToolStripItemCollection items)
    {
        var account=Account();
        ToolStripMenuItem username=null;
        if (account!=null)
        {
            username=new ToolStripMenuItem(account.Email.Replace("&","&&")) { Enabled=false };
            items.Add(username);
        }
        if (cloudBusy) { items.Add(new ToolStripMenuItem("Working..."){Enabled=false}); return; }
        if (NotebookPages.NotebookStatus!=null)
            items.Add(new ToolStripMenuItem("Notebook access details...",null,delegate { MessageBox.Show(NotebookPages.NotebookStatus,"OneDrive"); }));
        if (account==null || !CloudConnected)
            CloudItem(items,"Sign in",()=>AuthenticateCloud(false));
        else
        {
            bool enabled;
            try { enabled=SyncEnabled(account); }
            catch (Exception) { enabled=false; }
            items.Add(new CloudMenuItem("Sync settings and themes",enabled,delegate {
                Perform(delegate {
                    RequireAccount(account);
                    if (enabled) { settingsWatch.Dispose(); File.Delete(SyncPreference); settingsSync=null; syncResult=null; }
                    else {
                        string folder=account.Folder();
                        if (!CloudConfirm("Sync MoreTabs preferences, installed themes, bookmarks and pinned floatie references (including names, links and locations) with "+account.Email+"?\n\nWindows OneDrive must sync Apps\\MoreTabs on each PC. Earlier versions are kept there. A fresh PC adopts OneDrive settings automatically. If both PCs have custom settings, choose which to keep.")) return;
                        SettingsSync.Save(SyncPreference,new XElement("sync",new XAttribute("account",account.Key),new XAttribute("folder",folder)));
                        CheckSettings(null,true);
                    }
                });
            }));
            if (enabled)
            {
                string detail=syncResult ?? "Waiting for first check";
                if (detail==SettingsSync.InSync)
                {
                    username.Text+=" ("+detail+")";
                    username.AccessibleDescription=username.ToolTipText=
                        "MoreTabs settings match the OneDrive folder on this PC. Windows OneDrive handles transfer to other PCs.";
                }
                else items.Add(new ToolStripMenuItem(detail.Length>55?"Sync status...":detail,null,delegate { MessageBox.Show(detail,"OneDrive"); }));
                items.Add(new CloudMenuItem("Sync now",null,delegate { CheckSettings(null,true); }));
                var sync=settingsSync;
                if (sync!=null)
                {
                    var snapshot=sync.Heads;
                    string localHash=sync.LocalHash;
                    Action<string> choose=id=>{
                        if (cloudBusy || settingsSync!=sync || !snapshot.SequenceEqual(sync.Heads) || localHash!=sync.LocalHash)
                            MessageBox.Show("Settings changed. Reopen the cloud menu to choose a version.","OneDrive");
                        else ChooseSettings(id);
                    };
                    if (sync.Conflict)
                    {
                        CloudItem(items,"Use this PC's settings...",()=>choose("local"));
                        foreach (string id in sync.Heads)
                        {
                            var selected=id;
                            CloudItem(items,"Use OneDrive settings - "+sync.Labels[id]+"...",()=>choose(selected));
                        }
                    }
                    if (sync.Earlier.Length>0)
                    {
                        var older=new ToolStripMenuItem("Earlier OneDrive versions");
                        foreach (var id in sync.Earlier)
                        {
                            var selected=id;
                            CloudItem(older.DropDownItems,sync.Labels[id]+"...",()=>choose(selected));
                        }
                        items.Add(older);
                    }
                    if (sync.HasBackup) CloudItem(items,"Restore previous PC settings...",()=>choose("backup"));
                }
            }
            items.Add(new ToolStripSeparator());
            items.Add(new CloudMenuItem("Allow notebook deletion", account.CanDelete, delegate {
                Perform(delegate {
                    RequireAccount(account);
                    if (account.CanDelete) SetNotebookDeletion(account,false);
                    else AuthenticateCloud(true);
                });
            }) { ToolTipText="Allow MoreTabs on this PC to delete entire OneDrive notebooks. Each deletion requires confirmation." });
            CloudItem(items,"Sign out",delegate {
                if (CloudConfirm("Sign out of MoreTabs and stop syncing this PC? Local settings and OneDrive backups will remain. Windows OneDrive stays signed in."))
                    SignOutCloud(account);
            });
        }
    }
    void RequireAccount(CloudAccount expected)
    {
        var current=Account();
        if (expected==null || current==null || current.Key!=expected.Key)
            throw new InvalidOperationException("The account changed. Reopen the OneDrive menu.");
    }
    internal void SignOutCloud(CloudAccount account)
    {
        using (store.ProfileLock())
        {
            RequireAccount(account);
            File.Delete(SyncPreference);
            File.Delete(AccountFile);
        }
        settingsWatch.Dispose();
        NotebookPages.NotebookStatus=null;
        settingsSync=null;
        syncResult=null;
        RefreshCloud();
    }
    internal void SetNotebookDeletion(CloudAccount account, bool enabled)
    {
        using (store.ProfileLock())
        {
            RequireAccount(account);
            var record=SettingsSync.Read(AccountFile);
            record.SetAttributeValue("allowDelete",enabled ? "true" : null);
            SettingsSync.Save(AccountFile,record);
        }
    }
    async void AuthenticateCloud(bool consent)
    {
        if (cloudBusy || !CloudConfirm(consent ?
            "Allow file read and write access to delete entire OneDrive notebooks? Microsoft may ask for consent in your browser. Each deletion still requires confirmation. Unchecking this option blocks deletion on this PC and leaves Microsoft consent unchanged." :
            "Open Microsoft sign-in in your default browser? Choose the account that owns your notebooks. MoreTabs requests read access through Microsoft Graph Command Line Tools and installs Microsoft's Graph Authentication module for this Windows user if needed.")) return;
        cloudBusy=true;
        try
        {
            var previous=Account();
            await NotebookPages.CloudRequest(consent?"consent":"connect",cloudStop.Token);
            if (cloudStop.IsCancellationRequested) return;
            var account=Account();
            if (!CloudConnected || account==null) throw new InvalidOperationException("Sign in again from the cloud menu.");
            if (previous==null || account.Key!=previous.Key)
            {
                settingsWatch.Dispose(); File.Delete(SyncPreference);
                settingsSync=null;
                syncResult=null;
            }
            if (consent) SetNotebookDeletion(previous,true);
            MessageBox.Show(consent?"Notebook deletion is authorized.":"Connected as "+account.Email+". Open the picker to refresh notebooks. Right-click the cloud to manage settings sync.","MoreTabs");
        }
        catch (Exception ex) { if (!cloudStop.IsCancellationRequested) MessageBox.Show(ex.Message,"OneDrive"); }
        finally { cloudBusy=false; RefreshCloud(); }
    }
    void ChooseSettings(string choice)
    {
        if (CloudConfirm("Use "+(choice=="local"?"this PC's current settings":choice=="backup"?"the previous PC settings":"the selected OneDrive settings")+" on all synced PCs? This replaces preferences, themes and saved shortcuts. Your open tabs stay here."))
            CheckSettings(choice,true);
    }
    async void CheckSettings(string choice,bool show)
    {
        if (cloudBusy || cloudStop.IsCancellationRequested) return;
        cloudBusy=true;
        try
        {
            var account=Account();
            if (!CloudConnected || !SyncEnabled(account)) { settingsWatch.Dispose(); settingsSync=null; syncResult=null; return; }
            var folder=syncFolder(account);
            if ((string)SettingsSync.Read(SyncPreference).Attribute("folder")!=folder)
                throw new IOException("The OneDrive folder moved. Turn settings sync off and on again.");
            if (settingsSync==null || syncLocation!=folder)
            {
                settingsSync=new SettingsSync(store,folder,account.Key);
                syncLocation=folder;
            }
            var sync=settingsSync;
            settingsWatch.Observe(store.ProfileDirectory,folder);
            bool wasConflict=sync.Conflict;
            syncResult=await Task.Run(()=>sync.Run(choice,cloudStop.Token,()=>{
                var current=Account();
                return current!=null && current.Key==account.Key && SyncEnabled(account) && syncFolder(account)==folder;
            }));
            if (cloudStop.IsCancellationRequested) return;
            if (sync!=settingsSync) return;
            settingsWatch.Observe(store.ProfileDirectory,folder);
            if (sync.Applied) ApplyState(store.Read());
            if (show || (sync.Conflict && !wasConflict))
                MessageBox.Show(sync.Conflict ? "The saved settings differ. Right-click the MoreTabs cloud and choose this PC or a OneDrive version. Nothing was replaced." :
                    syncResult+". Windows OneDrive handles transfer to other PCs.","MoreTabs - OneDrive");
        }
        catch (Exception ex)
        {
            syncResult="Sync paused. "+ex.Message;
            if (show && !cloudStop.IsCancellationRequested) MessageBox.Show(syncResult,"OneDrive");
        }
        finally { cloudBusy=false; RefreshCloud(); }
    }
}
