using System;
using System.IO;
using System.Linq;
using System.Threading;
using System.Xml.Linq;

internal static class SettingsSyncTests
{
    static void Assert(bool ok,string reason) { if (!ok) throw new Exception("OneDrive sync: "+reason); }
    static SessionStore Profile(string root,string name)
    {
        string folder=Directory.CreateDirectory(Path.Combine(root,name,"Themes")).FullName;
        return new SessionStore(Path.Combine(root,name,"working-set.xml"),new ThemeCatalog(folder));
    }
    static void RunSync(SettingsSync service,string choice=null)
    {
        service.Run(choice,CancellationToken.None,()=>true);
    }
    static BookmarkLocation Book(string id)
    {
        return new BookmarkLocation(new BookmarkNotebook(id,"Demo",System.Drawing.Color.Empty,"https://d.docs.live.net/123/Demo"),
            "Pages",System.Drawing.Color.Empty,"section");
    }
    static void Until(Func<bool> done, string step)
    {
        var timer=System.Diagnostics.Stopwatch.StartNew();
        while (!done())
        {
            Assert(timer.ElapsedMilliseconds<12500,"automatic sync timed out: "+step);
            System.Windows.Forms.Application.DoEvents();
            Thread.Sleep(20);
        }
    }

    static void Connect(SessionStore store,string mirror)
    {
        var account=new XElement("account",new XAttribute("tenant","test"),new XAttribute("name","demo@example.invalid"),
            new XElement("browserRecord","fixture"));
        SettingsSync.Save(Path.Combine(store.ProfileDirectory,"notebook-account.xml"),account);
        SettingsSync.Save(Path.Combine(store.ProfileDirectory,"onedrive-sync.xml"),
            new XElement("sync",new XAttribute("account",new CloudAccount(account).Key),new XAttribute("folder",mirror)));
    }

    // Exercise the real timer, filesystem notifications, worker and WinForms renderer.
    // Only account discovery and transport between folders are simulated.
    static void LiveRoundTrip(string root)
    {
        var first=Profile(root,"x");
        var second=Profile(root,"y");
        string mirrorA=Directory.CreateDirectory(Path.Combine(root,"mirror-a")).FullName;
        string mirrorB=Directory.CreateDirectory(Path.Combine(root,"mirror-b")).FullName;
        Connect(first,mirrorA);
        Connect(second,mirrorB);
        RunSync(new SettingsSync(second,mirrorB,"test"));
        Assert(!Directory.GetFiles(mirrorB,"*.xml").Any(),"fresh PC raced an incoming download");
        first.Change(s=>{s.Theme=MoreTabsTheme.Fall;return true;});
        using(var frame=new System.Windows.Forms.Form())
        using(var a=new PageStrip(frame.Handle,new PrototypeTests.TestPages(),delegate {},e=>{throw e;},first))
        {
            Assert(((TabRenderer)a.Renderer).Theme.Id=="Fall","first PC initial theme");
            a.StartCloudMonitor(account=>mirrorA);
            first.Change(s=>{s.Theme=MoreTabsTheme.Fall; s.SetGroupPattern("tools",GroupPattern.MapleLeaves);return true;});
            Until(()=>Directory.GetFiles(mirrorA,"*.xml").Length==1,"first PC publishes");
            string one=Directory.GetFiles(mirrorA,"*.xml").Single();
            File.Copy(one,Path.Combine(mirrorB,Path.GetFileName(one)));
            using(var b=new PageStrip(frame.Handle,new PrototypeTests.TestPages(),delegate {},e=>{throw e;},second))
            {
                b.StartCloudMonitor(account=>mirrorB);
                Until(()=>((TabRenderer)b.Renderer).Theme.Id=="Fall","second PC starts");
                using (var menu=new System.Windows.Forms.ContextMenuStrip())
                {
                    // Painting can finish before the async check releases the busy menu.
                    Until(()=>{
                        PageStrip.ClearMenu(menu.Items);
                        b.AddCloudCommands(menu.Items);
                        return menu.Items.OfType<CloudMenuItem>().Any();
                    }, "sync menu becomes available");
                    var captions=menu.Items.Cast<System.Windows.Forms.ToolStripItem>().Select(i=>i.Text).ToArray();
                    int toggle=Array.IndexOf(captions,"Sync settings and themes");
                    Assert(captions[0]=="demo@example.invalid (In sync)" && toggle>=1 &&
                        Array.IndexOf(captions,"Sync now")==toggle+1 && !captions.Contains("In sync"),
                        "successful sync should appear beside the account only");
                }
                Assert(second.Read().PatternFor("tools")==GroupPattern.MapleLeaves,"first pattern missing");
                second.Change(s=>{s.Theme=MoreTabsTheme.Winter;s.ShowNotebookLabels=false;
                    s.SetGroupPattern("tools",GroupPattern.Pinstripes);s.SetGroupEffect("tools",GroupEffect.InkRipple);return true;});
                Until(()=>Directory.GetFiles(mirrorB,"*.xml").Length==2,"second PC publishes");
                string two=Directory.GetFiles(mirrorB,"*.xml").Single(p=>Path.GetFileName(p)!=Path.GetFileName(one));
                string temp=Path.Combine(mirrorA,"incoming.tmp");
                File.Copy(two,temp);
                File.Move(temp,Path.Combine(mirrorA,Path.GetFileName(two)));
                Until(()=>((TabRenderer)a.Renderer).Theme.Id=="Winter","first PC redraws live");
                Assert(!a.WantsCaptionRow && first.Read().PatternFor("tools")==GroupPattern.Pinstripes &&
                    first.Read().EffectFor("tools")==GroupEffect.InkRipple,"live settings lost");
            }
        }
        Console.WriteLine("PASS automatic OneDrive startup, reverse sync and live theme redraw with two local profiles.");
    }
    internal static void Run()
    {
        string dir=Directory.CreateDirectory(Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString("N").Substring(0,12))).FullName;
        try {
            LiveRoundTrip(dir);
            string remote=Path.Combine(dir,"mirror");
            var a=Profile(dir,"a");
            var b=Profile(dir,"b");
            var left=new SettingsSync(a,remote,"test");
            var right=new SettingsSync(b,remote,"test");
            string pack=Path.Combine(dir,"alf.moretabstheme");
            using(var input=typeof(SettingsSyncTests).Assembly.GetManifestResourceStream("alf.moretabstheme"))
            using(var output=File.Create(pack)) input.CopyTo(output);
            var alf=a.Themes.Install(pack);
            a.Change(s=>{
                s.LiveFloaties.Add(new SavedPage("live-demo","Live reference",""));
                s.Theme=alf;
                s.UseThemeSuite=true;
                s.SetGroupPattern("tools",GroupPattern.Pinstripes);
                s.SetGroupPattern("id:one",GroupPattern.MapleLeaves);
                s.SetGroupEffect("tools",GroupEffect.InkRipple);
                s.StripEffects[alf.Id]=alf.Suite.Effect;
                s.Tabs.Add(new SavedTab("private-tab",new SavedPage("a","private caption","",Book("one"))));
                return true;
            });
            File.WriteAllText(Path.Combine(a.ProfileDirectory,"notebook-account.xml"),"secret");
            b.Change(s=>{s.ShowNativeSectionTabs=false; s.Tabs.Add(new SavedTab("keep",new SavedPage("b","b","",Book("two")))); return true;});
            RunSync(left);
            // Upgrade a 0.2.18 baseline and change session layout only.
            string marker=Path.Combine(a.ProfileDirectory,"sync-test.xml");
            var previous=SettingsSync.Read(marker);
            previous.Attribute("format").Remove();
            var revision=SettingsSync.Read(Directory.GetFiles(remote,"*.xml").Single());
            previous.SetAttributeValue("hash",SettingsSync.Hash(revision.Element("settings").ToString(SaveOptions.DisableFormatting)));
            SettingsSync.Save(marker,previous);
            a.Change(s=>{s.CollapsedGroups["id:one"]="private-tab";return true;});
            RunSync(left);
            Assert(!left.Conflict && Directory.GetFiles(remote,"*.xml").Length==1,"upgrade or local tab edit echoed");
            var xml=File.ReadAllText(Directory.GetFiles(remote,"*.xml").Single());
            Assert(!xml.Contains("private caption") && !xml.Contains("secret") && xml.Contains("groupPattern") && xml.Contains("groupEffect"),"snapshot boundary");
            RunSync(right);
            Assert(right.Conflict && b.Read().Theme.Id!="alf","first-sync decision");
            string blob=Directory.GetFiles(remote,"*.moretabstheme").Single();
            File.WriteAllText(blob,"damaged");
            try { RunSync(right,right.Heads.Single()); throw new Exception("corruption accepted"); }
            catch (InvalidDataException) {}
            Assert(b.Read().Theme.Id!="alf","failed import modified profile");
            File.Copy(pack,blob,true);
            RunSync(right,right.Heads.Single());
            var state=b.Read();
            Assert(state.LiveFloaties.Single().Id=="live-demo" && state.Theme.Id=="alf" && state.UseThemeSuite && state.Tabs.Single().Key=="keep" &&
                state.StripEffects["alf"].Equals(state.Theme.Suite.Effect) &&
                state.SuiteArtwork["alf"].Patterns.ContainsKey("tools") && state.SuiteArtwork["alf"].Patterns.ContainsKey("id:two") &&
                state.SuiteArtwork["alf"].Effects.ContainsKey("tools"),"ALF settings or local tabs lost");
            RunSync(right);
            Assert(Directory.GetFiles(remote,"*.xml").Length==1,"echo");
            a.Change(s=>{s.Killswitch=true;return true;});
            RunSync(left);
            right=new SettingsSync(b,remote,"test");
            RunSync(right);
            Assert(b.Read().Killswitch,"startup did not restore changes");
            a.Change(s=>{s.ShowNotebookLabels=!s.ShowNotebookLabels; return true;});
            b.Change(s=>{s.Killswitch=false;return true;});
            RunSync(left);
            RunSync(right);
            Assert(right.Conflict && !b.Read().Killswitch,"divergent changes");
            RunSync(right,"local");
            RunSync(left);
            Assert(!a.Read().Killswitch && left.HasBackup,"PC choice or backup lost");
            RunSync(left,"backup");
            RunSync(right);
            Assert(b.Read().Killswitch,"backup did not restore");
            RunSync(left);
            RunSync(left,left.Earlier.Last());
            RunSync(right);
            Assert(!b.Read().Killswitch && b.Read().Theme.Id=="alf","earlier OneDrive version");
            // Two OneDrive clients can each save a new revision before the other arrives.
            string offline=Directory.CreateDirectory(Path.Combine(dir,"offline")).FullName;
            foreach (var entry in Directory.GetFiles(remote)) File.Copy(entry,Path.Combine(offline,Path.GetFileName(entry)));
            var branch=new SettingsSync(b,offline,"test");
            a.Change(s=>{s.Killswitch=true;return true;});
            b.Change(s=>{s.ShowNotebookLabels=!s.ShowNotebookLabels;return true;});
            RunSync(left);
            RunSync(branch);
            string other=branch.Heads.Single();
            File.Copy(Path.Combine(offline,other+".xml"),Path.Combine(remote,other+".xml"));
            RunSync(left);
            Assert(left.Conflict && left.Heads.Length==2,"offline edits were overwritten");
            RunSync(left,other);
            RunSync(right);
            Assert(!left.Conflict && !right.Conflict && !a.Read().Killswitch,"offline edits did not converge");
            try { left.Run(null,CancellationToken.None,()=>false); throw new Exception("disabled sync ran"); }
            catch(OperationCanceledException) {}
        } finally { Directory.Delete(dir,true); }
    }
}
