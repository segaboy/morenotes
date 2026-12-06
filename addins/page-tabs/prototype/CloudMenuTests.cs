using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using System.Xml.Linq;

internal static class CloudMenuTests
{
    static void Check(bool ok,string why) { if (!ok) throw new Exception("OneDrive menu: "+why); }
    internal static void Run()
    {
        string dir=Directory.CreateDirectory(Path.Combine(Path.GetTempPath(),Guid.NewGuid().ToString("N"))).FullName;
        var record=new XElement("account",new XAttribute("tenant","fixture"),new XAttribute("name","demo@example.invalid"),
            new XElement("browserRecord","fixture"));
        var account=new CloudAccount(record);
        string binding=Path.Combine(dir,"notebook-account.xml"), pref=Path.Combine(dir,"onedrive-sync.xml");
        try
        {
            SettingsSync.Save(binding,record);
            SettingsSync.Save(pref,new XElement("sync",new XAttribute("account",account.Key)));
            var store=new SessionStore(Path.Combine(dir,"working-set.xml"),new ThemeCatalog(Path.Combine(dir,"Themes")));
            store.Change(s=>{s.Theme=MoreTabsTheme.Winter;return true;});
            using(var frame=new Form())
            using(var strip=new PageStrip(frame.Handle,new PrototypeTests.TestPages(),delegate {},e=>{throw e;},store))
            using(var menu=new ContextMenuStrip())
            {
                Action rebuild=()=>{PageStrip.ClearMenu(menu.Items);strip.AddCloudCommands(menu.Items);};
                Func<string,CloudMenuItem> find=name=>menu.Items.OfType<CloudMenuItem>().Single(i=>i.Text==name);
                rebuild();
                Check(menu.Items[0].Text==account.Email && menu.Items[2].Text=="Waiting for first check","unverified sync state");
                Check(find("Sync settings and themes").Checked && !find("Allow notebook deletion").Checked &&
                    !find("Sync now").Toggle && menu.Items.Cast<ToolStripItem>().Last().Text=="Sign out","initial states");
                foreach (var fill in new[]{Color.FromArgb(32,30,40),Color.White})
                {
                    menu.Renderer=new TabRenderer(fill,96,false,false,MoreTabsTheme.Winter);
                    menu.ShowImageMargin=true;
                    menu.Size=menu.GetPreferredSize(Size.Empty);
                    menu.PerformLayout();
                    using(var image=new Bitmap(menu.Width,menu.Height))
                    {
                        menu.DrawToBitmap(image,new Rectangle(Point.Empty,menu.Size));
                        foreach(var item in menu.Items.OfType<CloudMenuItem>())
                        {
                            var bounds=item.Bounds;
                            int ink=0;
                            for(int x=bounds.Left+2;x<bounds.Left+26;x++)
                            for(int y=bounds.Top+2;y<bounds.Bottom-2;y++)
                                if(Math.Abs(image.GetPixel(x,y).GetBrightness()-fill.GetBrightness())>.32) ink++;
                            Check(ink>18,"missing glyph: "+item.Text);
                        }
                    }
                }
                strip.SetNotebookDeletion(account,true);
                rebuild();
                Check(find("Allow notebook deletion").Checked,"consent state");
                find("Allow notebook deletion").PerformClick();
                find("Sync settings and themes").PerformClick();
                rebuild();
                Check(!find("Allow notebook deletion").Checked && !find("Sync settings and themes").Checked &&
                    menu.Items.OfType<CloudMenuItem>().Count()==2,"disabled toggles");
                SettingsSync.Save(pref,new XElement("sync",new XAttribute("account",account.Key)));
                strip.SignOutCloud(account);
                rebuild();
                Check(menu.Items.Count==1 && menu.Items[0].Text=="Sign in" && !File.Exists(binding) &&
                    !File.Exists(pref) && store.Read().Theme.Id=="Winter","sign out");
            }
            Console.WriteLine("PASS OneDrive menu toggles, sync glyph, dark and light rendering, sign out and retained preferences.");
        }
        finally { Directory.Delete(dir,true); }
    }
}
