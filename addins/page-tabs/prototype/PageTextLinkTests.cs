using System;
using System.Drawing;
using System.Linq;
using System.Net;
using System.Windows.Forms;
using System.Xml.Linq;

internal static class PageTextLinkTests
{
    const string Section = "e4113e90-604a-46f0-b7f5-209691caa503";
    const string Target = "abcdef01-2345-4678-8123-0123456789ab";
    const string Other = "abcdef01-2345-4678-8123-0123456789ac";
    const string Desktop = "onenote:https://d.docs.live.net/123/Demo/%F0%9F%93%9A%20Reference.one#Demo%20Page&section-id={" + Section + "}&page-id={" + Target + "}&end";
    static string Anchor(string link) { return "<a href=\"" + WebUtility.HtmlEncode(link) + "\">different visible caption</a>"; }

    sealed class Source : PrototypeTests.TestPages, IPageTextMenu
    {
        internal string Markup;
        internal bool Busy;
        public XElement MenuSelectionXml(string id)
        {
            XNamespace ns = "http://schemas.microsoft.com/office/onenote/2013/onenote";
            return new XElement(ns+"Page",new XAttribute("ID",id),new XElement(ns+"OE",new XAttribute("selected","partial"),
                new XElement(ns+"T",new XCData(Anchor(Desktop.Replace(Target,Other)))),
                new XElement(ns+"T",new XAttribute("selected","all"),new XCData(Markup))));
        }
        public string FindMenuPage(PageTextLink selected)
        {
            if (Busy)
            {
                Busy=false;
                throw new System.Runtime.InteropServices.COMException("busy",unchecked((int)0x80010001));
            }
            return selected.Find(XElement.Parse("<Section><Page ID='a/1' name='Demo Page'/><Page ID='b/1' name='Demo Page'/></Section>").Elements(),
                id=>id=="a/1" ? Desktop.Replace(Target,Other) : Desktop);
        }
    }

    static void Check(bool ok,string why)
    {
        if (!ok) throw new Exception("Page link menu: "+why);
    }
    static void Send(Form frame,bool pin)
    {
        Check(PageMenuCommand.Request(frame.Handle,false,pin),"receiver unavailable");
        Application.DoEvents();
    }
    internal static void Run()
    {
        string web="https://onedrive.live.com/edit.aspx?resid=demo&wd="+Uri.EscapeDataString(
            "target(Notes.one|"+Section+"/Demo Page|"+Target+"/)");
        Check(PageTextLink.Parse(web).Page==new Guid(Target) &&
            PageTextLink.Parse(Desktop.Replace("{","%7B").Replace("}","%7D")).Page==new Guid(Target),"encoded IDs");
        Check(PageTextLink.Parse(Desktop+"&page-id="+Other)==null && PageTextLink.Parse(web.Replace("onedrive.live.com","example.org"))==null,"ambiguous or external link");
        var pages=new Source();
        pages.Navigate("a/1");
        var store=new SessionStore(null);
        using (var frame=new Form { ShowInTaskbar=false, StartPosition=FormStartPosition.Manual,
            Location=new Point(-16000,-16000), ClientSize=new Size(1000,300) })
        using (var strip=new PageStrip(frame.Handle,pages,delegate {},e=>{throw e;},store))
        {
            frame.Show();
            strip.Attach(new Rectangle(0,0,1000,HostChrome.StripHeight(96)));
            strip.RestoreOrSeed();
            string original=strip.ActiveTabKey;
            pages.Markup=Anchor(Desktop);
            Check(PageMenuCommand.Request(frame.Handle,false,false,true),"background receiver unavailable");
            Application.DoEvents();
            Check(pages.Current=="a/1" && strip.TabCount==1,"list background followed stale text selection");
            pages.Busy=true;
            Send(frame,false);
            pages.Markup="other text after popup dismissal";
            strip.ProcessMenuRequest();
            Check(pages.Current=="b/1" && strip.TabCount==2 && strip.ActiveTabKey!=original &&
                store.Read().Tabs.Single(t=>t.Key==original).Page.Id=="a/1","open lost target or replaced source");
            string destination=strip.ActiveTabKey;
            strip.OpenPageInNewTab("a/1");
            pages.Markup=Anchor(web);
            Send(frame,true);
            Check(pages.Current=="b/1" && strip.TabCount==2 && strip.ActiveTabKey==destination &&
                store.Read().Tabs.Single(t=>t.Pinned).Key==destination,"pin did not reuse only the linked tab");
            strip.OpenPageInNewTab("a/1");
            foreach (var markup in new[]{Anchor(Desktop.Replace(Target,Section)), Anchor(Desktop)+Anchor(web),
                Anchor("https://example.org/"), "", Anchor("onenote:#No page")})
            {
                pages.Markup=markup;
                Send(frame,true);
                Check(pages.Current=="a/1" && strip.ActiveTabKey==original && strip.TabCount==2 &&
                    store.Read().Tabs.Single(t=>t.Pinned).Key==destination,"unresolved link pinned the source");
            }
            pages.Markup="ordinary text";
            Send(frame,true);
            Check(store.Read().Tabs.All(t=>t.Pinned),"ordinary text menu changed");
        }
        Console.WriteLine("PASS linked-page open and pin, busy retry, duplicate titles, web links and unresolved destinations.");
    }
}
