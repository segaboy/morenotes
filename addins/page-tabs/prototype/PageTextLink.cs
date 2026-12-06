using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using One = Microsoft.Office.Interop.OneNote;

internal interface IPageTextMenu
{
    XElement MenuSelectionXml(string source);
    string FindMenuPage(PageTextLink target);
}

internal sealed partial class NotebookPages : IPageTextMenu
{
    public XElement MenuSelectionXml(string source)
    {
        string xml;
        App.GetPageContent(source, out xml, One.PageInfo.piSelection, One.XMLSchema.xs2013);
        return String.IsNullOrWhiteSpace(xml) ? null : XElement.Parse(xml);
    }

    public string FindMenuPage(PageTextLink target)
    {
        string xml;
        // A linked page's GUID is not its desktop automation ID. Narrow the lookup
        // to its section, then verify against OneNote's own links before navigating.
        App.GetHierarchy("", One.HierarchyScope.hsSections, out xml, One.XMLSchema.xs2013);
        var hierarchy = XElement.Parse(xml);
        var section = hierarchy.Descendants(hierarchy.Name.Namespace + "Section").FirstOrDefault(s =>
            !PageTextLink.Deleted(s) && SameLocation((string)s.Attribute("path"), target.Path));
        if (section != null)
            return target.Find(PickerChildren((string)section.Attribute("ID")), MenuHyperlink);
        // Short desktop links and OneDrive web links need not include a section path.
        App.GetHierarchy("", One.HierarchyScope.hsPages, out xml, One.XMLSchema.xs2013);
        hierarchy = XElement.Parse(xml);
        return target.Find(hierarchy.Descendants(hierarchy.Name.Namespace + "Page"), MenuHyperlink);
    }

    string MenuHyperlink(string id)
    {
        string link;
        // Preserve busy responses for the existing menu retry queue.
        App.GetHyperlinkToObject(id, "", out link);
        return link;
    }
}

internal sealed class PageTextLink
{
    internal readonly Guid Page;
    internal readonly string Path, Title, Section;
    PageTextLink(Guid page, string path, string title, string section)
    {
        Page = page; Path = path; Title = title; Section = section;
    }

    static readonly Regex Anchor = new Regex(@"<a\b[^<>]*?\s+href\s*=\s*(?:""([^""]*)""|'([^']*)')",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    static bool HasAnchor(string text)
    {
        return Regex.IsMatch(text, @"<a\b", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    }

    // Null means ordinary page text. An empty string means the link or
    // selection is ambiguous: callers must not fall back to the source page.
    internal static string Selected(XElement page, string source)
    {
        if (page == null || page.Name.LocalName != "Page" || (string)page.Attribute("ID") != source) return "";
        var t = page.Name.Namespace + "T";
        var runs = page.Descendants(t).Where(n => n.AncestorsAndSelf().Any(a =>
            (string)a.Attribute("selected") == "all") || (string)n.Attribute("selected") == "partial").ToArray();
        if (runs.Length == 0)
            return page.Descendants(t).Any(n => HasAnchor(n.Value)) ? "" : null;

        string result = null;
        foreach (var run in runs)
        {
            string markup = run.Value;
            if (!HasAnchor(markup)) continue;
            var anchors = Anchor.Matches(markup);
            if (anchors.Count == 0) return "";
            foreach (Match match in anchors)
            {
                string url = WebUtility.HtmlDecode(match.Groups[1].Success ? match.Groups[1].Value : match.Groups[2].Value).Trim();
                if (url.Length == 0 || result != null && result != url) return "";
                result = url;
            }
        }
        // OneNote normally selects the complete anchor. Never guess which
        // neighboring link an empty caret belongs to at a run boundary.
        if (result == null && runs.Length == 1 && runs[0].Value.Length == 0)
        {
            var before = runs[0].ElementsBeforeSelf(t).LastOrDefault();
            var after = runs[0].ElementsAfterSelf(t).FirstOrDefault();
            if (before != null && Regex.IsMatch(before.Value, @"</a>(?:</\w+>)*$", RegexOptions.IgnoreCase) ||
                after != null && Regex.IsMatch(after.Value, @"^(?:<span\b[^>]*>)*<a\b", RegexOptions.IgnoreCase))
                return "";
        }
        return result;
    }

    static string FileTitle(string path)
    {
        var name = path.Replace('\\','/').Split('/').Last();
        return name.EndsWith(".one",StringComparison.OrdinalIgnoreCase) ? name.Substring(0,name.Length-4) : name;
    }

    internal static PageTextLink Parse(string url)
    {
        if (String.IsNullOrEmpty(url) || url.Length > 16384 || url.Any(Char.IsControl)) return null;
        bool desktop = url.StartsWith("onenote:",StringComparison.OrdinalIgnoreCase);
        string address = desktop ? url.Substring(8) : url;
        Uri web;
        if (!desktop && (!Uri.TryCreate(address,UriKind.Absolute,out web) || web.Scheme!="https" ||
            !(web.Host=="onedrive.live.com" || web.Host=="d.docs.live.net" ||
            web.Host.EndsWith(".sharepoint.com",StringComparison.OrdinalIgnoreCase)))) return null;
        int hash = address.IndexOf('#');
        Guid id;
        if (hash >= 0)
        {
            var fields = address.Substring(hash+1).Split('&');
            var ids = fields.Where(f=>f.StartsWith("page-id=",StringComparison.OrdinalIgnoreCase)).ToArray();
            if (ids.Length>0)
            {
                if (ids.Length!=1 || !Guid.TryParse(Uri.UnescapeDataString(ids[0].Substring(8)),out id) || id==Guid.Empty) return null;
                string path = address.Substring(0,hash);
                return new PageTextLink(id,path,Uri.UnescapeDataString(fields[0]),FileTitle(Uri.UnescapeDataString(path)));
            }
        }
        // OneDrive and SharePoint web links may encode section.one|GUID/Page|GUID/
        // in the wd query parameter. Only use the identifier, never launch the URL.
        var targets = address.Split('?','&','#').Where(f=>f.StartsWith("wd=",StringComparison.OrdinalIgnoreCase)).ToArray();
        if (targets.Length!=1) return null;
        string value = Uri.UnescapeDataString(targets[0].Substring(3).Replace("+"," "));
        var m = Regex.Match(value,@"\Atarget\(([^|]+)\|([^/]+)/([^|]*)\|([^/)]+)(?:/.*)?\)\z",RegexOptions.IgnoreCase);
        Guid section;
        if (!m.Success || !Guid.TryParse(m.Groups[2].Value,out section) || !Guid.TryParse(m.Groups[4].Value,out id) || id==Guid.Empty) return null;
        return new PageTextLink(id,"",Uri.UnescapeDataString(m.Groups[3].Value),FileTitle(Uri.UnescapeDataString(m.Groups[1].Value)));
    }

    internal static bool Deleted(XElement node)
    {
        return node.AncestorsAndSelf().Any(n=>(string)n.Attribute("isInRecycleBin")=="true" ||
            (string)n.Attribute("isRecycleBin")=="true" || (string)n.Attribute("isDeletedPages")=="true");
    }

    internal string Find(IEnumerable<XElement> pages, Func<string,string> hyperlink)
    {
        // Names only order the search. Equal titles never establish identity.
        var candidates = pages.Where(p=>p.Name.LocalName=="Page" && !String.IsNullOrEmpty((string)p.Attribute("ID")) && !Deleted(p))
            .OrderByDescending(p=>String.Equals((string)p.Attribute("name"),Title,StringComparison.OrdinalIgnoreCase))
            .ThenByDescending(p=>p.Parent!=null && String.Equals((string)p.Parent.Attribute("name"),Section,StringComparison.OrdinalIgnoreCase));
        foreach (var p in candidates.Take(128))
        {
            string id = (string)p.Attribute("ID");
            var actual = Parse(hyperlink(id));
            if (actual!=null && actual.Page==Page) return id;
        }
        return null;
    }
}
