using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

internal sealed partial class SessionStore
{
    internal string ProfileDirectory { get { return path == null ? null : Path.GetDirectoryName(path); } }
    internal IDisposable ProfileLock() { return LockForWrite(); }
}

// Each revision is immutable. A concurrent writer creates a second head, never
// overwrites another PC. Theme blobs arrive independently and are verified before use.
internal sealed class SettingsSync
{
    readonly SessionStore store;
    readonly string local, themes, working, remote, baseline, backup;
    readonly Dictionary<string, Tuple<long,long,string>> hashes = new Dictionary<string,Tuple<long,long,string>>();
    readonly Dictionary<string, string[]> history = new Dictionary<string,string[]>();
    static readonly string[] session = { "collapsedPinned", "collapsedNotebook", "combinedGroup", "pinnedNotebook", "groupPosition" };
    internal string[] Earlier = new string[0];
    readonly Dictionary<string,DateTime> dates=new Dictionary<string,DateTime>();
    internal string[] Heads = new string[0];
    internal string LocalHash;
    internal const string InSync = "In sync";
    internal bool Conflict;
    internal bool Applied;
    internal bool HasBackup { get { return File.Exists(Path.Combine(backup,"previous.xml")); } }

    internal SettingsSync(SessionStore store, string folder, string account)
    {
        this.store = store;
        local = store.ProfileDirectory;
        themes = Path.Combine(local,"Themes");
        working = Path.Combine(local,"working-set.xml");
        remote = folder;
        baseline = Path.Combine(local,"sync-" + account + ".xml");
        backup = Path.Combine(local,"Backups",account);
    }

    static string Hex(byte[] digest) { return BitConverter.ToString(digest).Replace("-","").ToLowerInvariant(); }
    internal static string Hash(string text)
    {
        using (var sha = SHA256.Create()) return Hex(sha.ComputeHash(Encoding.UTF8.GetBytes(text)));
    }
    static string Id(XElement xml) { return Hash(xml.ToString(SaveOptions.DisableFormatting)); }
    // Older snapshots carry XML indentation from working-set.xml. Local-only
    // session changes can alter that whitespace without changing a preference.
    static string SettingsId(XElement xml)
    {
        var copy=new XElement(xml);
        copy.DescendantNodes().OfType<XText>().Where(n=>String.IsNullOrWhiteSpace(n.Value)).Remove();
        return Id(copy);
    }
    static string Digest(string path)
    {
        using (var file = File.OpenRead(path))
        using (var sha = SHA256.Create())
        {
            if (file.Length > 16 * 1024 * 1024) throw new InvalidDataException("Theme is too large.");
            return Hex(sha.ComputeHash(file));
        }
    }
    string CachedDigest(string path)
    {
        var info = new FileInfo(path);
        Tuple<long,long,string> entry;
        if (!hashes.TryGetValue(path,out entry) || entry.Item1 != info.Length || entry.Item2 != info.LastWriteTimeUtc.Ticks)
            hashes[path] = entry = Tuple.Create(info.Length,info.LastWriteTimeUtc.Ticks,Digest(path));
        return entry.Item3;
    }
    static string CheckedHash(string s)
    {
        if (!Regex.IsMatch(s ?? "", @"\A[0-9a-f]{64}\z")) throw new InvalidDataException("Invalid settings revision.");
        return s;
    }
    static string FileName(XElement pack)
    {
        string name = (string)pack.Attribute("file");
        if (!Regex.IsMatch(name ?? "", @"\Atheme-[a-z][a-z0-9-]{0,47}\.moretabstheme\z"))
            throw new InvalidDataException("Invalid theme filename.");
        return name;
    }
    static string Blob(string folder, XElement pack)
    {
        return Path.Combine(folder,CheckedHash((string)pack.Attribute("sha")) + ".moretabstheme");
    }
    internal static XElement Read(string path)
    {
        using (var file = new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite|FileShare.Delete))
        using (var reader = XmlReader.Create(file,new XmlReaderSettings {
            DtdProcessing=DtdProcessing.Prohibit, XmlResolver=null, MaxCharactersInDocument=4000000 }))
        {
            // Bound nesting before any recursive XML serialization.
            while (reader.Read()) if (reader.Depth > 32) throw new InvalidDataException("Invalid settings document.");
            file.Position=0;
            using (var second = XmlReader.Create(file,reader.Settings)) return XElement.Load(second);
        }
    }
    static void Atomic(string target, Action<string> write)
    {
        string temp = Path.Combine(Path.GetDirectoryName(target),Guid.NewGuid().ToString("N")+".tmp");
        try {
            write(temp);
            if (File.Exists(target)) File.Replace(temp,target,null);
            else File.Move(temp,target);
        } finally { File.Delete(temp); }
    }
    internal static void Save(string target,XElement value)
    {
        Atomic(target, p => value.Save(p,SaveOptions.DisableFormatting));
    }
    static XElement Portable(XElement root)
    {
        var options = new XElement(root.Element("options"));
        options.SetAttributeValue("closedLastTab",null);
        foreach (var name in session) options.Elements(name).Remove();
        var portable = new XElement("settings",options,root.Element("bookmarks"),root.Element("floaties"));
        portable.Descendants("page").Attributes("paperRevision").Remove();
        return portable;
    }
    internal static string StyleKey(string path)
    {
        return "drive:" + Hash(NotebookDiscovery.Location(path).ToUpperInvariant());
    }
    // Cache the location digest locally so closing the last tab in a notebook
    // does not lose the mapping or publish a different revision.
    void PortableStyles(XElement root, XElement settings)
    {
        string file = Path.Combine(local,"style-locations.xml");
        var keys = File.Exists(file) ? Read(file).Elements("key").ToDictionary(x=>(string)x.Attribute("id"),x=>x.Value)
            : new Dictionary<string,string>();
        bool changed=false;
        foreach (var book in root.Descendants("notebook"))
        {
            string id=(string)book.Attribute("id"), path=(string)book.Attribute("path");
            if (String.IsNullOrEmpty(id) || !NotebookDiscovery.Cloud(path)) continue;
            string value=StyleKey(path), old;
            if (keys.TryGetValue("id:"+id,out old) && value==old) continue;
            keys["id:"+id]=value;
            changed=true;
        }
        if (changed) Save(file,new XElement("locations",keys.Select(k=>new XElement("key",new XAttribute("id",k.Key),k.Value))));
        var options=settings.Element("options");
        foreach (var group in options.Elements("themeArtwork").Concat(new[]{options}))
        foreach (string kind in new[]{"groupPattern","groupEffect"})
        {
            var rules=group.Elements(kind).ToArray();
            foreach (var rule in rules)
            {
                string key=(string)rule.Attribute("key"), mapped;
                string prefix=key.StartsWith("bookmark:",StringComparison.Ordinal)?"bookmark:":"";
                if (keys.TryGetValue(key.Substring(prefix.Length),out mapped))
                    rule.SetAttributeValue("key",prefix+mapped);
            }
            if (rules.Length>0)
            {
                rules.First().AddBeforeSelf(rules.OrderBy(x=>(string)x.Attribute("key"),StringComparer.Ordinal).Select(x=>new XElement(x)).ToArray());
                foreach(var rule in rules) rule.Remove();
            }
        }
    }

    XElement Capture()
    {
        var root = Read(working);
        var settings = Portable(root);
        PortableStyles(root,settings);
        foreach (string path in Directory.GetFiles(themes,"*.moretabstheme").OrderBy(p=>p,StringComparer.Ordinal))
            settings.Add(new XElement("pack",new XAttribute("file",Path.GetFileName(path)),new XAttribute("sha",CachedDigest(path))));
        return settings;
    }
    static void CopyPack(string from,string to,XElement pack)
    {
        string expected = CheckedHash((string)pack.Attribute("sha"));
        if (new FileInfo(from).Length > 16*1024*1024) throw new InvalidDataException("Theme is too large.");
        Atomic(to, temp => {
            File.Copy(from,temp);
            if (Digest(temp) != expected || "theme-"+ThemePackage.Read(temp,FileName(pack)=="theme-winter.moretabstheme").Id+".moretabstheme" != FileName(pack))
                throw new InvalidDataException("Theme is damaged or incomplete.");
        });
    }
    void ExportPacks(string folder,XElement settings,CancellationToken cancel)
    {
        Directory.CreateDirectory(folder);
        foreach (var pack in settings.Elements("pack"))
        {
            cancel.ThrowIfCancellationRequested();
            string dest = Blob(folder,pack);
            if (!File.Exists(dest) || CachedDigest(dest) != (string)pack.Attribute("sha"))
                CopyPack(Path.Combine(themes,FileName(pack)),dest,pack);
        }
    }
    XElement Revision(string id)
    {
        var rev = Read(Path.Combine(remote,CheckedHash(id)+".xml"));
        if (rev.Name != "revision" || (string)rev.Attribute("version") != "1" || Id(rev)!=id || rev.Element("settings")==null)
            throw new InvalidDataException("Invalid OneDrive settings revision.");
        return rev;
    }
    string[] Scan(CancellationToken cancel)
    {
        var ids = Directory.GetFiles(remote,"*.xml").Select(Path.GetFileNameWithoutExtension).ToArray();
        var parents = new HashSet<string>();
        foreach (var id in ids)
        {
            cancel.ThrowIfCancellationRequested();
            if (!history.ContainsKey(id))
            {
                var rev=Revision(id);
                dates[id]=(DateTime)rev.Attribute("utc");
                history[id]=rev.Elements("parent").Select(p=>CheckedHash(p.Value)).ToArray();
            }
            parents.UnionWith(history[id]);
        }
        if (parents.Except(ids).Any()) throw new IOException("Waiting for OneDrive to download settings history.");
        return ids.Except(parents).OrderBy(id=>id,StringComparer.Ordinal).ToArray();
    }
    internal readonly Dictionary<string,string> Labels = new Dictionary<string,string>();
    internal string Run(string choice, CancellationToken cancel, Func<bool> stillEnabled)
    {
        // Separate from the working-set lock: OneDrive hydration must never block tab edits.
        using (var syncLock = File.Open(Path.Combine(local,"sync.lock"),FileMode.OpenOrCreate,FileAccess.Write,FileShare.None))
        {
            Applied=false;
            Action check = () => { cancel.ThrowIfCancellationRequested(); if (!stillEnabled()) throw new OperationCanceledException(); };
            check();
            if (!File.Exists(working) || (string)Read(working).Attribute("version")!="5")
                new SessionStore(working,new ThemeCatalog(themes)).Change(s=>true);
            Directory.CreateDirectory(remote);
            var heads = Scan(cancel);
            XElement current;
            using (store.ProfileLock()) current = Capture();
            string here = SettingsId(current);
            if (choice != null && (LocalHash != here || !Heads.SequenceEqual(heads)))
                throw new IOException("Settings changed. Check again before choosing a version.");
            Heads=heads;
            LocalHash=here;
            Conflict=false;
            Earlier=new string[0];
            Labels.Clear();
            var saved = File.Exists(baseline) ? Read(baseline) : new XElement("last");
            var last = (string)saved.Attribute("head");
            if (last != null && !File.Exists(Path.Combine(remote,CheckedHash(last)+".xml")))
                throw new IOException("Waiting for the last synced revision in OneDrive.");
            if (last!=null && (string)saved.Attribute("format")!="2")
            {
                saved.SetAttributeValue("hash",SettingsId(Revision(last).Element("settings")));
                saved.SetAttributeValue("format",2);
                Save(baseline,saved);
            }
            string head = heads.FirstOrDefault();
            var revisions = heads.ToDictionary(h=>h,Revision);
            Earlier=history.Keys.Except(heads).OrderByDescending(k=>dates[k]).Take(10).ToArray();
            foreach (var id in heads.Concat(Earlier))
                Labels[id]=dates[id].ToLocalTime().ToString("G")+" ("+id.Substring(0,6)+")";
            if (choice == null)
            {
                if (heads.Length == 1 && head==last && here==(string)saved.Attribute("hash")) return InSync;
                bool fresh = last==null && here==SettingsId(Portable(SessionStore.Serialize(new WorkingSet { Revision="default" })));
                // A first download can arrive late. Never race it with a blank upload.
                if (fresh && heads.Length==0) return "Waiting for settings or a local change";
                if (fresh && heads.Length==1) choice=head;
                else if (heads.Length == 1 && SettingsId(revisions[head].Element("settings")) == here) choice=head;
                else if (heads.Length == 0 || (heads.Length==1 && head==last)) choice="local";
                else if (heads.Length == 1 && last != null && here==(string)saved.Attribute("hash")) choice=head;
                else { Conflict=true; return "Choose which settings to keep"; }
            }
            bool older=Earlier.Contains(choice);
            if (older) revisions.Add(choice,Revision(choice));
            bool publish = older || choice=="local" || choice=="backup" || heads.Length>1;
            if (choice!="local")
            {
                var selected = choice=="backup" ? Read(Path.Combine(backup,"previous.xml")) : revisions[choice].Element("settings");
                if (SettingsId(selected)!=here)
                {
                    Restore(current,selected,choice=="backup"?backup:remote,check,cancel);
                    current=selected;
                    here=SettingsId(selected);
                    Applied=true;
                }
                head=choice;
            }
            if (publish)
            {
                check();
                ExportPacks(remote,current,cancel);
                var next = new XElement("revision",new XAttribute("version",1),new XAttribute("utc",DateTime.UtcNow),
                    heads.Select(h=>new XElement("parent",h)),current);
                head=Id(next);
                check();
                Save(Path.Combine(remote,head+".xml"),next);
            }
            Save(baseline,new XElement("last",new XAttribute("format",2),new XAttribute("head",head),new XAttribute("hash",here)));
            Heads=new[]{head};
            LocalHash=here;
            return InSync;
        }
    }

    void Restore(XElement before,XElement selected,string source,Action check,CancellationToken cancel)
    {
        var packs = selected.Elements("pack").ToDictionary(FileName);
        if (packs.Count>256 || selected.Name!="settings" || selected.Element("options")==null ||
            selected.Element("bookmarks")==null || selected.Element("floaties")==null ||
            !XNode.DeepEquals(Portable(selected), new XElement("settings",selected.Elements().Where(e=>e.Name!="pack"))))
            throw new InvalidDataException("Invalid settings snapshot.");
        string stage = Directory.CreateDirectory(Path.Combine(local,Guid.NewGuid().ToString("N"))).FullName;
        try
        {
            var prior = before.Elements("pack").ToDictionary(FileName);
            foreach (var pair in packs)
            {
                check();
                if (prior.ContainsKey(pair.Key) && XNode.DeepEquals(prior[pair.Key],pair.Value))
                {
                    File.Copy(Path.Combine(themes,pair.Key),Path.Combine(stage,pair.Key));
                    continue;
                }
                string from = Blob(source,pair.Value);
                if (!File.Exists(from)) throw new IOException("Waiting for OneDrive to download a theme.");
                CopyPack(from,Path.Combine(stage,pair.Key),pair.Value);
            }
            var candidate = new XElement("workingSet",new XAttribute("version",5),new XAttribute("revision",Guid.NewGuid().ToString("N")),
                new XElement("tabs"),Portable(selected).Elements());
            string trial = Path.Combine(stage,"trial.xml");
            Save(trial,candidate);
            var catalog = new ThemeCatalog(stage);
            if (catalog.Installed.Count()!=packs.Count) throw new InvalidDataException("A theme could not be loaded.");
            var validated = new SessionStore(trial,catalog).Read();
            if (validated.Theme.Id != (string)selected.Element("options").Attribute("theme"))
                throw new InvalidDataException("The active theme is missing.");
            ExportPacks(backup,before,cancel);
            using (store.ProfileLock())
            {
                check();
                if (SettingsId(Capture()) != SettingsId(before)) throw new IOException("Settings changed during download. Retrying.");
                var root = Read(working);
                candidate.Element("tabs").ReplaceWith(root.Element("tabs"));
                var old = root.Element("options");
                var opts = candidate.Element("options");
                opts.SetAttributeValue("closedLastTab",(string)old.Attribute("closedLastTab"));
                foreach (var name in session) opts.Add(old.Elements(name));
                Save(Path.Combine(backup,"previous.xml"),before);
                var changed = new List<string>();
                try
                {
                    foreach (string name in prior.Keys.Union(packs.Keys))
                    {
                        if (packs.ContainsKey(name) && prior.ContainsKey(name) && XNode.DeepEquals(prior[name],packs[name])) continue;
                        string target=Path.Combine(themes,name);
                        if (packs.ContainsKey(name)) Atomic(target,p=>File.Copy(Path.Combine(stage,name),p));
                        else File.Delete(target);
                        changed.Add(name);
                    }
                    Save(working,candidate);
                }
                catch
                {
                    foreach (string name in changed)
                    {
                        string target=Path.Combine(themes,name);
                        if (!prior.ContainsKey(name)) File.Delete(target);
                        else Atomic(target,p=>File.Copy(Blob(backup,prior[name]),p));
                    }
                    throw;
                }
                finally { hashes.Clear(); }
            }
        }
        finally { Directory.Delete(stage,true); }
    }
}
