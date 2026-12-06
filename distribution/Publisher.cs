using System;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;

internal static class Publisher
{
    private static int Main(string[] args)
    {
        try
        {
            if (args.Length == 3 && args[0] == "key")
            {
                Directory.CreateDirectory(Path.GetDirectoryName(args[1]));
                using (var rsa = Release.Rsa())
                {
                    if (!File.Exists(args[1]))
                    {
                        byte[] secret = ProtectedData.Protect(Encoding.UTF8.GetBytes(rsa.ToXmlString(true)), null, DataProtectionScope.CurrentUser);
                        using (var key = new FileStream(args[1], FileMode.CreateNew, FileAccess.Write, FileShare.None))
                            key.Write(secret, 0, secret.Length);
                    }
                    rsa.FromXmlString(Private(args[1]));
                    File.WriteAllText(args[2], rsa.ToXmlString(false));
                }
                return 0;
            }
            if (args.Length != 5 || args[0] != "publish") throw new ArgumentException("Expected publish key feed channel setup");
            string feed = args[2], channel = args[3];
            Release.CheckChannel(channel);
            var assembly = Assembly.Load(File.ReadAllBytes(args[4]));
            XElement build;
            string pinned;
            using (var data = assembly.GetManifestResourceStream("build.xml")) build = XElement.Load(data);
            using (var input = new StreamReader(assembly.GetManifestResourceStream("publisher.xml"))) pinned = input.ReadToEnd().Trim();
            var r = new Release { Channel = channel, Tray = Release.ParseVersion((string)build.Attribute("tray")), Tabs = Release.ParseVersion((string)build.Attribute("tabs")) };
            string dir = Directory.CreateDirectory(Path.Combine(feed, channel)).FullName;
            using (new FileStream(Path.Combine(dir, "publish.lock"), FileMode.OpenOrCreate, FileAccess.Write, FileShare.None))
            using (var rsa = Release.Rsa())
            using (var package = File.OpenRead(args[4]))
            {
                rsa.FromXmlString(Private(args[1]));
                if (pinned != rsa.ToXmlString(false)) throw new InvalidOperationException("Setup uses a different publisher key.");
                r.Length = package.Length;
                r.Digest = Release.Hash(package);
                string manifest = Path.Combine(dir, "release.xml");
                if (File.Exists(manifest))
                {
                    var old = Release.Read(feed, channel, rsa.ToXmlString(false));
                    if (old.Tray > r.Tray || old.Tabs > r.Tabs || (old.Tray == r.Tray && old.Tabs == r.Tabs && old.Digest != r.Digest))
                        throw new InvalidOperationException("Published versions are immutable. Increase the changed module version.");
                }
                string target = Directory.CreateDirectory(Path.Combine(feed, "builds", r.Folder)).FullName;
                string exe = Path.Combine(target, "MoreNotesSetup.exe");
                if (!File.Exists(exe))
                {
                    string tmp = exe + "." + Guid.NewGuid().ToString("N");
                    try
                    {
                        package.Position = 0;
                        using (var output = File.Create(tmp)) package.CopyTo(output);
                        try { File.Move(tmp, exe); } catch (IOException) { if (!File.Exists(exe)) throw; }
                    }
                    finally { if (File.Exists(tmp)) File.Delete(tmp); }
                }
                using (var existing = File.OpenRead(exe))
                    if (Release.Hash(existing) != r.Digest) throw new IOException("Existing versioned installer differs.");
                string sig = Convert.ToBase64String(rsa.SignData(Release.Payload(channel, r.Tray, r.Tabs, r.Digest, r.Length), "SHA256"));
                var xml = new XElement("release", new XAttribute("format", 1), new XAttribute("channel", channel),
                    new XAttribute("tray", r.Tray), new XAttribute("tabs", r.Tabs), new XAttribute("sha256", r.Digest),
                    new XAttribute("bytes", r.Length), sig);
                string next = manifest + "." + Guid.NewGuid().ToString("N");
                try
                {
                    xml.Save(next);
                    if (File.Exists(manifest)) File.Replace(next, manifest, null); else File.Move(next, manifest);
                }
                finally { if (File.Exists(next)) File.Delete(next); }
                // First-time installs have a memorable path. Updates always use the signed, immutable path.
                string entry = Path.Combine(dir, "MoreNotesSetup.exe");
                string pending = entry + "." + Guid.NewGuid().ToString("N");
                try
                {
                    File.Copy(exe, pending);
                    if (File.Exists(entry)) File.Replace(pending, entry, null); else File.Move(pending, entry);
                }
                finally { if (File.Exists(pending)) File.Delete(pending); }
                Console.WriteLine(exe);
            }
            return 0;
        }
        catch (Exception e) { Console.Error.WriteLine(e.Message); return 1; }
    }

    private static string Private(string file)
    {
        return Encoding.UTF8.GetString(ProtectedData.Unprotect(File.ReadAllBytes(file), null, DataProtectionScope.CurrentUser));
    }
}

