using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using Microsoft.Win32;

internal sealed class Release
{
    internal string Channel, Digest;
    internal Version Tray, Tabs;
    internal long Length;
    internal static readonly string[] Modules = { "MoreTabs", "MoreNotes.Tray" };
    internal const string Preferences = @"Software\MoreNotes\Updates";

    internal static Version ParseVersion(string value)
    {
        Version v;
        if (!Version.TryParse(value, out v) || v.Revision != -1 || v.Build < 0 ||
            v.Major > 255 || v.Minor > 255 || v.Build > 65535 || v.ToString() != value)
            throw new InvalidDataException("Invalid installer version.");
        return v;
    }

    internal static void CheckChannel(string channel)
    {
        if (channel != "Dev" && channel != "Stable") throw new InvalidDataException("Unknown release channel.");
    }

    internal static string Resource(string name)
    {
        using (var input = Assembly.GetExecutingAssembly().GetManifestResourceStream(name))
        using (var reader = new StreamReader(input)) return reader.ReadToEnd().Trim();
    }

    internal static string Hash(Stream stream)
    {
        using (var sha = SHA256.Create()) return BitConverter.ToString(sha.ComputeHash(stream)).Replace("-", "");
    }

    internal static RSACryptoServiceProvider Rsa()
    {
        var rsa = new RSACryptoServiceProvider(3072, new CspParameters(24) { Flags = CspProviderFlags.CreateEphemeralKey });
        return rsa;
    }

    internal static byte[] Payload(string channel, Version tray, Version tabs, string digest, long length)
    {
        return Encoding.ASCII.GetBytes(String.Join("\n", new[] { "MoreNotes-1", channel, tray.ToString(), tabs.ToString(),
            digest, length.ToString(CultureInfo.InvariantCulture) }));
    }

    internal static Release Read(string directory, string channel, string publicKey)
    {
        CheckChannel(channel);
        string file = Path.Combine(directory, channel, "release.xml");
        var options = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 32768 };
        XElement root;
        using (var input = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete))
        using (var reader = XmlReader.Create(input, options)) root = XElement.Load(reader);
        if (root.Name != "release" || (string)root.Attribute("format") != "1" || (string)root.Attribute("channel") != channel)
            throw new InvalidDataException("Release does not match the selected channel.");
        var r = new Release { Channel = channel, Tray = ParseVersion((string)root.Attribute("tray")), Tabs = ParseVersion((string)root.Attribute("tabs")),
            Digest = (string)root.Attribute("sha256"), Length = (long)root.Attribute("bytes") };
        if (r.Length < 1 || r.Length > 512L * 1024 * 1024 || !Regex.IsMatch(r.Digest, @"\A[0-9A-F]{64}\z"))
            throw new InvalidDataException("Invalid package size or digest.");
        using (var rsa = Rsa())
        {
            rsa.FromXmlString(publicKey);
            if (!rsa.VerifyData(Payload(channel, r.Tray, r.Tabs, r.Digest, r.Length), "SHA256", Convert.FromBase64String(root.Value)))
                throw new InvalidDataException("The publisher signature is invalid.");
        }
        return r;
    }

    internal string Folder { get { return "tray-" + Tray + "_tabs-" + Tabs + "_" + Digest; } }

    internal string Stage(string feed, string directory)
    {
        Directory.CreateDirectory(directory);
        string dest = Path.Combine(directory, "MoreNotesSetup.exe");
        bool created = false;
        try
        {
            using (var input = File.OpenRead(Path.Combine(feed, "builds", Folder, "MoreNotesSetup.exe")))
            using (var output = new FileStream(dest, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            {
                created = true;
                if (input.Length != Length) throw new InvalidDataException("The installer size differs from the signed release.");
                byte[] buffer = new byte[81920];
                int read;
                while ((read = input.Read(buffer, 0, buffer.Length)) != 0)
                {
                    if (output.Position + read > Length) throw new InvalidDataException("The installer changed during download.");
                    output.Write(buffer, 0, read);
                }
                output.Position = 0;
                if (output.Length != Length || Hash(output) != Digest) throw new InvalidDataException("Installer verification failed.");
            }
            return dest;
        }
        catch { if (created) File.Delete(dest); throw; }
    }

    internal static string Setting(string key, string fallback)
    {
        using (var k = Registry.CurrentUser.OpenSubKey(Preferences))
            return k == null ? fallback : (k.GetValue(key) as string ?? fallback);
    }

    internal static void Save(string key, string value)
    {
        using (var k = Registry.CurrentUser.CreateSubKey(Preferences)) k.SetValue(key, value);
    }

    internal static Version Installed(string module)
    {
        using (var k = Registry.CurrentUser.OpenSubKey(@"Software\MoreNotes\Modules\" + module))
        {
            if (k == null || k.GetValue("Version") == null) return null;
            return ParseVersion((string)k.GetValue("Version"));
        }
    }

    internal static ProcessStartInfo InstalledLauncher(string module)
    {
        using (var k = Registry.CurrentUser.OpenSubKey(@"Software\MoreNotes\Modules\" + module))
        {
            string path = k == null ? null : k.GetValue("Executable") as string;
            if (String.IsNullOrEmpty(path) || !File.Exists(path)) return null;
            return new ProcessStartInfo(path, module == "MoreTabs" ? "--installed" : "") { UseShellExecute = false };
        }
    }

    internal static void StartInstalled(string module)
    {
        var launch = InstalledLauncher(module);
        if (launch != null)
            using (Process.Start(launch)) { }
    }
}

