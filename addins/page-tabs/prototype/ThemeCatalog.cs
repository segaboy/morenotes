using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;

internal sealed class ThemeCatalog
{
    private readonly string folder;
    private sealed class Entry
    {
        internal DateTime Modified;
        internal long Length;
        internal ThemeDefinition Theme;
    }
    private readonly Dictionary<string, Entry> files = new Dictionary<string, Entry>(StringComparer.OrdinalIgnoreCase);
    internal int Revision { get; private set; }
    private static readonly string[] legacyIds = { "alf", "dream-theater", "marillion", "racecar", "robocop", "zappa" };
    private static readonly string[] bundledLegacyIds = legacyIds.Where(id =>
        typeof(ThemeCatalog).Assembly.GetManifestResourceInfo(id + ".moretabstheme") != null).ToArray();
    private static readonly Lazy<ThemeDefinition[]> sampleModules = new Lazy<ThemeDefinition[]>(() => bundledLegacyIds.Select(id => {
        using (var stream = typeof(ThemeCatalog).Assembly.GetManifestResourceStream(id + ".moretabstheme"))
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Read)) return ThemePackage.Read(archive);
    }).ToArray());

    internal ThemeCatalog(string folder)
    {
        this.folder = folder;
        if (folder == null)
            foreach (var module in sampleModules.Value) files.Add(module.Id, new Entry { Theme = module });
        Refresh();
    }

    // Called under the profile's write lock. Mark new profiles too, so the second launch cannot seed legacy modules.
    internal void MigrateLegacy(bool existingProfile)
    {
        string marker = Path.Combine(folder, "legacy-modules-v1");
        if (File.Exists(marker)) return;
        Directory.CreateDirectory(folder);
        if (existingProfile)
            foreach (var id in bundledLegacyIds)
            {
                string dest = Path.Combine(folder, "theme-" + id + ".moretabstheme");
                if (File.Exists(dest)) continue;
                string temp = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".tmp");
                try
                {
                    using (var source = typeof(ThemeCatalog).Assembly.GetManifestResourceStream(id + ".moretabstheme"))
                    using (var output = File.Create(temp)) source.CopyTo(output);
                    File.Move(temp, dest);
                }
                finally { if (File.Exists(temp)) File.Delete(temp); }
            }
        File.WriteAllText(marker, "");
        Refresh();
    }

    internal static string Canonical(string id)
    {
        if (id == "DreamTheater") return "dream-theater";
        if (id != null && legacyIds.Contains(id.ToLowerInvariant())) return id.ToLowerInvariant();
        return id;
    }

    internal ArtChoice<T>? ReadChoice<T>(string text, ThemeDefinition legacy, Func<ThemeDefinition, ArtChoice<T>> contribution) where T : struct
    {
        if (String.IsNullOrEmpty(text)) return null;
        int slash = text.IndexOf('/');
        string slot = slash < 0 ? text : text.Substring(slash + 1);
        if (!Enum.IsDefined(typeof(T), slot)) return null;
        T value = (T)Enum.Parse(typeof(T), slot);
        var owner = slash < 0 ? legacy : Resolve(text.Substring(0, slash));
        if (owner != null)
        {
            var choice = contribution(owner);
            if (choice.Provider != null && choice.Slot.Equals(value)) return choice;
        }
        if (slash >= 0) return null;
        return new ArtChoice<T>(value, null);
    }

    internal bool Uninstall(ThemeDefinition theme)
    {
        if (theme == null || theme.Class == ThemeClass.Default || !Installed.Contains(theme)) return false;
        if (folder == null) files.Remove(theme.Id);
        else
        {
            string path = Path.Combine(folder, FileName(theme));
            File.Delete(path);
            files.Remove(path);
        }
        Revision++;
        return true;
    }
    internal IEnumerable<ThemeDefinition> Installed
    {
        get { return files.Values.Where(e => e.Theme != null).Select(e => e.Theme).OrderBy(t => t.Name, StringComparer.CurrentCultureIgnoreCase).ThenBy(t => t.Id); }
    }
    internal ThemeDefinition Resolve(string id)
    {
        id = Canonical(id);
        return ThemeDefinition.BuiltIns.FirstOrDefault(t => t.Id == id) ?? Installed.FirstOrDefault(t => t.Id == id);
    }

    internal void Refresh()
    {
        if (folder == null) return;
        var paths = Directory.Exists(folder) ? Directory.GetFiles(folder, "*.moretabstheme") : new string[0];
        foreach (string missing in files.Keys.Except(paths, StringComparer.OrdinalIgnoreCase).ToArray())
        {
            files.Remove(missing);
            Revision++;
        }
        foreach (string path in paths)
        {
            var file = new FileInfo(path);
            Entry prior;
            if (!file.Exists || (files.TryGetValue(path, out prior) && prior.Modified == file.LastWriteTimeUtc && prior.Length == file.Length)) continue;
            var entry = new Entry { Modified = file.LastWriteTimeUtc, Length = file.Length };
            try
            {
                // Lowercase "winter" was a legal user ID before Winter became a default.
                var theme = ThemePackage.Read(path, Path.GetFileName(path) == "theme-winter.moretabstheme", catalogOnly: true);
                if (Path.GetFileName(path) == FileName(theme)) entry.Theme = theme;
            }
            catch (InvalidDataException) { }
            catch (IOException) { continue; }
            catch (UnauthorizedAccessException) { continue; }
            files[path] = entry;
            Revision++;
        }
    }

    private static string FileName(ThemeDefinition theme) { return "theme-" + theme.Id + ".moretabstheme"; }
    internal ThemeDefinition Install(string path)
    {
        if (folder == null) throw new InvalidOperationException("Theme installation requires a user theme folder.");
        Directory.CreateDirectory(folder);
        string temp = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".tmp");
        try
        {
            using (var input = File.OpenRead(path))
            using (var output = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                if (input.Length > ThemePackage.MaxArchiveBytes) throw new InvalidDataException("The package exceeds 16 MiB.");
                input.CopyTo(output);
            }
            var theme = ThemePackage.Read(temp, File.Exists(Path.Combine(folder, "theme-winter.moretabstheme")));
            string dest = Path.Combine(folder, FileName(theme));
            try { File.Move(temp, dest); }
            catch (IOException)
            {
                if (!File.Exists(dest)) throw;
                File.Replace(temp, dest, null);
            }
            var installed = new FileInfo(dest);
            files[dest] = new Entry { Modified = installed.LastWriteTimeUtc, Length = installed.Length, Theme = theme };
            Revision++;
            return theme;
        }
        finally { if (File.Exists(temp)) File.Delete(temp); }
    }
}
