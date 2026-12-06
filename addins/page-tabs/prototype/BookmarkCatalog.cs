using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;

internal interface IBookmarkCatalog
{
    BookmarkCatalog ReadBookmarkCatalog(bool refresh = false);
}

// OneNote's sections hierarchy includes notebooks and section groups with no pages.
internal sealed class BookmarkCatalog
{
    private readonly Dictionary<string, BookmarkNotebook> books = new Dictionary<string, BookmarkNotebook>();
    private readonly Dictionary<string, BookmarkLocation> branches;
    internal IEnumerable<string> LocalNotebookPaths
    {
        get { return books.Values.Select(b => b.Path).Where(p => p.Length != 0 && !NotebookDiscovery.Cloud(p)); }
    }
    internal BookmarkCatalog(XElement hierarchy)
        : this(hierarchy.DescendantsAndSelf().Where(n => n.Name.LocalName == "Notebook")
            .Select(n => BookmarkNotebook.FromXml(n)).Where(book => book != null), BookmarkLocation.IndexSections(hierarchy, true))
    {
    }

    internal BookmarkCatalog(IEnumerable<BookmarkNotebook> notebooks, IEnumerable<BookmarkLocation> sections)
        : this(notebooks, sections.ToDictionary(s => s.SectionId, StringComparer.Ordinal))
    {
    }

    private BookmarkCatalog(IEnumerable<BookmarkNotebook> notebooks, Dictionary<string, BookmarkLocation> sections)
    {
        foreach (var book in notebooks) books[book.Id] = book;
        branches = sections;
    }

    internal BookmarkNotebook FindNotebook(BookmarkNotebook saved)
    {
        if (saved == null) return null;
        BookmarkNotebook found;
        if (!String.IsNullOrEmpty(saved.Id) && books.TryGetValue(saved.Id, out found)) return found;
        if (saved.Path.Length != 0) return books.Values.FirstOrDefault(b => NotebookDiscovery.SameLocation(b.Path, saved.Path));
        if (!String.IsNullOrEmpty(saved.Id)) return null;
        var matches = books.Values.Where(book => String.Equals(book.Name, saved.Name, StringComparison.OrdinalIgnoreCase))
            .Take(2).ToArray();
        return matches.Length == 1 ? matches[0] : null;
    }

    internal BookmarkLocation SectionForId(string id)
    {
        BookmarkLocation found;
        return !String.IsNullOrEmpty(id) && branches.TryGetValue(id, out found) ? found : null;
    }

    internal BookmarkLocation FindSection(BookmarkLocation saved)
    {
        if (saved == null) return null;
        if (!String.IsNullOrEmpty(saved.SectionId)) return SectionForId(saved.SectionId);
        var notebook = FindNotebook(saved.Notebook);
        if (notebook == null || String.IsNullOrEmpty(saved.SectionName)) return null;
        // Older bookmarks recorded only a section name. Two same-named sections can
        // live in different section groups. A scoped picker must never guess which.
        var matches = branches.Values.Where(s => s.Notebook.Id == notebook.Id && s.IsSectionGroup == saved.IsSectionGroup &&
            String.Equals(s.SectionName, saved.SectionName, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray();
        return matches.Length == 1 ? matches[0] : null;
    }
}
