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
    internal IEnumerable<BookmarkNotebook> Notebooks { get { return books.Values; } }
    internal IEnumerable<BookmarkLocation> Sections { get { return branches.Values; } }

    internal BookmarkCatalog(XElement hierarchy)
    {
        foreach (var node in hierarchy.DescendantsAndSelf().Where(n => n.Name.LocalName == "Notebook"))
        {
            var book = BookmarkNotebook.FromXml(node);
            if (book != null) books[book.Id] = book;
        }
        branches = BookmarkLocation.IndexSections(hierarchy, true);
    }

    internal BookmarkNotebook FindNotebook(BookmarkNotebook saved)
    {
        if (saved == null) return null;
        BookmarkNotebook found;
        if (!String.IsNullOrEmpty(saved.Id)) return books.TryGetValue(saved.Id, out found) ? found : null;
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
