using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Xml.Linq;

internal static class BookmarkTreeTests
{
    private static void Check(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }

    internal static void Run(string path)
    {
        var books = new[] { new BookmarkNotebook("A", "Atlas", Color.MediumPurple), new BookmarkNotebook("B", "Atlas", Color.Gold) };
        var folder = new BookmarkLocation(books[0], "Projects", Color.Empty, "folder", true);
        var first = new BookmarkLocation(books[0], "Plans", Color.Teal, "nested", false, new[] { folder.SectionId });
        var second = new BookmarkLocation(books[0], "Plans", Color.Teal, "sibling");
        var third = new BookmarkLocation(books[1], "Plans", Color.Teal, "other");
        var original = new SavedPage("oldPage", "Sketch / Atlas", "", first);
        var sibling = new SavedPage("nextPage", original.Caption, "", second);
        var outside = new SavedPage("otherPage", original.Caption, "", third);

        // A pre-hierarchy bookmark has the notebook ID and a display name for the section.
        File.WriteAllText(path, "<workingSet version='4' revision='old'><tabs/><bookmarks><page id='oldPage' caption='Sketch / Atlas'>" +
            "<notebook id='A' name='Atlas'/><section name='Plans'/></page></bookmarks><floaties/></workingSet>");
        var store = new SessionStore(path);
        var state = store.Read();
        Check(state.IsBookmarked(books[0]) && !state.IsBookmarked(books[1]) && state.BookmarkedNotebooks.Count == 0,
            "An inherited notebook bookmark was lost or merged with a same-name notebook.");
        store.Change(s => s.UpdateBookmarkOwners(new Dictionary<string, BookmarkLocation> { { original.Id, first } }));
        state = new SessionStore(path).Read();
        Check(state.Bookmarks.Single().Location.SameAs(first) && state.IsBookmarked(first) && state.IsBookmarked(folder) &&
            !state.IsBookmarked(second) && state.BookmarkedSections.Count == 0, "A migrated page lost a parent or included a same-name sibling.");
        state = store.Change(s => s.SetBookmarked(original, false));
        var retained = new SessionStore(path).Read().BookmarkedSections.Single();
        Check(!state.IsBookmarked(original) && state.IsBookmarked(first) && state.IsBookmarked(books[0]) &&
            retained.SameAs(first) && retained.RetainedAfterPageRemoval,
            "Removing the last page must leave its section and notebook in the saved file.");
        state = store.Change(s => s.SetBookmarked(first, false));
        Check(!state.IsBookmarked(first) && new SessionStore(path).Read().BookmarkedNotebooks.Single().SameAs(books[0]),
            "Removing the last section must leave its notebook in the saved file.");

        // Independent windows can save an empty notebook, a section and a page without replacing the others.
        Parallel.Invoke(
            () => new SessionStore(path).Change(s => s.SetBookmarked(books[0], true)),
            () => new SessionStore(path).Change(s => s.SetBookmarked(first, true)),
            () => new SessionStore(path).Change(s => s.SetBookmarked(outside, true)));
        state = store.Read();
        Check(state.BookmarkedNotebooks.Single().SameAs(books[0]) && state.BookmarkedSections.Single().SameAs(first) &&
            !state.BookmarkedSections.Single().RetainedAfterPageRemoval &&
            state.Bookmarks.Single().Matches(outside) && state.IsBookmarked(books[1]) && state.IsBookmarked(folder),
            "Concurrent bookmark edits or explicit empty branches did not survive reopening.");
        store.Change(s => s.SetBookmarked(original, true));
        store.Change(s => s.SetBookmarked(sibling, true));
        state = store.Change(s => s.SetBookmarked(folder, false));
        Check(!state.IsBookmarked(folder) && !state.IsBookmarked(first) && !state.IsBookmarked(original) &&
            state.IsBookmarked(sibling) && state.IsBookmarked(outside), "Removing a folder crossed into a same-name section or notebook.");
        state = store.Change(s => s.SetBookmarked(second, false));
        Check(!state.IsBookmarked(sibling) && state.IsBookmarked(books[0]) && state.IsBookmarked(outside),
            "Removing a section also removed an independently bookmarked notebook.");
        store.Change(s => s.SetBookmarked(first, true));
        var renamed = new BookmarkLocation(books[0], "Designs", Color.Maroon, first.SectionId, false, first.AncestorIds);
        store.Change(s => s.UpdateBookmarkBranches(new BookmarkCatalog(books, new[] { renamed })));
        Check(store.Read().BookmarkedSections.Single().SameAs(renamed), "An empty bookmark did not retain its updated section metadata.");
        store.Change(s => s.SetBookmarked(original, true));
        state = store.Change(s => s.SetBookmarked(books[0], false));
        Check(!state.IsBookmarked(books[0]) && state.BookmarkedSections.Count == 0 && state.Bookmarks.Single().Matches(outside),
            "Notebook removal failed to cascade by identity.");
        Check(XElement.Load(path).Attribute("version").Value == "5", "The branch-aware session format was not identified.");
        var unresolved = new SavedPage("legacy", "Sketch / Atlas", "");
        store.Change(s => s.SetBookmarked(unresolved, true));
        state = store.Change(s => s.SetBookmarked(books[1], false));
        Check(state.IsBookmarked(unresolved) && !state.IsBookmarked(books[1]),
            "Removing the only identified notebook also deleted a legacy bookmark with its display name.");
        store.Change(s => s.SetBookmarked(outside, true));
        state = store.Change(s => s.SetBookmarked(unresolved.NotebookForMenu(), false));
        Check(!state.IsBookmarked(unresolved) && state.IsBookmarked(outside),
            "Removing an unresolved name-key heading also deleted a page in an identified notebook.");

        store.Change(s => s.SetBookmarked(first, true));
        store.Change(s => s.SetBookmarked(original, true));
        var moved = new BookmarkLocation(books[1], "Designs", Color.Coral, first.SectionId, false, first.AncestorIds);
        state = store.Change(s => {
            bool changed = s.UpdateBookmarkBranches(new BookmarkCatalog(books, new[] { moved }));
            return s.UpdateBookmarkOwners(new Dictionary<string, BookmarkLocation> { { original.Id, moved } }) || changed;
        });
        Check(!state.IsBookmarked(books[0]) && state.IsBookmarked(moved) && state.IsBookmarked(first) && state.IsBookmarked(folder),
            "A cross-notebook move lost the section or its parent folder's identity.");
        state = store.Change(s => s.SetBookmarked(first, true));
        Check(state.BookmarkedSections.Count == 1 && state.BookmarkedSections[0].SameAs(moved),
            "A stale picker row duplicated a moved bookmark or overwrote its new location.");
        state = store.Change(s => s.SetBookmarked(folder, false));
        Check(!state.IsBookmarked(moved) && !state.IsBookmarked(original) && state.IsBookmarked(outside),
            "A folder removal from an older window missed its moved descendants or removed unrelated pages.");

        // Two pages alone create the entire hierarchy. Deleting their section still leaves its notebook.
        var another = new SavedPage("otherPage2", outside.Caption, "", third);
        store.Change(s => s.SetBookmarked(another, true));
        store.Change(s => s.SetBookmarked(third, false));
        state = new SessionStore(path).Read();
        Check(state.Bookmarks.Count == 0 && state.BookmarkedSections.Count == 0 &&
            state.BookmarkedNotebooks.Single().SameAs(books[1]), "Deleting the last two pages' section also deleted their notebook.");

        // Retain name-only parents from old files until a unique live identity is available.
        var legacySection = new BookmarkLocation(books[0], first.SectionName, first.SectionColor);
        var oldPage = new SavedPage("old", original.Caption, "", legacySection);
        store.Change(s => s.SetBookmarked(oldPage, true));
        store.Change(s => s.SetBookmarked(oldPage, false));
        store.Change(s => s.SetBookmarked(unresolved, true));
        store.Change(s => s.SetBookmarked(unresolved, false));
        var ambiguous = new BookmarkCatalog(books, new[] { first, second });
        state = store.Change(s => s.UpdateBookmarkBranches(ambiguous));
        Check(state.IsBookmarked(unresolved.NotebookForMenu()) && !state.IsBookmarked(first) &&
            state.BookmarkedSections.Single().SameAs(legacySection) && state.BookmarkedSections.Single().RetainedAfterPageRemoval,
            "An ambiguous saved parent was lost or bound to the wrong target.");
        store.Change(s => s.SetBookmarked(first, true));
        store.Change(s => s.SetBookmarked(books[0], true));
        var unique = new BookmarkCatalog(new[] { books[0] }, new[] { first });
        state = store.Change(s => s.UpdateBookmarkBranches(unique));
        Check(state.BookmarkedSections.Single().SameAs(first) && state.BookmarkedSections.Single().RetainedAfterPageRemoval && state.BookmarkedNotebooks.Count == 2 &&
            !state.IsBookmarked(unresolved.NotebookForMenu()), "Resolving a legacy parent duplicated an existing bookmark.");
        Console.WriteLine("PASS durable bookmark parents, page and branch removal, legacy name resolution, nested moves and concurrent edits.");
    }
}
