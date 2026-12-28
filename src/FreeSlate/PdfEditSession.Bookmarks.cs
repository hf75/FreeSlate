using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfEditSession
{
    /// <summary>Give the document this list of bookmarks instead of the one it has. The level of each says below which one it
    /// stands: the last one before it with a smaller level. Bookmarks that were read from <see cref="PdfDocument.Bookmarks"/>
    /// can be among them, in any order and with other values.</summary>
    public void SetBookmarks(IReadOnlyList<PdfBookmark> bookmarks) => Bookmark("Change bookmarks",bookmarks);

    void Bookmark(string name,IReadOnlyList<PdfBookmark> bookmarks)
    {
        ArgumentNullException.ThrowIfNull(bookmarks);
        Step(name,(pdf,plan) => pdf.BuildBookmarks(plan,bookmarks,CancellationToken));
    }

    /// <summary>Add a bookmark, for example <c>new PdfBookmark("Chapter 2",7,0)</c> for page 7.</summary>
    /// <param name="at">Its place in the list of all bookmarks, from zero, or the last one without it. What stands behind it
    /// with a greater level belongs to it then.</param>
    /// <returns>The bookmark as the document has it now.</returns>
    public PdfBookmark AddBookmark(PdfBookmark bookmark,int? at = null)
    {
        ArgumentNullException.ThrowIfNull(bookmark);
        var all = Document.Bookmarks.ToList();
        int place = at ?? all.Count;
        if (place < 0 || place > all.Count) throw new ArgumentOutOfRangeException(nameof(at));
        all.Insert(place,bookmark with { Index = -1 });
        Bookmark("Add bookmark",all);
        return document.Bookmarks[place];
    }

    /// <summary>Change the title, the target or the look of a bookmark.</summary>
    /// <param name="bookmark">A bookmark that was read or returned before, with other values:
    /// <c>session.ChangeBookmark(bookmark with { Title = "Summary" })</c>.</param>
    /// <returns>The bookmark as the document has it now.</returns>
    public PdfBookmark ChangeBookmark(PdfBookmark bookmark)
    {
        ArgumentNullException.ThrowIfNull(bookmark);
        var all = Document.Bookmarks.ToList();
        all[Placed(bookmark)] = bookmark with { Level = all[bookmark.Index].Level };
        Bookmark("Change bookmark",all);
        return document.Bookmarks[bookmark.Index];
    }

    /// <summary>Move a bookmark with everything below it.</summary>
    /// <param name="to">The place in the list of all bookmarks that it has afterwards, from zero.</param>
    /// <param name="level">Its level afterwards.</param>
    /// <returns>The bookmark as the document has it now.</returns>
    public PdfBookmark MoveBookmark(PdfBookmark bookmark,int to,int level)
    {
        ArgumentNullException.ThrowIfNull(bookmark);
        var all = Document.Bookmarks.ToList();
        var (first,count) = Branch(all,Placed(bookmark));
        ArgumentOutOfRangeException.ThrowIfNegative(level);
        if (to < 0 || to > all.Count-count) throw new ArgumentOutOfRangeException(nameof(to));
        var moved = all.GetRange(first,count);
        int by = level-moved[0].Level;
        all.RemoveRange(first,count);
        all.InsertRange(to,moved.Select(b => b with { Level = b.Level+by }));
        Bookmark("Move bookmark",all);
        return document.Bookmarks[to];
    }

    /// <summary>Delete bookmarks with everything below them.</summary>
    public void DeleteBookmarks(params IReadOnlyList<PdfBookmark> bookmarks)
    {
        ArgumentNullException.ThrowIfNull(bookmarks);
        if (bookmarks.Count == 0) return;
        var all = Document.Bookmarks.ToList();
        var gone = new HashSet<int>();
        foreach (var bookmark in bookmarks)
        {
            var (first,count) = Branch(all,Placed(bookmark));
            gone.UnionWith(Enumerable.Range(first,count));
        }
        Bookmark(gone.Count == 1 ? "Delete bookmark" : "Delete bookmarks",all.Where(b => !gone.Contains(b.Index)).ToArray());
    }

    /// <summary>Add a bookmark for every heading of a tagged document, below each other like the headings. A document
    /// without tags has none, and nothing changes.</summary>
    /// <param name="levels">How many levels of headings count.</param>
    /// <returns>The new bookmarks.</returns>
    public IReadOnlyList<PdfBookmark> BookmarkHeadings(int levels = 6)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(levels,1);
        var found = Document.HeadingBookmarks(levels,CancellationToken);
        if (found.Count == 0) return [];
        int before = document.Bookmarks.Count;
        Bookmark("Add bookmarks for headings",[..document.Bookmarks,..found]);
        return document.Bookmarks.Skip(before).ToArray();
    }

    // Where a bookmark stands that was read before.
    int Placed(PdfBookmark bookmark)
    {
        ArgumentNullException.ThrowIfNull(bookmark);
        if (bookmark.Index < 0) throw new ArgumentException("Expected a bookmark that was read from the document.",nameof(bookmark));
        if (bookmark.Index >= Document.Bookmarks.Count) throw new InvalidOperationException("The document does not have this bookmark any more.");
        return bookmark.Index;
    }

    static (int First,int Count) Branch(List<PdfBookmark> all,int first)
    {
        int end = first+1;
        while (end < all.Count && all[end].Level > all[first].Level) end++;
        return (first,end-first);
    }
}
