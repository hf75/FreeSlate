using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Pages that follow each other and make a file of their own (<see cref="PdfEditSession.ExtractPages"/>).
/// The title is the one of the bookmark they begin at.</summary>
public sealed record PdfPart(int First,int Last,string? Title = null)
{
    /// <summary>The numbers of the pages.</summary>
    public IReadOnlyList<int> Pages => Enumerable.Range(First,Last-First+1).ToArray();
}

public sealed partial class PdfEditSession
{
    /// <summary>Where to split the document so that no part has more than the given number of pages. Splitting changes
    /// nothing: every part becomes a document of its own with <see cref="ExtractPages"/>.</summary>
    public IReadOnlyList<PdfPart> SplitByPages(int count)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(count,1);
        int pages = PageCount;
        return Enumerable.Range(0,(pages-1)/count+1).Select(i => new PdfPart(i*count+1,(int)Math.Min(pages,(i+1L)*count))).ToArray();
    }

    /// <summary>Where to split the document so that a part begins at every page that a bookmark leads to. With one level
    /// only the bookmarks count that stand below no other one. What comes before the first of them is a part without a title.</summary>
    /// <inheritdoc cref="SplitByPages"/>
    public IReadOnlyList<PdfPart> SplitByBookmarks(int levels = 1)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(levels,1);
        // The first of several bookmarks for one page gives the title.
        var starts = Document.Bookmarks.Where(b => b.Level < levels && b.Page != null).GroupBy(b => b.Page!.Value)
            .Select(g => (Page:g.Key,Title:(string?)g.First().Title)).OrderBy(s => s.Page).ToList();
        if (starts.Count == 0 || starts[0].Page > 1) starts.Insert(0,(1,null));
        return starts.Select((s,i) => new PdfPart(s.Page,i+1 < starts.Count ? starts[i+1].Page-1 : PageCount,s.Title)).ToArray();
    }

    /// <summary>Where to split the document so that no file is larger than the given number of bytes. The files are made
    /// for it, but not kept. A page that needs more on its own is a part for itself.</summary>
    /// <param name="bytes">The most bytes that a file can have.</param>
    /// <param name="options">How the parts will be saved.</param>
    /// <inheritdoc cref="SplitByPages"/>
    public IReadOnlyList<PdfPart> SplitBySize(long bytes,PdfSaveOptions? options = null)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(bytes,1);
        var parts = new List<PdfPart>();
        double page = Math.Max(1,(double)states[at].Length/PageCount);
        for (int first = 1; first <= PageCount;)
        {
            // The most pages that are known to fit, and the fewest that are known not to.
            var (fits,size,over,more) = (0,0L,PageCount-first+2,0L);
            for (int round = 0; over-fits > 1; round++)
            {
                // Fonts and other things that all pages share make the first page dearer than the ones after it.
                double wanted = fits > 0 && more > 0 ? fits+(double)(bytes-size)/(more-size)*(over-fits) :
                    fits > 0 ? fits+Math.Max(1,(bytes-size)/(size/(double)fits)) : more > 0 ? over*(double)bytes/more : bytes/page;
                int count = (int)Math.Clamp(round < 6 ? wanted : (fits+over)/2,fits+1,over-1);
                long measured = Measure(first,first+count-1);
                if (measured <= bytes) (fits,size) = (count,measured);
                else (over,more) = (count,measured);
                // Close enough: a few pages more would not make fewer files.
                if (fits > 0 && size >= bytes*0.95) break;
            }
            int last = first+Math.Max(1,fits)-1;
            if (size > 0) page = (double)size/fits;
            parts.Add(new(first,last));
            first = last+1;
        }
        return parts;

        long Measure(int first,int last)
        {
            using var part = ExtractPages(new PdfPart(first,last).Pages);
            return part.document.Rewritten(options ?? new(),true,CancellationToken).LongLength;
        }
    }
}
