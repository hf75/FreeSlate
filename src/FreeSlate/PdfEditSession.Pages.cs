using System.Globalization;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>Pages of a document that are joined with others, all of them without a list of numbers. The title is
/// the one of a bookmark that leads to the first of them.</summary>
public sealed record PdfPageSource(PdfDocument Document,IReadOnlyList<int>? Pages = null,string? Title = null);

/// <summary>How the numbers of page labels are written. None shows the prefix alone.</summary>
public enum PdfLabelStyle { None, Decimal, UpperRoman, LowerRoman, UpperLetters, LowerLetters }

public sealed partial class PdfEditSession
{
    static string Named(string one,string several,IReadOnlyCollection<int> pages) => pages.Count == 1
        ? one+" "+pages.First().ToString(CultureInfo.InvariantCulture) : several;

    int[] Checked(IReadOnlyList<int> pages)
    {
        ArgumentNullException.ThrowIfNull(pages);
        ObjectDisposedException.ThrowIf(disposed,this);
        if (pages.Any(n => n < 1 || n > PageCount)) throw new ArgumentOutOfRangeException(nameof(pages),$"Expected page numbers from 1 to {PageCount}.");
        if (pages.Distinct().Count() != pages.Count) throw new ArgumentException("A page is named twice.",nameof(pages));
        return [..pages];
    }

    /// <summary>Take pages out of the document, with all that leads to them: links and bookmarks, named places, form
    /// fields that stand on no other page, and what the tags say about them. A bookmark that has others below it stays
    /// as their heading. The other pages keep their page labels. At least one page has to be left.</summary>
    public void DeletePages(params IReadOnlyList<int> pages)
    {
        var numbers = Checked(pages);
        Step(Named("Delete page","Delete pages",numbers),(pdf,plan) => pdf.BuildPageDeletion(plan,numbers,CancellationToken));
    }

    /// <summary>Move pages, in the order they are named, so that the first of them gets the given number.
    /// Every page keeps its page label.</summary>
    public void MovePages(IReadOnlyList<int> pages,int to)
    {
        var numbers = Checked(pages);
        if (numbers.Length == 0) return;
        if (to < 1 || to > PageCount-numbers.Length+1) throw new ArgumentOutOfRangeException(nameof(to));
        var order = Enumerable.Range(1,PageCount).Except(numbers).ToList();
        order.InsertRange(to-1,numbers);
        Step(Named("Move page","Move pages",numbers),(pdf,plan) => pdf.BuildPageOrder(plan,order,CancellationToken));
    }

    /// <summary>Give all pages another order at once. Every page is named once, by its number so far.</summary>
    public void ArrangePages(IReadOnlyList<int> order)
    {
        var numbers = Checked(order);
        if (numbers.Length != PageCount) throw new ArgumentException("Expected every page of the document once.",nameof(order));
        Step("Arrange pages",(pdf,plan) => pdf.BuildPageOrder(plan,numbers,CancellationToken));
    }

    /// <summary>Turn pages clockwise by a multiple of 90 degrees, or counterclockwise by a negative one.</summary>
    public void RotatePages(IReadOnlyList<int> pages,int by)
    {
        if (by % 90 != 0) throw new ArgumentOutOfRangeException(nameof(by),"Expected a multiple of 90 degrees.");
        var numbers = Checked(pages);
        Step(Named("Rotate page","Rotate pages",numbers),(pdf,plan) =>
            pdf.BuildPages(plan,numbers.Select(n => new PdfPageEdit(n) { Rotation = pdf.PageInfo(n).Rotation+by%360 }).ToArray(),CancellationToken));
    }

    /// <summary>Set the visible area of pages. What lies outside of it is hidden and not removed: it can be shown again,
    /// and everybody can find it. The rectangle is given in the coordinates of the page's boxes (<see cref="PdfPageInfo"/>).</summary>
    public void CropPages(IReadOnlyList<int> pages,PdfPageRectangle area)
    {
        var numbers = Checked(pages);
        Step(Named("Crop page","Crop pages",numbers),(pdf,plan) =>
            pdf.BuildPages(plan,numbers.Select(n => new PdfPageEdit(n) { CropBox = area }).ToArray(),CancellationToken));
    }

    /// <summary>Change the geometry of pages: rotation, boxes, the size of their unit.</summary>
    public void EditPages(params IReadOnlyList<PdfPageEdit> edits)
    {
        ArgumentNullException.ThrowIfNull(edits);
        Step("Change pages",(pdf,plan) => pdf.BuildPages(plan,edits,CancellationToken));
    }

    /// <summary>Insert an empty page that gets the given number. The size is in points (A4 without one).</summary>
    public void InsertBlankPage(int at,double width = 595.28,double height = 841.89)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        if (at < 1 || at > PageCount+1) throw new ArgumentOutOfRangeException(nameof(at));
        if (!(width is >= 1 and <= 14400)) throw new ArgumentOutOfRangeException(nameof(width),"Expected a length from 1 to 14400 points.");
        if (!(height is >= 1 and <= 14400)) throw new ArgumentOutOfRangeException(nameof(height),"Expected a length from 1 to 14400 points.");
        Step("Insert page",(pdf,plan) => pdf.BuildBlankPage(plan,at,width,height,CancellationToken));
    }

    /// <summary>Insert pages of another document, all of them without a list, so that the first one gets the given
    /// number. Text, fonts and pictures come along as they are stored, with links, comments, form fields, layers,
    /// tags and the bookmarks that lead to the pages. A link to a page that does not come along is left out. A field
    /// whose name the document has already gets another one, so that both keep their values. What is seen of a
    /// signature becomes a part of the page, because it only vouches for the document it was made in.</summary>
    public void InsertPages(int at,PdfDocument source,IReadOnlyList<int>? pages = null,PdfImportOptions? options = null)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(source);
        if (at < 1 || at > PageCount+1) throw new ArgumentOutOfRangeException(nameof(at));
        int[] numbers = pages == null ? Enumerable.Range(1,source.PageCount).ToArray() : [..pages];
        Step(numbers.Length == 1 ? "Insert page" : "Insert pages",(pdf,plan) =>
            pdf.BuildPageInsertion(plan,at,source,numbers,options ?? PdfImportOptions.Default,CancellationToken));
    }

    /// <summary>Double pages, so that the first of the new ones gets the given number. They share fonts and pictures
    /// with the old ones. Comments and form fields are doubled as well, the fields under other names.</summary>
    public void DuplicatePages(IReadOnlyList<int> pages,int at)
    {
        var numbers = Checked(pages);
        if (at < 1 || at > PageCount+1) throw new ArgumentOutOfRangeException(nameof(at));
        Step(Named("Duplicate page","Duplicate pages",numbers),(pdf,plan) =>
            pdf.BuildPageInsertion(plan,at,pdf,numbers,PdfImportOptions.Default,CancellationToken));
    }

    /// <summary>Let pages, beginning with the given one, show what pages of another document show, all of them without a
    /// list. The comments on those come along. What leads to the old pages and what can be done on them stays: links,
    /// bookmarks, form fields, page labels and the comments that are there already.</summary>
    public void ReplacePages(int first,PdfDocument source,IReadOnlyList<int>? pages = null,PdfImportOptions? options = null)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(source);
        int[] numbers = pages == null ? Enumerable.Range(1,source.PageCount).ToArray() : [..pages];
        if (first < 1 || first > PageCount-numbers.Length+1) throw new ArgumentOutOfRangeException(nameof(first));
        Step(numbers.Length == 1 ? "Replace page" : "Replace pages",(pdf,plan) =>
            pdf.BuildPageReplacement(plan,first,source,numbers,options ?? PdfImportOptions.Default,CancellationToken));
    }

    /// <summary>A new document with some of the pages, in the order they are named. It has everything that concerns
    /// them and says the same about itself, and nothing of the other pages is left in it. It has no password.</summary>
    public PdfEditSession ExtractPages(IReadOnlyList<int> pages,PdfImportOptions? options = null)
    {
        var numbers = Checked(pages);
        if (numbers.Length == 0) throw new ArgumentException("Expected a page.",nameof(pages));
        return Begin(PdfDocument.Joined([(document,numbers,options ?? PdfImportOptions.Default)],CancellationToken));
    }

    /// <summary>A new document with one empty page. The size is in points (A4 without one).</summary>
    public static PdfEditSession Create(double width = 595.28,double height = 841.89)
    {
        if (!(width is >= 1 and <= 14400)) throw new ArgumentOutOfRangeException(nameof(width),"Expected a length from 1 to 14400 points.");
        if (!(height is >= 1 and <= 14400)) throw new ArgumentOutOfRangeException(nameof(height),"Expected a length from 1 to 14400 points.");
        return new(PdfDocument.Blank(width,height)) { saved = -1 };
    }

    /// <summary>Join documents, or some pages of them, to a new one. Everything that <see cref="InsertPages"/>
    /// describes comes along. With titles every part gets a bookmark that has its own ones below it. The documents
    /// themselves are not changed.</summary>
    public static PdfEditSession Combine(IReadOnlyList<PdfPageSource> parts,PdfImportOptions? options = null,CancellationToken token = default)
    {
        ArgumentNullException.ThrowIfNull(parts);
        options ??= PdfImportOptions.Default;
        return Begin(PdfDocument.Joined(parts.Select(p => (p.Document,p.Pages ?? Enumerable.Range(1,p.Document.PageCount).ToArray(),
            p.Title == null ? options : options with { Heading = p.Title })).ToArray(),token));
    }

    /// <summary>Join files to a new document, with a bookmark for each of them that is called like the file.</summary>
    public static PdfEditSession CombineFiles(params IReadOnlyList<string> paths)
    {
        ArgumentNullException.ThrowIfNull(paths);
        var documents = new List<PdfDocument>();
        try
        {
            foreach (string path in paths) documents.Add(PdfDocument.Open(path));
            return Combine(documents.Select((d,i) => new PdfPageSource(d,Title:Path.GetFileNameWithoutExtension(paths[i]))).ToArray());
        }
        finally
        {
            foreach (var document in documents) document.Dispose();
        }
    }

    // A document that is not in any file yet.
    static PdfEditSession Begin(byte[] bytes)
    {
        using var stream = new MemoryStream(bytes,writable:false);
        var session = Start(PdfDocument.Open(stream));
        session.saved = -1;
        return session;
    }

    /// <summary>Number pages from one to another as a reader shows them, for example i, ii, iii or A-1, A-2.
    /// The other pages keep their labels.</summary>
    public void LabelPages(int first,int last,PdfLabelStyle style,string prefix = "",int start = 1)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        ArgumentNullException.ThrowIfNull(prefix);
        if (first < 1 || first > PageCount) throw new ArgumentOutOfRangeException(nameof(first));
        if (last < first || last > PageCount) throw new ArgumentOutOfRangeException(nameof(last));
        ArgumentOutOfRangeException.ThrowIfLessThan(start,1);
        string code = style switch
        {
            PdfLabelStyle.None => "", PdfLabelStyle.Decimal => "D", PdfLabelStyle.UpperRoman => "R", PdfLabelStyle.LowerRoman => "r",
            PdfLabelStyle.UpperLetters => "A", PdfLabelStyle.LowerLetters => "a", _ => throw new ArgumentOutOfRangeException(nameof(style))
        };
        Step("Number pages",(pdf,plan) => pdf.BuildPageLabels(plan,first,last,code,prefix,start,CancellationToken));
    }

    /// <summary>Remove all page labels, so that a reader only counts the pages.</summary>
    public void RemovePageLabels() => Step("Remove page labels",(pdf,plan) => pdf.BuildPageLabels(plan,0,0,"","",1,CancellationToken));
}
