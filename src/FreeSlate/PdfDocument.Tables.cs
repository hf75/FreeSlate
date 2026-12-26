namespace FreeSlate;

/// <summary>How tables are looked for in a PDF (<see cref="PdfDocument.FindTables"/>).</summary>
public sealed class PdfTableOptions
{
    /// <summary>The first page that is read, counted from 1.</summary>
    public int FirstPage { get; init; } = 1;

    /// <summary>The last page that is read; null for the last there is.</summary>
    public int? LastPage { get; init; }

    /// <summary>Whether a gap as wide as a space parts words also where the file has no sign for one.</summary>
    public bool ReadsGapsAsSpaces { get; init; } = true;

    /// <summary>Whether the lines round a cell alone say where it ends: texts far apart in it stay together.</summary>
    public bool KeepsBorders { get; init; }

    /// <summary>Whether a table at the foot of a page goes on with one at the head of the next that has the same first row.</summary>
    public bool JoinsPages { get; init; } = true;
}

/// <summary>What a PDF shows in rows and columns: all of a page, or a table on it.</summary>
public sealed class PdfTable
{
    internal PdfTable(string id, string?[][] rows, int first, int last, bool isPage) => (Id, Rows, FirstPage, LastPage, IsPage) = (id, rows, first, last, isPage);

    /// <summary>What tells it from the others: "Page001" by the number of the page, "Table001" by the place among the tables found.</summary>
    public string Id { get; }

    /// <summary>The name with the pages: "Table001 (Page 1)", "Table002 (Page 1-3)".</summary>
    public string Name => IsPage ? Id : FirstPage == LastPage ? $"{Id} (Page {FirstPage})" : $"{Id} (Page {FirstPage}-{LastPage})";

    /// <summary>Whether it is a whole page and not a table on one.</summary>
    public bool IsPage { get; }

    /// <summary>The page it begins on, counted from 1.</summary>
    public int FirstPage { get; }

    /// <summary>The page it ends on.</summary>
    public int LastPage { get; }

    /// <summary>The texts, row by row, all rows of the same length. Null where nothing is, "" for a cell between lines that holds nothing.</summary>
    public IReadOnlyList<IReadOnlyList<string?>> Rows { get; }
}

public sealed partial class PdfDocument
{
    /// <summary>
    /// Puts the texts of the pages in rows and columns and finds the tables among them, as <c>Pdf.Tables</c> does in queries:
    /// for each page all it shows, then the tables that end on it. It goes by where texts and lines stand and reads the pages
    /// only as somebody goes through what is found.
    /// </summary>
    public IEnumerable<PdfTable> FindTables(PdfTableOptions? options = null)
    {
        options ??= new();
        ArgumentOutOfRangeException.ThrowIfLessThan(options.FirstPage, 1, nameof(options));
        return Pdf.PdfTables.Find(this, options);
    }
}
