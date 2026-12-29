using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Ods;

/// <summary>
/// What a workbook comes to as a spreadsheet of OpenDocument, written to be held against what it came to before (see
/// <see cref="Odf.OdfMerge"/>): the package with its tables empty, and beside it their columns and rows. Its styles are called by what they
/// say, so that what looks alike reads alike in both.
/// </summary>
sealed class OdsTold
{
    /// <summary>The bytes of the package; its tables have neither columns nor rows, and all drawings stand in their table:shapes.</summary>
    public byte[] Package { get; set; } = [];

    /// <summary>What says of a drawing which cell it hangs on.</summary>
    public static readonly XName Row = Docx.Wml.Own + "row", Column = Docx.Wml.Own + "column";

    /// <summary>The tables in their order.</summary>
    public List<OdsTable> Tables { get; } = [];

    /// <summary>What cells with a style of the file and nothing else come to have.</summary>
    public Dictionary<string, string> Styles { get; } = new(StringComparer.Ordinal);

    /// <summary>A name for what says this.</summary>
    /// <param name="prefix">What the name begins with.</param>
    public static string Called(string prefix, string content)
    {
        var print = 14695981039346656037UL;
        foreach (var c in content)
            print = (print ^ c) * 1099511628211UL;
        return prefix + print.ToString("x16", CultureInfo.InvariantCulture);
    }

    /// <summary>Whether the tables of two have the same columns and rows.</summary>
    public static bool Same(OdsTold one, OdsTold other) => one.Tables.Count == other.Tables.Count
        && one.Tables.Zip(other.Tables).All(t => t.First.Origin?.Table == t.Second.Origin?.Table && t.First.Columns.SequenceEqual(t.Second.Columns) && t.First.Rows.SequenceEqual(t.Second.Rows));
}

/// <summary>A table: what its sheet was read from, its columns and its rows, those next to each other that are alike together.</summary>
sealed class OdsTable(OdsOrigin? origin)
{
    public OdsOrigin? Origin { get; } = origin;
    public List<OdsLines> Columns { get; } = [];
    public List<OdsLines> Rows { get; } = [];

    /// <summary>
    /// The cell a place lies in that is so many points to the right of another cell's corner and below it, and how far it lies in it, with columns and rows as large as
    /// the file says; null for one beyond the sheet's corner.
    /// </summary>
    public Func<(int Row, int Column), double, double, (string Cell, double Across, double Down)?>? Reach { get; init; }

    /// <summary>How many points the corner of a cell is from that of the sheet, with columns and rows as large as the file says.</summary>
    public Func<(int Row, int Column), (double Across, double Down)>? Corner { get; init; }
}

/// <summary>Columns or rows next to each other that are alike.</summary>
/// <param name="First">The first of them.</param>
/// <param name="Count">How many there are.</param>
/// <param name="Style">Their style.</param>
/// <param name="Cell">The style of a column's cells.</param>
/// <param name="Shown">What is said of them where they are hidden (table:visibility).</param>
/// <param name="Groups">The groups of the outline they stand in, the outermost first: 1 for a closed one, 0 for an open one; then t for those that repeat on every page.</param>
/// <param name="Cells">The markup of a row's cells.</param>
sealed record OdsLines(int First, int Count, string Style, string? Cell, string? Shown, string Groups, string Cells);
