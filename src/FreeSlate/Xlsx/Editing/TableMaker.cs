using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Makes a table of a range as Excel's ListObjects.Add does (measured against Excel 16,
/// tests/corpus/xlsx/questions/tables/04-new): see <see cref="Worksheet.AddTable(RangeRef, string?, bool)"/>.
/// </summary>
static class TableMaker
{
    const string TableType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";
    const string TableContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";

    /// <summary>Excel's words where a table would lie over another.</summary>
    internal const string Overlap = "A table cannot overlap another table.";

    /// <summary>Excel's words where a range holds an array formula of several cells.</summary>
    internal const string ArrayInTable = "Multi-cell array formulas are not allowed in tables.";

    /// <summary>Excel's words where a table's name is none.</summary>
    internal const string BadName = "The syntax of this name isn't correct.";

    /// <summary>Excel's words where a table's name is taken.</summary>
    internal const string TakenName = "The name is already used.";

    /// <param name="bare">Whether the table is to have no row of headers at all: the range is its data as it stands, its columns have names of Excel's kind.</param>
    public static Table Make(Worksheet sheet, RangeRef range, string? name, bool headers, bool bare = false)
    {
        Filtering.Check(sheet, range);
        if (Refusals.Protection(sheet) != null)
            throw new InvalidOperationException(Refusals.Protected);
        var book = sheet.Workbook;
        Refusals.Unshared(book);
        if (name != null)
            CheckName(book, name);
        // A table has a row of data at least: a header alone gets an empty one below it.
        headers |= bare;
        var area = headers && !bare && range.Rows == 1 ? range with { LastRow = range.LastRow + 1 } : range;
        if (!headers)
            area = range with { LastRow = range.LastRow + 1 };
        if (!new CellRef(area.LastRow, area.LastColumn).IsValid)
            throw new ArgumentOutOfRangeException(nameof(range), range, "The table reaches past the sheet's end.");
        foreach (var other in book.Tables)
        {
            if (ReferenceEquals(other.Sheet, sheet) && other.Range.Intersects(area))
                throw new InvalidOperationException(Overlap);
        }
        foreach (var array in sheet.Arrays.Values)
        {
            if (!array.Range.IsSingleCell && array.Range.Intersects(area))
                throw new InvalidOperationException(ArrayInTable);
        }
        if (Refusals.PivotTables(sheet).Any(area.Intersects))
            throw new InvalidOperationException(Refusals.Pivot);
        // Without headers the cells go down a row to make room for them: into the row below them where that is empty,
        // else with all that lies below (measured: A5 stays where A1:B3 with A4:B4 empty gets headers).
        if (!headers)
        {
            var below = new RangeRef(range.LastRow + 1, range.Column, range.LastRow + 1, range.LastColumn);
            if (Enumerable.Range(range.Column, range.Columns).All(c => sheet[below.Row, c].IsEmpty && !sheet.HasFormula(below.Row, c)))
                sheet.MoveCells(range, new CellRef(range.Row + 1, range.Column));
            else
                sheet.InsertCells(range with { LastRow = range.Row }, CellShift.Down);
        }
        RangeEditor.Unmerge(sheet, merge => merge.Intersects(area));
        // The sheet's own filter over the range becomes the table's, its rows hidden as they are (measured); one that
        // reaches into the range from elsewhere goes.
        var filter = Filtering.Take(sheet, area);

        var names = bare ? [.. Enumerable.Range(1, area.Columns).Select(n => RangeTables.Word(book) + n.ToString(CultureInfo.InvariantCulture))] : Headers(sheet, area);
        var package = book.Package;
        var id = NextId(book);
        name ??= FreeName(book, id);
        var main = XNamespace.Get(sheet.MainNamespace);
        var root = new XElement(main + "table",
            new XAttribute("id", id), new XAttribute("name", name), new XAttribute("displayName", name),
            new XAttribute("ref", area.ToMarkup()),
            bare ? new XAttribute("headerRowCount", "0") : range.Rows == 1 ? new XAttribute("insertRow", "1") : null, new XAttribute("totalsRowShown", "0"),
            bare ? null : filter ?? new XElement(main + "autoFilter", new XAttribute("ref", area.ToMarkup())),
            new XElement(main + "tableColumns", new XAttribute("count", names.Length),
                names.Select((column, i) => new XElement(main + "tableColumn", new XAttribute("id", i + 1), new XAttribute("name", RangeTables.Markup(column))))),
            new XElement(main + "tableStyleInfo", book.DefaultTableStyle is { } style ? new XAttribute("name", style) : null, new XAttribute("showFirstColumn", "0"),
                new XAttribute("showLastColumn", "0"), new XAttribute("showRowStripes", "1"), new XAttribute("showColumnStripes", "0")));
        var part = SheetParts.Free(package, "/xl/tables/table", ".xml");
        var relationship = SheetParts.Add(package, sheet.Part!, part, PackageParts.Bytes(new XDocument(root)), TableType, TableContentType);
        RangeEditor.AddTablePart(sheet, relationship);
        book.NewTable(part);
        book.HighestTable = id;
        book.TablesChanged();
        sheet.MarkupChanged();
        sheet.Touch();
        book.FormulasChanged = true;
        TableLooks.Made(book.Tables[name]!);
        book.Edited();
        return book.Tables[name]!;
    }

    /// <summary>
    /// The columns' names, written into the cells of the first row: what a cell holds as text, an empty cell the word
    /// Excel names new columns with and the smallest number free, a name taken already with a number behind it.
    /// </summary>
    static string[] Headers(Worksheet sheet, RangeRef area)
    {
        var names = new string[area.Columns];
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var c = 0; c < names.Length; c++)
        {
            var column = area.Column + c;
            var value = sheet[area.Row, column];
            var text = Said(c);
            // One that has to be cut leaves its name to a column further right that has it as it stands (measured).
            var others = text.Length > RangeTables.LongestName ? Enumerable.Range(c + 1, names.Length - c - 1).Select(Said).Concat(taken).ToHashSet(StringComparer.OrdinalIgnoreCase) : taken;
            names[c] = text.Length == 0 ? RangeTables.Unique(RangeTables.Word(sheet.Workbook), taken, numbered: true) : RangeTables.Unique(text, others);
            taken.Add(names[c]);
            if (!value.IsText || value.Rich != null || value.Text != names[c] || sheet.HasFormula(area.Row, column))
                sheet.PutValue(area.Row, column, CellValue.From(names[c]));
        }
        return names;

        string Said(int c)
        {
            var value = sheet[area.Row, area.Column + c];
            return value.IsEmpty ? "" : value.IsText ? value.Text : sheet.Text(area.Row, area.Column + c);
        }
    }

    /// <summary>
    /// The id a new table gets: one more than the highest of the workbook's tables, of the cells bound to XML maps, which are
    /// counted with them, and of the tables made before that are gone (measured: make p13, "sheets numbered: details, deleted,
    /// details, listed": Tabelle2, though Tabelle1 went with its sheet).
    /// </summary>
    internal static int NextId(Workbook book)
    {
        var package = book.Package;
        return 1 + book.Tables.Select(t => t.Part).Where(p => p != null && package.Exists(p))
            .Select(p => int.TryParse((string?)package.ReadXml(p!).Root!.Attribute("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var n) ? n : 0)
            .Append(XmlData.XmlBindings.HighestCell(book)).Append(book.HighestTable).Max();
    }

    /// <summary>The name Excel gives a new table: its word for tables in the workbook's language and a number, its id where that is free.</summary>
    static string FreeName(Workbook book, int id)
    {
        var word = book.Culture.Language.Table;
        for (var n = id; ; n++)
        {
            var name = word + n.ToString(CultureInfo.InvariantCulture);
            if (book.Tables[name] == null && book.Names[name] == null)
                return name;
        }
    }

    /// <summary>Refuses a name that is none for a table, or that another table or a name of the workbook has.</summary>
    internal static void CheckName(Workbook book, string name)
    {
        if (name.Length is 0 or > 255 || !FormulaParser.IsName(name, book.Culture))
            throw new InvalidOperationException(BadName);
        if (book.Tables[name] != null || book.Names[name] != null)
            throw new InvalidOperationException(TakenName);
    }
}
