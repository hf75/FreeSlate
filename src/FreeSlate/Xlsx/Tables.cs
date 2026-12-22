using System.Collections;
using System.Xml.Linq;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

/// <summary>
/// A table: a range of a sheet with a header row of column names, rows of data, and perhaps a row of totals. Formulas
/// name its parts by the table's and the columns' names (Sales[Amount], Sales[[#This Row],[Amount]]).
/// </summary>
public sealed class Table
{
    internal Table(string name, Worksheet sheet, RangeRef range, int headerRows, int totalsRows, string[] columns)
    {
        Name = name;
        Sheet = sheet;
        Range = range;
        HeaderRows = headerRows;
        TotalsRows = totalsRows;
        Columns = columns;
    }

    /// <summary>The name formulas use.</summary>
    public string Name { get; }

    public Worksheet Sheet { get; }

    /// <summary>All of the table: headers, data and totals.</summary>
    public RangeRef Range { get; internal set; }

    /// <summary>1 for a table with a header row, 0 for one without.</summary>
    public int HeaderRows { get; }

    /// <summary>1 for a table with a row of totals.</summary>
    public int TotalsRows { get; }

    /// <summary>The columns' names from left to right.</summary>
    public IReadOnlyList<string> Columns { get; }

    /// <summary>The part the table was read from; null for a table made here.</summary>
    internal string? Part;

    /// <summary>The first and last row of the data.</summary>
    internal (int First, int Last) DataRows => (Range.Row + HeaderRows, Range.LastRow - TotalsRows);

    string? styleName;
    bool firstColumn, lastColumn, rowStripes, columnStripes;

    /// <summary>
    /// The name of the style that formats the table, one of Excel's (<see cref="Styles.TableStyle.Names"/>) or of the
    /// workbook's own; null for none. The cells' own formats lie over it.
    /// </summary>
    /// <exception cref="ArgumentException">There is no style of the name.</exception>
    public string? StyleName
    {
        get => styleName;
        set
        {
            if (value != null && Sheet.Workbook.Styles.TableStyle(value) == null)
                throw new ArgumentException($"The workbook has no table style {value}.", nameof(value));
            styleName = value;
            Restyle();
        }
    }

    /// <summary>Whether the style's format for the first column shows, for the last, and its stripes of rows and of columns.</summary>
    public bool ShowFirstColumn
    {
        get => firstColumn;
        set
        {
            firstColumn = value;
            Restyle();
        }
    }

    public bool ShowLastColumn
    {
        get => lastColumn;
        set
        {
            lastColumn = value;
            Restyle();
        }
    }

    public bool ShowRowStripes
    {
        get => rowStripes;
        set
        {
            rowStripes = value;
            Restyle();
        }
    }

    public bool ShowColumnStripes
    {
        get => columnStripes;
        set
        {
            columnStripes = value;
            Restyle();
        }
    }

    /// <summary>Reads how the table is styled (tableStyleInfo).</summary>
    internal void ReadStyle(XElement? info)
    {
        styleName = (string?)info?.Attribute("name") is { Length: > 0 } name ? name : null;
        firstColumn = Flag("showFirstColumn");
        lastColumn = Flag("showLastColumn");
        rowStripes = Flag("showRowStripes");
        columnStripes = Flag("showColumnStripes");

        bool Flag(string attribute) => (string?)info?.Attribute(attribute) is "1" or "true";
    }

    /// <summary>Writes how the table is styled into its part.</summary>
    void Restyle()
    {
        var (table, book) = (Current, Sheet.Workbook);
        if (Refusals.Protection(Sheet) != null)
            throw new InvalidOperationException(Refusals.Protected);
        var document = book.Package.ReadXml(table.Part!);
        var (root, main) = (document.Root!, document.Root!.Name.Namespace);
        var info = root.Element(main + "tableStyleInfo");
        if (info == null)
        {
            info = new XElement(main + "tableStyleInfo");
            if (root.Element(main + "tableColumns") is { } columns)
                columns.AddAfterSelf(info);
            else
                root.Add(info);
        }
        info.ReplaceAttributes(styleName == null ? null : new XAttribute("name", styleName), new XAttribute("showFirstColumn", firstColumn ? "1" : "0"), new XAttribute("showLastColumn", lastColumn ? "1" : "0"),
            new XAttribute("showRowStripes", rowStripes ? "1" : "0"), new XAttribute("showColumnStripes", columnStripes ? "1" : "0"));
        book.Package.Replace(table.Part!, PackageParts.Bytes(document));
        book.TablesChanged();
        book.Revision++;
    }

    /// <summary>The number of the column of a name, counted from zero; -1 where the table has none.</summary>
    public int ColumnIndex(string name)
    {
        for (var i = 0; i < Columns.Count; i++)
        {
            if (string.Equals(Columns[i], name, StringComparison.OrdinalIgnoreCase))
                return i;
        }
        return -1;
    }

    /// <summary>The table as the workbook has it now: an edit may have moved or resized it since this was asked for.</summary>
    Table Current =>
        (Part == null ? null : Sheet.Workbook.Tables.FirstOrDefault(t => string.Equals(t.Part, Part, StringComparison.OrdinalIgnoreCase)))
        ?? throw new InvalidOperationException($"The table {Name} is not in the workbook any more.");

    /// <summary>The range of the table's filter, its headers and data; null where the filter is turned off.</summary>
    public RangeRef? AutoFilterRange => Filtering.Range(Current);

    /// <summary>Turns the table's filter on (one that is on stays as it is).</summary>
    /// <exception cref="InvalidOperationException">The table has no header row, or its sheet is protected.</exception>
    public void AutoFilter() => Filtering.TurnOn(Current);

    /// <summary>
    /// Filters a column of the table, or clears the column's filter where <paramref name="criteria"/> is null, as
    /// Excel does with the table's own AutoFilter; the filters of several columns all hold, the totals always show.
    /// </summary>
    /// <param name="field">The column's number in the table, from 1.</param>
    /// <exception cref="InvalidOperationException">Excel refuses it: see <see cref="Worksheet.AutoFilter(RangeRef, int, ColumnFilter?)"/>.</exception>
    public void AutoFilter(int field, ColumnFilter? criteria) => Filtering.Filter(Current, field, criteria);

    /// <summary>Filters a column of the table by its name.</summary>
    /// <exception cref="ArgumentException">The table has no column of the name.</exception>
    public void AutoFilter(string column, ColumnFilter? criteria) => AutoFilter(Known(column) + 1, criteria);

    /// <summary>Shows every row of the table and takes the filters of its columns away; the filter stays on.</summary>
    public void ShowAllData() => Filtering.ShowAll(Current);

    /// <summary>Applies the table's filter again to what its cells hold now.</summary>
    public void ApplyFilter() => Filtering.Reapply(Current);

    /// <summary>Turns the table's filter off: its rows are all shown; the sort it keeps stays.</summary>
    public void RemoveAutoFilter() => Filtering.Remove(Current);

    /// <summary>
    /// Sorts the table's rows of data by keys as Excel's ListObject.Sort does: the headers and the totals stay, rows a
    /// filter hides too; the table keeps the sort in the file. A key names a column of the sheet
    /// (<see cref="SortField.Index"/>); <see cref="Key"/> makes one of a column's name.
    /// </summary>
    /// <exception cref="InvalidOperationException">Excel refuses it: see <see cref="Worksheet.Sort(RangeRef, IReadOnlyList{SortField}, SortHeader, bool, SortOrientation)"/>.</exception>
    public void Sort(IReadOnlyList<SortField> keys, bool matchCase = false) => Sorter.Sort(Current, keys, matchCase);

    /// <summary>Sorts the table's rows of data by keys (see <see cref="Sort(IReadOnlyList{SortField}, bool)"/>).</summary>
    public void Sort(params SortField[] keys) => Sort(keys, false);

    /// <summary>A key to sort the table by: a column by its name.</summary>
    /// <exception cref="ArgumentException">The table has no column of the name.</exception>
    public SortField Key(string column, bool descending = false) => new(Current.Range.Column + Known(column), descending);

    int Known(string column) => Current.ColumnIndex(column) is var index and >= 0 ? index : throw new ArgumentException($"The table {Name} has no column {column}.", nameof(column));

    public override string ToString() => $"{Name} {Sheet.Name}!{Range}";
}

/// <summary>The tables of a workbook, read from the sheets' table parts when first asked for.</summary>
public sealed class Tables : IReadOnlyCollection<Table>
{
    readonly Workbook book;
    List<Table>? tables;

    internal Tables(Workbook book) => this.book = book;

    /// <summary>Counts up when a table is added or changed: what formulas found out about tables holds no longer.</summary>
    internal int Version { get; private set; }

    List<Table> All
    {
        get
        {
            if (tables != null)
                return tables;
            tables = [];
            foreach (var sheet in book.Sheets)
            {
                if (sheet.Part == null)
                    continue;
                foreach (var relationship in book.Package.Relationships(sheet.Part))
                {
                    if (!relationship.Is("table") || relationship.External || !book.Package.Exists(relationship.Target))
                        continue;
                    if (Read(sheet, relationship.Target) is { } table)
                        tables.Add(table);
                }
            }
            return tables;
        }
    }

    Table? Read(Worksheet sheet, string part)
    {
        XElement root;
        try
        {
            root = book.Package.ReadXml(part).Root!;
        }
        catch (System.Xml.XmlException)
        {
            return null;
        }
        var main = root.Name.Namespace;
        var name = (string?)root.Attribute("displayName") ?? (string?)root.Attribute("name");
        if (name == null || (string?)root.Attribute("ref") is not { } area || !RangeRef.TryParse(area, out var range))
            return null;
        var headers = (string?)root.Attribute("headerRowCount") is { } h && int.TryParse(h, out var headerRows) ? headerRows : 1;
        var totals = (string?)root.Attribute("totalsRowCount") is { } t && int.TryParse(t, out var totalsRows) ? totalsRows : 0;
        var columns = root.Element(main + "tableColumns")?.Elements(main + "tableColumn")
            .Select(c => XString.Decode((string?)c.Attribute("name") ?? "")).ToArray() ?? [];
        var table = new Table(name, sheet, range, Math.Clamp(headers, 0, 1), Math.Clamp(totals, 0, 1), columns) { Part = part };
        table.ReadStyle(root.Element(main + "tableStyleInfo"));
        return table;
    }

    public int Count => All.Count;

    public IEnumerator<Table> GetEnumerator() => All.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>The table of a name (letters in either case); null where there is none.</summary>
    public Table? this[string name] => All.Find(t => string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>The table a cell lies in; null for a cell in none.</summary>
    public Table? At(Worksheet sheet, int row, int column)
    {
        foreach (var table in All)
        {
            if (ReferenceEquals(table.Sheet, sheet) && table.Range.Contains(row, column))
                return table;
        }
        return null;
    }

    /// <summary>Reads what a formula writes in brackets after a table's name (or alone, inside a table) into its parts.</summary>
    internal bool TryRead(TableRefNode node, Worksheet sheet, out StructuredReference? reference)
    {
        reference = StructuredReference.Parse(node.Table, node.Specifier);
        return reference != null;
    }
}

/// <summary>
/// A reference into a table as a formula writes it: which rows (the data, the headers, the totals, all, the row of
/// the formula) and which columns (one, a run from one to another, all).
/// </summary>
sealed class StructuredReference
{
    public string? Table;
    public bool All, Headers, Data, Totals, ThisRow;
    public string? FirstColumn, LastColumn;

    /// <summary>
    /// The parts of a specifier: "[Amount]", "[[#This Row],[Amount]]", "[[#Headers],[#Data],[A]:[C]]", "[@Amount]",
    /// "[#All]", "[]". As files write it; with a culture, as that culture writes it, with its words for the table's
    /// parts and its separator between the items (what INDIRECT reads).
    /// </summary>
    public static StructuredReference? Parse(string? table, string specifier, Culture? local = null)
    {
        if (specifier.Length < 2 || specifier[0] != '[' || specifier[^1] != ']')
            return null;
        var reference = new StructuredReference { Table = table };
        var separator = local?.ListSeparator ?? ',';
        var inner = specifier.AsSpan(1, specifier.Length - 2);
        var at = 0;
        Skip(inner, ref at);
        if (at < inner.Length && inner[at] == '@')
        {
            reference.ThisRow = true;
            at++;
        }
        if (!Opens(inner[at..]))
        {
            // One item without brackets of its own: a keyword or a column's name.
            return reference.Take(inner[at..], bare: true, local) ? reference : null;
        }
        var afterColon = false;
        while (true)
        {
            Skip(inner, ref at);
            if (at >= inner.Length)
                break;
            if (inner[at] != '[')
                return null;
            var start = ++at;
            while (at < inner.Length && inner[at] != ']')
                at += inner[at] == '\'' ? 2 : 1;
            if (at >= inner.Length)
                return null;
            var item = inner[start..at];
            at++;
            if (afterColon)
                reference.LastColumn = Unescape(item.ToString());
            else if (!reference.Take(item, bare: false, local))
                return null;
            Skip(inner, ref at);
            afterColon = false;
            if (at >= inner.Length)
                break;
            if (inner[at] == ':')
                afterColon = true;
            else if (inner[at] != separator)
                return null;
            at++;
        }
        return afterColon ? null : reference;
    }

    /// <summary>Whether a bracket opens an item in what a specifier holds: one that no apostrophe makes an ordinary character.</summary>
    internal static bool Opens(ReadOnlySpan<char> inner)
    {
        for (var i = 0; i < inner.Length; i++)
        {
            if (inner[i] == '\'')
                i++;
            else if (inner[i] == '[')
                return true;
        }
        return false;
    }

    static void Skip(ReadOnlySpan<char> text, ref int at)
    {
        while (at < text.Length && text[at] == ' ')
            at++;
    }

    /// <summary>A name in a specifier without the apostrophes that make brackets, hashes and apostrophes ordinary characters.</summary>
    static string Unescape(string item)
    {
        if (item.IndexOf('\'') < 0)
            return item;
        var plain = new System.Text.StringBuilder(item.Length);
        for (var i = 0; i < item.Length; i++)
        {
            if (item[i] == '\'' && i + 1 < item.Length)
                i++;
            plain.Append(item[i]);
        }
        return plain.ToString();
    }

    bool Take(ReadOnlySpan<char> written, bool bare, Culture? local)
    {
        // A hash written as it is begins the word for a part of the table; behind an apostrophe it begins a column's name.
        if (written.Length > 0 && written[0] == '#')
        {
            if (Is(written, local?.TableAll ?? "#All"))
                All = true;
            else if (Is(written, local?.TableHeaders ?? "#Headers"))
                Headers = true;
            else if (Is(written, local?.TableData ?? "#Data"))
                Data = true;
            else if (Is(written, local?.TableTotals ?? "#Totals"))
                Totals = true;
            else if (Is(written, local?.TableThisRow ?? "#This Row"))
                ThisRow = true;
            else
                return false;
            return true;
        }
        if (written.Length == 0 && bare)
            return true;
        if (FirstColumn != null)
            return false;
        FirstColumn = Unescape(written.ToString());
        return true;

        static bool Is(ReadOnlySpan<char> written, string word) => written.Equals(word, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>The cells the reference names for the cell a formula is calculated for.</summary>
    public Value Resolve(Evaluator evaluator)
    {
        var table = Table != null ? evaluator.Book.Tables[Table] : evaluator.Book.Tables.At(evaluator.Sheet, evaluator.Row, evaluator.Column);
        if (table == null)
            return Value.BadReference;
        var range = table.Range;
        var (dataFirst, dataLast) = table.DataRows;
        int top, bottom;
        if (ThisRow)
        {
            // The formula's own row, which must be one of the table's rows of data (on the table's sheet or beside it).
            if (evaluator.Row < dataFirst || evaluator.Row > dataLast)
                return Value.BadValue;
            top = bottom = evaluator.Row;
        }
        else if (All)
            (top, bottom) = (range.Row, range.LastRow);
        else
        {
            // A part the table does not have is #REF! where it is asked for alone, and left out beside others
            // (measured: the data and the totals of a table without totals are its data).
            var headers = Headers && table.HeaderRows > 0;
            var totals = Totals && table.TotalsRows > 0;
            if ((Headers || Totals) && !headers && !totals && !Data)
                return Value.BadReference;
            if (headers && totals && !Data)
                return Value.BadValue;
            top = headers ? range.Row : totals && !Data ? range.LastRow : dataFirst;
            bottom = totals ? range.LastRow : headers && !Data ? range.Row : dataLast;
        }
        if (bottom < top)
            return Value.BadReference;
        var (left, right) = (range.Column, range.LastColumn);
        if (FirstColumn != null)
        {
            var first = table.ColumnIndex(FirstColumn);
            var last = LastColumn == null ? first : table.ColumnIndex(LastColumn);
            if (first < 0 || last < 0)
                return Value.BadReference;
            (left, right) = (range.Column + Math.Min(first, last), range.Column + Math.Max(first, last));
        }
        return Value.Of(new Reference(table.Sheet, new RangeRef(top, left, bottom, right)));
    }
}
