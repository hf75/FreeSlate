using System.Collections;
using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx;

/// <summary>
/// A table: a range of a sheet with a header row of column names, rows of data, and perhaps a row of totals. Formulas
/// name its parts by the table's and the columns' names (Sales[Amount], Sales[[#This Row],[Amount]]).
/// </summary>
public sealed partial class Table
{
    string name = "";
    RangeRef range;
    int headerRows, totalsRows;
    bool insertRow;
    TableColumn[] columns = [];
    string? styleName;
    bool firstColumn, lastColumn, rowStripes, columnStripes;

    internal Table(Worksheet sheet, string part) => (Sheet, Part) = (sheet, part);

    /// <summary>
    /// The name formulas use. A new one takes the place of the old in all formulas of the workbook, in its defined names
    /// and in the sources of its pivot tables.
    /// </summary>
    /// <exception cref="InvalidOperationException">The name is none for a table, or another table or a defined name has it, or the sheet is protected.</exception>
    public string Name
    {
        get => Fresh.name;
        set => TableEditor.Rename(Current, value);
    }

    public Worksheet Sheet { get; private set; }

    /// <summary>All of the table: headers, data and totals.</summary>
    public RangeRef Range => Fresh.range;

    /// <summary>1 for a table with a header row, 0 for one without.</summary>
    public int HeaderRows => Fresh.headerRows;

    /// <summary>1 for a table with a row of totals.</summary>
    public int TotalsRows => Fresh.totalsRows;

    /// <summary>The columns from left to right.</summary>
    public IReadOnlyList<TableColumn> Columns => Fresh.columns;

    /// <summary>The part the table is read from.</summary>
    internal string Part { get; }

    /// <summary>The number the table's part gives it, which formulas of binary workbooks name it by.</summary>
    internal uint Number { get; private set; }

    /// <summary>The first and last row of the data.</summary>
    internal (int First, int Last) DataRows => (Range.Row + HeaderRows, Range.LastRow - TotalsRows);

    /// <summary>The rows of data; a table without any has an empty one all the same (<see cref="IsEmpty"/>).</summary>
    public RangeRef DataRange => Range with { Row = DataRows.First, LastRow = DataRows.Last };

    /// <summary>The table has no row of data: the one it shows is there for the first to be typed into.</summary>
    public bool IsEmpty => Fresh.insertRow;

    /// <summary>The table as its part says it now: an edit may have moved or resized it.</summary>
    Table Fresh
    {
        get
        {
            Sheet.Workbook.ReadTables();
            return this;
        }
    }

    /// <summary>Takes what the table's part says.</summary>
    internal void Load(Worksheet sheet, XElement root, string name, RangeRef range)
    {
        var main = root.Name.Namespace;
        (Sheet, this.name, this.range) = (sheet, name, range);
        this.Number = (uint)Math.Max(0, Number("id", 0));
        headerRows = Math.Clamp(Number("headerRowCount", 1), 0, 1);
        totalsRows = Math.Clamp(Number("totalsRowCount", 0), 0, 1);
        insertRow = (string?)root.Attribute("insertRow") is "1" or "true";
        // A column stays the same object as long as the table has it.
        var known = new Dictionary<int, TableColumn>();
        foreach (var column in columns)
            known.TryAdd(column.Id, column);
        var list = new List<TableColumn>();
        foreach (var element in root.Element(main + "tableColumns")?.Elements(main + "tableColumn") ?? [])
        {
            var id = int.TryParse((string?)element.Attribute("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) ? number : -1;
            if (!known.Remove(id, out var column))
                column = new TableColumn(this, id);
            column.Load(element, list.Count);
            list.Add(column);
        }
        foreach (var gone in known.Values)
            gone.Gone();
        columns = [.. list];
        ReadStyle(root.Element(main + "tableStyleInfo"));

        int Number(string attribute, int missing) => int.TryParse((string?)root.Attribute(attribute), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : missing;
    }

    /// <summary>
    /// Gives the table another range, as Excel's Resize does: the cells stay where they are. The first row stays the
    /// same, and the new range lies over the old one in part at least. New rows take the formulas of the calculated
    /// columns where their cells are empty; new columns are named by their header cells, empty ones as Excel names them
    /// (after Feb comes Mar, after Q3 Q4, else Column1); columns left out keep their cells, but references to them
    /// become #REF!. With the last row of data the ranges follow that end there and begin with the table's first row
    /// or its headers, in formulas, names, formats by condition, validations and charts. A row of totals stays the
    /// last: a range that holds it has it as its last row, a shorter one gets it below.
    /// </summary>
    /// <exception cref="InvalidOperationException">Excel refuses the range: it begins in another row, lies beside the table, has no row for data, or reaches into another table, an array formula or a pivot table; or the sheet is protected.</exception>
    public void Resize(RangeRef range) => TableEditor.Resize(Current, range);

    /// <inheritdoc cref="Resize(RangeRef)"/>
    public void Resize(string range) => Resize(RangeRef.Parse(range));

    /// <summary>
    /// Whether the table has a row of totals. Turned on, it is put in below the data, the cells below going down; the
    /// first time the last column gets its sum, or its count where it holds more than numbers, and the first column a
    /// label. Turned off, its cells go, and the columns keep what they had there for the next time.
    /// </summary>
    /// <exception cref="InvalidOperationException">Cells below cannot give way, or the sheet is protected.</exception>
    public bool ShowTotals
    {
        get => TotalsRows > 0;
        set => TableEditor.ShowTotals(Current, value);
    }

    /// <summary>
    /// Whether the table has a header row. Turned off, its cells are cleared and the table begins with its data, without
    /// a filter; the columns keep their names. Turned on, the headers are put in above the data, which goes down a row.
    /// </summary>
    /// <exception cref="InvalidOperationException">Cells below cannot give way, or the sheet is protected.</exception>
    public bool ShowHeaders
    {
        get => HeaderRows > 0;
        set => TableEditor.ShowHeaders(Current, value);
    }

    /// <summary>
    /// Puts a row into the table before one of its rows of data (counted from zero), or below the last where no place is
    /// given; the cells below go down. The row takes the formats of the one above it and the formulas of the calculated
    /// columns, and ranges over all rows of data reach over it.
    /// </summary>
    /// <returns>The row of the sheet, counted from zero.</returns>
    /// <exception cref="InvalidOperationException">Cells below cannot give way, or the sheet is protected.</exception>
    public int AddRow(int? before = null) => TableEditor.AddRow(Current, before);

    /// <summary>Takes a row of data out of the table (counted from zero); the cells below go up. The last one left is emptied instead.</summary>
    /// <exception cref="InvalidOperationException">Cells below cannot follow, or the sheet is protected.</exception>
    public void DeleteRow(int row) => TableEditor.DeleteRow(Current, row);

    /// <summary>
    /// Puts a column into the table before one of its columns (counted from zero), or right of the last where no place is
    /// given; the cells right of it move on. Without a name it gets the one Excel would give it: after Feb comes Mar,
    /// after Q3 Q4, else Column1.
    /// </summary>
    /// <exception cref="InvalidOperationException">Cells to the right cannot give way, or the sheet is protected.</exception>
    public TableColumn AddColumn(int? before = null, string? name = null) => TableEditor.AddColumn(Current, before, name);

    /// <summary>
    /// Makes the table a plain range: its cells keep what they hold and look as they did, with formats of their own now;
    /// formulas name the cells in place of the table (Sales[Qty] is Data!$B$2:$B$9). The filter goes.
    /// </summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public void ConvertToRange() => TableEditor.ConvertToRange(Current);

    /// <summary>Takes the table away with all its cells hold, their formats included; no cell moves. References to the table become #REF!.</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public void Delete() => TableEditor.Delete(Current);

    /// <summary>
    /// The name of the style that formats the table, one of Excel's (<see cref="Styles.TableStyle.Names"/>) or of the
    /// workbook's own; null for none. The cells' own formats lie over it.
    /// </summary>
    /// <exception cref="ArgumentException">There is no style of the name.</exception>
    public string? StyleName
    {
        get => Fresh.styleName;
        set
        {
            if (value != null && Sheet.Workbook.Styles.TableStyle(value) == null)
                throw new ArgumentException($"The workbook has no table style {value}.", nameof(value));
            Unprotected.styleName = value;
            Restyle();
        }
    }

    /// <summary>Whether the style's format for the first column shows, for the last, and its stripes of rows and of columns.</summary>
    public bool ShowFirstColumn
    {
        get => Fresh.firstColumn;
        set
        {
            Unprotected.firstColumn = value;
            Restyle();
        }
    }

    public bool ShowLastColumn
    {
        get => Fresh.lastColumn;
        set
        {
            Unprotected.lastColumn = value;
            Restyle();
        }
    }

    public bool ShowRowStripes
    {
        get => Fresh.rowStripes;
        set
        {
            Unprotected.rowStripes = value;
            Restyle();
        }
    }

    public bool ShowColumnStripes
    {
        get => Fresh.columnStripes;
        set
        {
            Unprotected.columnStripes = value;
            Restyle();
        }
    }

    /// <summary>Reads how the table is styled (tableStyleInfo).</summary>
    void ReadStyle(XElement? info)
    {
        styleName = (string?)info?.Attribute("name") is { Length: > 0 } name ? name : null;
        firstColumn = Flag("showFirstColumn");
        lastColumn = Flag("showLastColumn");
        rowStripes = Flag("showRowStripes");
        columnStripes = Flag("showColumnStripes");

        bool Flag(string attribute) => (string?)info?.Attribute(attribute) is "1" or "true";
    }

    /// <summary>The table as it is now, on a sheet that is not protected.</summary>
    Table Unprotected => Refusals.Protection(Sheet) == null ? Current : throw new InvalidOperationException(Refusals.Protected);

    /// <summary>Gives the table another style where its own was deleted, on a protected sheet too.</summary>
    internal void Restyle(string name)
    {
        Current.styleName = name.Length > 0 ? name : null;
        Restyle();
    }

    /// <summary>Writes how the table is styled into its part.</summary>
    void Restyle()
    {
        var (table, book) = (this, Sheet.Workbook);
        var document = book.Package.ReadXml(table.Part);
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
        book.Package.Replace(table.Part, PackageParts.Bytes(document));
        book.TablesChanged();
        book.Revision++;
    }

    /// <summary>The number of the column of a name, counted from zero; -1 where the table has none.</summary>
    public int ColumnIndex(string name)
    {
        var list = Fresh.columns;
        for (var i = 0; i < list.Length; i++)
        {
            if (string.Equals(list[i].Known, name, StringComparison.OrdinalIgnoreCase))
                return i;
        }
        return -1;
    }

    /// <summary>The column of a name (letters in either case).</summary>
    /// <exception cref="ArgumentException">The table has no column of the name.</exception>
    public TableColumn Column(string name) => Columns[Known(name)];

    /// <summary>The table, which has to be in the workbook still.</summary>
    internal Table Current => Sheet.Workbook.Tables.Contains(this) ? this : throw new InvalidOperationException($"The table {name} is not in the workbook any more.");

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

    /// <summary>What a column of the table's filter keeps; null where the filter is turned off or the column's keeps everything.</summary>
    /// <param name="field">The column's number in the table, from 1.</param>
    public ColumnFilter? FilterOf(int field) => FilterReading.Of(Sheet.Workbook, FilterReading.Column(Filtering.Markup(Current), field));

    /// <summary>Shows or hides the button of a column of the table's filter; what the column keeps stays as it is.</summary>
    /// <param name="field">The column's number in the table, from 1.</param>
    /// <exception cref="InvalidOperationException">The filter is turned off, or the table has no such column, or its sheet is protected.</exception>
    public void ShowFilterButton(int field, bool visible) => Filtering.Button(Current, field, visible);

    /// <summary>Whether a column of the table's filter shows its button; false where the filter is turned off.</summary>
    /// <param name="field">The column's number in the table, from 1.</param>
    public bool ShowsFilterButton(int field) => Filtering.HasButton(Filtering.Markup(Current), field);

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
    readonly Dictionary<string, Table> known;
    List<Table>? tables;

    /// <param name="known">The tables read so far by their parts.</param>
    internal Tables(Workbook book, Dictionary<string, Table> known) => (this.book, this.known) = (book, known);

    /// <summary>Whether the tables were read from their parts.</summary>
    internal bool IsRead => tables != null;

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
        var name = (string?)root.Attribute("displayName") ?? (string?)root.Attribute("name");
        if (name == null || (string?)root.Attribute("ref") is not { } area || !RangeRef.TryParse(area, out var range))
            return null;
        // A table stays the same object over all edits: it takes what its part says now.
        if (!known.TryGetValue(part, out var table))
            known.Add(part, table = new Table(sheet, part));
        table.Load(sheet, root, name, range);
        return table;
    }

    public int Count => All.Count;

    public IEnumerator<Table> GetEnumerator() => All.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>The table of a name (letters in either case); null where there is none.</summary>
    public Table? this[string name] => All.Find(t => string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>The table a cell lies in; null for a cell in none.</summary>
    public Table? At(Worksheet? sheet, int row, int column)
    {
        foreach (var table in All)
        {
            if (ReferenceEquals(table.Sheet, sheet) && table.Range.Contains(row, column))
                return table;
        }
        return book.Taking is { } taking && ReferenceEquals(taking.Sheet, sheet) && taking.Row == row && taking.Column == column ? taking.Table : null;
    }

    /// <summary>
    /// A formula with its tables named as files name them: one named alone (SUM(Sales)) with brackets (SUM(Sales[])),
    /// since a name alone is a defined name's to Excel; and the cell's own table where a reference names none ([@Qty]
    /// is Sales[@Qty]), without which Excel opens no file.
    /// </summary>
    internal string Named(string formula, Worksheet? sheet, int row, int column, Table? own = null)
    {
        var any = formula.Contains('[');
        foreach (var table in All)
            any |= formula.Contains(table.Name, StringComparison.OrdinalIgnoreCase);
        if (!any || FormulaParser.TryParse(formula, row, column) is not { } parsed)
            return formula;
        var namer = new Namer(this, name => book.Names.Find(name, sheet) != null, own ?? At(sheet, row, column));
        var made = namer.Of(parsed.Root);
        return ReferenceEquals(made, parsed.Root) ? formula : FormulaWriter.Write(new ParsedFormula(made, parsed.Trailing), row, column);
    }

    sealed class Namer(Tables tables, Func<string, bool> defined, Table? own) : NodeRewriter
    {
        public Node Of(Node node) => Visit(node);

        protected override Node Reference(RefNode node) => node;

        protected override Node Table(TableRefNode node) => string.IsNullOrEmpty(node.Table) && own != null ? new TableRefNode(own.Name, node.Specifier) { Space = node.Space } : node;

        protected override Node Named(NameNode node) => node.Sheet == null && tables[node.Name] is { } table && !defined(node.Name) ? new TableRefNode(table.Name, "[]") { Space = node.Space } : node;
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
            switch ((local?.Language ?? Language.English).TablePart(written))
            {
                case "#All":
                    All = true;
                    break;
                case "#Headers":
                    Headers = true;
                    break;
                case "#Data":
                    Data = true;
                    break;
                case "#Totals":
                    Totals = true;
                    break;
                case "#This Row":
                    ThisRow = true;
                    break;
                default:
                    return false;
            }
            return true;
        }
        if (written.Length == 0 && bare)
            return true;
        if (FirstColumn != null)
            return false;
        FirstColumn = Unescape(written.ToString());
        return true;
    }

    /// <summary>The cells the reference names for the cell a formula is calculated for.</summary>
    public Value Resolve(Evaluator evaluator)
    {
        var table = Table != null ? evaluator.Book.Tables[Table] : evaluator.Book.Tables.At(evaluator.Sheet, evaluator.Row, evaluator.Column);
        if (table == null)
            return Value.BadReference;
        return Area(table, evaluator.Row, out var area) is { } error ? Value.Fail(error) : Value.Of(new Reference(table.Sheet, area));
    }

    /// <summary>The cells the reference names in a table for a formula in a row; the error it is where it names none.</summary>
    public CellError? Area(Table table, int row, out RangeRef area)
    {
        area = default;
        var range = table.Range;
        var (dataFirst, dataLast) = table.DataRows;
        int top, bottom;
        if (ThisRow)
        {
            // The formula's own row, which must be one of the table's rows of data (on the table's sheet or beside it).
            if (row < dataFirst || row > dataLast)
                return CellError.Value;
            top = bottom = row;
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
                return CellError.Reference;
            if (headers && totals && !Data)
                return CellError.Value;
            top = headers ? range.Row : totals && !Data ? range.LastRow : dataFirst;
            bottom = totals ? range.LastRow : headers && !Data ? range.Row : dataLast;
        }
        if (bottom < top)
            return CellError.Reference;
        var (left, right) = (range.Column, range.LastColumn);
        if (FirstColumn != null)
        {
            var first = table.ColumnIndex(FirstColumn);
            var last = LastColumn == null ? first : table.ColumnIndex(LastColumn);
            if (first < 0 || last < 0)
                return CellError.Reference;
            (left, right) = (range.Column + Math.Min(first, last), range.Column + Math.Max(first, last));
        }
        area = new RangeRef(top, left, bottom, right);
        return null;
    }
}
