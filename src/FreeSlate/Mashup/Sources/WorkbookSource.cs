using System.Globalization;
using System.Text;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Mashup;

/// <summary>
/// Workbooks as tables of tables: those of files, and the one the formulas stand in. What Excel's answers show
/// (questions/m/sources-workbook.txt, sources-current.txt, sources-current-more.txt), if not said otherwise.
/// </summary>
static class WorkbookSource
{
    static readonly MTableType OfFile = Told(LibraryBuilder.Type("table [Name = text, Data = table, Item = text, Kind = text, Hidden = logical] key Item+Kind"),
        ("NavigationTable.NameColumn", "Name"), ("NavigationTable.DataColumn", "Data"), ("NavigationTable.KindColumn", "Kind"), ("NavigationTable.HiddenColumn", "Hidden"));

    static readonly MTableType OfCurrent = Told(LibraryBuilder.Type("table [Content = any, Name = text] key Name"), ("NavigationTable.NameColumn", "Name"), ("NavigationTable.DataColumn", "Content"));

    static MTableType Told(MType type, params (string Name, string Column)[] columns) => (MTableType)type.WithMetadata(new MRecord([.. columns.Select(c => (c.Name, (MReference)MText.Of(c.Column)))]));

    public static void Add(LibraryBuilder to)
    {
        to.Function("Excel.Workbook", "(workbook as binary, optional useHeaders as any, optional delayTypes as nullable logical) as table", c =>
        {
            var reading = Reading.Of(c);
            var bytes = c.Bytes(0);
            return Contents(Read(() => Workbook.Open(bytes)), reading, c.Engine.Culture);
        });
        to.Function("Excel.CurrentWorkbook", "() as table", c =>
        {
            var book = c.Engine.Host.CurrentWorkbook ?? throw IMashupHost.Refused("the workbook it stands in");
            return new CurrentTable(book);
        });
        to.Function("Excel.ShapeTable", "(table as table, optional options as nullable [optional MaxDepth = nullable Int32.Type, optional AllowedTypeNames = nullable {text}, optional ApiVersion = nullable text]) as any", Shaped);
    }

    // --- Files ----------------------------------------------------------------------------------------------------

    /// <summary>How a workbook is to be read.</summary>
    /// <param name="HasHeaders">Whether the first row of a sheet or range names the columns.</param>
    /// <param name="IsUntyped">Whether the columns get no types.</param>
    /// <param name="IsMeasured">Whether a sheet is as large as its cells say, not as its part says.</param>
    sealed record Reading(bool HasHeaders, bool IsUntyped, bool IsMeasured)
    {
        /// <summary>The headers are asked for by themselves, or all is said in a record; not both.</summary>
        public static Reading Of(Call call)
        {
            if (call[1] is not MRecord options)
                return new(IsTrue(call[1]), call.Logical(2), false);
            if (call.Has(2))
                throw MException.NotOfType(options, MType.Logical);
            var (headers, untyped, measured) = (false, false, false);
            for (var i = 0; i < options.Names.Count; i++)
            {
                switch (options.Names[i])
                {
                    case "UseHeaders":
                        headers = IsTrue(options[i].Value);
                        break;
                    case "DelayTypes":
                        untyped = IsTrue(options[i].Value);
                        break;
                    case "InferSheetDimensions":
                        measured = IsTrue(options[i].Value);
                        break;
                    default:
                        throw MException.Expression($"There is no option \"{options.Names[i]}\" here.", options[i].Value);
                }
            }
            return new(headers, untyped, measured);
        }

        static bool IsTrue(MValue value) => value switch
        {
            MNull => false,
            MLogical logical => logical.IsTrue,
            _ => throw MException.NotOfType(value, MType.Logical),
        };
    }

    /// <summary>What a damaged file, one that is no workbook or one with a password answers is an error of the formula.</summary>
    static T Read<T>(Func<T> read)
    {
        try
        {
            return read();
        }
        catch (Exception error) when (error is InvalidDataException or FormatException or NotSupportedException or PasswordException or EndOfStreamException or System.Xml.XmlException)
        {
            throw MException.Format(error.Message, null);
        }
    }

    /// <summary>The sheets, hidden ones too, then the tables, then the names of ranges.</summary>
    static MTable Contents(Workbook book, Reading reading, MCulture culture)
    {
        var (rows, taken, number) = (new List<MRecord>(), new HashSet<string>(StringComparer.Ordinal), 0);
        // Sheets without cells of their own, those of charts, are left out: by the documentation, which knows sheets of cells alone.
        foreach (var sheet in book.Sheets.Where(s => s.HasCells))
        {
            Add(sheet.Name, sheet.Name, "Sheet", sheet.Visibility != SheetVisibility.Visible, () =>
            {
                var said = reading.IsMeasured ? null : Said(book, sheet);
                sheet.Load();
                return sheet.UsedRange is { } used ? Range(sheet, said ?? used, reading, culture, false) : Range(sheet, null, reading, culture, false);
            });
        }
        foreach (var table in book.Tables)
            Add(table.Name, table.Name, "Table", false, () => Of(table, reading, culture));
        foreach (var name in book.Names)
        {
            // A name of a constant, of a formula, of several ranges or of none is not among them.
            if (Named(book, name) is not var (sheet, range))
                continue;
            Add(name.Name, name.ToString(), "DefinedName", name.Hidden || name.Name.Equals("_xlnm._FilterDatabase", StringComparison.OrdinalIgnoreCase), () =>
            {
                sheet.Load();
                var used = sheet.UsedRange;
                // Whole rows go from the first column to the last the sheet uses.
                if (range.Columns == Grid.Columns && range.Rows < Grid.Rows)
                    range = range with { LastColumn = used?.LastColumn ?? 0 };
                return Range(sheet, range, reading, culture, false);
            });
        }
        return new PartsTable(rows);

        // A name that is there already gets a number, counted on over all of them.
        void Add(string name, string item, string kind, bool isHidden, Func<MTable> data)
        {
            var free = name;
            while (!taken.Add(free))
                free = name + (++number).ToString(CultureInfo.InvariantCulture);
            rows.Add(new MRecord(OfFile.Columns, MText.Of(free), MDelayed.Of(() => Read(data)), MText.Of(item), MText.Of(kind), MLogical.Of(isHidden)));
        }
    }

    /// <summary>The parts of a workbook, each found by its item and its kind. Where there is none the error shows them all with their keys.</summary>
    sealed class PartsTable(List<MRecord> rows) : MTable(OfFile), IKeyed
    {
        public override IEnumerable<MRecord> Rows => rows;

        public override bool TryCount(out long count)
        {
            count = rows.Count;
            return true;
        }

        public override MRecord? At(int index) => (uint)index < (uint)rows.Count ? rows[index] : null;

        public bool TryFind(MRecord key, bool optional, out MRecord? row)
        {
            row = null;
            if (key.Names.Count != 2 || key.Option("Item") is not { } item || key.Option("Kind") is not { } kind)
                return false;
            row = rows.Find(r => MOperators.Equal(r[2].Value, item) && MOperators.Equal(r[3].Value, kind));
            return row != null || optional ? true : throw MException.Expression("The workbook has no such part.", new MRecord(("Key", key), ("Table", this)));
        }
    }

    /// <summary>The range a name stands for, where its formula is that of one range and nothing else.</summary>
    static (Worksheet Sheet, RangeRef Range)? Named(Workbook book, DefinedName name) =>
        name.Parts?.Root is RefNode { Sheet: { Book: null, First: { } first, Last: null } } place && book.Sheet(first) is { HasCells: true } sheet ? (sheet, place.Resolve(0, 0)) : null;

    /// <summary>
    /// The size a sheet's part says it has, which Excel goes by even where it is not true: of a sheet of three columns that
    /// says "A1:B2" there are two columns and two rows. Null where it says none, and for sheets of binary files.
    /// </summary>
    static RangeRef? Said(Workbook book, Worksheet sheet)
    {
        if (sheet.Part == null || !book.Package.Exists(sheet.Part))
            return null;
        // It stands before the cells, behind little else.
        var text = Encoding.UTF8.GetString(book.Package.ReadStart(sheet.Part, 0x4000));
        var end = text.IndexOf("sheetData", StringComparison.Ordinal);
        var at = text.AsSpan(0, end < 0 ? text.Length : end).IndexOf("dimension ", StringComparison.Ordinal);
        if (at <= 0 || text[at - 1] is not ('<' or ':'))
            return null;
        const string attribute = "ref=\"";
        var from = text.IndexOf(attribute, at, StringComparison.Ordinal) + attribute.Length;
        var to = from < attribute.Length ? -1 : text.IndexOf('"', from);
        return to > from && RangeRef.TryParse(text.AsSpan(from, to - from), out var range) ? range : null;
    }

    static MTable Of(Table table, Reading reading, MCulture culture)
    {
        // Its totals are among its rows, and its columns are called what the table calls them, asked for or not.
        table.Sheet.Load();
        var range = table.Range with { Row = table.DataRange.Row };
        return Range(table.Sheet, range, reading with { HasHeaders = false }, culture, true, Names(table));
    }

    static string[] Names(Table table) => [.. table.Columns.Select(c => c.Name)];

    /// <summary>A range of a sheet as a table. It ends with the last row there is, but it has all its columns.</summary>
    static MTable Range(Worksheet sheet, RangeRef? of, Reading reading, MCulture culture, bool isTable, string[]? names = null)
    {
        var (book, cells) = (sheet.Workbook, new CellReader(sheet.Workbook, isLive: false));
        var place = of ?? default;
        var (first, last) = (place.Row, of == null ? -1 : Math.Min(place.LastRow, sheet.Cells.RowCount - 1));
        var count = of == null ? 1 : place.Columns;
        var isNamed = reading.HasHeaders && first <= last;
        if (isNamed)
            names = Heads(sheet, first++, place.Column, count, cells, culture);
        var keys = names == null ? TableTools.Numbered(count) : MKeys.Of(names);
        int[] columns = [.. Enumerable.Range(place.Column, count)];
        var types = reading.IsUntyped ? null : cells.Types(sheet, first, last, columns);
        var layout = types == null ? MTableType.OfAny(keys) : MTableType.Of(MRecordType.Of(keys, types));
        // What Excel notes with a table: that its types were not looked for, that its first row may be names.
        var notes = new List<(string, MReference)>();
        if (reading.IsUntyped)
            notes.Add(("ShouldInferTableType", MNull.Value));
        if (!isTable && !isNamed)
            notes.Add(("FirstRowMayContainHeaders", MNull.Value));
        var table = new RangeTable(layout, sheet, first, last, columns, cells);
        return notes.Count == 0 ? table : (MTable)table.WithMetadata(new MRecord([.. notes]));
    }

    /// <summary>
    /// The names a row of cells gives the columns. Texts are names as they are; what has none leaves Column1, Column2 by its
    /// place. A name that is there already gets a number, counted on over the whole range (measured: x, x, x1, x become x, x1,
    /// x12, x3), but a cell without a name does not look whether its place's is taken: then the table is an error.
    /// </summary>
    static string[] Heads(Worksheet sheet, int row, int column, int count, CellReader cells, MCulture culture)
    {
        var (names, taken, number) = (new string[count], new HashSet<string>(StringComparer.Ordinal), 0);
        for (var i = 0; i < count; i++)
        {
            if (!sheet.Cells.TryGet(row, column + i, out var cell) || Name(cell.Value.Kind == ValueKind.Error ? MNull.Value : cells.Value(in cell).Value) is not { } name)
            {
                names[i] = "Column" + (i + 1).ToString(CultureInfo.InvariantCulture);
                continue;
            }
            for (names[i] = name; !taken.Add(names[i]);)
                names[i] = name + (++number).ToString(CultureInfo.InvariantCulture);
        }
        return names;

        string? Name(MValue value) => value switch
        {
            MNull => null,
            MText text => text.Text,
            // Numbers are written in the way of no region, with all the digits they have in the file.
            MNumber => (TextLibrary.From(value, MCulture.Invariant) as MText)?.Text,
            // The day has its time in the name: "15.03.2023 00:00:00".
            MDate date => (TextLibrary.From(new MDateTime(date.Date.ToDateTime(TimeOnly.MinValue)), culture) as MText)?.Text,
            _ => (TextLibrary.From(value, culture) as MText)?.Text,
        };
    }

    // --- The workbook the formulas stand in ------------------------------------------------------------------------

    /// <summary>
    /// The tables and names of a workbook that is open: the tables sheet by sheet, then the names by the alphabet, those of
    /// a sheet with its name before theirs, which does not count for the order. A name may be a formula that gives a range
    /// (OFFSET); that of a constant or of several ranges is not there. A hidden one is, but its content is an error.
    /// </summary>
    sealed class CurrentTable(Workbook book) : MTable(OfCurrent), IKeyed
    {
        public override IEnumerable<MRecord> Rows
        {
            get
            {
                foreach (var table in book.Tables)
                    yield return Row(table.Name, () => Content(table));
                foreach (var name in book.Names.Order(Comparer<DefinedName>.Create((a, b) => book.Culture.Compare(Title(a), Title(b)))))
                {
                    if (Place(name) is not { } place)
                        continue;
                    var shown = name.Sheet == null ? Title(name) : $"{Culture.EnUS.SheetName(name.Sheet.Name)}!{Title(name)}";
                    yield return Row(shown, () => name.Hidden || name.Name.Equals("_xlnm._FilterDatabase", StringComparison.OrdinalIgnoreCase)
                        ? throw MException.Expression("The name is a hidden one.", MText.Of(shown)) : Content(shown, place.Sheet, place.Range, null));
                }
            }
        }

        MRecord Row(string name, Func<MValue> content) => new(Columns, MDelayed.Of(content), MText.Of(name));

        /// <summary>The name as the user sees it: those of Excel's own in the words of the region, as far as these are known here.</summary>
        string Title(DefinedName name)
        {
            if (!name.IsBuiltIn)
                return name.Name;
            var own = name.Name[6..];
            return book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase)
                ? own switch { "_FilterDatabase" => "_FilterDatenbank", "Print_Area" => "Druckbereich", "Print_Titles" => "Drucktitel", _ => own } : own;
        }

        (Worksheet Sheet, RangeRef Range)? Place(DefinedName name)
        {
            if (WorkbookSource.Named(book, name) is { } place)
                return place;
            return name.Parts is { Root: not (RefNode or NumberNode or TextNode or LogicalNode or ErrorNode or ArrayNode) } formula && (name.Sheet ?? book.Sheets.FirstOrDefault(s => s.HasCells)) is { } sheet
                && book.Calculator.Refer(formula, sheet, 0, 0) is { } cells ? (cells.Sheet, cells.Range) : null;
        }

        MTable Content(Table table) => Content(table.Name, table.Sheet, table.Range with { Row = table.DataRange.Row }, Names(table));

        /// <summary>A range has all its rows, also the empty ones below the last there is, and its columns have no types.</summary>
        static MTable Content(string name, Worksheet sheet, RangeRef range, string[]? names)
        {
            sheet.Load();
            var cells = new CellReader(sheet.Workbook, isLive: true);
            int[] columns = [.. Enumerable.Range(range.Column, range.Columns)];
            // Excel asks for all values at once, and there are none if one of them is shown as a day that no calendar has.
            if (cells.HasNoDay(sheet, range))
                throw MException.Expression("A cell of the range is shown as a day that there is not.", MText.Of(name));
            var table = new RangeTable(MTableType.OfAny(names == null ? TableTools.Numbered(range.Columns) : MKeys.Of(names)), sheet, range.Row, range.LastRow, columns, cells);
            return (MTable)table.WithMetadata(new MRecord([("ShouldInferTableType", MNull.Value), .. names != null ? [] : new (string, MReference)[] { ("FirstRowMayContainHeaders", MNull.Value) }]));
        }

        /// <summary>A name is looked up without regard to case, and one that is not there is told by itself.</summary>
        public bool TryFind(MRecord key, bool optional, out MRecord? row)
        {
            row = null;
            if (key.Names.Count != 1 || key.Names[0] != "Name" || key[0].Value is not MText name)
                return false;
            row = Rows.FirstOrDefault(r => string.Equals(((MText)r[1].Value).Text, name.Text, StringComparison.OrdinalIgnoreCase));
            return row != null || optional ? true : throw MException.Expression($"The workbook has no table and no range of the name \"{name.Text}\".", name);
        }
    }

    // --- What a sheet can show ------------------------------------------------------------------------------------

    /// <summary>
    /// A table as the grid of Excel can show it: values that have parts are told by their kind alone. (The documentation says
    /// how deep lists and records may be kept for whoever can show them; Excel here keeps none whatever it is told.)
    /// </summary>
    static MValue Shaped(Call call)
    {
        var table = call.Table(0);
        var options = call[1] as MRecord ?? MRecord.Empty;
        foreach (var name in options.Names)
        {
            if (name is not ("MaxDepth" or "AllowedTypeNames" or "ApiVersion"))
                throw MException.Expression($"There is no option \"{name}\" here.", null);
        }
        string[] versions = ["ExcelDesktop.0", "ExcelOnline.0"];
        if (options.Option("ApiVersion") is MText version && !versions.Contains(version.Text))
            throw MException.Expression("There is no such version.", new MRecord(("DataSourceName", MText.Of("Excel.ShapeTable")), ("ApiVersion", MList.Of([.. versions.Select(MText.Of)]))));
        return MTable.Stream(table.Layout, () => table.Rows.Select(row => row.Error != null ? row : new MRecord(table.Columns, Array.ConvertAll(row.FieldArray, cell => MDelayed.Of(() => cell.Value switch
        {
            MList => MText.Of("[List]"),
            MRecord => MText.Of("[Record]"),
            MTable => MText.Of("[Table]"),
            MBinary => MText.Of("[Binary]"),
            MType => MText.Of("[Type]"),
            MFunction => MText.Of("[Function]"),
            var value => value,
        })))));
    }
}
