using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Vba;

// Which cells a member of a range means: by numbers and letters inside it, beside it, around it; how they are written. All measured from Excel.
sealed partial class RangeObject
{
    static void DescribePlaces(VbaTypeBuilder<RangeObject> t)
    {
        t.Get("Cells As Range", o => new RangeObject(o.Sheet, o.Areas));
        t.Get("Rows As Range", o => new RangeObject(o.Sheet, o.Areas, RangeKind.Rows));
        t.Get("Columns As Range", o => new RangeObject(o.Sheet, o.Areas, RangeKind.Columns));
        t.Get("Areas As Areas", o => new AreasObject(o));
        t.Get("EntireRow As Range", o => new RangeObject(o.Sheet, [.. o.Areas.Select(a => a with { Column = 0, LastColumn = Grid.Columns - 1 })], RangeKind.Rows));
        t.Get("EntireColumn As Range", o => new RangeObject(o.Sheet, [.. o.Areas.Select(a => a with { Row = 0, LastRow = Grid.Rows - 1 })], RangeKind.Columns));
        t.Get("Range(Cell1, [Cell2]) As Range", (o, a) => o.Within(a));
        t.Get("Offset([RowOffset], [ColumnOffset]) As Range", (o, a) => o.Moved(a.Whole(0, 0), a.Whole(1, 0)));
        t.Get("Resize([RowSize], [ColumnSize]) As Range", (o, a) => o.Sized(a));
        t.Get("End(Direction As XlDirection) As Range", (o, a) => o.End(a[0].ToInt32()));
        t.Get("Next As Range", o => o.Beside(1));
        t.Get("Previous As Range", o => o.Beside(-1));
        t.Get("CurrentRegion As Range", o => o.On(o.Sheet.CurrentRegion(o.Area.Row, o.Area.Column)));
        t.Get("Worksheet As Worksheet", o => o.Excel.ObjectOf(o.Sheet));
        t.Get("Row As Long", o => o.Area.Row + 1);
        t.Get("Column As Long", o => o.Area.Column + 1);
        t.Get("Count As Long", o => o.Counted <= int.MaxValue ? (int)o.Counted : throw new VbaException(6));
        t.Get("CountLarge", o => VbaValue.LongLong(o.Counted));
        t.Get("Address([RowAbsolute], [ColumnAbsolute], [ReferenceStyle As XlReferenceStyle = 1], [External], [RelativeTo]) As String", (o, a) => o.Address(a, null));
        t.Get("AddressLocal([RowAbsolute], [ColumnAbsolute], [ReferenceStyle As XlReferenceStyle = 1], [External], [RelativeTo]) As String", (o, a) => o.Address(a, o.Book.Culture));
        t.Get("Left", o => Points(o.Sheet.ColumnsWidth(0, o.Area.Column)));
        t.Get("Top", o => Points(o.Sheet.RowsHeight(0, o.Area.Row)));
        t.Get("Width", o => Points(o.Sheet.ColumnsWidth(o.Area.Column, o.Area.LastColumn + 1)));
        t.Get("Height", o => Points(o.Sheet.RowsHeight(o.Area.Row, o.Area.LastRow + 1)));
        t.Each(o => o.All());
        t.Method("Select", (o, a) => o.SelectAsync());
        t.Method("Activate", (o, a) => o.ActivateAsync());
        t.Method("Show", o =>
        {
            o.Scroll(false);
            return true;
        });
    }

    /// <summary>How many cells it has, or rows or columns: of these only those of the first area count (measured).</summary>
    long Counted => Kind switch { RangeKind.Rows => Area.Rows, RangeKind.Columns => Area.Columns, _ => Areas.Sum(a => a.Count) };

    // ---- Inside

    /// <summary>
    /// What an index in brackets means: a cell by row and column or by its number (row by row, columns by the width of the first area, also beyond the range), one
    /// of its rows or columns, which a text can name ("2:4", "B").
    /// </summary>
    RangeObject Item(VbaArguments a)
    {
        var area = Area;
        if (Kind == RangeKind.Cells)
        {
            if (!a.Has(1))
                return Numbered(a[0]);
            return Checked(area.Row + RowOf(a), area.Column + ColumnOf(a[1]), area.Row + RowOf(a), area.Column + ColumnOf(a[1]));
        }
        if (a.Has(1))
            throw ExcelErrors.Failed();
        var rows = Kind == RangeKind.Rows;
        var (from, to) = Lines(a[0], rows);
        return rows ? Checked(area.Row + from, area.Column, area.Row + to, area.LastColumn, Kind) : Checked(area.Row, area.Column + from, area.LastRow, area.Column + to, Kind);
    }

    static long RowOf(VbaArguments a) => a.Has(0) ? (long)a[0].ToInt32() - 1 : 0;

    /// <summary>The column an index means, from 0: a number, or letters.</summary>
    /// <exception cref="VbaException">Error 13 for letters no column has; 1004 for other texts.</exception>
    static long ColumnOf(VbaValue index)
    {
        if (index.AsObject is { } held)
            index = held.GetDefault();
        if (!index.IsText)
            return (long)index.ToInt32() - 1;
        var text = index.ToText();
        foreach (var letter in text)
        {
            if (!char.IsAsciiLetter(letter))
                throw ExcelErrors.Failed();
        }
        return Column(text);
    }

    static int Column(ReadOnlySpan<char> letters) =>
        letters.Length is > 0 and <= 3 && CellRef.ColumnIndex(letters) is >= 0 and < Grid.Columns and var column ? column : throw ExcelErrors.Mismatch();

    /// <summary>The cell with a number: 1 is the first, the next one is right of it, then comes the next row. Rows and columns before the first are counted back.</summary>
    RangeObject Numbered(VbaValue index)
    {
        if (index.AsObject is { } held)
            index = held.GetDefault();
        if (index.IsText && !double.TryParse(index.ToText(), NumberStyles.Float, CultureInfo.InvariantCulture, out _))
            throw ExcelErrors.Invalid();
        var number = Math.Round(index.ToDouble(), MidpointRounding.ToEven) - 1;
        if (!(Math.Abs(number) < 1L << 40))
            throw ExcelErrors.Failed();
        var (area, n) = (Area, (long)number);
        var (row, column) = (area.Row + n / area.Columns, area.Column + n % area.Columns);
        return Checked(row, column, row, column);
    }

    /// <summary>The rows or columns an index means, from 0: a number, or a text that names one or several of them.</summary>
    static (long From, long To) Lines(VbaValue index, bool rows)
    {
        if (index.AsObject is { } held)
            index = held.GetDefault();
        if (!index.IsText)
        {
            var one = (long)index.ToInt32() - 1;
            return (one, one);
        }
        var text = index.ToText();
        if (text.Contains(','))
            throw ExcelErrors.Mismatch();
        var parts = text.Replace("$", "").Split(':');
        if (parts.Length > 2)
            throw ExcelErrors.Mismatch();
        var (from, to) = (Line(parts[0].Trim()), Line(parts[^1].Trim()));
        return (Math.Min(from, to), Math.Max(from, to));

        long Line(string part)
        {
            if (rows)
                return long.TryParse(part, NumberStyles.None, CultureInfo.InvariantCulture, out var row) ? row - 1 : throw ExcelErrors.Failed();
            foreach (var letter in part)
            {
                if (!char.IsAsciiLetter(letter))
                    throw ExcelErrors.Failed();
            }
            return Column(part);
        }
    }

    /// <summary>What Range(…) of a range means: the cells texts name on a sheet whose first cell were the first of this one.</summary>
    RangeObject Within(VbaArguments a)
    {
        var named = RangeTexts.Read(Sheet, a, "Range", false);
        var (down, right) = (Area.Row, Area.Column);
        var areas = new RangeRef[named.Areas.Count];
        for (var i = 0; i < areas.Length; i++)
            areas[i] = Shifted(named.Areas[i], down, right);
        return new RangeObject(sheet, areas);
    }

    /// <summary>An area moved by rows and columns.</summary>
    /// <exception cref="VbaException">Error 1004: it would reach beyond the sheet.</exception>
    static RangeRef Shifted(RangeRef area, long rows, long columns)
    {
        if (area.Row + rows < 0 || area.LastRow + rows >= Grid.Rows || area.Column + columns < 0 || area.LastColumn + columns >= Grid.Columns)
            throw ExcelErrors.Failed();
        return new RangeRef((int)(area.Row + rows), (int)(area.Column + columns), (int)(area.LastRow + rows), (int)(area.LastColumn + columns));
    }

    /// <summary>
    /// All it has, one after another, over all areas: cells row by row, rows, or columns. Which is next is asked when it is wanted, as Excel does (measured): a loop
    /// that takes cells out makes the range shorter, and steps over the one that came in the place of the one it took.
    /// </summary>
    IEnumerable<VbaValue> All()
    {
        // The areas as they were for the last one, whose turn it is, and how much those before it have.
        var (several, one, turn, before) = (all, first, 0, 0L);
        for (var index = 0L; Exists; index++)
        {
            if (several != all || one != first)
                (several, one, turn, before) = (all, first, 0, 0);
            var area = all == null ? first : all[turn];
            for (long size; index - before >= (size = Kind switch { RangeKind.Rows => area.Rows, RangeKind.Columns => area.Columns, _ => area.Count }); area = all![turn])
            {
                before += size;
                if (++turn >= (all?.Length ?? 1))
                    yield break;
            }
            var n = index - before;
            var (row, column) = Kind switch { RangeKind.Rows => ((int)n, 0), RangeKind.Columns => (0, (int)n), _ => ((int)(n / area.Columns), (int)(n % area.Columns)) };
            (row, column) = (area.Row + row, area.Column + column);
            yield return new RangeObject(sheet, new RangeRef(row, column, Kind == RangeKind.Columns ? area.LastRow : row, Kind == RangeKind.Rows ? area.LastColumn : column), Kind);
        }
    }

    // ---- Beside

    /// <summary>
    /// The cells some rows and columns further. From a merged cell the steps go over all of it, and end in one cell (measured: with B3:C4 merged B3.Offset(1, 0) is B5,
    /// B3.Offset(0, 1) is D3).
    /// </summary>
    RangeObject Moved(int rows, int columns)
    {
        if (HasSeveral)
            return new RangeObject(sheet, [.. all!.Select(a => Shifted(a, rows, columns))], Kind);
        var area = first;
        if (Kind == RangeKind.Cells && sheet.MergedRange(area.Row, area.Column) is { } merged && (area == merged || area == new RangeRef(merged.First)))
        {
            var row = rows > 0 ? merged.LastRow + rows : merged.Row + rows;
            var column = columns > 0 ? merged.LastColumn + columns : merged.Column + columns;
            return Checked(row, column, row, column);
        }
        return new RangeObject(sheet, Shifted(area, rows, columns), Kind);
    }

    RangeObject Sized(VbaArguments a)
    {
        if (HasSeveral)
            throw ExcelErrors.Failed();
        var area = first;
        long rows = a.Whole(0, area.Rows), columns = a.Whole(1, area.Columns);
        return Checked(area.Row, area.Column, area.Row + rows - 1, area.Column + columns - 1, Kind);
    }

    /// <summary>The last cell of a block, or the first of the next one, as Ctrl with an arrow key finds it.</summary>
    RangeObject End(int direction)
    {
        var way = direction switch
        {
            -4162 or 3 => Direction.Up,
            -4121 or 4 => Direction.Down,
            -4159 or 1 => Direction.Left,
            -4161 or 2 => Direction.Right,
            _ => throw ExcelErrors.Failed(),
        };
        Excel.Settle(Book);
        return On(new RangeRef(Sheet.Jump(Area.Row, Area.Column, way)));
    }

    /// <summary>The cell the Tab key goes to: the one to the right, or left; on a protected sheet the next one that may be changed.</summary>
    RangeObject Beside(int step)
    {
        var (row, column) = (Area.Row, Area.Column);
        if (Refusals.Protection(sheet) == null)
            return Checked(row, column + step, row, column + step);
        // Cells that may be changed are those whose format says so: row by row, round the sheet (measured).
        var open = Unlocked();
        if (open.Count == 0)
            return Checked(row, column + step, row, column + step);
        var here = new CellRef(row, column);
        var found = step > 0 ? open.Find(c => c.CompareTo(here) > 0) : open.FindLast(c => c.CompareTo(here) < 0);
        if (found == default && !(step > 0 ? open.Exists(c => c.CompareTo(here) > 0) : open.Exists(c => c.CompareTo(here) < 0)))
            found = step > 0 ? open[0] : open[^1];
        return On(new RangeRef(found));
    }

    /// <summary>The cells of the used range a user may change on the protected sheet, row by row.</summary>
    /// <summary>AllowEdit: whether the user may change all of the cells.</summary>
    internal bool AllowsEdit => Areas.All(sheet.CanEdit);

    List<CellRef> Unlocked()
    {
        var open = new List<CellRef>();
        if (sheet.UsedRange is not { } used)
            return open;
        for (var r = used.Row; r <= used.LastRow; r++)
        {
            for (var c = used.Column; c <= used.LastColumn; c++)
            {
                if (sheet.CanEdit(r, c))
                    open.Add(new CellRef(r, c));
            }
        }
        return open;
    }

    // ---- Written

    /// <summary>The address as macros write it: "$A$1:$B$3", several areas with commas between.</summary>
    public string Address(bool rowAbsolute = true, bool columnAbsolute = true) =>
        HasSeveral ? string.Join(',', all!.Select(a => a.Address(rowAbsolute, columnAbsolute))) : first.Address(rowAbsolute, columnAbsolute);

    /// <summary>The longest address Excel gives: areas that would go beyond are left out (measured).</summary>
    const int LongestAddress = 255;

    string Address(VbaArguments a, Culture? culture)
    {
        var style = a.Has(2) && a[2].ToInt32() != 1 ? ReferenceStyle.R1C1 : ReferenceStyle.A1;
        bool rows = Said(a, 0), columns = Said(a, 1), external = a.Has(3) && Said(a, 3);
        var from = a.RangeOrNull(4) is { } other ? other.Area.First : default;
        var text = Sheet.Address(first, rows, columns, style, external, from, culture);
        if (all == null)
            return text;
        var separator = culture?.ListSeparator ?? ',';
        foreach (var area in all.Skip(1))
        {
            var more = area.Address(rows, columns, style, from, culture);
            if (text.Length + 1 + more.Length > LongestAddress)
                break;
            text += separator + more;
        }
        return text;
    }

    /// <summary>An argument that is true or false; a text that is neither counts as true (measured).</summary>
    static bool Said(VbaArguments a, int index)
    {
        if (!a.Has(index))
            return true;
        return a[index].IsText && !double.TryParse(a[index].ToText(), NumberStyles.Float, CultureInfo.InvariantCulture, out _) && !bool.TryParse(a[index].ToText(), out _) || a[index].ToBoolean();
    }

    static VbaValue Points(long pixels) => VbaValue.Double(pixels * 0.75);

    // ---- Selected

    /// <summary>Whether its sheet is the one in front, whose cells alone can be selected.</summary>
    bool IsInFront => Excel.ActiveWorkbook == Book && Excel.ActiveSheet == Sheet;

    /// <summary>Selects the cells, merged ones as a whole; the first is the active one.</summary>
    /// <exception cref="VbaException">Error 1004: another sheet is in front.</exception>
    public async ValueTask<VbaValue> SelectAsync()
    {
        if (!IsInFront)
            throw ExcelErrors.MethodFailed("Select", "Range");
        await Excel.SelectAsync(sheet, [.. Areas.Select(Whole)], Corner);
        return true;
    }

    /// <summary>The first cell; the one that stands for it where it is part of merged ones.</summary>
    CellRef Corner => sheet.MergedRange(first.Row, first.Column)?.First ?? first.First;

    /// <summary>Makes the first cell the active one: where that is among those selected the selection stays (measured, also for several cells), else the cells are selected.</summary>
    /// <exception cref="VbaException">Error 1004: another sheet is in front.</exception>
    public async ValueTask<VbaValue> ActivateAsync()
    {
        if (!IsInFront)
            throw ExcelErrors.MethodFailed("Activate", "Range");
        var within = Excel.SelectedObject == null && sheet.Selection.Any(s => s.Contains(first.First));
        await Excel.SelectAsync(sheet, within ? sheet.Selection : [.. Areas.Select(Whole)], Corner);
        return true;
    }

    /// <summary>An area with all of the merged cells it touches.</summary>
    RangeRef Whole(RangeRef area)
    {
        if (sheet.MergedRanges.Count == 0 || area.IsWholeRows || area.IsWholeColumns)
            return area;
        for (var grown = true; grown;)
        {
            grown = false;
            foreach (var merged in sheet.MergedRanges)
            {
                if (merged.Intersects(area) && !area.Contains(merged))
                    (area, grown) = (area.Union(merged), true);
            }
        }
        return area;
    }

    /// <summary>Scrolls the sheet to the cells: to the corner of the window, or as little as shows them where they lie before it.</summary>
    public void Scroll(bool corner)
    {
        var (row, column) = (Area.Row, Area.Column);
        var top = sheet.View.TopLeft;
        var to = corner ? first.First : new CellRef(Math.Min(top.Row, row), Math.Min(top.Column, column));
        if (to != top)
            sheet.View = sheet.View with { TopLeft = to };
    }
}
