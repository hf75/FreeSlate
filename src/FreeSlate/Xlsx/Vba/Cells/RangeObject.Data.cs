using FreeSlate.Vba;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Vba;

// Commands for lists of cells: sorting, filtering, taking out what is there twice, subtotals, texts to columns, putting together, what if, outlines (measured
// from Excel, question files 05, 07, 08, 13, 15 and 24).
sealed partial class RangeObject
{
    static void DescribeData(VbaTypeBuilder<RangeObject> t)
    {
        t.Method("Sort([Key1], [Order1], [Key2], [Type], [Order2], [Key3], [Order3], [Header], [OrderCustom], [MatchCase], [Orientation], [SortMethod], [DataOption1], [DataOption2], [DataOption3], [SubField1])",
            (o, a) => o.SortAsync(a, 0, 1, 2, 4, 5, 6, 7, 11, 12));
        t.Method("_Sort([Key1], [Order1], [Key2], [Type], [Order2], [Key3], [Order3], [Header], [OrderCustom], [MatchCase], [Orientation], [SortMethod], [DataOption1], [DataOption2], [DataOption3])",
            (o, a) => o.SortAsync(a, 0, 1, 2, 4, 5, 6, 7, 11, 12));
        t.Method("SortSpecial([SortMethod], [Key1], [Order1], [Type], [Key2], [Order2], [Key3], [Order3], [Header], [OrderCustom], [MatchCase], [Orientation], [DataOption1], [DataOption2], [DataOption3])",
            (o, a) => o.SortAsync(a, 1, 2, 4, 5, 6, 7, 8, 0, 12));
        t.Method("AutoFilter([Field], [Criteria1], [Operator As XlAutoFilterOperator = 1], [Criteria2], [VisibleDropDown], [SubField])", (o, a) => o.AutoFilterAsync(a));
        t.Method("_AutoFilter([Field], [Criteria1], [Operator As XlAutoFilterOperator = 1], [Criteria2], [VisibleDropDown])", (o, a) => o.AutoFilterAsync(a));
        t.Method("AdvancedFilter(Action As XlFilterAction, [CriteriaRange], [CopyToRange], [Unique])", (o, a) => o.AdvancedFilterAsync(a));
        t.Method("RemoveDuplicates([Columns], [Header As XlYesNoGuess = 2])", (o, a) => o.RemoveDuplicatesAsync(a));
        t.Method("Subtotal(GroupBy As Long, Function As XlConsolidationFunction, TotalList, [Replace], [PageBreaks], [SummaryBelowData As XlSummaryRow])", (o, a) => o.SubtotalAsync(a));
        t.Method("RemoveSubtotal", async (o, _) =>
        {
            var list = o.Listed;
            // Where nothing is there is no list; one without totals is left as it is (measured).
            if (list.IsSingleCell && o.Sheet[list.Row, list.Column].IsEmpty)
                throw ExcelErrors.MethodFailed("RemoveSubtotal", "Range");
            o.Sheet.RemoveSubtotals(list);
            await o.Excel.Affected(o.Book);
            return VbaValue.Boolean(true);
        });
        t.Method("TextToColumns([Destination], [DataType As XlTextParsingType = 1], [TextQualifier As XlTextQualifier], [ConsecutiveDelimiter], [Tab], [Semicolon], [Comma], [Space], [Other], [OtherChar], [FieldInfo], [DecimalSeparator], [ThousandsSeparator], [TrailingMinusNumbers])",
            (o, a) => o.TextToColumnsAsync(a));
        t.Method("Parse([ParseLine], [Destination])", (o, a) => o.ParseAsync(a));
        t.Method("GoalSeek(Goal, ChangingCell As Range) As Boolean", (o, a) => o.GoalSeekAsync(a));
        t.Method("Table([RowInput], [ColumnInput])", (o, a) => o.TableAsync(a));
        // Inside a pivot table these are about its items.
        t.Method("Group([Start], [End], [By], [Periods])", (o, a) => o.InPivot is { } table ? o.GroupAsync(table, a) : new ValueTask<VbaValue>(o.Outline(true)));
        t.Method("Ungroup", (o, _) => o.InPivot is { } table ? o.UngroupAsync(table) : new ValueTask<VbaValue>(o.Outline(false)));
        t.Property("OutlineLevel", o => o.Level, (o, value) => o.SetLevel(value.ToInt32()));
        t.Get("ShowDetail", o => o.InPivot is { } table ? o.ShownInside(table) : o.Details);
        t.Let("ShowDetail", (o, _, value) =>
        {
            if (o.InPivot is { } table)
                return o.ShowInsideAsync(table, value.ToBoolean());
            o.ShowDetails(value.ToBoolean());
            return default;
        });
        t.Method("AutoOutline", o =>
        {
            o.Sheet.AutoOutline(o.Area.IsSingleCell && !o.HasSeveral ? null : o.Area);
            return true;
        });
        // The styles of outlines are none a workbook has from the beginning, and Excel gives none either (measured: all stays as it was).
        t.Method("ApplyOutlineStyles", o => o.Exists ? true : throw ExcelErrors.Deleted());
        // Cells partly inside a table are in it (measured).
        t.Get("ListObject As ListObject", o => (o.Book.Tables.At(o.Sheet, o.Area.Row, o.Area.Column) ?? o.Book.Tables.FirstOrDefault(table => ReferenceEquals(table.Sheet, o.sheet) && o.Areas.Any(table.Range.Intersects))) is { } table
            ? new ListObjectObject(table) : VbaValue.Nothing);
        t.Get("Summary", o => o.IsLines(o.Area) ? o.Summary : throw ExcelErrors.CannotGet("Summary", "Range"));
    }

    /// <summary>The list a command works on: the cells of the first area, and for a cell alone all that lie around it without a gap.</summary>
    RangeRef Listed => Area is { IsSingleCell: true } cell ? Sheet.CurrentRegion(cell.Row, cell.Column) : Area;

    // ---- Sorted

    /// <summary>Sorts by up to three keys. The places are those of the arguments, which SortSpecial has in another order.</summary>
    async ValueTask<VbaValue> SortAsync(VbaArguments a, int key1, int order1, int key2, int order2, int key3, int order3, int header, int method, int data)
    {
        if (HasSeveral || !a.Has(key1))
            throw ExcelErrors.MethodFailed("Sort", "Range");
        ExcelApplication.CheckFreed(Sheet, SheetAllowances.Sort);
        // The columns of a table keep their places (measured).
        if (a.Whole(header + 3, Excel.SortOf(Sheet).Habits.Orientation) == 2 && Book.Tables.At(sheet, Area.Row, Area.Column) != null)
            throw ExcelErrors.Failed("Columns of a table cannot be sorted.");
        var plan = Excel.SortOf(Sheet);
        var habits = plan.Habits;
        habits = habits with
        {
            Order1 = a.Whole(order1, habits.Order1), Order2 = a.Whole(order2, habits.Order2), Order3 = a.Whole(order3, habits.Order3),
            List = a.Whole(header + 1, habits.List), MatchCase = a.Flag(header + 2, habits.MatchCase), Orientation = a.Whole(header + 3, habits.Orientation),
        };
        var headers = a.Whole(header, 2);
        if (habits is not { Order1: 1 or 2, Order2: 1 or 2, Order3: 1 or 2, Orientation: 1 or 2, List: >= 1 } || headers is < 0 or > 2)
            throw ExcelErrors.MethodFailed("Sort", "Range");
        var area = Listed;
        // Cells of a table are sorted with all of it but its totals (measured, also for a part of its columns), a cell alone with those around it.
        if (Book.Tables.At(sheet, area.Row, area.Column) is { } table && table.Range.Contains(area))
            area = table.Range with { LastRow = table.Range.LastRow - table.TotalsRows };
        else if (Area.IsSingleCell && area.IsSingleCell && sheet[area.Row, area.Column].IsEmpty)
            throw ExcelErrors.MethodFailed("Sort", "Range");
        Excel.Settle(Book);
        var rows = habits.Orientation == 1;
        var headed = rows && (headers == 1 || headers == 0 && Sorter.Headed(sheet, area));
        var keys = new List<SortKey>();
        foreach (var (key, order, option) in new[] { (key1, habits.Order1, data), (key2, habits.Order2, data + 1), (key3, habits.Order3, data + 2) })
        {
            if (!a.Has(key))
                continue;
            keys.Add(new SortKey(Key(a[key], area, rows, headed))
            {
                Descending = order == 2, TextAsNumbers = a.Whole(option, 0) == 1, Order = habits.List > 1 && SortPlan.List(Book, habits.List - 1) != null ? habits.List - 1 : default,
            });
        }
        var fields = keys.Select(k => plan.Field(k, rows ? k.Cells.Area.Column : k.Cells.Area.Row)).ToArray();
        sheet.Sort(area, fields, headed ? SortHeader.Yes : SortHeader.No, habits.MatchCase, rows ? SortOrientation.Rows : SortOrientation.Columns);
        plan.Set(new RangeObject(sheet, headed && area.Rows > 1 ? area with { Row = area.Row + 1 } : area), keys, habits.MatchCase, habits.Orientation);
        plan.Habits = habits;
        plan.Method = a.Whole(method, plan.Method) == 2 ? 2 : 1;
        await Excel.Affected(Book);
        return true;
    }

    /// <summary>A key as Range.Sort takes it: a cell of the column, whatever its row, or the text of a header.</summary>
    RangeObject Key(VbaValue key, RangeRef area, bool rows, bool headed)
    {
        if (key.AsObject is RangeObject cells)
        {
            var place = cells.Area;
            if (cells.Sheet != sheet || (rows ? place.Column < area.Column || place.Column > area.LastColumn : place.Row < area.Row || place.Row > area.LastRow))
                throw ExcelErrors.Failed(Sorter.OutsideKey);
            return new RangeObject(sheet, new RangeRef(place.First));
        }
        if (key.IsText && headed)
        {
            var text = key.ToText();
            for (var c = area.Column; c <= area.LastColumn; c++)
            {
                if (string.Equals(sheet.Text(area.Row, c), text, StringComparison.OrdinalIgnoreCase))
                    return new RangeObject(sheet, new RangeRef(area.Row + 1, c, area.Row + 1, c));
            }
        }
        throw ExcelErrors.Failed(Sorter.OutsideKey);
    }

    // ---- Filtered

    /// <summary>Turns the filter of the cells on or off where no field is given, else sets what one of its columns keeps.</summary>
    async ValueTask<VbaValue> AutoFilterAsync(VbaArguments a)
    {
        if (HasSeveral)
            throw ExcelErrors.MethodFailed("AutoFilter", "Range");
        var area = Area;
        var table = Book.Tables.At(Sheet, area.Row, area.Column);
        if (!a.Has(0))
        {
            // Criteria need a field (measured).
            if (a.Has(1) || a.Has(3))
                throw ExcelErrors.MethodFailed("AutoFilter", "Range");
            if (table != null)
            {
                if (table.AutoFilterRange == null)
                    table.AutoFilter();
                else
                    table.RemoveAutoFilter();
            }
            else if (sheet.AutoFilterRange == null)
                sheet.AutoFilter(area);
            else
                Unfiltered(Excel, sheet);
            await Excel.Affected(Book);
            return true;
        }

        Excel.Settle(Book);
        if (a[0].IsText && !int.TryParse(a[0].ToText(), System.Globalization.CultureInfo.InvariantCulture, out _))
            throw ExcelErrors.MethodFailed("AutoFilter", "Range");
        var (field, criteria, visible) = (a[0].ToInt32(), Kept(a), a.Flag(4, true));
        // A field of the entities in the column.
        if (criteria != null && a.Text(5) is { Length: > 0 } part)
            criteria = criteria.OfField(part);
        if (table != null)
        {
            table.AutoFilter(field, criteria);
            table.ShowFilterButton(field, visible);
        }
        else
        {
            sheet.AutoFilter(area, field, criteria);
            sheet.ShowFilterButton(field, visible);
        }
        await Excel.Affected(Book);
        return true;
    }

    /// <summary>Turns the filter of a sheet off.</summary>
    internal static void Unfiltered(ExcelApplication excel, Worksheet sheet)
    {
        sheet.RemoveAutoFilter();
        excel.ForgetFilterSort(sheet);
    }

    /// <summary>What a column is to keep; null for all.</summary>
    ColumnFilter? Kept(VbaArguments a)
    {
        var (first, second) = (a.Has(1) ? a[1] : (VbaValue?)null, a.Has(3) ? a[3] : (VbaValue?)null);
        var kind = a.Whole(2, FilterObject.And);
        switch (kind)
        {
            case FilterObject.And or FilterObject.Or:
                if (first is null && second is null)
                    return null;
                return first is { } one ? ColumnFilter.Matching(Criterion(one), second is { } two ? Criterion(two) : null, kind == FilterObject.Or) : ColumnFilter.Matching(Criterion(second!.Value));
            case FilterObject.Values:
                if (first is null && second is null)
                    return null;
                var (values, blanks) = (new List<string>(), false);
                // Of an array the texts alone count (measured: numbers keep nothing).
                foreach (var value in first is not { } given ? [] : given.IsArray ? Elements(given.AsArray!).Where(v => v.IsText) : [Sought(given)])
                {
                    var text = value.ToText().TrimEnd(' ');
                    if (text.StartsWith('='))
                        text = text[1..];
                    if (text.Length == 0)
                        blanks = true;
                    else
                        values.Add(text);
                }
                return ColumnFilter.Equal(values, blanks, second is { IsArray: true } dates ? Groups([.. Elements(dates.AsArray!)]) : null);
            case FilterObject.Top or FilterObject.Bottom or FilterObject.TopPercent or FilterObject.BottomPercent:
                // Without a number it is ten (measured).
                var count = first ?? 10;
                if (count.IsText && !double.TryParse(count.ToText(), System.Globalization.CultureInfo.InvariantCulture, out _))
                    throw ExcelErrors.MethodFailed("AutoFilter", "Range");
                var percent = kind is FilterObject.TopPercent or FilterObject.BottomPercent;
                return kind is FilterObject.Top or FilterObject.TopPercent ? ColumnFilter.Top(count.ToDouble(), percent) : ColumnFilter.Least(count.ToDouble(), percent);
            // Without a color no cell matches (measured, but for black ones).
            case FilterObject.CellColor:
                return ColumnFilter.Filled(Color(first ?? 0));
            case FilterObject.FontColor:
                return ColumnFilter.Font(Color(first ?? 0));
            case FilterObject.NoFill:
                return ColumnFilter.Filled(null);
            case FilterObject.AutomaticFontColor:
                return ColumnFilter.Font(null);
            case FilterObject.Icon when first?.AsObject is IconObject icon:
                return ColumnFilter.WithIcon(icon.Set, icon.Number);
            // Without an icon the cells that have none are kept (measured).
            case FilterObject.NoIcon or FilterObject.Icon when first is null:
                return ColumnFilter.WithoutIcon();
            case FilterObject.NoIcon:
                return ColumnFilter.WithoutIcon();
            case FilterObject.Dynamic when first is { } period && period.ToInt32() is >= 1 and <= 34 and var number:
                return ColumnFilter.Of((DynamicFilter)(number - 1));
            default:
                throw ExcelErrors.MethodFailed("AutoFilter", "Range");
        }

        static uint Color(VbaValue value) => (uint)value.ToInt64() is var c ? (c & 0xFF) << 16 | c & 0xFF00 | c >> 16 & 0xFF : 0;
    }

    /// <summary>A criterion as an American Excel reads it. Of an array the last counts (measured).</summary>
    static string Criterion(VbaValue value) => Sought(value is { IsArray: true, AsArray: { Length: > 0 } many } ? many.ElementAt(many.Length - 1) : value);

    static IEnumerable<VbaValue> Elements(VbaArray array)
    {
        for (var i = 0; i < array.Length; i++)
            yield return array.ElementAt(i);
    }

    /// <summary>Groups of dates, given in pairs: how much of the date counts (0 its year … 5 its second), and the date, as a value or as an American writes it.</summary>
    List<DateGroup> Groups(List<VbaValue> pairs)
    {
        var groups = new List<DateGroup>();
        for (var i = 0; i + 1 < pairs.Count; i += 2)
        {
            var level = pairs[i].ToInt32();
            var date = pairs[i + 1].IsText ? FilterColumns.Parse(sheet, pairs[i + 1].ToText()) is { } serial and >= 1 and < 2958466 ? DateTime.FromOADate(serial) : (DateTime?)null : pairs[i + 1].ToDateTime();
            if (level is < 0 or > 5 || date is not { } day)
                throw ExcelErrors.MethodFailed("AutoFilter", "Range");
            groups.Add(new DateGroup((DateGrouping)level, day));
        }
        return groups;
    }

    async ValueTask<VbaValue> AdvancedFilterAsync(VbaArguments a)
    {
        if (HasSeveral || a[0].ToInt32() is not (1 or 2) || a[0].ToInt32() == 2 && !a.Has(2))
            throw ExcelErrors.MethodFailed("AdvancedFilter", "Range");
        Excel.Settle(Book);
        var (from, list) = (Sheet, Listed);
        // Without criteria those of the last advanced filter of the sheet count, which a name keeps (measured).
        var criteria = a.RangeOrNull(1) ?? (Book.Names.Find(AdvancedFiltering.CriteriaName, from) is { Sheet: not null } kept ? Excel.CellsOf(from, kept.Formula) : null);
        var to = a[0].ToInt32() == 2 ? a.RangeOrNull(2) : null;
        if (criteria is { HasSeveral: true } || to is { HasSeveral: true })
            throw ExcelErrors.MethodFailed("AdvancedFilter", "Range");
        from.AdvancedFilter(list, criteria == null ? null : new SheetRange(criteria.Sheet, criteria.Area), to == null ? null : new SheetRange(to.Sheet, to.Area), a.Flag(3, false));
        await Excel.Affected(Book);
        return true;
    }

    /// <summary>Takes rows out that say the same as one before in some columns, counted within the range. Without columns nothing changes (measured).</summary>
    async ValueTask RemoveDuplicatesAsync(VbaArguments a)
    {
        if (HasSeveral)
            throw ExcelErrors.Failed("That command cannot be used on multiple selections.");
        var area = Listed;
        if (!a.Has(0) || a[0].AsObject is null && a[0].IsEmpty)
            return;
        var columns = new List<int>();
        if (a[0].AsArray is { } many)
        {
            foreach (var column in Elements(many))
                columns.Add(column.ToInt32() is >= 1 and var number && number <= area.Columns ? area.Column + number - 1 : throw ExcelErrors.Invalid());
        }
        else
            columns.Add(a[0].ToInt32() is >= 1 and var number && number <= area.Columns ? area.Column + number - 1 : throw ExcelErrors.MethodFailed("RemoveDuplicates", "Range"));
        Excel.Settle(Book);
        var there = Sheet;
        there.RemoveDuplicates(area, columns, a.Whole(1, 2) == 1);
        await Excel.Placed(there, area);
    }

    // ---- Subtotals

    internal static readonly Choices<PivotFunction> Functions = new((PivotFunction.Sum, -4157), (PivotFunction.Count, -4112), (PivotFunction.Average, -4106), (PivotFunction.Max, -4136), (PivotFunction.Min, -4139),
        (PivotFunction.Product, -4149), (PivotFunction.CountNumbers, -4113), (PivotFunction.StdDev, -4155), (PivotFunction.StdDevP, -4156), (PivotFunction.Var, -4164), (PivotFunction.VarP, -4165));

    async ValueTask<VbaValue> SubtotalAsync(VbaArguments a)
    {
        var area = Listed;
        // Cells that hold nothing are no list (measured).
        if (HasSeveral || !Functions.TryGet(a[1], out var function) || a[0].ToInt32() is not (>= 1 and var by) || by > area.Columns || Sheet.UsedRange?.Intersect(area) is not { } used || Sheet.IsBlank(used))
            throw ExcelErrors.MethodFailed("Subtotal", "Range");
        var totals = new List<int>();
        foreach (var column in a[2].AsArray is { } many ? Elements(many) : [a[2]])
            totals.Add(column.ToInt32() is >= 1 and var number && number <= area.Columns ? area.Column + number - 1 : throw ExcelErrors.MethodFailed("Subtotal", "Range"));
        if (totals.Count == 0)
            throw ExcelErrors.Mismatch();
        Excel.Settle(Book);
        // Where nothing is said of it the totals stand where the sheet's groups have them (measured).
        Sheet.Subtotal(area, area.Column + by - 1, function, totals, a.Flag(3, true), a.Flag(4, false), a.Has(5) ? a[5].ToInt32() == 0 : !Sheet.SummaryBelow);
        await Excel.Affected(Book);
        return true;
    }

    // ---- Texts to columns

    static readonly TextColumnKind[] TextKinds =
    [
        TextColumnKind.General, TextColumnKind.Text, TextColumnKind.MonthDayYear, TextColumnKind.DayMonthYear, TextColumnKind.YearMonthDay, TextColumnKind.MonthYearDay, TextColumnKind.DayYearMonth,
        TextColumnKind.YearDayMonth, TextColumnKind.Skip, TextColumnKind.YearMonthDay,
    ];

    async ValueTask<VbaValue> TextToColumnsAsync(VbaArguments a)
    {
        var (area, to) = (Split("TextToColumns"), a.RangeOrNull(0));
        var fields = Fields(a.Has(10) ? a[10] : default);
        // Nothing is said of a kind that does not exist, and nothing done (measured).
        if (a.Whole(1, 1) is not (1 or 2))
            return true;
        var fixedWidth = a.Whole(1, 1) == 2;
        var last = Excel.Delimiters;
        last = Excel.Delimiters = (a.Flag(3, last.Consecutive), a.Flag(4, last.Tab), a.Flag(5, last.Semicolon), a.Flag(6, last.Comma), a.Flag(7, last.Space), a.Flag(8, last.Other), a.Text(9, last.Own), a.Whole(2, last.Qualifier));
        var options = new TextToColumnsOptions
        {
            Delimiters = (last.Tab ? "\t" : "") + (last.Semicolon ? ";" : "") + (last.Comma ? "," : "") + (last.Space ? " " : "") + (last.Other && last.Own.Length > 0 ? last.Own[..1] : ""),
            Consecutive = last.Consecutive, Quote = last.Qualifier switch { 1 => '"', 2 => '\'', _ => null },
            DecimalSeparator = a.Text(11) is { Length: > 0 } point ? point[0] : null, ThousandsSeparator = a.Text(12) is { Length: > 0 } thousands ? thousands[0] : null, TrailingMinus = a.Flag(13, false),
        };
        if (fixedWidth)
        {
            var starts = fields.Count > 0 ? fields.OrderBy(f => f.Place).ToList() : [.. Breaks(area).Select(b => (b, TextColumnKind.General))];
            options = options with { Starts = [.. starts.Select(f => f.Place)], Columns = [.. starts.Select(f => f.Kind)] };
        }
        // The pairs count one after another in the order of the columns they name, whatever these are (measured: a single one for the second column is taken for the first).
        else
            options = options with { Columns = [.. fields.OrderBy(f => f.Place).Take(Grid.Columns).Select(f => f.Kind)] };
        return await SplitAsync(area, to, options);
    }

    /// <summary>What a macro says of the columns: pairs of a number (of the column, or of the character it begins behind) and a kind, or one such pair.</summary>
    static List<(int Place, TextColumnKind Kind)> Fields(VbaValue info)
    {
        var fields = new List<(int, TextColumnKind)>();
        if (info.AsArray is not { Length: > 0 } list)
            return fields;
        if (list.Rank == 2)
        {
            for (var i = list.Lower(); i <= list.Upper(); i++)
                fields.Add(Field(list[i, list.Lower(1)], list[i, list.Lower(1) + 1]));
        }
        else if (list.ElementAt(0).IsArray)
        {
            foreach (var pair in Elements(list))
                fields.Add(pair.AsArray is { Length: >= 2 } two ? Field(two.ElementAt(0), two.ElementAt(1)) : throw ExcelErrors.MethodFailed("TextToColumns", "Range"));
        }
        else if (list.Length >= 2)
            fields.Add(Field(list.ElementAt(0), list.ElementAt(1)));
        return fields;

        static (int, TextColumnKind) Field(VbaValue place, VbaValue kind) =>
            (Math.Max(0, place.ToInt32()), kind.ToInt32() is >= 1 and var number && number <= TextKinds.Length ? TextKinds[number - 1] : throw ExcelErrors.MethodFailed("TextToColumns", "Range"));
    }

    /// <summary>The cells whose texts are split: one column with something in it.</summary>
    RangeRef Split(string method)
    {
        if (HasSeveral || Area.Columns > 1 || Sheet.UsedRange is not { } used || used.Intersect(Area) is not { } area || !Enumerable.Range(area.Row, area.Rows).Any(r => !sheet[r, area.Column].IsEmpty || sheet.HasFormula(r, area.Column)))
            throw ExcelErrors.MethodFailed(method, "Range");
        return area;
    }

    /// <summary>Splits the texts, numbers among them as an American writes them. Of a destination on another sheet the place alone counts (both measured).</summary>
    async ValueTask<VbaValue> SplitAsync(RangeRef area, RangeObject? to, TextToColumnsOptions options)
    {
        Excel.Settle(Book);
        sheet.TextToColumns(area, (to?.Area ?? area).First, options with { Notation = Culture.EnUS });
        await Excel.Affected(Book);
        return true;
    }

    /// <summary>
    /// Where the parts of texts of fixed width seem to begin: at each character that stands behind a blank in every text long enough, as Excel's wizard proposes it. Parse wants two blanks
    /// (measured).
    /// </summary>
    List<int> Breaks(RangeRef area, int blanks = 1)
    {
        var texts = Enumerable.Range(area.Row, Math.Min(area.Rows, 1000)).Select(r => sheet.Text(r, area.Column)).Where(t => t.Length > 0).ToList();
        var starts = new List<int> { 0 };
        for (var i = blanks; i < texts.Max(t => t.Length); i++)
        {
            if (Enumerable.Range(i - blanks, blanks).All(b => texts.All(t => t.Length <= b || t[b] == ' ')) && texts.Any(t => t.Length > i && t[i] != ' '))
                starts.Add(i);
        }
        return starts;
    }

    /// <summary>Splits texts as a line of brackets says: "[abc] [de]" makes parts of three characters and of two, and leaves the one between them out.</summary>
    async ValueTask<VbaValue> ParseAsync(VbaArguments a)
    {
        var area = Split("Parse");
        var (starts, kinds, count) = (new List<int>(), new List<TextColumnKind>(), 0);
        if (a.Text(0) is { Length: > 0 } line)
        {
            var inside = false;
            foreach (var c in line)
            {
                if (c is '[' or ']')
                {
                    inside = c == '[';
                    if (starts.Count > 0 && starts[^1] == count)
                        (starts[^1], kinds[^1]) = (count, inside ? TextColumnKind.General : TextColumnKind.Skip);
                    else
                    {
                        starts.Add(count);
                        kinds.Add(inside ? TextColumnKind.General : TextColumnKind.Skip);
                    }
                }
                else
                    count++;
            }
            // Without brackets there are no parts, and nothing is written (measured).
            if (starts.Count == 0)
                return true;
            if (starts[0] > 0)
            {
                starts.Insert(0, 0);
                kinds.Insert(0, TextColumnKind.Skip);
            }
        }
        else
        {
            starts = Breaks(area, blanks: 2);
            kinds = [.. starts.Select(_ => TextColumnKind.General)];
        }
        return await SplitAsync(area, a.RangeOrNull(1), new TextToColumnsOptions { Starts = starts, Columns = kinds });
    }

    // ---- What if

    async ValueTask<VbaValue> GoalSeekAsync(VbaArguments a)
    {
        var changing = a.Range(1);
        if (!Area.IsSingleCell || HasSeveral || !changing.Area.IsSingleCell || changing.HasSeveral || changing.Sheet != Sheet)
            throw ExcelErrors.Failed("Reference isn't valid.");
        Excel.Settle(Book);
        var found = sheet.GoalSeek(Area.Row, Area.Column, a[0].ToDouble(), changing.Area.Row, changing.Area.Column);
        await Excel.Affected(Book);
        return found;
    }

    async ValueTask<VbaValue> TableAsync(VbaArguments a)
    {
        var (row, column) = (Input(0), Input(1));
        if (HasSeveral || row == null && column == null)
            throw ExcelErrors.MethodFailed("Table", "Range");
        Sheet.SetDataTable(Area, row, column);
        await Excel.Affected(Book);
        return true;

        string? Input(int index) => a.RangeOrNull(index) is not { } cell ? null : cell is { HasSeveral: false, Area.IsSingleCell: true } && cell.Sheet == Sheet ? cell.Area.First.ToString()
            : throw ExcelErrors.Failed("Input cell reference is not valid.");
    }

    // ---- Outlines

    bool IsLines(RangeRef area) => area.IsWholeRows || area.IsWholeColumns;

    /// <summary>Whether each of the rows or columns stands for a group; Null where some do.</summary>
    VbaValue Summary
    {
        get
        {
            var (area, rows) = (Area, Area.IsWholeRows);
            var (first, last) = rows ? (area.Row, Math.Min(area.LastRow, Sheet.Cells.RowCount)) : (area.Column, area.LastColumn);
            return Alike(Enumerable.Range(first, Math.Max(1, last - first + 1)).Select(i => rows ? sheet.IsSummaryRow(i) : sheet.IsSummaryColumn(i)));
        }
    }

    /// <summary>Puts rows or columns one level deeper, or takes them out of one. Cells that are no whole rows stand for their columns, whatever their shape (measured: B3:B4 for B, B3:C5 for B:C).</summary>
    VbaValue Outline(bool deeper)
    {
        if (HasSeveral)
            throw ExcelErrors.MethodFailed(deeper ? "Group" : "Ungroup", "Range");
        var area = Area;
        switch (area.IsWholeRows, deeper)
        {
            case (true, true):
                Sheet.GroupRows(area.Row, area.LastRow);
                break;
            case (false, true):
                Sheet.GroupColumns(area.Column, area.LastColumn);
                break;
            case (true, false):
                if (!Enumerable.Range(area.Row, Math.Min(area.Rows, sheet.Cells.RowCount - area.Row)).Any(r => sheet.RowOutlineLevel(r) > 0))
                    throw ExcelErrors.MethodFailed("Ungroup", "Range");
                sheet.UngroupRows(area.Row, area.LastRow);
                break;
            default:
                if (!Enumerable.Range(area.Column, area.Columns).Any(c => Sheet.ColumnOutlineLevel(c) > 0))
                    throw ExcelErrors.MethodFailed("Ungroup", "Range");
                sheet.UngroupColumns(area.Column, area.LastColumn);
                break;
        }
        return true;
    }

    /// <summary>The level of whole rows or columns, from 1 for those in no group; Null where they differ.</summary>
    VbaValue Level
    {
        get
        {
            var area = Area;
            if (!IsLines(area))
                throw ExcelErrors.CannotGet("OutlineLevel", "Range");
            // The rows below all that is there are in no group.
            var levels = area.IsWholeRows
                ? Enumerable.Range(area.Row, Math.Max(0, Math.Min(area.LastRow, Sheet.Cells.RowCount - 1) - area.Row + 1)).Select(sheet.RowOutlineLevel).Concat(area.LastRow >= sheet.Cells.RowCount ? [0] : Array.Empty<int>())
                : Enumerable.Range(area.Column, area.Columns).Select(Sheet.ColumnOutlineLevel);
            var one = -1;
            foreach (var level in levels)
            {
                if (one >= 0 && level != one)
                    return VbaValue.Null;
                one = level;
            }
            return (double)(one + 1);
        }
    }

    void SetLevel(int level)
    {
        if (level is < 1 or > 8 || HasSeveral || !IsLines(Area))
            throw ExcelErrors.CannotSet("OutlineLevel", "Range");
        var area = Area;
        if (area.IsWholeRows)
            Sheet.SetRowOutlineLevel(area.Row, area.LastRow, level - 1);
        else
            Sheet.SetColumnOutlineLevel(area.Column, area.LastColumn, level - 1);
    }

    /// <summary>Whether the rows or columns summed up in a row or column are shown.</summary>
    VbaValue Details
    {
        get
        {
            var area = Area;
            if (!IsLines(area) || area.IsWholeRows && area.Rows > 1 || !area.IsWholeRows && area.Columns > 1)
                throw ExcelErrors.CannotGet("ShowDetail", "Range");
            return area.IsWholeRows ? Sheet.RowDetailsShown(area.Row) : Sheet.ColumnDetailsShown(area.Column);
        }
    }

    void ShowDetails(bool shown)
    {
        var area = Area;
        if (!IsLines(area) || area.IsWholeRows && area.Rows > 1 || !area.IsWholeRows && area.Columns > 1)
            throw ExcelErrors.CannotSet("ShowDetail", "Range");
        if (area.IsWholeRows)
            Sheet.SetRowDetails(area.Row, shown);
        else
            Sheet.SetColumnDetails(area.Column, shown);
    }
}
