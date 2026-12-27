using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Sorting;

/// <summary>
/// Excel's advanced filter (Range.AdvancedFilter), measured against Excel 16 (tests/corpus/xlsx/questions/advanced): see
/// <see cref="Worksheet.AdvancedFilter(RangeRef, RangeRef?, RangeRef?, bool)"/>.
/// </summary>
static class AdvancedFiltering
{
    internal const string CriteriaName = "_xlnm.Criteria";
    const string ExtractName = "_xlnm.Extract";

    /// <summary>Excel's words where the list has one row.</summary>
    internal const string OneRow = "This command requires at least two rows of source data. You cannot use the command on a selection in only one row.";

    /// <summary>Excel's words where the place to copy to names a column the list does not have, or leaves one unnamed.</summary>
    internal const string MissingField = "The extract range has a missing or invalid field name.";

    /// <param name="criteriaSheet">The sheet of the criteria, where it is not the list's.</param>
    /// <param name="copySheet">The sheet the rows are copied to, where it is not the list's.</param>
    public static void Filter(Worksheet sheet, RangeRef list, RangeRef? criteria, RangeRef? copyTo, bool unique, Worksheet? criteriaSheet = null, Worksheet? copySheet = null)
    {
        Filtering.Check(sheet, list);
        if (criteria is { } given)
            Filtering.Check(criteriaSheet ??= sheet, given);
        if (copyTo is { } place)
            Filtering.Check(copySheet ??= sheet, place);
        // The list is the range as given, a cell no more than itself (measured: A2 is refused).
        if (list.Rows < 2)
            throw new InvalidOperationException(OneRow);
        var last = Filtering.Last(sheet, list);
        var test = criteria is { } range ? Criteria(sheet, list, criteriaSheet!, range) : null;
        var passed = new List<int>();
        for (var r = list.Row + 1; r <= last; r++)
        {
            if (test == null || test(r))
                passed.Add(r);
        }

        if (copyTo is not { } target)
        {
            var kept = unique ? Unique(sheet, passed, Enumerable.Range(list.Column, list.Columns).ToList()) : passed;
            var hidden = new HashSet<int>();
            var keep = new HashSet<int>(kept);
            for (var r = list.Row + 1; r <= last; r++)
            {
                if (!keep.Contains(r))
                    hidden.Add(r);
            }
            Filtering.Hide(sheet, list, hidden);
            // The sheet counts as filtered where a row is hidden (measured: criteria every row passes leave it unfiltered).
            Filtering.FilterMode(sheet, hidden.Count > 0);
        }
        else
            Copy(sheet, list, passed, copySheet!, target, unique);
        Filtering.Name(sheet, Filtering.DatabaseName, list, hidden: true);
        if (criteria is { } named)
            Filtering.Name(criteriaSheet!, CriteriaName, named, hidden: false);
        Filtering.Done(sheet);
        if (copySheet != null && copySheet != sheet)
            Filtering.Done(copySheet);
    }

    /// <summary>The rows of a list that meet criteria.</summary>
    internal static List<int> Matching(Worksheet sheet, RangeRef list, Worksheet criteriaSheet, RangeRef criteria)
    {
        var test = Criteria(sheet, list, criteriaSheet, criteria);
        return [.. Enumerable.Range(list.Row + 1, Math.Max(0, Filtering.Last(sheet, list) - list.Row)).Where(test)];
    }

    /// <summary>The rows of which no row before is alike in the columns given (letters in either case alike, numbers as values).</summary>
    static List<int> Unique(Worksheet sheet, List<int> rows, List<int> columns)
    {
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var kept = new List<int>();
        foreach (var r in rows)
        {
            if (seen.Add(Key(sheet, r, columns)))
                kept.Add(r);
        }
        return kept;
    }

    /// <summary>A row's cells as one text, to find rows alike: each value with its kind, texts in capitals.</summary>
    static string Key(Worksheet sheet, int row, List<int> columns)
    {
        var key = new StringBuilder();
        foreach (var c in columns)
        {
            if (c < 0)
                continue;
            var value = sheet[row, c];
            key.Append((char)('0' + (int)value.Kind));
            key.Append(value.Kind switch
            {
                ValueKind.Number or ValueKind.Logical => value.Number.ToString("R", CultureInfo.InvariantCulture),
                ValueKind.Text => value.Text.ToUpperInvariant(),
                ValueKind.Error => Known(value).ToString(),
                _ => "",
            });
            key.Append('\u0001');
        }
        return key.ToString();
    }

    /// <summary>
    /// The error this filter takes a value for: an entity, a picture and the errors newer than the filter are #VALUE! to it, as
    /// files keep them: a list with #VALUE!, two entities, #FIELD! and #CALC! has one of them once (measured).
    /// </summary>
    static CellError Known(in CellValue value) => Newer(value) ? CellError.Value : value.Error;

    static bool Newer(in CellValue value) => value.IsRichError || value.Rich is { Kind: not RichKind.Error };

    /// <summary>The columns of a list by their headers as the cells show them, letters in either case alike; the first of a header.</summary>
    static Dictionary<string, int> Headers(Worksheet sheet, RangeRef list)
    {
        var headers = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        for (var c = list.Column; c <= list.LastColumn; c++)
        {
            var label = Label(sheet, list.Row, c);
            if (label.Length > 0)
                headers.TryAdd(label, c);
        }
        return headers;
    }

    /// <summary>
    /// The test of a criteria range: its first row names columns of the list, each row below holds conditions that all
    /// hold together, and the rows are alternatives (a row without conditions lets every row pass); under a label that
    /// names no column a formula written for the list's first row of data is a condition, anything else lets no row
    /// pass (measured). A formula under a label that names a column is a condition by its value, as a constant is.
    /// </summary>
    static Func<int, bool> Criteria(Worksheet sheet, RangeRef list, Worksheet place, RangeRef criteria)
    {
        var headers = Headers(sheet, list);
        var alternatives = new List<List<Func<int, bool>>>();
        var lastRow = Math.Min(criteria.LastRow, place.Cells.Bounds() is { } bounds ? Math.Max(bounds.LastRow, criteria.Row + 1) : criteria.Row + 1);
        for (var r = criteria.Row + 1; r <= lastRow; r++)
        {
            var conditions = new List<Func<int, bool>>();
            for (var c = criteria.Column; c <= criteria.LastColumn; c++)
            {
                var value = place[r, c];
                if (value.IsEmpty || value.IsText && value.Text.Length == 0)
                    continue;
                if (headers.TryGetValue(Label(place, criteria.Row, c), out var column))
                    conditions.Add(Condition(sheet, column, value));
                else
                    conditions.Add(Formula(place, r, c, list.Row + 1) ?? (_ => false));
            }
            alternatives.Add(conditions);
        }
        return row =>
        {
            foreach (var conditions in alternatives)
            {
                if (conditions.TrueForAll(condition => condition(row)))
                    return true;
            }
            return false;
        };
    }

    static string Label(Worksheet sheet, int row, int column)
    {
        var value = sheet[row, column];
        if (value.IsEmpty)
            return "";
        var culture = sheet.Workbook.Culture;
        return sheet.Style(row, column).NumberFormat(culture).Format(value, culture, sheet.Workbook.Date1904).Text.Trim();
    }

    /// <summary>
    /// A condition of a column (measured): a number or a logical value the cell equals; a text with an operator (=,
    /// &lt;&gt;, &lt;, &lt;=, &gt;, &gt;=) compares as a custom AutoFilter does, its value read as an American Excel reads
    /// it (1/1/2025 is a date, 1,5 a text); =text keeps the cells that are the text, wildcards and all; a text without
    /// an operator keeps the texts that begin with it (letters in either case alike).
    /// </summary>
    static Func<int, bool> Condition(Worksheet sheet, int column, CellValue criterion)
    {
        var culture = sheet.Workbook.Culture;
        if (criterion.IsNumber)
            return row => sheet[row, column] is { IsNumber: true } value && Operators.CompareNumbers(value.Number, criterion.Number) == 0;
        if (criterion.IsLogical)
            return row => sheet[row, column] is { IsLogical: true } value && value.Logical == criterion.Logical;
        // An entity as a criterion finds the cells with #VALUE!, but no cell with an entity or one of the newer errors is found (measured).
        if (criterion.IsError)
            return Same(Known(criterion));
        Func<int, bool> Same(CellError error) => row => sheet[row, column] is { IsError: true } value && !Newer(value) && value.Error == error;
        var text = criterion.Text;
        var (op, operand) = text switch
        {
            _ when text.StartsWith("<>", StringComparison.Ordinal) => ("notEqual", text[2..]),
            _ when text.StartsWith("<=", StringComparison.Ordinal) => ("lessThanOrEqual", text[2..]),
            _ when text.StartsWith(">=", StringComparison.Ordinal) => ("greaterThanOrEqual", text[2..]),
            _ when text.StartsWith('<') => ("lessThan", text[1..]),
            _ when text.StartsWith('>') => ("greaterThan", text[1..]),
            _ when text.StartsWith('=') => ("equal", text[1..]),
            _ => ("begins", text),
        };
        // The word for an error is one, as an American Excel writes it (measured: #VALUE! and =#N/A).
        if (op is "begins" or "equal" && CellErrors.TryParse(operand, out var named))
            return Same(named);
        var number = FilterColumns.Parse(sheet, operand);
        if (op == "begins")
        {
            if (number is { } exact)
                return row => sheet[row, column] is { IsNumber: true } value && Operators.CompareNumbers(value.Number, exact) == 0;
            var pattern = new Wildcards(operand + "*");
            return row => sheet[row, column] is { IsText: true } value && pattern.Match(value.Text, culture);
        }
        if (operand.Length == 0)
        {
            return op switch
            {
                "equal" => row => sheet[row, column].IsEmpty,
                "notEqual" => row => !sheet[row, column].IsEmpty,
                _ => _ => false,
            };
        }
        if (number is { } n)
            return row => sheet[row, column] is { IsNumber: true } value ? Holds(op, Operators.CompareNumbers(value.Number, n)) : op == "notEqual";
        if (op is "equal" or "notEqual")
        {
            var pattern = new Wildcards(operand);
            var equal = op == "equal";
            return row => sheet[row, column] is { IsText: true } value ? pattern.Match(value.Text, culture) == equal : !equal;
        }
        return row => sheet[row, column] is { IsText: true } value && Holds(op, culture.Compare(value.Text, operand));
    }

    static bool Holds(string op, int order) => op switch
    {
        "equal" => order == 0,
        "notEqual" => order != 0,
        "lessThan" => order < 0,
        "lessThanOrEqual" => order <= 0,
        "greaterThan" => order > 0,
        "greaterThanOrEqual" => order >= 0,
        _ => false,
    };

    /// <summary>
    /// A condition by a formula: the criteria cell's formula, written for the list's first row of data, calculated for
    /// each row as a copy of it written for that row would be; the row passes where it gives TRUE.
    /// </summary>
    static Func<int, bool>? Formula(Worksheet sheet, int row, int column, int first)
    {
        ref readonly var cell = ref sheet.Cells.Find(row, column);
        if (Unsafe.IsNullRef(in cell) || cell.Formula is not { } formula)
            return null;
        ParsedFormula parsed;
        try
        {
            parsed = FormulaParser.Parse(formula.Text, formula.Row, formula.Column);
        }
        catch (FormatException)
        {
            return null;
        }
        var calculator = sheet.Workbook.Calculator;
        var (anchorRow, anchorColumn) = (formula.Row, formula.Column);
        return r =>
        {
            var at = anchorRow + (r - first);
            if (at < 0 || at >= Grid.Rows)
                return false;
            var value = calculator.Evaluate(parsed, sheet, at, anchorColumn, FormulaKind.Plain, null, out _);
            return value is { } result && Evaluator.Finish(result.IsArray ? result.Array.First : result).ToCell() is { IsLogical: true, Logical: true };
        };
    }

    /// <summary>
    /// The rows that passed, copied to another place (measured): where the place's first row names columns of the list
    /// those are copied in its order (a name the list lacks, or a cell left empty between them, is refused), else all
    /// with their headers; values without their formulas, with the cells' formats. A place of one row takes as many
    /// rows as there are, and the values below it in its columns are cleared, their formats kept; so does a place of
    /// more rows too small for the rows, while one large enough is cleared and filled within its own rows alone.
    /// </summary>
    static void Copy(Worksheet sheet, RangeRef list, List<int> rows, Worksheet to, RangeRef target, bool unique)
    {
        var headers = Headers(sheet, list);
        var columns = new List<int>();
        var named = false;
        for (var c = target.Column; c <= target.LastColumn; c++)
        {
            var label = Label(to, target.Row, c);
            if (label.Length == 0)
            {
                columns.Add(-1);
                continue;
            }
            named = true;
            columns.Add(headers.TryGetValue(label, out var column) ? column : -1);
        }
        if (!named)
            columns = Enumerable.Range(list.Column, list.Columns).ToList();
        else if (columns.Contains(-1))
            throw new InvalidOperationException(MissingField);
        if (target.Column + columns.Count > Grid.Columns)
            throw new InvalidOperationException(Filtering.Failed);
        if (unique)
            rows = Unique(sheet, rows, columns);

        // What stood in the place's columns below its headers goes: within the place where the rows fit, else all of it.
        var fits = target.Rows > 1 && rows.Count <= target.Rows - 1;
        var bottom = fits ? target.LastRow : to.Cells.Bounds() is { } bounds ? bounds.LastRow : target.Row;
        for (var r = target.Row + 1; r <= bottom; r++)
        {
            if (to.Cells.Row(r) == null)
                continue;
            for (var i = 0; i < columns.Count; i++)
                to[r, target.Column + i] = CellValue.Empty;
        }
        var room = Math.Min(rows.Count, Grid.Rows - 1 - target.Row);
        for (var i = 0; i < columns.Count; i++)
        {
            var (from, column) = (columns[i], target.Column + i);
            if (!named)
                Put(sheet, list.Row, from, to, target.Row, column);
            for (var k = 0; k < room; k++)
                Put(sheet, rows[k], from, to, target.Row + 1 + k, column);
        }
        var extract = named ? target : new RangeRef(target.Row, target.Column, target.Row, target.Column + columns.Count - 1);
        Filtering.Name(to, ExtractName, extract, hidden: false);
    }

    /// <summary>A cell's value, without its formula, and its format put in another cell.</summary>
    static void Put(Worksheet sheet, int fromRow, int fromColumn, Worksheet to, int row, int column)
    {
        var style = sheet.StyleIndex(fromRow, fromColumn);
        to[row, column] = sheet[fromRow, fromColumn];
        ref var cell = ref to.Cells.Edit(row, column);
        if (!Unsafe.IsNullRef(in cell))
            cell.Style = style;
        else if (style != 0)
            to.Cells.Ensure(row, column).Style = style;
    }
}
