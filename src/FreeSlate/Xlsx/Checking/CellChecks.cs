using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Checking;

/// <summary>
/// Excel's error checks of a sheet's cells, as measured on small sheets (tests/corpus/xlsx/questions/errorchecks, asked
/// by Range.Errors). A cell is looked at when somebody asks about it, with the cells beside it and those its formula
/// names, so that a window asks for its own cells alone; what was read for one is kept for the next. It holds until
/// something changes (see Worksheet.Checks).
/// </summary>
sealed partial class CellChecks(Worksheet sheet)
{
    /// <summary>How many cells' answers are kept: those of a window many times over, not those of a whole sheet that is gone through.</summary>
    const int Most = 1 << 16;

    readonly Workbook book = sheet.Workbook;
    readonly Dictionary<long, ErrorCheck> marks = [];
    readonly Dictionary<long, string?> shapes = [];
    readonly Dictionary<Formula, CheckedFormula?> formulas = [];
    ErrorCheck on;

    /// <summary>The checks somebody ignores for a cell.</summary>
    public ErrorCheck Ignored(int row, int column) => IgnoredErrors.At(sheet.Ignoring, row, column);

    /// <summary>What a cell's green corner stands for: the checks it fails of those that are on and not ignored for it.</summary>
    public ErrorCheck Marks(int row, int column)
    {
        ref readonly var cell = ref sheet.Cells.Find(row, column);
        // What most cells of large sheets hold, nothing or a number, fails nothing outside of a table.
        if ((Unsafe.IsNullRef(in cell) || !cell.HasFormula && cell.Kind != ValueKind.Text) && Holder(row, column) == null)
            return ErrorCheck.None;
        if (on != book.ErrorChecks || marks.Count > Most)
        {
            marks.Clear();
            on = book.ErrorChecks;
        }
        var key = Grid.Key(row, column);
        if (!marks.TryGetValue(key, out var failing))
        {
            failing = Failing(row, column, on);
            if (failing != ErrorCheck.None)
                failing &= ~Ignored(row, column);
            marks[key] = failing;
        }
        return failing;
    }

    /// <summary>The checks a cell fails, of those asked for.</summary>
    public ErrorCheck Failing(int row, int column, ErrorCheck among)
    {
        ref readonly var found = ref sheet.Cells.Find(row, column);
        var holder = Holder(row, column);
        if (Unsafe.IsNullRef(in found) && holder == null)
            return ErrorCheck.None;
        var cell = Unsafe.IsNullRef(in found) ? default : found;
        var failing = ErrorCheck.None;
        // A cell of a calculated column is held against the column's formula and not against its neighbours.
        var calculated = holder != null ? ColumnFormula(holder, row, column) : null;
        // Of the cells an array formula fills the first alone has the formula; the others are not looked at.
        if (cell.Formula is { } formula)
        {
            var parts = Read(formula);
            // An entity, a picture or a link is no error, though files keep #VALUE! for it.
            Test(ErrorCheck.EvaluatesToError, cell.Kind == ValueKind.Error && cell.Value.Rich is not { Kind: not RichKind.Error } && !(cell.Value.Error == CellError.NotAvailable && parts is { CallsNA: true }));
            Test(ErrorCheck.UnlockedFormula, !book.Styles.CellFormat(cell.Style).Protection.Locked);
            if (Asked(ErrorCheck.InconsistentFormula) && calculated == null)
                Test(ErrorCheck.InconsistentFormula, Unlike(row, column));
            if (parts != null)
            {
                if (Asked(ErrorCheck.TextDate) && parts.Texts.Count > 0)
                    Test(ErrorCheck.TextDate, parts.Texts.Exists(IsTextDate));
                if (Asked(ErrorCheck.OmittedCells) && !parts.FitsRanges && sheet.ArrayRange(row, column) is null or { IsSingleCell: true })
                    Test(ErrorCheck.OmittedCells, LeavesOut(parts, row, column));
                if (Asked(ErrorCheck.EmptyReference))
                    Test(ErrorCheck.EmptyReference, NamesEmpty(parts, row, column));
                if (Asked(ErrorCheck.MisleadingFormat) && parts.Alone is { } alone)
                    Test(ErrorCheck.MisleadingFormat, cell.Kind == ValueKind.Number && Misleads(alone, row, column, cell.Style));
            }
        }
        else if (cell.Kind == ValueKind.Text && (cell.Flags & CellFlags.ArrayPart) == 0 && cell.Value.Text is { Length: > 0 } text)
        {
            var number = book.Culture.IsNumberText(text);
            Test(ErrorCheck.NumberAsText, number);
            if (!number && Asked(ErrorCheck.TextDate))
                Test(ErrorCheck.TextDate, IsTextDate(text));
        }
        if (calculated != null && (cell.Kind != ValueKind.Empty || cell.HasFormula))
            Test(ErrorCheck.InconsistentColumnFormula, cell.Formula is not { } own || FormulaText.At(own, row, column) != FormulaText.At(calculated, row, column));
        // A table's headers are asked as its data is, its totals are not; a blank cell fails where its rule does not allow one.
        if (holder != null && Asked(ErrorCheck.InvalidData) && row <= holder.DataRows.Last)
            Test(ErrorCheck.InvalidData, !sheet.Passes(row, column, cell.Value, Rules));
        return failing;

        bool Asked(ErrorCheck check) => (among & check) != 0;

        void Test(ErrorCheck check, bool fails)
        {
            if (fails)
                failing |= check & among;
        }
    }

    /// <summary>A formula read for the checks, null for one the engine cannot read.</summary>
    CheckedFormula? Read(Formula formula)
    {
        if (!formulas.TryGetValue(formula, out var read))
        {
            if (formulas.Count > Most)
                formulas.Clear();
            formulas[formula] = read = FormulaText.Parts(formula) is { } parts ? new CheckedFormula(parts) : null;
        }
        return read;
    }

    /// <summary>Whether a text is a date with a year of two digits, and no number (which the check for numbers as texts names).</summary>
    bool IsTextDate(string text) =>
        text.Length < 256 && !book.Culture.IsNumberText(text) && book.Culture.IsShortYearDate(text, (book.Clock?.Invoke() ?? DateTime.Now).Year);

    // ---------------------------------------------------------------- formulas unlike those beside them

    /// <summary>
    /// Whether a formula is unlike the ones on both sides of it, left and right or above and below, which are alike:
    /// alike are formulas that read the same with their cells named by numbers. Blank cells, numbers and texts beside
    /// it are no neighbours, and nothing further away is looked at (measured on 392 rows and columns of all kinds).
    /// </summary>
    bool Unlike(int row, int column)
    {
        if (sheet.MergedRanges.Count > 0 && sheet.MergedRange(row, column) != null)
            return false;
        var own = Shape(row, column);
        return own != null && (Between(Shape(row, column - 1), Shape(row, column + 1)) || Between(Shape(row - 1, column), Shape(row + 1, column)));

        bool Between(string? before, string? after) => before != null && before == after && before != own && before != Constants;
    }

    /// <summary>What stands for a formula with an array of constants, which is unlike every other and has no other like it.</summary>
    const string Constants = "{}";

    /// <summary>
    /// A cell's formula as it is held against those beside it: its cells named by numbers, names in capital letters,
    /// and cells behind the name of a sheet by their place, for that is how Excel compares them (measured: =Other!A2 is
    /// unlike =Other!A1 above and below it, and =Other!A2*3 unlike nothing between =Other!A1*2 and =Other!A3*2). Null for
    /// a cell without a formula. Two formulas with an array of constants are alike to it never, whatever stands between
    /// them (=H4 or =SUM({3}) between =SUM({1,2}) and =SUM({1,2})), while one between two others is unlike them.
    /// </summary>
    string? Shape(int row, int column)
    {
        if (row < 0 || column < 0 || row >= Grid.Rows || column >= Grid.Columns)
            return null;
        ref readonly var cell = ref sheet.Cells.Find(row, column);
        if (Unsafe.IsNullRef(in cell) || cell.Formula is not { } formula)
            return null;
        var key = Grid.Key(row, column);
        if (!shapes.TryGetValue(key, out var shape))
        {
            if (shapes.Count > Most)
                shapes.Clear();
            var read = Read(formula);
            shapes[key] = shape = read is { HoldsArrays: true } ? Constants
                : read is { NamesMore: true } && FormulaText.Parts(formula) is { } parts
                ? FormulaWriter.Write(new ParsedFormula(new Placing(row, column).Of(parts.Root), parts.Trailing), row, column, true)
                : FormulaText.At(formula, row, column, ReferenceStyle.R1C1);
        }
        return shape;
    }

    /// <summary>Puts the places of cells behind the name of a sheet into a formula, as texts, and names in capital letters.</summary>
    sealed class Placing(int row, int column) : NodeRewriter
    {
        public Node Of(Node node) => Visit(node);

        protected override Node Reference(RefNode node) =>
            node.Sheet == null ? node : new TextNode(FormulaWriter.Write(new ParsedFormula(node, ""), row, column).ToUpperInvariant());

        protected override Node Named(NameNode node) => new NameNode(node.Sheet, node.Name.ToUpperInvariant()) { Space = node.Space };
    }

    // ---------------------------------------------------------------- cells beside a range

    /// <summary>How far the numbers beside a range are followed to see whether the formula names one of them, and how long a range is looked through cell by cell.</summary>
    const int Followed = 1 << 12;

    /// <summary>The rows of a column that hold something else than a number typed in, of the columns long ranges were asked of.</summary>
    readonly Dictionary<(Worksheet Sheet, int Column), int[]> interruptions = [];

    /// <summary>
    /// Whether a formula names a part of a column or a row and leaves out a number beside its first or last cell:
    /// =SUM(C2:C8) with a number typed into C9 or C1. Dates are numbers; formulas, texts, logical values and errors
    /// beside it are none, and a range that holds one of them is not asked, one with blank cells is. An end that is
    /// absolute is meant as it is (C2:C$8 above C9). A formula that names one of the numbers beside a range elsewhere is
    /// not flagged at all (=SUM(C2:C4,C7:C8) and =SUM(C3:C7)+C2 in a column of numbers), nor is one whose result fills
    /// several cells or that calls SUMIF or LOOKUP. References to several sheets neither fail nor count for that.
    /// </summary>
    bool LeavesOut(CheckedFormula formula, int row, int column)
    {
        var leaves = false;
        foreach (var (node, _) in formula.References)
        {
            if (node.Kind != RefKind.Area)
                continue;
            var range = node.Resolve(row, column);
            var down = range.Columns == 1;
            if (range.IsSingleCell || !down && range.Rows > 1 || Target(node) is not { } target)
                continue;
            // The corners change sides where a relative one lies behind the other.
            var turned = down ? RefNode.At(node.Row1, node.RowAbsolute1, row, Grid.Rows) > range.Row : RefNode.At(node.Column1, node.ColumnAbsolute1, column, Grid.Columns) > range.Column;
            var (first, last) = down ? (node.RowAbsolute1, node.RowAbsolute2) : (node.ColumnAbsolute1, node.ColumnAbsolute2);
            if (turned)
                (first, last) = (last, first);
            if (!Beside(target, range.Row, range.Column, down ? -1 : 0, down ? 0 : -1, out var before) || !Beside(target, range.LastRow, range.LastColumn, down ? 1 : 0, down ? 0 : 1, out var after))
                return false;
            leaves |= (before && !first || after && !last) && !HoldsElse(target, range);
        }
        return leaves;

        // Whether a number stands beside one end of a range; false for the whole where the formula names it or one that follows it.
        bool Beside(Worksheet target, int r, int c, int down, int right, out bool number)
        {
            number = IsNumber(target, r + down, c + right);
            if (!number)
                return true;
            // What lies beyond this end in the range's column or row and is named by another reference, on whatever sheet.
            foreach (var (other, _) in formula.References)
            {
                var named = other.Resolve(row, column);
                var steps = down != 0
                    ? named.Column > c || named.LastColumn < c ? -1 : down > 0 ? Steps(r, named.Row, named.LastRow) : Steps(-r, -named.LastRow, -named.Row)
                    : named.Row > r || named.LastRow < r ? -1 : right > 0 ? Steps(c, named.Column, named.LastColumn) : Steps(-c, -named.LastColumn, -named.Column);
                if (steps is < 1 or > Followed)
                    continue;
                var next = 2;
                while (next <= steps && IsNumber(target, r + next * down, c + next * right))
                    next++;
                if (next > steps)
                    return false;
            }
            return true;
        }

        // How many cells behind an end the first one is that another range holds; -1 where all of it lies before it.
        static int Steps(int end, int first, int last) => last <= end ? -1 : Math.Max(1, first - end);

        static bool IsNumber(Worksheet target, int r, int c)
        {
            if (r < 0 || c < 0 || r >= Grid.Rows || c >= Grid.Columns)
                return false;
            ref readonly var cell = ref target.Cells.Find(r, c);
            return !Unsafe.IsNullRef(in cell) && cell.Kind == ValueKind.Number && !Interrupts(cell);
        }
    }

    /// <summary>Whether a cell is something else than a number typed in or a blank.</summary>
    static bool Interrupts(in Cell cell) => cell.HasFormula || cell.Kind is not (ValueKind.Number or ValueKind.Empty) || (cell.Flags & CellFlags.ArrayPart) != 0;

    /// <summary>Whether a part of a column or a row holds something else than numbers typed in and blanks.</summary>
    bool HoldsElse(Worksheet target, RangeRef range)
    {
        if (range.Rows > Followed)
        {
            // Sums that grow row by row ask for the same column again and again: what interrupts it is looked for once.
            if (!interruptions.TryGetValue((target, range.Column), out var rows))
            {
                var found = new List<int>();
                for (var r = 0; r < target.Cells.RowCount; r++)
                {
                    ref readonly var cell = ref target.Cells.Find(r, range.Column);
                    if (!Unsafe.IsNullRef(in cell) && Interrupts(cell))
                        found.Add(r);
                }
                interruptions[(target, range.Column)] = rows = [.. found];
            }
            var at = Array.BinarySearch(rows, range.Row);
            at = at < 0 ? ~at : at;
            return at < rows.Length && rows[at] <= range.LastRow;
        }
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                ref readonly var cell = ref target.Cells.Find(r, c);
                if (!Unsafe.IsNullRef(in cell) && Interrupts(cell))
                    return true;
            }
        }
        return false;
    }

    /// <summary>The sheet a reference names cells of; null for one that is gone, another workbook's, and several.</summary>
    Worksheet? Target(RefNode node)
    {
        if (node.Sheet == null)
            return sheet;
        if (node.Sheet.Book != null || !book.Calculator.Sheets(node.Sheet, out var first, out var last) || last != null)
            return null;
        first.Load();
        return first;
    }

    // ---------------------------------------------------------------- empty cells

    /// <summary>
    /// Whether a formula names an empty cell, wherever it does: also in a branch that is not taken, through a name and
    /// a part of a table, and on any of several sheets; of two ranges with a blank between them the cells they share, or
    /// all where they share none.
    /// </summary>
    bool NamesEmpty(CheckedFormula formula, int row, int column)
    {
        var apart = false;
        foreach (var other in formula.Others)
        {
            if (book.Calculator.Refer(new ParsedFormula(other, ""), sheet, row, column) is not { } cells)
                apart |= other is BinaryNode;
            else if (HasEmpty(cells.Sheet, cells.Range))
                return true;
        }
        foreach (var (node, meets) in formula.References)
        {
            if ((apart || !meets) && Target(node) is { } target && HasEmpty(target, node.Resolve(row, column)))
                return true;
        }
        foreach (var node in formula.Spans)
        {
            if (node.Sheet!.Book != null || !book.Calculator.Sheets(node.Sheet, out var first, out var last))
                continue;
            var (from, to) = (first.Index, (last ?? first).Index);
            for (var i = Math.Min(from, to); i <= Math.Max(from, to); i++)
            {
                if (!book.Sheets[i].HasCells)
                    continue;
                book.Sheets[i].Load();
                if (HasEmpty(book.Sheets[i], node.Resolve(row, column)))
                    return true;
            }
        }
        return false;
    }

    /// <summary>
    /// Whether a range has an empty cell to Excel. Rows without any cell that lie between the sheet's used rows are
    /// passed over, unless the whole range lies in such rows (measured: with values in A1:A3 and A5:A7, SUM(A1:A7) has
    /// none as long as nothing else stands in row 4, SUM(A4:A4) has; rows above and below the used ones count).
    /// </summary>
    static bool HasEmpty(Worksheet target, RangeRef range)
    {
        var cells = target.Cells;
        if (range.LastRow >= cells.RowCount)
            return true;
        var any = false;
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            if (cells.Row(r) is not { Count: > 0 } row)
                continue;
            any = true;
            var at = row.Find(range.Column);
            for (var c = range.Column; c <= range.LastColumn; c++, at++)
            {
                if (at < 0 || at >= row.Count || row.Cells[at].Column != c || row.Cells[at].Kind == ValueKind.Empty && !row.Cells[at].HasFormula)
                    return true;
            }
        }
        return !any || range.Row < First(cells);

        static int First(CellStore cells)
        {
            var first = 0;
            while (first < cells.RowCount && cells.Row(first) is not { Count: > 0 })
                first++;
            return first;
        }
    }

    // ---------------------------------------------------------------- tables

    List<Table>? holders;
    readonly Dictionary<TableColumn, Formula?> columns = [];
    Worksheet.RuleSet? rules;

    /// <summary>The validations of the sheet, read once.</summary>
    Worksheet.RuleSet Rules => rules ??= sheet.ReadRules();

    List<RangeRef>? wanted;

    /// <summary>The cells of tables whose rules want something in them: blank ones of these fail a check too.</summary>
    List<RangeRef> Wanted
    {
        get
        {
            if (wanted != null)
                return wanted;
            wanted = [];
            holders ??= [.. sheet.Tables];
            if (holders.Count == 0)
                return wanted;
            foreach (var (rule, ranges, _) in Rules.Rules)
            {
                if (rule.IgnoreBlank || rule.Kind == ValidationKind.Any)
                    continue;
                foreach (var table in holders)
                    wanted.AddRange(ranges.Select(r => r.Intersect(table.Range with { LastRow = table.DataRows.Last })).OfType<RangeRef>());
            }
            return wanted;
        }
    }

    /// <summary>The part of the sheet whose cells can fail a check; null for a sheet without any.</summary>
    public RangeRef? Area
    {
        get
        {
            var area = sheet.UsedRange;
            foreach (var range in Wanted)
                area = area?.Union(range) ?? range;
            return area;
        }
    }

    /// <summary>The columns of a row whose cells can fail a check, in their order: those of the cells there are, and of blank ones that are to hold something.</summary>
    public IEnumerable<int> Places(int row, int first, int last)
    {
        var cells = sheet.Cells.Row(row);
        var at = cells?.Find(first) ?? 0;
        at = at < 0 ? ~at : at;
        var here = Wanted.Count > 0 ? Wanted.FindAll(r => r.Row <= row && row <= r.LastRow) : Wanted;
        for (var column = first; column <= last; column++)
        {
            while (cells != null && at < cells.Count && cells.Cells[at].Column < column)
                at++;
            var next = cells != null && at < cells.Count ? cells.Cells[at].Column : int.MaxValue;
            foreach (var range in here)
            {
                if (range.LastColumn >= column)
                    next = Math.Min(next, Math.Max(range.Column, column));
            }
            if (next > last)
                yield break;
            yield return column = next;
        }
    }

    /// <summary>The table a cell is one of.</summary>
    Table? Holder(int row, int column)
    {
        holders ??= [.. sheet.Tables];
        foreach (var table in holders)
        {
            if (table.Range.Contains(row, column))
                return table;
        }
        return null;
    }

    /// <summary>The formula a table's column has for a cell of its data; null for a column without one.</summary>
    Formula? ColumnFormula(Table table, int row, int column)
    {
        if (table.IsEmpty || table.DataRange is var data && !data.Contains(row, column))
            return null;
        var of = table.Columns[column - data.Column];
        if (!columns.TryGetValue(of, out var formula))
            columns[of] = formula = of.Formula is { } text ? new Formula(text, data.Row, column) : null;
        return formula;
    }

    // ---------------------------------------------------------------- formats

    /// <summary>What a number format makes of a number for this check.</summary>
    enum Shown : byte { Number, Date, Neither }

    /// <summary>
    /// Whether a formula that is nothing but one cell shows its number as something else than that cell does: a date
    /// or a time by any format of another kind, or a number as a date (measured with forty formats against each other).
    /// </summary>
    bool Misleads(RefNode node, int row, int column, int style)
    {
        if (Target(node) is not { } target)
            return false;
        var cell = node.Resolve(row, column);
        var (own, other) = (Kind(book.Styles.CellFormat(style).NumberFormat(book.Culture)), Kind(target.Style(cell.Row, cell.Column).NumberFormat(book.Culture)));
        return other == Shown.Date ? own != Shown.Date : other == Shown.Number && own == Shown.Date;

        // The first section with places for digits or parts of a date decides (General;dd.mm.yyyy is a date's format,
        // 0;dd.mm.yyyy a number's); texts, signs alone and General with something beside it are neither.
        static Shown Kind(NumberFormat format)
        {
            if (format.IsGeneral)
                return Shown.Number;
            foreach (var section in format.NumberSections)
            {
                if (section.Kind == SectionKind.Date && section.ShowsDate)
                    return Shown.Date;
                if (section.Kind == SectionKind.Number && section.HasDigits)
                    return Shown.Number;
            }
            return Shown.Neither;
        }
    }
}
