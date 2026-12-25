using FreeSlate.Xlsx.Rich;

namespace FreeSlate.Xlsx.Calc;

// XLOOKUP and XMATCH.
static partial class Functions
{
    static void RegisterMatching()
    {
        Set("XLOOKUP", XLookup);
        Set("XMATCH", static (ref Args a) =>
        {
            if (!Line(a.E, Ranges(a.E, a[1]), out var block, out var failure))
                return failure;
            if (!Modes(ref a, 2, out var match, out var search, out failure))
                return failure;
            // Of a block of several rows and columns nothing is found.
            if (block.Rows > 1 && block.Columns > 1)
                return Value.BadValue;
            int found;
            if (match != 3)
                found = Seek(a.E, a[0], block, block.Columns == 1, match, search);
            else if (!SeekPattern(ref a, block, block.Columns == 1, search, out found, out failure))
                return failure;
            return found < 0 ? Value.NA : found + 1;
        });
    }

    /// <summary>
    /// XLOOKUP(value, where, what, if not found, match mode, search mode): the row (column) of what is to be given
    /// where the value is found in a column (row), as cells where what is a range; a single cell looked through gives
    /// the whole column or row of what. Several values looked up give the first item of each one's result.
    /// </summary>
    static Value XLookup(ref Args a)
    {
        // Several values looked up at once take what is given where one is not found as a value only: a reference
        // there is #VALUE! for each of them (measured: XLOOKUP({1;7}, A1:A5, B1:B5, C1) is 10 and #VALUE!).
        var lifting = a.E.Lifting;
        if (!Line(a.E, a[1], out var where, out var failure))
            return a[1].IsError ? Noted(ref a, 1) : failure;
        // A function is nothing to give (measured: #VALUE!, where it is #N/A to look through).
        if (a[2].IsLambda)
            return Value.BadValue;
        if (!Line(a.E, a[2], out var what, out failure))
            return failure;
        if (!Modes(ref a, 4, out var match, out var search, out failure))
            return failure;
        if (where.Rows > 1 && where.Columns > 1)
            return Value.BadValue;
        // What is given counts along the line looked through: its rows for a column, its columns for a row. A single
        // cell looked through takes a single row of what, or else a single column, whole (measured).
        bool byRow;
        if (where.Columns == 1 && what.Rows == where.Rows)
            byRow = true;
        else if (where.Rows == 1 && what.Columns == where.Columns)
            byRow = false;
        else
            return Value.BadValue;
        int found;
        if (match != 3)
            found = Seek(a.E, a[0], where, where.Columns == 1, match, search);
        else if (!SeekPattern(ref a, where, where.Columns == 1, search, out found, out failure))
            return failure;
        if (found < 0)
        {
            if (!a.Has(3))
                return Value.NA;
            ref readonly var otherwise = ref a[3];
            if (otherwise.IsReference && (lifting || !otherwise.Reference.IsSimple))
                return Value.BadValue;
            return otherwise;
        }
        var (row, column) = byRow ? (found, 0) : (0, found);
        var (lastRow, lastColumn) = byRow ? (found, what.Columns - 1) : (what.Rows - 1, found);
        if (what.Cells(row, column, lastRow, lastColumn) is { } cells)
            return Value.Of(cells);
        if (row == lastRow && column == lastColumn)
            return what[row, column];
        var part = new ArrayValue(lastRow - row + 1, lastColumn - column + 1);
        for (var r = row; r <= lastRow; r++)
        {
            for (var c = column; c <= lastColumn; c++)
                part[r - row, c - column] = what[r, c];
        }
        return Value.Of(part);
    }

    /// <summary>
    /// An array of ranges (what OFFSET gives for several places at once) where a function takes one range: in an array
    /// formula each cell takes the range at its place within the formula's range (measured: XMATCH(10,
    /// OFFSET(A1,{0;3},0,3,1)) entered for E2:E3 is 2 and #N/A, finding 10 in A1:A3 but not in A4:A6). Elsewhere the
    /// array stays what it is, its items references that are no values (XMATCH finds nothing in it, TOCOL gives
    /// #VALUE! for each).
    /// </summary>
    static Value Ranges(Evaluator e, in Value value)
    {
        if (!value.IsArray || !value.Array.HasReferences || e.Mode != FormulaKind.Array)
            return value;
        var array = value.Array;
        if (array.Count > 1)
            e.Placed = true;
        return array.Spread(e.PlaceRow, e.PlaceColumn);
    }

    /// <summary>
    /// What XLOOKUP and XMATCH look through or give: a range, an array or a single value as a block. An error is that
    /// error; several rectangles are #N/A, as is a function (measured); the cells of several sheets are #VALUE!.
    /// </summary>
    static bool Line(Evaluator e, in Value value, out Block block, out Value failure)
    {
        if (value.IsReference && !value.Reference.IsSimple)
        {
            block = default;
            failure = value.Reference.LastSheet != null ? Value.BadValue : Value.NA;
            return false;
        }
        if (value.IsLambda)
        {
            (block, failure) = (default, Value.NA);
            return false;
        }
        return Block.From(e, value, out block, out failure);
    }

    /// <summary>
    /// The match mode and the search mode of XLOOKUP and XMATCH, from their places on: whole numbers the way the older
    /// functions read them (1.9999999 is 2, -0.5 is -1); left out, 0 and 1. Match modes are 0 (exact), -1 and 1 (the
    /// next smaller or larger value where none is equal), 2 (wildcards) and 3 (regular expressions); search modes 1
    /// and -1 (from the first or the last) and 2 and -2 (halving a line sorted upwards or downwards). Wildcards are not
    /// for halving, and neither are regular expressions (measured: #VALUE!).
    /// </summary>
    static bool Modes(ref Args a, int at, out int match, out int search, out Value failure)
    {
        match = a.Has(at) ? a.Near(at) : 0;
        search = a.Has(at + 1) ? a.Near(at + 1) : 1;
        if (a.Failed)
        {
            failure = a.Failure;
            return false;
        }
        failure = Value.BadValue;
        return match is >= -1 and <= 3 && search is 1 or -1 or 2 or -2 && !(match >= 2 && search is 2 or -2);
    }

    /// <summary>
    /// The place of the first text (from the end, the last) that a regular expression matches anywhere, the way REGEXTEST
    /// does, capital letters told from small ones; -1 where it matches none. The expression is the text of the value looked
    /// up, and what is looked through is taken as text too: a number, the word of a logical value, an empty cell as the
    /// empty text; an error never matches (measured: XMATCH(42,A1:A9,3) finds the text "42" and the number, XMATCH("",A1:A9,3)
    /// the first that is no error). False where it is none, #VALUE! whatever is looked through.
    /// </summary>
    static bool SeekPattern(ref Args a, in Block block, bool vertical, int search, out int found, out Value failure)
    {
        found = -1;
        var e = a.E;
        if (!e.ToText(a[0], out var pattern, out failure))
            return false;
        if (PatternProgram(ref a, pattern, false, out failure) is not { } program)
            return false;
        var count = vertical ? block.Rows : block.Columns;
        var filled = vertical ? block.FilledRows : block.FilledColumns;
        // The cells beyond the filled ones are all empty: the first of them (the last, from the end) stands for them all.
        var tail = filled < count;
        var steps = tail ? filled + 1 : filled;
        try
        {
            for (var k = 0; k < steps; k++)
            {
                var at = search > 0 ? k : tail ? k == 0 ? count - 1 : filled - k : filled - 1 - k;
                var cell = at >= filled ? Value.Empty : vertical ? block[at, 0] : block[0, at];
                if (cell.Kind is not (Kind.Number or Kind.Text or Kind.Logical or Kind.Empty or Kind.Missing)
                    || !Operators.ToText(cell, e.Culture, out var text, out _))
                    continue;
                // Half of a surrogate pair met on the way ends the search (measured).
                if (!IsWellFormed(text))
                {
                    failure = Torn;
                    return false;
                }
                if (new PcreMachine(program, text).Search(0, false, false) != null)
                {
                    found = at;
                    break;
                }
            }
        }
        catch (PcreRunaway)
        {
            failure = Runaway;
            return false;
        }
        return true;
    }

    /// <summary>
    /// The order of a value XLOOKUP and XMATCH look through and the value looked up: numbers before texts before entities,
    /// pictures and links (as SORT has them) before logical values, then errors, and empty cells after everything (measured: XMATCH(9,{1,#N/A,5,7},1) finds the
    /// error, and so does an empty cell looking for the next smaller value). Numbers are compared as they are, to the
    /// last binary digit (measured: 0.1+0.2 is not 0.3 to them, nor 1+1E-15 one); errors in the order of their codes
    /// (measured: XMATCH(9,{1,#N/A,#DIV/0!},1) is 3, #DIV/0! being the next larger value).
    /// </summary>
    static int Ranked(in Value cell, in Value lookup, Culture culture)
    {
        var (a, b) = (Rank(cell.Kind), Rank(lookup.Kind));
        if (a != b)
            return a.CompareTo(b);
        return a switch
        {
            1 => culture.Compare(cell.Text, lookup.Text),
            2 => RichShown.Compare(cell.Rich!, lookup.Rich!, culture),
            0 or 3 => cell.Number.CompareTo(lookup.Number),
            4 => ((byte)cell.Error).CompareTo((byte)lookup.Error),
            _ => 0,
        };

        static int Rank(Kind kind) => kind switch
        {
            Kind.Number => 0,
            Kind.Text => 1,
            Kind.Rich => 2,
            Kind.Logical => 3,
            Kind.Empty or Kind.Missing => 5,
            _ => 4,
        };
    }

    /// <summary>
    /// Whether a value looked through is the one looked up: of the same kind and equal, a text where formulas take it
    /// for the same ("ae" finds "æ" here, unlike in MATCH); an empty cell is found by an empty cell or a value left
    /// out, and by nothing else ("" finds only texts).
    /// </summary>
    static bool Equal(in Value cell, in Value lookup, Wildcards? pattern, Culture culture)
    {
        var empty = lookup.Kind is Kind.Empty or Kind.Missing;
        if (empty || cell.Kind is Kind.Empty or Kind.Missing)
            return empty && cell.Kind is Kind.Empty or Kind.Missing;
        if (cell.Kind != lookup.Kind)
            return false;
        return cell.Kind switch
        {
            Kind.Text => pattern != null ? pattern.Match(cell.Text, culture) : culture.Same(cell.Text, lookup.Text),
            Kind.Number or Kind.Logical => cell.Number == lookup.Number,
            Kind.Rich => cell.Rich == lookup.Rich,
            _ => false,
        };
    }

    /// <summary>
    /// The place of a value in a row or column, counted from zero, the way XLOOKUP and XMATCH find it; -1 where it is
    /// not found.
    /// Going through from the first (search mode 1) or from the last (-1), the first equal value is found; where none
    /// is and the match mode asks for the next smaller (-1) or larger (1) value, the nearest of those, the first of
    /// them in the direction of the search, in the order of <see cref="Ranked"/>: an error is never equal, but it may be
    /// the nearest.
    /// Halving (search modes 2 and -2) takes the line as sorted, whatever it is, and finds what a binary search finds:
    /// see <see cref="Halve"/>.
    /// </summary>
    static int Seek(Evaluator e, in Value lookup, in Block block, bool vertical, int match, int search)
    {
        if (lookup.Kind is not (Kind.Number or Kind.Text or Kind.Logical or Kind.Rich or Kind.Empty or Kind.Missing))
            return -1;
        if (search is 2 or -2)
            return Halve(e, lookup, block, vertical, match, search < 0);
        var culture = e.Culture;
        var count = vertical ? block.Rows : block.Columns;
        var filled = vertical ? block.FilledRows : block.FilledColumns;
        var pattern = match == 2 && lookup.IsText && Wildcards.Has(lookup.Text) ? new Wildcards(lookup.Text) : null;
        var (best, nearest) = (-1, default(Value));
        // The cells beyond the filled ones are all empty: the first of them (the last, from the end) stands for them all.
        var tail = filled < count;
        var steps = tail ? filled + 1 : filled;
        for (var k = 0; k < steps; k++)
        {
            var at = search > 0 ? k : tail ? k == 0 ? count - 1 : filled - k : filled - 1 - k;
            var cell = at >= filled ? Value.Empty : vertical ? block[at, 0] : block[0, at];
            if (Equal(cell, lookup, pattern, culture))
                return at;
            if (match is not (-1 or 1))
                continue;
            // The nearest smaller (larger) value; of several equal ones the first found.
            var order = Ranked(cell, lookup, culture);
            if (order != 0 && Math.Sign(order) == match && (best < 0 || Math.Sign(Ranked(cell, nearest, culture)) == -match))
                (best, nearest) = (at, cell);
        }
        return best;
    }

    /// <summary>
    /// XLOOKUP and XMATCH halving a line: the middle of what is left (rounded down) is compared with the value looked
    /// up, in the order of <see cref="Ranked"/> (an empty cell or an error is larger than anything), turned round for a
    /// line sorted downwards; an equal value is taken and the search goes on toward the first equal one (the last,
    /// downwards). Where none is equal, the next smaller or larger value is the one beside the place where the value
    /// would stand, whatever it holds. Measured with 240 searches through unsorted rows of numbers and of mixed values.
    /// </summary>
    static int Halve(Evaluator e, in Value lookup, in Block block, bool vertical, int match, bool downwards)
    {
        var culture = e.Culture;
        var count = vertical ? block.Rows : block.Columns;
        var filled = vertical ? block.FilledRows : block.FilledColumns;
        var (low, high, found) = (0, count - 1, -1);
        while (low <= high)
        {
            var middle = low + (high - low) / 2;
            var cell = middle >= filled ? Value.Empty : vertical ? block[middle, 0] : block[0, middle];
            var order = Ranked(cell, lookup, culture);
            if (downwards)
                order = -order;
            if (order == 0)
            {
                found = middle;
                if (downwards)
                    low = middle + 1;
                else
                    high = middle - 1;
            }
            else if (order < 0)
                low = middle + 1;
            else
                high = middle - 1;
        }
        if (found >= 0 || match == 0)
            return found;
        var at = (match < 0) != downwards ? high : low;
        return at >= 0 && at < count ? at : -1;
    }
}
