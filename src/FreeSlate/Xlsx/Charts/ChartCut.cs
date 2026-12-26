namespace FreeSlate.Xlsx.Charts;

/// <summary>
/// How Excel cuts the cells one selects for a chart into names and values. Nothing of it is written down anywhere: it was
/// measured with 1,785 selections of up to eleven rows and nine columns, with texts, dates and nothing at their edges,
/// for columns, points and bubbles, and 602 blocks with all of them mixed there.
/// </summary>
/// <param name="Above">The rows of names above the values.</param>
/// <param name="Beside">The columns of names beside them.</param>
/// <param name="InRows">Whether the rows are the series.</param>
/// <param name="Leads">Whether the first of the lines holds the x values of the others.</param>
readonly record struct ChartCut(int Above, int Beside, bool InRows, bool Leads)
{
    /// <summary>What a cell at the edge of a selection is: a text and a date name what stands beside them, a number does not.</summary>
    enum Sort
    {
        Nothing,
        Text,
        Date,
        Value,
    }

    /// <param name="rows">The rows of the selection, which may lie apart.</param>
    /// <param name="byRows">Whether the rows are to be the series; null for what Excel makes of the selection.</param>
    public static ChartCut Of(Worksheet sheet, List<int> rows, List<int> columns, ChartKind kind, bool? byRows)
    {
        var (m, n) = (rows.Count, columns.Count);
        Sort At(int r, int c) => sheet[rows[r], columns[c]] switch
        {
            { Kind: ValueKind.Empty } => Sort.Nothing,
            // An entity, a link and a picture name what stands beside them as a text does (measured).
            { Kind: ValueKind.Text } or { Kind: ValueKind.Error, Rich: { Kind: not RichKind.Error } } => Sort.Text,
            { Kind: ValueKind.Number } when sheet.Style(rows[r], columns[c]).NumberFormat(sheet.Workbook.Culture).IsDateTime => Sort.Date,
            _ => Sort.Value,
        };
        if (kind is ChartKind.Bubble or ChartKind.Bubble3D)
            return m == 1 || n == 1 ? Line(m * n, m == 1, At(0, 0) is Sort.Text or Sort.Date, byRows) : Bubbles(m, n, At, byRows);
        var cut = m == 1 || n == 1 ? Single(m * n, m == 1, At, byRows) : Block(m, n, At, byRows);
        // Of points without names beside or above them the first line holds the x values.
        var lines = cut.InRows ? m - cut.Above : n - cut.Beside;
        return cut with { Leads = ChartMarkup.IsScatter(kind) && (cut.InRows ? cut.Above : cut.Beside) == 0 && lines > 1 };
    }

    /// <summary>
    /// One row or one column is one series, and what stands before its values is its name: empty cells, else texts, and dates
    /// before numbers (45292 as a date, 3, 4, 5; but dates alone are values). A text among the values takes all before it into
    /// the name, where the line begins with one: a, 3, b, 5 is the value 5 under the name "a 3 b".
    /// </summary>
    static ChartCut Single(int count, bool across, Func<int, int, Sort> at, bool? byRows)
    {
        Sort At(int i) => across ? at(0, i) : at(i, 0);
        var names = 0;
        if (count > 1 && At(0) == Sort.Nothing)
        {
            while (names < count - 1 && At(names) == Sort.Nothing)
                names++;
        }
        else if (count > 1 && At(0) != Sort.Value)
        {
            // The values are the run of cells of one sort at the end.
            var last = At(count - 1);
            names = count - 1;
            while (last != Sort.Text && names > 0 && (At(names - 1) == last || At(names - 1) == Sort.Nothing || last == Sort.Nothing && At(names - 1) != Sort.Text))
                last = At(--names) is var sort && sort != Sort.Nothing ? sort : last;
        }
        return new ChartCut(across ? 0 : names, across ? names : 0, byRows ?? across, false);
    }

    /// <summary>
    /// The names around a block of values. An empty corner tells how many rows and columns of names there are, a side without any cell filled that there is one; else the last row
    /// tells the columns, up to the last text or date in it before its last cell, and the last column the rows: whatever stands
    /// above them, a column of three texts over a number names nothing, one of numbers over a text does.
    /// </summary>
    static ChartCut Block(int m, int n, Func<int, int, Sort> at, bool? byRows)
    {
        bool Names(int r, int c) => at(r, c) is Sort.Text or Sort.Date;
        bool Empty(int r, int c) => at(r, c) == Sort.Nothing;
        var (above, beside) = (m - 1, n - 1);
        if (Empty(0, 0))
        {
            (above, beside) = (1, 1);
            while (above < m - 1 && Empty(above, 0))
                above++;
            while (beside < n - 1 && Empty(0, beside))
                beside++;
            (above, beside) = (Empty(above, 0) ? 1 : above, Empty(0, beside) ? 1 : beside);
            // As many rows as columns of values are rows, but beneath more rows of names than there are columns of them.
            return new ChartCut(above, beside, byRows ?? (m <= n && m - above <= n - beside), false);
        }
        while (beside > 0 && !Names(m - 1, beside - 1))
            beside--;
        while (above > 0 && !Names(above - 1, n - 1))
            above--;
        return new ChartCut(above, beside, byRows ?? Dated(above, beside, at) ?? m - above <= n - beside, false);
    }

    /// <summary>
    /// Dates down the block are its points whatever its shape, where the corner is not empty: three days of four stocks beneath
    /// their names are four lines of three points. So are dates along it. The first cell of the first column beneath the names
    /// above tells it, or that of the first row behind the names beside, whether the column or the row is one of names or not.
    /// </summary>
    static bool? Dated(int above, int beside, Func<int, int, Sort> at)
    {
        var (down, along) = (at(above, 0) == Sort.Date, at(0, beside) == Sort.Date);
        return down == along ? null : along;
    }

    /// <summary>For bubbles: whether names that are dates alone stand along the block, or down it.</summary>
    static bool? Days(int m, int n, int above, int beside, Func<int, int, Sort> at)
    {
        var down = beside == 1 && Enumerable.Range(above, m - above).All(r => at(r, 0) == Sort.Date);
        var along = above == 1 && Enumerable.Range(beside, n - beside).All(c => at(0, c) == Sort.Date);
        return down == along ? null : along;
    }

    /// <summary>One line of bubbles: pairs of a value and a size, behind an x value where their number is odd without the text that stands first.</summary>
    static ChartCut Line(int count, bool across, bool named, bool? byRows)
    {
        // The cells of a row are its columns, each a series' values of one point.
        if (named && count == 2)
            return new ChartCut(across ? 0 : 1, across ? 1 : 0, byRows ?? across, false);
        var values = named ? count - 1 : count;
        return new ChartCut(0, 0, byRows ?? !across, values >= 3 && values % 2 == 1);
    }

    /// <summary>
    /// The lines of bubbles go in pairs, values and sizes, behind one of x values. Excel looks which way the numbers of values
    /// allow that, and only where both do, or none, at the shape; and it counts otherwise where there are names on one side
    /// alone, so that these may end among the values: x, y and size above four rows of numbers are three lines of five points.
    /// Where the direction is given, the lines have to go into pairs as they are. An empty corner has its way where the names it
    /// tells leave lines that go in pairs, whether the direction is given or not.
    /// </summary>
    static ChartCut Bubbles(int m, int n, Func<int, int, Sort> at, bool? byRows)
    {
        bool Names(int r, int c) => at(r, c) is Sort.Text or Sort.Date;
        static bool Odd(int number) => number % 2 == 1;
        var (above, beside, corner) = (Names(0, 1), Names(1, 0), at(0, 0) == Sort.Nothing);
        var (high, wide) = (m - 1, n - 1);
        // Without names for the x values the first line holds them.
        ChartCut Plain() => Block(m, n, at, byRows) is var cut && (cut.InRows ? cut.Above : cut.Beside) == 0 ? cut with { Leads = true } : cut;
        if (above && beside)
        {
            if (byRows != null && high > 1 && wide > 1 && Odd(high) && Odd(wide))
                return Plain();
            // Lines of one point go in pairs from the names on where their number is even, and those of an even number of points where it is odd.
            static bool Leading(int lines, int points) => points == 1 ? Odd(lines) : lines == 1 || !Odd(lines) || Odd(points);
            if (byRows ?? (high == 1 && wide == 1 ? corner || Days(m, n, 1, 1, at) != false : wide == 1))
                return new ChartCut(0, 1, true, Leading(high, wide));
            if (byRows == false || high == 1)
                return new ChartCut(1, 0, false, Leading(wide, high));
            if (Odd(high) && Odd(wide))
                return Plain();
            return Odd(wide) || !Odd(high) && m <= n ? new ChartCut(0, 1, true, true) : new ChartCut(1, 0, false, true);
        }
        if (above)
        {
            if (byRows != true && high == 1)
                return new ChartCut(1, 0, false, Odd(n));
            if (corner && high > 1 && Odd(n) && Odd(high))
                return Plain();
            if (Odd(n) && !Odd(high))
                return byRows == true ? new ChartCut(0, 1, true, false) : new ChartCut(0, 0, false, true);
            return byRows ?? (Odd(n) && Days(m, n, 1, 0, at) is { } dates ? dates : high <= n) ? new ChartCut(0, 0, true, high == 1 || Odd(n)) : new ChartCut(1, 0, false, true);
        }
        if (beside)
        {
            if (byRows != false && wide == 1)
                return new ChartCut(0, 1, true, Odd(m));
            if (corner && wide > 1 && Odd(m) && Odd(wide))
                return Plain();
            if (Odd(m) && !Odd(wide))
                return byRows == false ? new ChartCut(0, 0, false, false) : new ChartCut(0, 1, true, true);
            return byRows ?? (Odd(m) && Days(m, n, 0, 1, at) is { } days ? days : m <= wide) ? new ChartCut(0, 1, true, true) : new ChartCut(0, 0, false, wide == 1 || Odd(m));
        }
        if (corner && Odd(m) && Odd(n))
            return Plain();
        // Numbers alone: the longer side has the points, unless the lines of the other way go into pairs behind their x values.
        var inRows = byRows ?? (m <= n ? Odd(m) || !Odd(n) : Odd(m) && !Odd(n));
        return new ChartCut(0, 0, inRows, Odd(inRows ? m : n));
    }
}
