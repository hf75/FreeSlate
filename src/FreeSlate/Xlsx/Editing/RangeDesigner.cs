using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Editing;

using CellBorder = Styles.CellBorder;

/// <summary>
/// The ready-made looks for tables from the time before table styles. Which row is a total of which others is read from the formulas, as for an outline; what each look gives to headers,
/// labels, details and totals of each height was measured with some sixty tables.
/// </summary>
sealed class RangeDesigner
{
    enum Kind : byte
    {
        Header,

        /// <summary>A row or column nothing sums up beside others that are summed up, or any where there are no totals.</summary>
        Detail,
        Total,

        /// <summary>What stands behind the last total and is none itself, and the first total behind one that is higher.</summary>
        Odd,
    }

    /// <summary>What a row or column is, how high its total stands above the details, and whether none stands above it.</summary>
    readonly record struct Line(Kind Kind, int Height = 0, bool IsTop = false);

    /// <summary>A font: the workbook's or the next smaller of its sizes; the color as a number of the palette, 0 for the look's own.</summary>
    readonly record struct Letters(bool Bold = false, bool Italic = false, int Color = 0, bool Small = false, UnderlineStyle Underline = UnderlineStyle.None);

    /// <summary>What a cell gets.</summary>
    readonly record struct Look(Letters Letters, HorizontalAlignment Horizontal, bool IsAmount, Ground Ground, BorderEdge Left, BorderEdge Right, BorderEdge Top, BorderEdge Bottom);

    /// <summary>A fill by numbers of the palette: a full one, or one of three quarters dots of another color.</summary>
    readonly record struct Ground(int Color, int Dots = 0, int Behind = 17);

    /// <summary>What a look gives to letters: of the headers, those above totals, and the labels of details, of totals one, two and three high, and of odd lines.</summary>
    readonly record struct Fonts(int Color, Letters Header, Letters Above, Letters Detail, Letters First, Letters Second, Letters Third, Letters Odd);

    static readonly Letters Plain = new(), Bold = new(true), Italic = new(false, true), Both = new(true, true);

    static Fonts FontsOf(RangeDesign design) => design switch
    {
        RangeDesign.Simple => new(0, Bold, Bold, Plain, Bold, Bold, Bold, Bold),
        RangeDesign.Classic1 => new(0, Italic, Both, Plain, Bold, Both, Bold, Bold),
        RangeDesign.Classic2 => new(0, new(Color: 2, Small: true), new(true, Color: 2, Small: true), Bold, new(true, Color: 11), Both, new(true, Color: 11), new(true, Color: 11)),
        RangeDesign.Classic3 => new(11, new(true, true, 2, true), new(true, true, 2, true), new(true, Color: 1), new(true, Color: 1), new(true, true, 1), new(true, true, 1), Both),
        RangeDesign.Accounting1 => new(0, new(true, true, 16, true), new(true, true, Small: true), Plain, Italic, new(true, Color: 16), Bold, Both),
        RangeDesign.Accounting2 => new(0, Plain, Plain, Plain, Plain, Bold, Bold, Bold),
        RangeDesign.Accounting3 => new(0, new(false, true, Small: true), new(true, true, Small: true), Italic, Bold, new(true, true, 10), Bold, new(true, Color: 11)),
        RangeDesign.Accounting4 => new(0, new(Underline: UnderlineStyle.SingleAccounting), new(Underline: UnderlineStyle.SingleAccounting), Plain, Plain, Bold, Bold, Bold),
        RangeDesign.Color1 => new(2, new(true, true, Small: true), new(true, true, Small: true), Both, Bold, Bold, Bold, Bold),
        RangeDesign.Color2 => new(1, new(true, true, 2), new(true, true, 2), Both, Bold, new(true, Color: 16), Bold, new(true, Color: 9)),
        RangeDesign.Color3 => new(2, new(true, true, 15), new(true, true, 8), new(true, true, 7), new(true, Color: 15), new(true, Color: 8), Bold, new(true, true, 15)),
        RangeDesign.List1 => new(0, new(true, true, 9), new(true, true, 9), Plain, Bold, Bold, new(true, true, 9), Both),
        RangeDesign.List2 => new(0, new(true, Color: 2), new(true, Color: 2), Plain, Bold, Bold, Bold, Both),
        RangeDesign.List3 => new(0, new(true, Color: 11), new(true, Color: 11), Plain, new(false, true, 11), new(false, true, 11), new(true, true, 11), new(true, Color: 11)),
        RangeDesign.Raised1 => new(0, new(true, Color: 13, Small: true), new(true, Color: 13, Small: true), Bold, new(true, Color: 11), new(true, Color: 13), new(true, Color: 13), new(true, Color: 11)),
        _ => new(0, Bold, Bold, Plain, Bold, Both, Bold, Bold),
    };

    readonly Worksheet sheet;
    readonly RangeRef range;
    readonly RangeDesign design;
    readonly Line[] rows, columns;

    /// <summary>Whether the table has totals, and with them labels in front that look unlike the rest.</summary>
    readonly bool isRead;

    // Of every row of details where it stands among those that follow each other, from 0 on.
    readonly int[] places;

    RangeDesigner(Worksheet sheet, RangeRef range, RangeDesign design)
    {
        (this.sheet, this.range, this.design) = (sheet, range, design);
        (rows, columns, isRead) = Read();
        places = new int[rows.Length];
        for (var r = 1; r < rows.Length; r++)
            places[r] = rows[r].Kind == Kind.Detail && rows[r - 1].Kind == Kind.Detail ? places[r - 1] + 1 : 0;
    }

    // ------------------------------------------------------------------------ what the rows and columns are

    (Line[] Rows, Line[] Columns, bool IsRead) Read()
    {
        var (down, across) = (new Line[range.Rows], new Line[range.Columns]);
        Array.Fill(down, new Line(Kind.Detail));
        Array.Fill(across, new Line(Kind.Detail));
        if (IsEmpty)
        {
            // An empty range is taken for a table with headers, labels and totals below and at the right.
            down[0] = across[0] = new Line(Kind.Header);
            if (down.Length > 1)
                down[^1] = new Line(Kind.Total, 1, true);
            if (across.Length > 1)
                across[^1] = new Line(Kind.Total, 1, true);
            return (down, across, true);
        }
        var (byRow, byColumn) = OutlineMaker.Totals(sheet, range);
        if (byRow.Lines.Count + byColumn.Lines.Count == 0)
        {
            for (var r = 0; r < Headers; r++)
                down[r] = new Line(Kind.Header);
            return (down, across, false);
        }
        Place(down, byRow, byColumn, range.Row, range.LastRow, rows: true);
        Place(across, byColumn, byRow, range.Column, range.LastColumn, rows: false);
        return (down, across, true);
    }

    bool IsEmpty => sheet.Cells.Bounds() is not { } held || held.Intersect(range) is not { } cells || !Enumerable.Range(cells.Row, cells.Rows).Any(r => Enumerable.Range(cells.Column, cells.Columns).Any(c => sheet.Holds(r, c)));

    /// <summary>How many rows stand above a table without totals: the first, and those after it as long as texts stand above numbers.</summary>
    int Headers
    {
        get
        {
            var texts = 0;
            while (texts < range.Rows && !Numbers(range.Row + texts))
                texts++;
            return texts == range.Rows ? 1 : Math.Max(texts, 1);

            bool Numbers(int row) => Enumerable.Range(range.Column, range.Columns).Any(c => sheet[row, c].Kind is not (ValueKind.Empty or ValueKind.Text) || sheet.HasFormula(row, c));
        }
    }

    void Place(Line[] lines, OutlineMaker.Summary own, OutlineMaker.Summary other, int first, int last, bool rows)
    {
        // What stands before the first total and what it sums up, and before the first line the totals of the other direction stand in, are headers.
        var start = Math.Min(own.Lines.Count == 0 ? int.MaxValue : Math.Min(own.Lines[0], own.Groups.Min(g => g.First)), other.Lines.Count == 0 ? int.MaxValue : other.Beside);
        var levels = new int[lines.Length];
        foreach (var (from, to) in own.Groups)
        {
            for (var i = Math.Max(from, first); i <= Math.Min(to, last); i++)
                levels[i - first]++;
        }
        var deepest = levels.Max();
        for (var i = 0; i < lines.Length; i++)
        {
            var height = deepest - levels[i];
            lines[i] = first + i < start ? new Line(Kind.Header) : height == 0 ? new Line(Kind.Detail) : new Line(IsOdd(i, height) ? Kind.Odd : Kind.Total, height, levels[i] == 0);
        }

        bool IsOdd(int i, int height)
        {
            if (height != 1 || i == 0 || first + i - 1 < start)
                return false;
            return levels[i - 1] < levels[i] || levels[i] == 0 && levels[i - 1] == 0 && !own.Lines.Contains(first + i) && !HasFormula(first + i);
        }

        bool HasFormula(int line)
        {
            var cells = rows ? range with { Row = line, LastRow = line } : range with { Column = line, LastColumn = line };
            for (var r = cells.Row; r <= cells.LastRow; r++)
            {
                for (var c = cells.Column; c <= cells.LastColumn; c++)
                {
                    if (sheet.HasFormula(r, c))
                        return true;
                }
            }
            return false;
        }
    }

    // ------------------------------------------------------------------------ what they get

    static BorderEdge Edge(BorderStyle style, int color = 0) => new(style, StyleColor.FromPalette(color == 0 ? 64 : color + 7));

    /// <summary>The line above a row, which is that between it and the one before; no row stands above the first and below the last.</summary>
    BorderEdge Above(int r)
    {
        Line? above = r == 0 ? null : rows[r - 1], below = r == rows.Length ? null : rows[r];
        var (a, b) = (above?.Kind, below?.Kind);
        // The last of several rows of headers stands apart from those above in the first two looks.
        if (a == Kind.Header && b == Kind.Header)
            return design is RangeDesign.Simple or RangeDesign.Classic1 && (r + 1 == rows.Length || rows[r + 1].Kind != Kind.Header) ? Edge(BorderStyle.Thin) : default;
        // Odd lines are parted from the details beside them as details are from each other.
        var isQuiet = a != Kind.Total && (a == b || a is Kind.Detail or Kind.Odd && b is Kind.Detail or Kind.Odd);
        var isEnd = above == null || below == null;
        // A line under every total, a stronger one under those that nothing sums up, and a thin one above the first.
        BorderEdge Ruled(BorderEdge header, BorderEdge under, BorderEdge top) => above == null ? default : a == Kind.Header ? header : a == Kind.Total ? above.Value.IsTop ? top : under
            : b == Kind.Total ? Edge(BorderStyle.Thin) : default;
        return design switch
        {
            RangeDesign.Simple or RangeDesign.Classic1 or RangeDesign.Classic2 => isEnd ? Edge(BorderStyle.Medium) : isQuiet ? default : Edge(BorderStyle.Thin),
            RangeDesign.Accounting2 => isEnd ? Edge(BorderStyle.Thick, 13) : isQuiet ? default : Edge(BorderStyle.Thin, 13),
            RangeDesign.List1 => isEnd ? Edge(BorderStyle.Thick, 14) : isQuiet ? default : Edge(BorderStyle.Thin),
            RangeDesign.Classic3 => isEnd || !isQuiet && (a == Kind.Total || b == Kind.Total) ? Edge(BorderStyle.Medium) : isQuiet ? default : Edge(BorderStyle.Thin),
            RangeDesign.Accounting1 => Ruled(Edge(BorderStyle.Thin), Edge(BorderStyle.Medium), Edge(BorderStyle.Double)),
            RangeDesign.Accounting3 => Ruled(Edge(BorderStyle.Medium, 11), Edge(BorderStyle.Medium, 11), Edge(BorderStyle.Double)),
            RangeDesign.Color1 => isEnd ? Edge(BorderStyle.Thick, 14) : Edge(BorderStyle.Thin, 8),
            RangeDesign.Color2 => Ruled(Edge(BorderStyle.Medium), Edge(BorderStyle.Thin), Edge(BorderStyle.Medium)),
            RangeDesign.List2 => above == null ? default : below == null ? Edge(BorderStyle.Thick, 16) : a == Kind.Total || b == Kind.Total ? Edge(BorderStyle.Thin, 16) : default,
            RangeDesign.List3 => isEnd || !isQuiet || a == Kind.Total ? Edge(BorderStyle.Medium, 16) : a == Kind.Detail || b == Kind.Detail ? Edge(BorderStyle.Thin, 16) : default,
            _ => default,
        };
    }

    Look Of(int r, int c)
    {
        var (row, column) = (rows[r], columns[c]);
        var (isHeader, isLabel) = (row.Kind == Kind.Header, column.Kind == Kind.Header);
        var fonts = FontsOf(design);
        var letters = isHeader ? isLabel ? Plain : column.Kind == Kind.Total ? fonts.Above : fonts.Header : isLabel ? Label(fonts, row) : Plain;
        if (letters.Color == 0)
            letters = letters with { Color = fonts.Color };
        var horizontal = isHeader ? isLabel ? HorizontalAlignment.General
                : design is >= RangeDesign.Classic2 and <= RangeDesign.Accounting3 or RangeDesign.Color2 or RangeDesign.Color3 ? HorizontalAlignment.Right : HorizontalAlignment.Center
            : isLabel && (design != RangeDesign.List3 || row.Kind != Kind.Detail) ? HorizontalAlignment.Left : HorizontalAlignment.General;
        var isAmount = design is >= RangeDesign.Accounting1 and <= RangeDesign.Accounting4 && !isHeader && !isLabel;
        // The lines of the accounts are drawn under the numbers alone, not under the labels, those of the headers under both.
        var (above, below) = (Above(r), Above(r + 1));
        if (design == RangeDesign.Accounting3 && isLabel)
            (above, below) = (r > 0 && rows[r - 1].Kind == Kind.Header ? above : default, isHeader ? below : default);
        if (design == RangeDesign.Accounting4 && !isHeader && !isLabel)
        {
            letters = letters with
            {
                Underline = row.Kind == Kind.Total ? row.IsTop ? UnderlineStyle.DoubleAccounting : UnderlineStyle.SingleAccounting
                    : row.Kind == Kind.Detail && r + 1 < rows.Length && rows[r + 1].Kind == Kind.Total ? UnderlineStyle.SingleAccounting : UnderlineStyle.None,
            };
        }
        var (left, right) = Sides(c);
        // A line between two rows is that of the total below, or of the row above: only one of the two cells has it.
        if (r > 0 && !(row.Kind == Kind.Total && rows[r - 1].Kind is Kind.Detail or Kind.Odd))
            above = default;
        if (r < rows.Length - 1 && rows[r + 1].Kind == Kind.Total && row.Kind is Kind.Detail or Kind.Odd)
            below = default;
        if (design is RangeDesign.Raised1 or RangeDesign.Raised2)
            (left, right, above, below) = Relief(r, c);
        return new Look(letters, horizontal, isAmount, GroundOf(r, c), left, right, above, below);
    }

    static Letters Label(in Fonts fonts, Line row) => row.Kind switch
    {
        Kind.Detail => fonts.Detail,
        Kind.Odd => fonts.Odd,
        _ => row.Height switch { 1 => fonts.First, 2 => fonts.Second, _ => fonts.Third },
    };

    /// <summary>The lines beside a cell.</summary>
    (BorderEdge Left, BorderEdge Right) Sides(int c)
    {
        var frame = design switch
        {
            RangeDesign.Classic3 => Edge(BorderStyle.Medium),
            RangeDesign.Color1 => Edge(BorderStyle.Thick, 14),
            RangeDesign.List1 => Edge(BorderStyle.Thin, 14),
            _ => default,
        };
        var behindLabels = design == RangeDesign.Classic1 && columns[c].Kind == Kind.Header && (c + 1 == columns.Length || columns[c + 1].Kind != Kind.Header);
        return (c == 0 ? frame : default, behindLabels ? Edge(BorderStyle.Thin) : c == columns.Length - 1 ? frame : default);
    }

    /// <summary>The light and the dark lines that let blocks of cells stand out or lie deeper.</summary>
    (BorderEdge Left, BorderEdge Right, BorderEdge Top, BorderEdge Bottom) Relief(int r, int c)
    {
        var (light, dark) = (Edge(BorderStyle.Thin, 2), Edge(BorderStyle.Thin, 16));
        var inside = columns[c].Kind != Kind.Header && rows[r].Kind == Kind.Detail;
        if (design == RangeDesign.Raised2)
        {
            // Every second row of details, from the first on.
            if (!inside || places[r] % 2 != 0)
                return default;
            return (c == 0 || columns[c - 1].Kind == Kind.Header ? dark : default, c == columns.Length - 1 ? light : default, dark, light);
        }
        var deep = inside && columns[c].Kind == Kind.Detail;
        bool Deep(int line, Line[] lines) => line >= 0 && line < lines.Length && lines[line].Kind == Kind.Detail;
        return (deep && !Deep(c - 1, columns) ? dark : c == 0 ? light : default, deep && !Deep(c + 1, columns) ? light : c == columns.Length - 1 ? dark : default,
            deep && !Deep(r - 1, rows) ? dark : r == 0 ? light : default, deep && !Deep(r + 1, rows) ? light : r == rows.Length - 1 ? dark : default);
    }

    Ground GroundOf(int r, int c)
    {
        var (row, column) = (rows[r].Kind, columns[c].Kind);
        return design switch
        {
            RangeDesign.Classic2 => new(row == Kind.Header ? 13 : column == Kind.Header ? 15 : 0),
            RangeDesign.Classic3 => new(row == Kind.Header ? 11 : row == Kind.Total ? 2 : 15),
            RangeDesign.Color1 => new(row == Kind.Header ? 1 : column == Kind.Header ? 11 : 14),
            RangeDesign.Color2 => row == Kind.Header ? new(9) : column == Kind.Total ? new(15, Behind: 8) : new(6, 2),
            RangeDesign.Color3 => new(1),
            RangeDesign.List1 => new(row == Kind.Header || row == Kind.Detail && places[r] % 2 == 0 ? 15 : 2),
            RangeDesign.List2 => row == Kind.Header ? new(10, 14) : new(row == Kind.Detail && places[r] % 4 < 2 ? 35 : 2),
            RangeDesign.Raised1 or RangeDesign.Raised2 => new(15),
            _ => default,
        };
    }

    static CellFill Fill(Ground ground) => ground.Color == 0 ? CellFill.None
        : ground.Dots != 0 ? CellFill.Patterned(FillPattern.DarkGray, StyleColor.FromPalette(ground.Dots + 7), StyleColor.FromPalette(ground.Color + 7))
        : CellFill.Patterned(FillPattern.Solid, StyleColor.FromPalette(ground.Color + 7), StyleColor.FromPalette(ground.Behind + 7));

    // ------------------------------------------------------------------------ giving it

    /// <summary>Gives a range a look, or takes all formats away (<see cref="RangeDesign.None"/>); of a format only the parts named change.</summary>
    public static void Give(Worksheet sheet, RangeRef range, RangeDesign design, FormatParts parts)
    {
        var borders = (parts & FormatParts.Border) != 0;
        if (borders)
            sheet.LineCells(range, BorderSides.All | BorderSides.DiagonalDown | BorderSides.DiagonalUp, BorderStyle.None, null);
        if (design == RangeDesign.None)
        {
            var none = Change(sheet, parts, new Look(), isNone: true);
            sheet.Restyle(range, index => sheet.Workbook.Styles.EnsureChanged(index, none));
            return;
        }
        var designer = new RangeDesigner(sheet, range, design);
        // Runs of cells that get the same, and rows of the same runs together.
        var (open, start) = (designer.Row(0), 0);
        for (var r = 1; r <= range.Rows; r++)
        {
            var next = r < range.Rows ? designer.Row(r) : null;
            if (next != null && next.AsSpan().SequenceEqual(open))
                continue;
            for (int c = 0, from = 0; c < open!.Length; c++)
            {
                if (c + 1 < open.Length && open[c + 1] == open[c])
                    continue;
                Give(sheet, new RangeRef(range.Row + start, range.Column + from, range.Row + r - 1, range.Column + c), open[c], parts);
                from = c + 1;
            }
            (open, start) = (next, r);
        }
    }

    Look[] Row(int r)
    {
        var looks = new Look[columns.Length];
        for (var c = 0; c < looks.Length; c++)
            looks[c] = Of(r, c);
        return looks;
    }

    static void Give(Worksheet sheet, RangeRef cells, Look look, FormatParts parts)
    {
        var styles = sheet.Workbook.Styles;
        var change = Change(sheet, parts, look, isNone: false);
        var amounts = look.IsAmount && (parts & FormatParts.Number) != 0;
        var border = (parts & FormatParts.Border) != 0 && (look.Left != default || look.Right != default || look.Top != default || look.Bottom != default)
            ? new CellBorder { Left = look.Left, Right = look.Right, Top = look.Top, Bottom = look.Bottom } : null;
        sheet.Restyle(cells, index =>
        {
            var changed = styles.EnsureChanged(index, change);
            if (border != null)
                changed = styles.EnsureBorders(changed, border);
            // Numbers with a format of their own keep it.
            return amounts && styles.CellFormat(changed).NumberFormatId == 0 ? styles.EnsureCellFormat(changed, 44) : changed;
        });
    }

    /// <summary>The next smaller of the sizes a list of them has; the smallest have none.</summary>
    static double Smaller(double size)
    {
        ReadOnlySpan<double> sizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
        for (var i = sizes.Length - 1; i >= 0; i--)
        {
            if (sizes[i] < size)
                return sizes[i];
        }
        return size;
    }

    static FormatChange Change(Worksheet sheet, FormatParts parts, Look look, bool isNone)
    {
        var usual = sheet.Workbook.Styles.DefaultFont;
        var change = new FormatChange();
        if ((parts & FormatParts.Font) != 0)
        {
            var letters = look.Letters;
            change = change with
            {
                FontName = usual.Scheme == FontScheme.None ? usual.Name : null, FontScheme = usual.Scheme == FontScheme.None ? null : usual.Scheme, FontSize = letters.Small ? Smaller(usual.Size) : usual.Size,
                Bold = letters.Bold, Italic = letters.Italic, Underline = letters.Underline, Strike = false, VerticalAlign = FontVerticalAlign.Baseline,
                FontColor = letters.Color == 0 ? usual.Color ?? StyleColor.Automatic : StyleColor.FromPalette(letters.Color + 7),
            };
        }
        if ((parts & FormatParts.Fill) != 0)
            change = change with { Fill = Fill(look.Ground) };
        if ((parts & FormatParts.Alignment) != 0)
            change = isNone ? change with { Horizontal = HorizontalAlignment.General, Vertical = VerticalAlignment.Bottom, WrapText = false, ShrinkToFit = false, Indent = 0, TextRotation = 0 } : change with { Horizontal = look.Horizontal };
        return isNone && (parts & FormatParts.Number) != 0 ? change with { NumberFormat = "General" } : change;
    }
}
