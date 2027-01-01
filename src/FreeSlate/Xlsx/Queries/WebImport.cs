using System.Globalization;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// The cells of a web page, or of its tables, as a connection's settings say. The page is laid out over cells
/// (<see cref="PageLayout"/>); a text is taken as one typed by the user of the workbook's language, but one that begins with a
/// sign and is no number stays a text (measured: +x, -x, @x), while =x is a formula.
/// </summary>
sealed class WebImport : RangeSource
{
    readonly PageLayout page;
    readonly WebFormats formats;
    readonly bool datesAsText;

    /// <summary>The pixels each column needs for the cells of tables that are written.</summary>
    readonly Dictionary<int, int> needed = [];

    /// <summary>The cells that are written merged, with the pixels the text of each needs on one line, and whether it may take several.</summary>
    readonly List<(RangeRef Cells, int Pixels, bool Wraps)> merged = [];

    WebImport(PageLayout page, WebSettings settings) => (this.page, formats, datesAsText) = (page, settings.Formats, settings.DatesAsText);

    public override int Columns => page.Columns;

    public override int Rows => page.Rows;

    public override bool Formatted => formats != WebFormats.None;

    /// <summary>Lays out a page.</summary>
    /// <param name="normal">The size of the font of the workbook's cells.</param>
    /// <exception cref="InvalidOperationException">The page holds nothing, or none of the tables asked for.</exception>
    public static WebImport Read(byte[] bytes, WebSettings settings, double normal, CancellationToken cancel)
    {
        var read = PageReader.Read(PageReader.Decode(bytes, out var fonts), cancel);
        var page = PageLayout.Of(read, new PageStyles(read, fonts, normal), settings, cancel);
        if (page.Rows == 0)
            throw new InvalidOperationException(settings.TablesOnly && settings.Tables.Count > 0 ? $"The page has no table {string.Join(", ", settings.Tables)}." : "The page holds nothing a sheet could show.");
        return new WebImport(page, settings);
    }

    // ---------------------------------------------------------------- addresses

    /// <summary>
    /// The parameters of an address, or of what is sent to it, where they stand: ["name"] or ["name","What to ask"], as Excel
    /// writes them into the addresses of web queries.
    /// </summary>
    public static IEnumerable<(int Start, int End, string Name, string? Prompt)> Parameters(string address)
    {
        for (var at = 0; address.IndexOf("[\"", at, StringComparison.Ordinal) is >= 0 and var open;)
        {
            var close = address.IndexOf("\"]", open + 2, StringComparison.Ordinal);
            if (close < 0)
                yield break;
            var said = address[(open + 2)..close].Split('"');
            yield return (open, close + 2, said[0], said.Length > 2 && said[2].Length > 0 ? said[2] : null);
            at = close + 2;
        }
    }

    // ---------------------------------------------------------------- cells

    public override void Write(Worksheet sheet, int row, int column, int rows)
    {
        needed.Clear();
        merged.Clear();
        var styles = sheet.Workbook.Styles;
        var fonts = new Dictionary<PageLook, CellFont>();
        CellFont Font(PageLook look) => fonts.TryGetValue(look, out var font) ? font : fonts[look] = styles.CellFormat(styles.EnsureChanged(0, FontOf(look))).Font;
        var written = new List<PageLine>();
        foreach (var line in page.Lines)
        {
            var (r, c) = (row + line.Row, column + line.Column);
            if (line.Row >= rows || c >= Grid.Columns)
                continue;
            // A line of blanks leaves its cell empty, but the cell has its font.
            var text = line.Text;
            if (!string.IsNullOrWhiteSpace(text) || line.Box?.Said != null)
                Enter(sheet, r, c, text.Length > Operators.LongestText ? text[..Operators.LongestText] : text, line.Box, row, column);
            written.Add(line);
        }
        if (Formatted)
        {
            Paint(sheet, row, column, rows, wrap: false);
            foreach (var line in written)
            {
                var (r, c) = (row + line.Row, column + line.Column);
                if (line.Runs.Count > 1 && sheet[r, c].IsText && !sheet.HasFormula(r, c))
                    sheet.SetTextRuns(r, c, [.. line.Runs.Select(run => new RichTextRun(run.Text.ToString().Replace('\u00A0', ' '), Font(run.Look)))]);
                else if (line.Box == null)
                    Change(sheet, r, c, FontOf(line.Look));
            }
        }
        // The widths go by the texts before they are told to wrap.
        var fitting = new Fitting(sheet, sheet.Zoom);
        int Pixels(int r, int c) => fitting.Columns(c, c, r, r)[0];
        foreach (var line in written.Where(l => !l.Prepared && l.Box != null && (l.Box.Columns == 1 || formats != WebFormats.All)))
        {
            var (r, c) = (row + line.Row, column + line.Column);
            needed[c] = Math.Max(needed.GetValueOrDefault(c), Pixels(r, c));
        }
        if (formats != WebFormats.All)
            return;
        // A cell with a line at most is one; of one with more each row is (measured).
        foreach (var box in page.Boxes.Where(b => (b.Rows > 1 || b.Columns > 1) && b.Row < rows && column + b.Column < Grid.Columns - 1))
        {
            var last = Math.Min(column + box.Column + box.Columns, Grid.Columns) - 1;
            for (var r = box.Row; r < Math.Min(box.Row + box.Rows, rows); r += box.Joined ? box.Rows : 1)
            {
                var cells = new RangeRef(row + r, column + box.Column, row + (box.Joined ? Math.Min(r + box.Rows, rows) - 1 : r), last);
                if (!cells.IsSingleCell && box.Look(r - box.Row).Look is { } look)
                    merged.Add((cells, box.Columns > 1 ? Pixels(cells.Row, cells.Column) : 0, !look.OneLine));
            }
        }
        Paint(sheet, row, column, rows, wrap: true);
        foreach (var (at, look) in written.Where(l => l.Box == null && l.Look.Placed).Select(l => (l.Row, l.Look)).Concat(page.Gaps.Where(g => g.Row < rows)))
            Change(sheet, row + at, column, PlaceOf(look));
        RangeEditor.AddMerges(sheet, [.. merged.Select(m => m.Cells)]);
        sheet.MarkupChanged();
        sheet.PutLinks([.. written.Where(l => l.Links == 1 && !string.IsNullOrWhiteSpace(l.Text)).Select(l => (row + l.Row, column + l.Column, page.Target(l.Link!))).Where(l => l.Item3 != null).Select(l => (l.Item1, l.Item2, l.Item3!))]);
    }

    /// <summary>
    /// Makes the columns as wide as the cells of tables need, prepared text and all text outside of tables excepted; and then
    /// those under cells merged over several, one after the other from the top (measured).
    /// </summary>
    public override void Fit(Worksheet sheet, RangeRef range)
    {
        foreach (var (column, pixels) in needed)
        {
            if (pixels > 0 && column >= range.Column && column <= range.LastColumn)
                sheet.FitFilled(column, pixels);
        }
        // Without the pixel of its grid line.
        foreach (var (cells, pixels, _) in merged.OrderBy(m => m.Cells.Row).ThenBy(m => m.Cells.Column))
            sheet.WidenMerged(cells, pixels - 1);
    }

    public override bool FitsRows => false;

    /// <summary>
    /// Makes rows as high as the text of merged cells needs, which rows are not by themselves: the first of its rows takes what
    /// the others lack (measured: 6 lines over 2 rows make the first 5 lines high, one line makes a single row as high as it is
    /// anyway, and a row that is higher stays).
    /// </summary>
    public override void Finish(Worksheet sheet)
    {
        if (!merged.Exists(m => m.Wraps))
            return;
        var fitting = new Fitting(sheet);
        int Height(int row) => sheet.Cells.Row(row) is { } line && !double.IsNaN(line.Height) ? line.Pixels : fitting.Apart(row);
        foreach (var (cells, _, wraps) in merged)
        {
            if (!wraps || fitting.Lines(cells.Row, cells.Column, Enumerable.Range(cells.Column, cells.Columns).Sum(sheet.OwnPixels)) is not (> 0 and var lines))
                continue;
            var first = lines - Enumerable.Range(cells.Row + 1, cells.Rows - 1).Sum(Height);
            if (first > 0 && first >= Height(cells.Row))
                sheet.SetRowHeight(cells.Row, cells.Row, Math.Min(first * 0.75, 409.5));
        }
    }

    /// <param name="top">The row of the sheet the page begins in, and the column: the cells formulas name are counted from there.</param>
    void Enter(Worksheet sheet, int row, int column, string text, PageBox? box, int top, int left)
    {
        var book = sheet.Workbook;
        var format = Formatted ? box?.Frame.Number : null;
        if (box?.Said is { } said)
        {
            // Numbers are in English notation, those of the text too (measured with a German Excel: 8000,5 is 80005, 7.25 a
            // number and no date).
            var value = said.Text is { } told ? CellValue.From(told.Length > 0 ? told : text)
                : said.Number is { } of && double.TryParse(of.Length > 0 ? of : text, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number)
                    ? CellValue.From(number) : (CellValue?)null;
            if (said.Formula is { Length: > 1 } formula && formula[0] == '=')
            {
                try
                {
                    // The page is written as if it began in A1 (measured: =B3 in a page that stands in B3 is =C5), and tells what
                    // comes of its formulas: the widths go by that.
                    sheet.SetFormula(row, column, FormulaWriter.Write(FormulaParser.Parse(formula[1..], 0, 0), top, left));
                    sheet.Formatted(row, column).SetValue(value ?? book.Culture.ReadEntry(text, book.Date1904, 2000, true, out _, file: true));
                    return;
                }
                catch (FormatException)
                {
                    // One that cannot be read is no better than its text.
                }
            }
            if (value is { } known)
            {
                sheet.SetValue(row, column, known);
                return;
            }
        }
        if (string.IsNullOrWhiteSpace(text))
            return;
        // The year only stands in for one the text does not name: what the text is does not depend on it but for the 29th of February.
        var word = book.Culture.ReadEntry(text, book.Date1904, 2000, true, out var shape).IsText;
        var dated = shape is EntryShape.Date or EntryShape.DayMonth or EntryShape.MonthYear or EntryShape.DayMonthYear or EntryShape.DateTime
            or EntryShape.SignedDate or EntryShape.SignedMonth or EntryShape.SignedDay or EntryShape.EraDate or EntryShape.EraSigned;
        if (format == "@" || word && text[0] is '+' or '-' or '@' || datesAsText && !word && dated)
        {
            sheet.SetValue(row, column, CellValue.From(text));
            return;
        }
        TextSplitter.Enter(sheet, row, column, text, TextColumnKind.General, Typed);
    }

    static readonly TextToColumnsOptions Typed = new() { TrailingMinus = false, Read = true };

    // ---------------------------------------------------------------- formats

    static FormatChange FontOf(PageLook look) => new()
    {
        FontSize = look.Size, FontName = look.Font, Bold = look.Bold, Italic = look.Italic, Strike = look.Strike, Underline = look.Underline ? UnderlineStyle.Single : UnderlineStyle.None,
        VerticalAlign = look.Raised, FontColor = look.Color is { } color ? StyleColor.FromRgb(color) : null,
    };

    static FormatChange PlaceOf(PageLook look) => new()
    {
        Horizontal = look.Horizontal, Vertical = look.Vertical, TextRotation = look.Rotation, Indent = look.Horizontal is HorizontalAlignment.Left or HorizontalAlignment.Right ? look.Indent : 0,
    };

    static void Change(Worksheet sheet, int row, int column, FormatChange change)
    {
        ref var cell = ref sheet.Formatted(row, column);
        cell.Style = sheet.Workbook.Styles.EnsureChanged(cell.Style, change);
    }

    /// <summary>How many cells of a page get formats: more would be a page made to do harm.</summary>
    const long MostPainted = 5_000_000;

    /// <summary>
    /// Gives the cells of tables their fonts, places, colors and lines, those of a table around others first, so that these
    /// keep their own; or tells those whose text may take several lines to wrap it, once the widths of the columns are known.
    /// </summary>
    void Paint(Worksheet sheet, int row, int column, int rows, bool wrap)
    {
        var (styles, all) = (sheet.Workbook.Styles, formats == WebFormats.All);
        if (page.Boxes.Sum(b => (long)b.Rows * b.Columns) > MostPainted)
            throw new InvalidOperationException("The tables of the page take more cells than can be given formats.");
        var made = new Dictionary<(int Style, PageRow Look, PageFrame Frame), int>();
        foreach (var box in page.Boxes)
        {
            var (frame, last, end) = (box.Frame, box.Row + box.Rows - 1, box.Column + box.Columns - 1);
            for (var r = box.Row; r <= Math.Min(last, rows - 1); r++)
            {
                var looks = box.Look(r - box.Row);
                if (wrap && looks.Look is not { OneLine: false })
                    continue;
                for (var c = box.Column; c <= end && column + c < Grid.Columns; c++)
                {
                    // Cells made one look alike; where they are not made one only the first has the font, and a title is one cell.
                    var look = box.Joined && (r > box.Row || c > box.Column) && (!all || box.Caption) ? default : looks;
                    var own = wrap ? default : all ? frame with
                    {
                        Fill = box.Caption && c > box.Column ? null : frame.Fill,
                        Left = c == box.Column ? frame.Left : null, Top = r == box.Row ? frame.Top : null, Right = c == end ? frame.Right : null, Bottom = r == last ? frame.Bottom : null,
                    } : new PageFrame { Fill = c > box.Column || box.Joined && r > box.Row ? null : frame.Fill, Number = frame.Number };
                    if (look.Look == null && own with { Number = null } == default)
                        continue;
                    ref var cell = ref sheet.Formatted(row + r, column + c);
                    if (!made.TryGetValue((cell.Style, look, own), out var style))
                        made[(cell.Style, look, own)] = style = wrap ? styles.EnsureChanged(cell.Style, new FormatChange { WrapText = true }) : Styled(cell.Style, look, own);
                    cell.Style = style;
                }
            }
        }

        int Styled(int style, PageRow look, PageFrame own)
        {
            var change = look is { Look: { } font, Font: true } ? FontOf(font) : new FormatChange();
            if (look.Look is { } placed)
            {
                var place = all ? PlaceOf(placed) : change;
                change = change with { Horizontal = place.Horizontal, Vertical = place.Vertical, Indent = place.Indent, TextRotation = place.TextRotation, NumberFormat = own.Number };
            }
            if (own.Fill is { } fill)
                change = change with { Fill = CellFill.Solid(StyleColor.FromRgb(fill)) };
            if (own.Left != null || own.Top != null || own.Right != null || own.Bottom != null)
            {
                // The lines of a cell go before those of a table in it, where these stand at its edges (measured).
                var border = styles.CellFormat(style).Border;
                BorderEdge Edge(PageEdge? edge, BorderEdge had) => had.Style == BorderStyle.None && edge is { Style: not BorderStyle.None } line ? new BorderEdge(line.Style, StyleColor.FromRgb(line.Color)) : had;
                change = change with { Border = border with { Left = Edge(own.Left, border.Left), Top = Edge(own.Top, border.Top), Right = Edge(own.Right, border.Right), Bottom = Edge(own.Bottom, border.Bottom) } };
            }
            return styles.EnsureChanged(style, change);
        }
    }
}
