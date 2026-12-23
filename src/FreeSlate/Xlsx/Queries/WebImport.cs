using System.Globalization;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formats;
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
                Enter(sheet, r, c, text.Length > Operators.LongestText ? text[..Operators.LongestText] : text, line.Box);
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
        foreach (var line in written.Where(l => !l.Prepared && l.Box is { Columns: 1 } or { Joined: false }))
        {
            var (r, c) = (row + line.Row, column + line.Column);
            needed[c] = Math.Max(needed.GetValueOrDefault(c), fitting.Columns(c, c, r, r)[0]);
        }
        if (formats != WebFormats.All)
            return;
        Paint(sheet, row, column, rows, wrap: true);
        foreach (var (at, look) in written.Where(l => l.Box == null && l.Look.Placed).Select(l => (l.Row, l.Look)).Concat(page.Gaps.Where(g => g.Row < rows)))
            Change(sheet, row + at, column, PlaceOf(look));
        // A cell with a line at most is one; of one with more each row is (measured).
        RangeEditor.AddMerges(sheet, [.. page.Boxes.Where(b => (b.Rows > 1 || b.Columns > 1) && b.Row < rows && column + b.Column < Grid.Columns - 1)
            .SelectMany(b => (b.Joined ? [(b.Row, Rows: Math.Min(b.Rows, rows - b.Row))] : b.Columns == 1 ? [] : Enumerable.Range(b.Row, Math.Min(b.Rows, rows - b.Row)).Select(r => (Row: r, Rows: 1)))
                .Where(part => b.Look(part.Row - b.Row).Look != null)
                .Select(part => new RangeRef(row + part.Row, column + b.Column, row + part.Row + part.Rows - 1, Math.Min(column + b.Column + b.Columns, Grid.Columns) - 1))).Where(r => !r.IsSingleCell)]);
        sheet.PutLinks([.. written.Where(l => l.Links == 1 && !string.IsNullOrWhiteSpace(l.Text)).Select(l => (row + l.Row, column + l.Column, page.Target(l.Link!))).Where(l => l.Item3 != null).Select(l => (l.Item1, l.Item2, l.Item3!))]);
    }

    /// <summary>
    /// Makes the columns as wide as the cells of tables need, prepared text, cells over several columns and all text outside
    /// of tables excepted (measured).
    /// </summary>
    public override void Fit(Worksheet sheet, RangeRef range)
    {
        foreach (var (column, pixels) in needed)
        {
            if (pixels > 0 && column >= range.Column && column <= range.LastColumn)
                sheet.FitFilled(column, pixels);
        }
    }

    void Enter(Worksheet sheet, int row, int column, string text, PageBox? box)
    {
        var book = sheet.Workbook;
        var number = Formatted ? box?.Frame.Number : null;
        try
        {
            switch (box?.Said)
            {
                case ("fmla", { Length: > 1 } formula) when formula[0] == '=':
                    sheet.SetFormula(row, column, formula);
                    return;
                case ("num", { Length: > 0 } said) when double.TryParse(said, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value):
                    sheet.SetValue(row, column, CellValue.From(value));
                    return;
                case ("str", var said):
                    sheet.SetValue(row, column, CellValue.From(said.Length > 0 ? said : text));
                    return;
            }
        }
        catch (FormatException)
        {
            // A formula of a page is no better than its text where it cannot be read.
        }
        if (string.IsNullOrWhiteSpace(text))
            return;
        // The year only stands in for one the text does not name: what the text is does not depend on it but for the 29th of February.
        var word = book.Culture.ReadEntry(text, book.Date1904, 2000, true, out var shape).IsText;
        var dated = shape is EntryShape.Date or EntryShape.DayMonth or EntryShape.MonthYear or EntryShape.DayMonthYear or EntryShape.DateTime;
        if (number == "@" || word && text[0] is '+' or '-' or '@' || datesAsText && !word && dated)
        {
            sheet.SetValue(row, column, CellValue.From(text));
            return;
        }
        TextSplitter.Enter(sheet, row, column, text, TextColumnKind.General, Typed);
    }

    static readonly TextToColumnsOptions Typed = new() { TrailingMinus = false };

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
                    } : new PageFrame { Fill = frame.Fill, Number = frame.Number };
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
