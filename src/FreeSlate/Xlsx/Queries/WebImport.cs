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
    /// <exception cref="InvalidOperationException">The page holds nothing, or none of the tables asked for.</exception>
    public static WebImport Read(byte[] bytes, WebSettings settings, CancellationToken cancel)
    {
        var page = PageLayout.Of(PageReader.Read(PageReader.Decode(bytes), cancel), settings, cancel);
        if (page.Rows == 0)
            throw new InvalidOperationException(settings.TablesOnly && settings.Tables.Count > 0 ? $"The page has no table {string.Join(", ", settings.Tables)}." : "The page holds nothing a sheet could show.");
        return new WebImport(page, settings);
    }

    // ---------------------------------------------------------------- addresses

    /// <summary>
    /// The parameters of an address, or of what is sent to it, where they stand: ["name"] or ["name","What to ask"], as Excel
    /// writes them into the addresses of web queries.
    /// </summary>
    public static IEnumerable<(int Start, int End, string Name)> Parameters(string address)
    {
        for (var at = 0; address.IndexOf("[\"", at, StringComparison.Ordinal) is >= 0 and var open;)
        {
            var close = address.IndexOf("\"]", open + 2, StringComparison.Ordinal);
            if (close < 0)
                yield break;
            var said = address[(open + 2)..close];
            var end = said.IndexOf('"');
            yield return (open, close + 2, end < 0 ? said : said[..end]);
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
            var text = line.Text;
            if (string.IsNullOrWhiteSpace(text) && line.Box?.Said == null)
                continue;
            Enter(sheet, r, c, text.Length > Operators.LongestText ? text[..Operators.LongestText] : text, line.Box);
            written.Add(line);
        }
        if (Formatted)
        {
            Paint(sheet, row, column, rows);
            foreach (var line in written)
            {
                var (r, c) = (row + line.Row, column + line.Column);
                if (line.Runs.Count > 1 && sheet[r, c].IsText && !sheet.HasFormula(r, c))
                    sheet.SetTextRuns(r, c, [.. line.Runs.Select(run => new RichTextRun(run.Text.ToString().Replace('\u00A0', ' '), Font(run.Look)))]);
                else
                    Change(sheet, r, c, FontOf(line.Runs.Count > 0 ? line.Runs[0].Look : line.Look));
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
        foreach (var line in written)
        {
            var (r, c, look) = (row + line.Row, column + line.Column, line.Look);
            if (line.Box != null || look.Placed)
                Change(sheet, r, c, PlaceOf(look, line.Box != null));
        }
        RangeEditor.AddMerges(sheet, [.. page.Boxes.Where(b => b is { Joined: true, Look: not null } && (b.Rows > 1 || b.Columns > 1) && b.Row < rows && column + b.Column < Grid.Columns - 1)
            .Select(b => new RangeRef(row + b.Row, column + b.Column, row + Math.Min(b.Row + b.Rows, rows) - 1, Math.Min(column + b.Column + b.Columns, Grid.Columns) - 1)).Where(r => !r.IsSingleCell)]);
        sheet.PutLinks([.. written.Where(l => l.Links == 1).Select(l => (row + l.Row, column + l.Column, page.Target(l.Link!))).Where(l => l.Item3 != null).Select(l => (l.Item1, l.Item2, l.Item3!))]);
    }

    /// <summary>
    /// Makes the columns as wide as the cells of tables need, prepared text, cells over several columns and all text outside
    /// of tables excepted. One that needed more than the width of the sheet's other columns gets that (all measured: 40
    /// letters in a column 50 wide make it 10.71).
    /// </summary>
    public override void Fit(Worksheet sheet, RangeRef range)
    {
        foreach (var (column, pixels) in needed)
        {
            if (pixels > 0 && column >= range.Column && column <= range.LastColumn)
                sheet.FitColumn(column, pixels);
        }
    }

    void Enter(Worksheet sheet, int row, int column, string text, PageBox? box)
    {
        var book = sheet.Workbook;
        var number = formats == WebFormats.All ? box?.Frame.Number : null;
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

    static FormatChange PlaceOf(PageLook look, bool cell) => new()
    {
        Horizontal = look.Horizontal, Vertical = look.Vertical, WrapText = cell && !look.OneLine, Indent = look.Horizontal is HorizontalAlignment.Left or HorizontalAlignment.Right ? look.Indent : 0,
    };

    static void Change(Worksheet sheet, int row, int column, FormatChange change)
    {
        ref var cell = ref sheet.Formatted(row, column);
        cell.Style = sheet.Workbook.Styles.EnsureChanged(cell.Style, change);
    }

    /// <summary>How many cells of a page get formats: more would be a page made to do harm.</summary>
    const long MostPainted = 5_000_000;

    /// <summary>Gives the cells of tables their colors, lines and places: those of a table around others first, so that these keep their own.</summary>
    void Paint(Worksheet sheet, int row, int column, int rows)
    {
        var (styles, all) = (sheet.Workbook.Styles, formats == WebFormats.All);
        if (page.Boxes.Sum(b => b.Holds ? 2L * (b.Rows + b.Columns) : (long)b.Rows * b.Columns) > MostPainted)
            throw new InvalidOperationException("The tables of the page take more cells than can be given formats.");
        var made = new Dictionary<(int Style, PageLook? Look, PageFrame Frame), int>();
        foreach (var box in page.Boxes)
        {
            var (frame, last, end) = (box.Frame, box.Row + box.Rows - 1, box.Column + box.Columns - 1);
            for (var r = box.Row; r <= Math.Min(last, rows - 1); r++)
            {
                for (var c = box.Column; c <= end && column + c < Grid.Columns; c++)
                {
                    // Of a cell with a table in it only the color and the lines around it are seen.
                    var inside = r > box.Row && r < last && c > box.Column && c < end;
                    if (box.Holds && inside && frame.Fill == null)
                    {
                        c = end - 1;
                        continue;
                    }
                    var own = all ? frame with
                    {
                        Left = c == box.Column ? frame.Left : null, Top = r == box.Row ? frame.Top : null, Right = c == end ? frame.Right : null, Bottom = r == last ? frame.Bottom : null,
                    } : new PageFrame { Fill = frame.Fill };
                    var look = box.Holds ? null : box.Look;
                    if (look == null && own == default)
                        continue;
                    ref var cell = ref sheet.Formatted(row + r, column + c);
                    if (!made.TryGetValue((cell.Style, look, own), out var style))
                        made[(cell.Style, look, own)] = style = Styled(cell.Style, look, own);
                    cell.Style = style;
                }
            }
        }

        int Styled(int style, PageLook? look, PageFrame own)
        {
            var change = look is { } said ? FontOf(said) : new FormatChange();
            // The places come once the widths are known (see Write), those of cells without a text now.
            if (all && look is { } placed)
            {
                var place = PlaceOf(placed, true);
                change = change with { Horizontal = place.Horizontal, Vertical = place.Vertical, Indent = place.Indent, NumberFormat = own.Number };
            }
            if (own.Fill is { } fill)
                change = change with { Fill = CellFill.Solid(StyleColor.FromRgb(fill)) };
            if (own.Left != null || own.Top != null || own.Right != null || own.Bottom != null)
            {
                var border = styles.CellFormat(style).Border;
                BorderEdge Edge(PageEdge? edge, BorderEdge had) => edge is { } line ? line.Style == BorderStyle.None ? default : new BorderEdge(line.Style, StyleColor.FromRgb(line.Color)) : had;
                change = change with { Border = border with { Left = Edge(own.Left, border.Left), Top = Edge(own.Top, border.Top), Right = Edge(own.Right, border.Right), Bottom = Edge(own.Bottom, border.Bottom) } };
            }
            return styles.EnsureChanged(style, change);
        }
    }
}
