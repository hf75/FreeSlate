using System.Globalization;
using System.Runtime.CompilerServices;
using System.Xml;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Formats;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Rich;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>A run of columns as the sheet describes them: the width in widths of a digit of the default font, the format of the columns' empty cells.</summary>
    readonly record struct ColumnRun(int First, int Last, double Width, bool HasWidth, int Style, bool Hidden);

    List<ColumnRun>? columns;
    bool columnsAscend;
    SheetConditions? conditions;
    (int Revision, int Styles) conditionsAt;
    double defaultWidth = double.NaN;
    int? baseWidth;
    int zoom = 100;
    bool showZeros = true;
    List<RangeRef>? merged;

    /// <summary>Reads what the sheet says about its columns and merged cells from the markup kept beside the cells.</summary>
    void LoadColumns()
    {
        if (columns != null)
            return;
        Load();
        (defaultWidth, baseWidth, zoom, showZeros) = (double.NaN, null, 100, true);
        var runs = new List<ColumnRun>();
        var ranges = new List<RangeRef>();
        var viewed = false;
        foreach (var section in Sections)
        {
            if (section.Markup == null || section.Name is not ("cols" or "sheetFormatPr" or "mergeCells" or "sheetViews"))
                continue;
            try
            {
                using var reader = XmlReader.Create(new StringReader(section.Markup), XmlOut.Fragment);
                while (reader.Read())
                {
                    if (reader.NodeType != XmlNodeType.Element)
                        continue;
                    switch (reader.LocalName)
                    {
                        case "sheetFormatPr":
                            if (Number(reader.GetAttribute("defaultColWidth")) is { } width)
                                defaultWidth = width;
                            // A sheet that says something about its format has columns of eight digits unless it says how many.
                            baseWidth = (int)(Number(reader.GetAttribute("baseColWidth")) ?? 8);
                            break;
                        case "sheetView" when !viewed:
                            // The first view is the one the sheet shows.
                            viewed = true;
                            if (Number(reader.GetAttribute("zoomScale")) is { } scale and >= 10 and <= 400)
                                zoom = (int)scale;
                            showZeros = reader.GetAttribute("showZeros") is not ("0" or "false");
                            break;
                        case "col":
                            var first = (int)(Number(reader.GetAttribute("min")) ?? 1) - 1;
                            var last = (int)(Number(reader.GetAttribute("max")) ?? first + 1) - 1;
                            var own = Number(reader.GetAttribute("width"));
                            runs.Add(new ColumnRun(first, last, own ?? 0, own != null, (int)(Number(reader.GetAttribute("style")) ?? 0),
                                reader.GetAttribute("hidden") is "1" or "true" or "on"));
                            break;
                        case "mergeCell":
                            if (reader.GetAttribute("ref") is { } range && RangeRef.TryParse(range, out var cells))
                                ranges.Add(cells);
                            break;
                    }
                }
            }
            catch (XmlException)
            {
            }
        }
        // Runs that follow one another from left to right, as Excel writes them, are found by halving.
        columnsAscend = true;
        for (var i = 1; i < runs.Count; i++)
            columnsAscend &= runs[i].First > runs[i - 1].Last;
        merged = ranges;
        columns = runs;

        static double? Number(string? text) => double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : null;
    }

    /// <summary>The run a column belongs to; null for a column the sheet says nothing about.</summary>
    ColumnRun? Column(int column)
    {
        LoadColumns();
        var runs = columns!;
        if (!columnsAscend)
        {
            // Of runs that overlap the first one counts.
            foreach (var run in runs)
            {
                if (column >= run.First && column <= run.Last)
                    return run;
            }
            return null;
        }
        var (low, high) = (0, runs.Count - 1);
        while (low <= high)
        {
            var middle = (low + high) / 2;
            var run = runs[middle];
            if (column < run.First)
                high = middle - 1;
            else if (column > run.Last)
                low = middle + 1;
            else
                return run;
        }
        return null;
    }

    /// <summary>
    /// The index of the format a cell is shown with among the workbook's cell formats: the cell's own, or for a cell
    /// the sheet does not have its row's, else its column's, else 0, the default format.
    /// </summary>
    internal int FormatIndex(int row, int column)
    {
        Load();
        ref readonly var cell = ref Cells.Find(row, column);
        return Unsafe.IsNullRef(in cell) ? InheritedFormat(row, column) : cell.Style;
    }

    /// <summary>The format of a cell the sheet does not have: its row's where the row has one of its own, else its column's, else the default.</summary>
    int InheritedFormat(int row, int column)
    {
        if (Cells.Row(row) is { } line && (line.Flags & RowFlags.CustomFormat) != 0)
            return line.Style;
        return Column(column)?.Style ?? 0;
    }

    /// <summary>The formats of cells the sheet does not have in rows without a format of their own: runs of columns from the first to the last.</summary>
    internal List<(int First, int Last, int Style)> ColumnFormats()
    {
        LoadColumns();
        var formats = new List<(int, int, int)>();
        var next = 0;
        foreach (var run in columns!.OrderBy(c => c.First))
        {
            if (run.Last < next)
                continue;
            if (run.First > next)
                formats.Add((next, run.First - 1, 0));
            formats.Add((Math.Max(next, run.First), run.Last, run.Style));
            next = run.Last + 1;
        }
        if (next < Grid.Columns)
            formats.Add((next, Grid.Columns - 1, 0));
        return formats;
    }

    /// <summary>
    /// The cell at a place, to write to. One the sheet did not have begins with the format of its row, else of its
    /// column, as a cell of Excel does that gets its first content: a date typed into a column of dates is a date.
    /// </summary>
    internal ref Cell Formatted(int row, int column)
    {
        ref var existing = ref Cells.Edit(row, column);
        if (!Unsafe.IsNullRef(in existing))
            return ref existing;
        var format = InheritedFormat(row, column);
        ref var cell = ref Cells.Ensure(row, column);
        cell.Style = format;
        return ref cell;
    }

    /// <summary>
    /// The format a cell is shown with: its number format, font, fill, borders, alignment and protection. A cell without
    /// a format of its own has its row's, else its column's, else the workbook's default format.
    /// </summary>
    public CellFormat Style(int row, int column)
    {
        Check(row, column);
        return Workbook.Styles.CellFormat(FormatIndex(row, column));
    }

    /// <summary>
    /// The format a cell is shown with: its own (<see cref="Style(int, int)"/>), under it what the style of its table or
    /// pivot table makes of it, and over both what the conditional formats do. Data bars and icon sets are not told.
    /// </summary>
    public CellFormat DisplayFormat(int row, int column)
    {
        var format = StyledTables.Apply(row, column, Style(row, column));
        if (Conditions.IsEmpty)
            return format;
        // Merged cells show what the first of them does (measured, tests/corpus/xlsx/questions/conditions).
        var place = MergedRange(row, column)?.First ?? new CellRef(row, column);
        return Conditions.Apply(place.Row, place.Column, format, out _, out _);
    }

    public CellFormat DisplayFormat(string cell)
    {
        var place = CellRef.Parse(cell);
        return DisplayFormat(place.Row, place.Column);
    }

    SheetTables? styled;

    /// <summary>The tables of the sheet whose styles format its cells.</summary>
    internal SheetTables StyledTables => styled is { IsCurrent: true } known ? known : styled = SheetTables.Read(this);

    /// <summary>The format of a cell by the cell's name, "B3".</summary>
    public CellFormat Style(string cell)
    {
        var place = CellRef.Parse(cell);
        return Style(place.Row, place.Column);
    }

    /// <summary>
    /// Gives a cell a number format by its code in the notation of files ("0.00", "#,##0", "yyyy-mm-dd"): the cell
    /// keeps everything else of its format. A code that is one of Excel's built-in formats becomes that format, which a
    /// user's Excel shows in the way of its country, as it does when it is given the code.
    /// </summary>
    /// <exception cref="FormatException">The code is none Excel takes.</exception>
    public void SetNumberFormat(int row, int column, string code)
    {
        PutNumberFormat(row, column, code);
        Widen(new RangeRef(row, column, row, column));
    }

    /// <summary>Gives a cell a number format and leaves its column as wide as it is.</summary>
    internal void PutNumberFormat(int row, int column, string code)
    {
        ArgumentNullException.ThrowIfNull(code);
        Check(row, column);
        if (!NumberFormat.TryParse(code, out _))
            throw new FormatException($"'{code}' is no number format.");
        var index = FormatIndex(row, column);
        var styles = Workbook.Styles;
        var format = styles.EnsureCellFormat(index, styles.EnsureNumberFormat(code));
        Touch();
        ref var cell = ref Cells.Ensure(row, column);
        cell.Style = format;
        Refit(row, row);
    }

    public void SetNumberFormat(string cell, string code)
    {
        var place = CellRef.Parse(cell);
        SetNumberFormat(place.Row, place.Column, code);
    }

    /// <summary>
    /// The width of a column in pixels at 96 pixels per inch. The sheet gives widths in widths of a digit of the
    /// workbook's default font; a hidden column has none.
    /// </summary>
    internal int ColumnPixels(int column) => Column(column) is { Hidden: true } ? 0 : OwnPixels(column);

    /// <summary>The pixels of a column's width, for a hidden column of the width it has when it is shown.</summary>
    internal int OwnPixels(int column)
    {
        var digit = Workbook.DefaultDigit;
        var run = Column(column);
        var width = run is { HasWidth: true } ? run.Value.Width : defaultWidth;
        if (double.IsNaN(width))
        {
            // No width anywhere: so many digits. A sheet that says nothing at all about its format has the columns of a
            // new sheet of the user's Excel.
            return BasePixels(baseWidth ?? Workbook.Culture.Words.ColumnDigits, digit);
        }
        return FilePixels(width, digit);
    }

    /// <summary>
    /// The zoom the sheet is shown at, in percent, as the file has it for the sheet's view; 100 where it says nothing.
    /// What a narrow cell shows depends on it: the screen's letters do not grow evenly with the zoom.
    /// </summary>
    public int Zoom
    {
        get
        {
            LoadColumns();
            return zoom;
        }
    }

    /// <summary>
    /// Whether the sheet shows the zeros of its cells, as the file has it for the sheet's view. Where it does not, a
    /// cell whose value is zero shows nothing, unless its number format has a section of its own for zero.
    /// </summary>
    public bool ShowZeros
    {
        get
        {
            LoadColumns();
            return showZeros;
        }
    }

    /// <summary>
    /// The text a cell shows: its value through its number format, in the language of the workbook's
    /// <see cref="FreeSlate.Workbook.Culture"/> and fitted to the column as Excel fits it at the sheet's
    /// <see cref="Zoom"/>. A number in General is rounded to the digits the column has room for; a number or date too
    /// wide for its column shows # signs; a text is shown in full, it flows over the cell's edge. How much fits is
    /// measured by the workbook's <see cref="FreeSlate.Workbook.TextMeasurer"/>. In an OpenDocument file that neither
    /// Excel nor this engine wrote it is what LibreOffice shows.
    /// </summary>
    public string Text(int row, int column) => Text(row, column, Zoom);

    /// <summary>The text a cell shows at a zoom in percent (see <see cref="Text(int, int)"/>).</summary>
    public string Text(int row, int column, double zoom) => Text(row, column, zoom, ShowZeros);

    /// <param name="zeros">Whether the window the text is for shows zeros, which each window has of its own.</param>
    internal string Text(int row, int column, double zoom, bool zeros)
    {
        if (!(zoom >= 10 && zoom <= 400))
            throw new ArgumentOutOfRangeException(nameof(zoom), "A sheet is zoomed to 10 to 400 percent.");
        Load();
        ref readonly var cell = ref Cells.Find(row, column);
        if (Unsafe.IsNullRef(in cell) || cell.Kind == ValueKind.Empty)
            return "";
        return Shown(cell.Value, row, column, ShownPixels(row, column, zoom), zoom, zeros);
    }

    /// <summary>
    /// The text a value shows in a cell's format and font where the cell is so many pixels wide at a zoom: what
    /// <see cref="Text(int, int)"/> says for the cell's own value and width. The sheet's conditional formats count: a
    /// rule that holds may give the cell another number format, and a data bar or an icon set may stand alone, without
    /// the number.
    /// </summary>
    internal string Shown(in CellValue given, int row, int column, int pixels, double zoom, bool? zeros = null)
    {
        var style = Workbook.Styles.CellFormat(FormatIndex(row, column));
        if (FormatOf(given, row, column, style, zeros) is not { } format)
            return "";
        var culture = Workbook.Culture;
        var value = RichShown.Of(given, culture);
        // A text through a format without a section for texts is the text.
        if (value.Kind == ValueKind.Text && format.IsGeneral)
            return ShownText.Cut(value.Text);
        // The heads and totals of a table are bold by its style.
        var look = StyledTables.IsEmpty ? style.Font : StyledTables.ApplyFont(row, column, style).Font;
        if (Workbook.Said is { } said)
            return said.Text(this, format, value, row, column, style, look);
        var font = Workbook.TextMeasurer.Shown(look.Name, look.Size, look.Bold, look.Italic, zoom, look.Family);
        var alignment = style.Alignment;
        var indent = Indent(alignment, zoom);
        // The button before a pivot table's label takes its room from a number at the left alone; one at the right stays.
        if (alignment.Horizontal is not (HorizontalAlignment.General or HorizontalAlignment.Right or HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous)
            && StyledTables.Labels.Find(row, column) is { } label)
            indent = PivotButton.OnScreen(this, zoom).Beside((font.DigitWidth + 3) / 4).Indent(label, indent);
        var layout = new ShownText.Layout(indent, alignment.ShrinkToFit, alignment.Horizontal == HorizontalAlignment.Fill,
            alignment.Horizontal == HorizontalAlignment.Distributed);
        if (alignment.TextRotation != 0)
        {
            // A text turned upright has the row's height for its length; the row of a file that gives it no height is as
            // high as its content needs, and so is the room of a text turned by any other angle, as far as the engine knows.
            if (alignment.TextRotation is 90 or 180 && Cells.Row(row) is { } line && !double.IsNaN(line.Height))
                pixels = Zoomed((int)Math.Round(line.Height * 96 / 72, MidpointRounding.AwayFromZero), zoom);
            else
                layout = layout with { Whole = true };
        }
        return ShownText.Of(format, value, culture, Workbook.Date1904, pixels, font, constant: !HasFormula(row, column), layout);
    }

    /// <summary>The number format a cell shows a value in, the one a conditional format gives it counted; null where the cell shows no text.</summary>
    NumberFormat? FormatOf(in CellValue value, int row, int column, CellFormat style, bool? zeros = null)
    {
        if (value.Kind == ValueKind.Empty || value.Rich?.Picture != null || value.Kind == ValueKind.Logical && style.Control == CellControl.CheckBox)
            return null;
        var culture = Workbook.Culture;
        var format = style.NumberFormat(culture);
        // A number with a format of its own is shown in that where the cell has none; the text of an entity or a link as it is,
        // whatever the cell's format says of texts (measured, "x"@ and ;;;).
        if (value.Rich is { ShownFormat: { } own } && format.IsGeneral)
            format = own;
        else if (value.Kind == ValueKind.Error && value.Rich is { Kind: not RichKind.Error })
            return NumberFormat.General;
        // A value out of a cube has the format of its measure where the cell has none; that of the cell stays General.
        if (value.Rich == null && format.IsGeneral && value.Kind == ValueKind.Number)
        {
            // The value may be one the cell does not have, or of a cell the sheet does not have.
            ref readonly var cell = ref Cells.Find(row, column);
            if (!Unsafe.IsNullRef(in cell) && cell.Cube is { } cube)
                format = cube.Format.Shown(culture) ?? format;
        }
        if (value.Kind != ValueKind.Error && Conditions.ChangesTexts)
        {
            var (given, hidden) = Conditions.TextAt(row, column, value);
            if (hidden)
                return null;
            format = given ?? format;
        }
        // A sheet that hides its zeros shows nothing for one, unless the format has a section of its own for zero or
        // none of its sections takes the zero.
        if (value.Kind == ValueKind.Number && value.Number == 0 && !(zeros ?? ShowZeros) && !format.HasZeroSection && !format.Format(value, culture, Workbook.Date1904).Overflow)
            return null;
        return format;
    }

    /// <summary>The color a cell's number format gives what the cell shows ([Red] for what is negative, say); null for none.</summary>
    internal StyleColor? NamedColor(int row, int column)
    {
        ref readonly var cell = ref Cells.Find(row, column);
        if (Unsafe.IsNullRef(in cell) || FormatOf(cell.Value, row, column, Workbook.Styles.CellFormat(FormatIndex(row, column))) is not { NamesColors: true } format)
            return null;
        // A logical value has the color of the first section, though it is shown as it is (w-draft).
        var value = cell.Kind == ValueKind.Logical ? CellValue.From(1) : RichShown.Of(cell.Value, Workbook.Culture);
        return format.Format(value, Workbook.Culture, Workbook.Date1904).Color is { } color ? StyleColor.FromPalette(color.Index + 7) : null;
    }

    /// <summary>What a value shows in a cell before the column's width decides about it: the text of its number format, whole.</summary>
    internal FormattedValue Whole(in CellValue value, int row, int column) =>
        FormatOf(value, row, column, Workbook.Styles.CellFormat(FormatIndex(row, column))) is { } format
            ? format.Format(RichShown.Of(value, Workbook.Culture), Workbook.Culture, Workbook.Date1904, GeneralNumber.MostCells)
            : new FormattedValue("");

    /// <summary>The pixels a cell's indent takes from its room: for each step as many as the zoom makes of <see cref="IndentStep"/>.</summary>
    internal int Indent(CellAlignment alignment, double zoom) => alignment.Indent > 0 ? alignment.Indent * Zoomed(IndentStep, zoom) : 0;

    /// <summary>The pixels of a step of an indent at 100 percent: three blanks of the workbook's default font.</summary>
    internal int IndentStep
    {
        get
        {
            var normal = Workbook.Styles.DefaultFont;
            return 3 * Workbook.TextMeasurer.Font(normal.Name, normal.Family, normal.Size, normal.Bold, normal.Italic).Width(' ');
        }
    }

    /// <summary>The sheet's conditional formats: what they make of the cells' look and of the texts they show.</summary>
    internal SheetConditions Conditions
    {
        get
        {
            var at = (Workbook.Revision, Workbook.Styles.Version);
            if (conditions == null || conditionsAt.Styles != at.Version)
            {
                Load();
                conditions = SheetConditions.Read(this);
            }
            else if (conditionsAt.Revision != at.Revision)
                conditions.Forget();
            conditionsAt = at;
            return conditions;
        }
    }

    /// <summary>
    /// Says that values of the sheet have changed: what was worked out from all the values of a range (the average
    /// and the highest values a conditional format asks for) is worked out anew when it is next needed.
    /// </summary>
    internal void ValuesChanged() => conditions?.Forget();


    /// <summary>The text a cell shows, by the cell's name, "B3".</summary>
    public string Text(string cell)
    {
        var place = CellRef.Parse(cell);
        return Text(place.Row, place.Column);
    }

    /// <summary>
    /// The width a cell has for what it shows, in pixels of the screen at a zoom: its column's, or that of all the
    /// columns it is merged across. A zoomed column is as wide as its width times the zoom, rounded to a pixel.
    /// </summary>
    internal int ShownPixels(int row, int column, double zoom)
    {
        LoadColumns();
        foreach (var range in merged!)
        {
            if (!range.Contains(row, column) || range.Column == range.LastColumn)
                continue;
            var width = 0;
            for (var c = range.Column; c <= range.LastColumn; c++)
                width += Zoomed(ColumnPixels(c), zoom);
            return width;
        }
        return Zoomed(ColumnPixels(column), zoom);
    }

    internal static int Zoomed(int pixels, double zoom) => (int)Math.Round(pixels * zoom / 100, MidpointRounding.AwayFromZero);
}
