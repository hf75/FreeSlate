using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Editing;

// Sparklines made and changed, as Excel 16 does it (measured, tests/corpus/xlsx/questions/make/16-sparklines.txt).
static partial class RangeSparklines
{
    static readonly string[] Types = ["line", "column", "stacked"];
    static readonly string[] BlankWords = ["gap", "zero", "span"];
    static readonly string[] Scales = ["individual", "group", "custom"];

    /// <summary>The colors in the order files write them.</summary>
    static readonly (string Name, Func<SparklineLook, StyleColor?> Of)[] Colors =
    [
        ("colorSeries", l => l.Color), ("colorNegative", l => l.NegativeColor), ("colorAxis", l => l.AxisColor), ("colorMarkers", l => l.MarkerColor),
        ("colorFirst", l => l.FirstColor), ("colorLast", l => l.LastColor), ("colorHigh", l => l.HighColor), ("colorLow", l => l.LowColor),
    ];

    public static List<SparklineGroup> Read(Worksheet sheet)
    {
        var list = new List<SparklineGroup>();
        if (Find(sheet) is not { } found)
            return list;
        foreach (var group in Children(found.Groups, "sparklineGroup"))
        {
            var lines = Lines(group).Select(e => (Cell: Cell(e), Data: Children(e, "f").FirstOrDefault()?.Value.Trim())).Where(l => l.Cell != null)
                .Select(l => new Sparkline(l.Cell!.Value, string.IsNullOrEmpty(l.Data) ? null : l.Data)).ToList();
            list.Add(new SparklineGroup(ReadLook(group), lines));
        }
        return list;
    }

    static SparklineLook ReadLook(XElement group)
    {
        bool Flag(string name) => SheetSections.Flag(group, name, false);
        double Number(string name, double otherwise) => double.TryParse((string?)group.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : otherwise;
        T Word<T>(string name, string[] words, T otherwise) where T : struct, Enum => Array.IndexOf(words, (string?)group.Attribute(name)) is >= 0 and var at ? Enum.GetValues<T>()[at] : otherwise;
        StyleColor? Color(string name) => Children(group, name).FirstOrDefault() is { } color ? SheetConditions.ReadColor(color) : null;
        return new SparklineLook
        {
            Type = Word("type", Types, SparklineType.Line), LineWeight = Number("lineWeight", 0.75),
            Markers = Flag("markers"), High = Flag("high"), Low = Flag("low"), First = Flag("first"), Last = Flag("last"), Negative = Flag("negative"),
            Axis = Flag("displayXAxis"), ShowHidden = Flag("displayHidden"), RightToLeft = Flag("rightToLeft"),
            Blanks = Word("displayEmptyCellsAs", BlankWords, SparklineBlanks.Zero),
            Min = Bound("min"), Max = Bound("max"),
            Dates = Flag("dateAxis") ? Children(group, "f").FirstOrDefault()?.Value.Trim() : null,
            Color = Color("colorSeries"), NegativeColor = Color("colorNegative"), AxisColor = Color("colorAxis"), MarkerColor = Color("colorMarkers"),
            FirstColor = Color("colorFirst"), LastColor = Color("colorLast"), HighColor = Color("colorHigh"), LowColor = Color("colorLow"),
        };

        // The value stays also while the end takes none (measured: CustomMinScaleValue).
        SparklineBound Bound(string end) => new(Word(end + "AxisType", Scales, SparklineScale.Own), Number(end == "min" ? "manualMin" : "manualMax", 0));
    }

    /// <summary>Makes a group's markup say a look; what else it says stays, as does a value of an end of the axis that is not in use (measured).</summary>
    static void Write(Worksheet sheet, XElement group, SparklineLook look)
    {
        if (!(look.LineWeight is >= 0 and <= 1584))
            throw new ArgumentException("A sparkline's line is between 0 and 1584 points thick.", nameof(look));
        var dates = look.Dates is { } cells ? Data(sheet, cells) : null;
        if (dates is { Area: { Rows: > 1, Columns: > 1 } })
            throw new ArgumentException("The dates of sparklines stand in one row or one column.", nameof(look));
        void Set(string name, object? value) => group.SetAttributeValue(name, value);
        void Flag(string name, bool on) => Set(name, on ? 1 : null);
        if (look.Max is { Scale: SparklineScale.Custom } or not { Value: 0 })
            Set("manualMax", look.Max.Value);
        if (look.Min is { Scale: SparklineScale.Custom } or not { Value: 0 })
            Set("manualMin", look.Min.Value);
        Set("lineWeight", look.LineWeight == 0.75 ? null : look.LineWeight);
        Set("type", look.Type == SparklineType.Line ? null : Types[(int)look.Type]);
        Flag("dateAxis", dates != null);
        Set("displayEmptyCellsAs", look.Blanks == SparklineBlanks.Zero ? null : BlankWords[(int)look.Blanks]);
        Flag("markers", look.Markers);
        Flag("high", look.High);
        Flag("low", look.Low);
        Flag("first", look.First);
        Flag("last", look.Last);
        Flag("negative", look.Negative);
        Flag("displayXAxis", look.Axis);
        Flag("displayHidden", look.ShowHidden);
        Set("minAxisType", look.Min.Scale == SparklineScale.Own ? null : Scales[(int)look.Min.Scale]);
        Set("maxAxisType", look.Max.Scale == SparklineScale.Own ? null : Scales[(int)look.Max.Scale]);
        Flag("rightToLeft", look.RightToLeft);
        group.Elements().Where(e => e.Name.LocalName is "f" || e.Name.LocalName.StartsWith("color", StringComparison.Ordinal)).Remove();
        var parts = new List<XElement>();
        foreach (var (name, of) in Colors)
        {
            if (Stylesheet.Written(name, of(look)) is { } color)
            {
                color.Name = X14 + name;
                parts.Add(color);
            }
        }
        if (dates != null)
            parts.Add(new XElement(Xm + "f", dates.Text));
        group.AddFirst(parts);
    }

    /// <summary>The cells a text names, as a sparkline's markup names them: with their sheet, or by the name that was given.</summary>
    sealed record Source(string Text, RangeRef Area, RefNode Reference);

    static Source Data(Worksheet sheet, string source)
    {
        var text = source.Trim();
        var root = FormulaParser.TryParse(text.StartsWith('=') ? text[1..] : text, 0, 0)?.Root;
        var name = root as NameNode;
        // A name for cells stands for them; it is what is written where it is not cut into pieces.
        if (name != null)
            root = sheet.Workbook.Names.Find(name.Name, name.Sheet?.First is { } holder ? sheet.Workbook.Sheet(holder) : sheet)?.Parts?.Root;
        if (root is not RefNode { Sheet: null or { Book: null, Last: null } } reference || reference.Sheet is { First: { } first } && sheet.Workbook.Sheet(first) is null)
            throw new ArgumentException($"'{source}' names no cells of a sheet.", nameof(source));
        var area = reference.Kind switch
        {
            RefKind.Columns => new RangeRef(0, Math.Min(reference.Column1, reference.Column2), Grid.Rows - 1, Math.Max(reference.Column1, reference.Column2)),
            RefKind.Rows => new RangeRef(Math.Min(reference.Row1, reference.Row2), 0, Math.Max(reference.Row1, reference.Row2), Grid.Columns - 1),
            RefKind.Cell => new RangeRef(reference.Row1, reference.Column1, reference.Row1, reference.Column1),
            _ => new RangeRef(Math.Min(reference.Row1, reference.Row2), Math.Min(reference.Column1, reference.Column2), Math.Max(reference.Row1, reference.Row2), Math.Max(reference.Column1, reference.Column2)),
        };
        reference = new RefNode
        {
            Sheet = ReferenceRewriter.Prefix(reference.Sheet?.First is { } other ? sheet.Workbook.Sheet(other)! : sheet), Kind = reference.Kind, Row1 = reference.Row1, Column1 = reference.Column1, Row2 = reference.Row2, Column2 = reference.Column2,
            RowAbsolute1 = reference.RowAbsolute1, ColumnAbsolute1 = reference.ColumnAbsolute1, RowAbsolute2 = reference.RowAbsolute2, ColumnAbsolute2 = reference.ColumnAbsolute2,
        };
        return new Source(name != null ? FormulaWriter.Write(new ParsedFormula(name, ""), 0, 0) : Text(reference), area, reference);
    }

    static string Text(RefNode reference) => FormulaWriter.Write(new ParsedFormula(reference, ""), 0, 0);

    /// <summary>A row or a column of the data, with the dollar signs it was given with (one cell as A1:A1, as Excel writes it).</summary>
    static string Piece(Source data, int index, bool rows)
    {
        var (area, given) = (data.Area, data.Reference);
        var piece = rows ? area with { Row = area.Row + index, LastRow = area.Row + index } : area with { Column = area.Column + index, LastColumn = area.Column + index };
        return Text(new RefNode
        {
            Sheet = given.Sheet, Kind = RefKind.Area, Row1 = piece.Row, Column1 = piece.Column, Row2 = piece.LastRow, Column2 = piece.LastColumn,
            RowAbsolute1 = given.RowAbsolute1, ColumnAbsolute1 = given.ColumnAbsolute1, RowAbsolute2 = given.RowAbsolute2, ColumnAbsolute2 = given.ColumnAbsolute2,
        });
    }

    /// <summary>
    /// The values of all sparklines of a group as one text, as Excel shows a group's data range: A1:C4 where they are the rows or the columns of one range, else each on its own with the
    /// separator between them (measured: A1:D1;A3:D3;A4:D4). Cells of another sheet have its name; null where some are gone.
    /// </summary>
    public static string? Together(Worksheet sheet, IReadOnlyList<Sparkline> lines, char separator)
    {
        var pieces = new List<RefNode>();
        foreach (var line in lines)
        {
            if (line.Source == null)
                return null;
            if (FormulaParser.TryParse(line.Source, 0, 0)?.Root is RefNode { Kind: RefKind.Area or RefKind.Cell, Sheet: null or { Book: null, Last: null } } node)
                pieces.Add(node);
        }
        // Names stay what they are.
        if (pieces.Count < lines.Count)
            return string.Join(separator, lines.Select(l => l.Source).Distinct());
        var whole = pieces.Count > 0 ? Span(pieces[0], pieces[0]) : null;
        foreach (var piece in pieces.Skip(1))
        {
            whole = whole != null && string.Equals(whole.Sheet?.First, Span(piece, piece).Sheet?.First, StringComparison.OrdinalIgnoreCase)
                && (whole.Column1 == piece.Column1 && whole.Column2 == piece.Column2 && piece.Row1 == whole.Row2 + 1 || whole.Row1 == piece.Row1 && whole.Row2 == piece.Row2 && piece.Column1 == whole.Column2 + 1)
                ? Span(whole, piece) : null;
        }
        return whole != null ? Text(whole) : string.Join(separator, pieces.Select(p => Text(Span(p, p))));

        // From the first cell of one to the last of another, without the name of the sheet the sparklines are on.
        RefNode Span(RefNode first, RefNode last) => new()
        {
            Sheet = first.Sheet?.First is { } name && !string.Equals(name, sheet.Name, StringComparison.OrdinalIgnoreCase) ? first.Sheet : null, Kind = RefKind.Area,
            Row1 = first.Row1, Column1 = first.Column1, RowAbsolute1 = first.RowAbsolute1, ColumnAbsolute1 = first.ColumnAbsolute1,
            Row2 = last.Row2, Column2 = last.Column2, RowAbsolute2 = last.RowAbsolute2, ColumnAbsolute2 = last.ColumnAbsolute2,
        };
    }

    public static SparklineGroup Add(Worksheet sheet, RangeRef cells, string source, SparklineLook look)
    {
        if (cells.Rows > 1 && cells.Columns > 1)
            throw new ArgumentException("Sparklines stand in cells of one row or one column.", nameof(cells));
        var data = Data(sheet, source);
        var count = Math.Max(cells.Rows, cells.Columns);
        var rows = data.Area.Rows == count;
        if (!rows && data.Area.Columns != count)
            throw new ArgumentException($"Data of {data.Area.Rows} rows and {data.Area.Columns} columns makes sparklines for {data.Area.Rows} or {data.Area.Columns} cells, not for {count}.", nameof(source));
        var cut = Enumerable.Range(0, count).Select(i => (cells.Columns > 1 ? new CellRef(cells.Row, cells.Column + i) : new CellRef(cells.Row + i, cells.Column), count == 1 ? data.Text : Piece(data, i, rows)));
        return Add(sheet, [.. cut], look, () => Remove(sheet, cells));
    }

    /// <summary>Puts a group of sparklines on a sheet, each with the cells of its values, as a file names them (Sheet1!A1:E1).</summary>
    /// <param name="room">What makes room for them, where there may be others in their cells.</param>
    public static SparklineGroup Add(Worksheet sheet, IReadOnlyList<(CellRef Cell, string Source)> drawn, SparklineLook look, Action? room = null)
    {
        var group = new XElement(X14 + "sparklineGroup");
        Write(sheet, group, look);
        group.Add(new XElement(X14 + "sparklines", drawn.Select(d => new XElement(X14 + "sparkline", new XElement(Xm + "f", d.Source), new XElement(Xm + "sqref", d.Cell.ToString())))));
        room?.Invoke();
        var found = Find(sheet) ?? Make(sheet);
        found.Groups.AddFirst(group);
        Done(sheet, found);
        return new SparklineGroup(ReadLook(group), Lines(group).Select(e => new Sparkline(Cell(e)!.Value, Children(e, "f").First().Value)).ToList());
    }

    public static void SetLook(Worksheet sheet, RangeRef range, SparklineLook look)
    {
        if (Find(sheet) is not { } found)
            return;
        foreach (var group in Children(found.Groups, "sparklineGroup").Where(g => Lines(g).Any(e => In(e, range))))
            Write(sheet, group, look);
        Done(sheet, found);
    }

    public static void SetSource(Worksheet sheet, CellRef cell, string source)
    {
        var (found, line) = At(sheet, cell);
        var data = Data(sheet, source);
        if (data.Area is { Rows: > 1, Columns: > 1 })
            throw new ArgumentException("A sparkline draws the values of one row or one column.", nameof(source));
        Children(line, "f").Remove();
        line.AddFirst(new XElement(Xm + "f", data.Text));
        Done(sheet, found);
    }

    public static void Relocate(Worksheet sheet, CellRef cell, CellRef destination)
    {
        var (found, line) = At(sheet, cell);
        if (cell == destination)
            return;
        found.Groups.Descendants().Where(e => e.Name.LocalName == "sparkline" && e != line && Cell(e) == destination).ToList().ForEach(e => e.Remove());
        Children(line, "sqref").First().Value = destination.ToString();
        Done(sheet, found);
    }

    public static void Group(Worksheet sheet, RangeRef range, CellRef? like)
    {
        var found = Find(sheet);
        var lines = found?.Groups.Descendants().Where(e => e.Name.LocalName == "sparkline" && In(e, range)).ToList() ?? [];
        if (lines.Count == 0)
            throw new InvalidOperationException($"No cell of {range.ToMarkup()} has a sparkline.");
        var first = like is { } at ? At(at, found!) : lines.MinBy(e => Cell(e) is { } c ? Grid.Key(c.Row, c.Column) : long.MaxValue)!;
        var own = first.Parent!;
        foreach (var line in lines.Where(e => e.Parent != own))
        {
            line.Remove();
            own.Add(line);
        }
        Done(sheet, found!);
    }

    public static void Ungroup(Worksheet sheet, RangeRef range)
    {
        if (Find(sheet) is not { } found)
            return;
        foreach (var group in Children(found.Groups, "sparklineGroup").ToList())
        {
            var lines = Lines(group).ToList();
            foreach (var line in lines.Where(e => In(e, range)))
            {
                if (lines.Count == 1)
                    break;
                line.Remove();
                var alone = Look(group);
                alone.Add(new XElement(X14 + "sparklines", line));
                found.Groups.AddFirst(alone);
            }
        }
        Done(sheet, found);
    }

    public static void Take(Worksheet sheet, RangeRef range, bool groups)
    {
        if (Find(sheet) is not { } found)
            return;
        if (groups)
            Children(found.Groups, "sparklineGroup").Where(g => Lines(g).Any(e => In(e, range))).ToList().ForEach(g => g.Remove());
        else
            found.Groups.Descendants().Where(e => e.Name.LocalName == "sparkline" && In(e, range)).ToList().ForEach(e => e.Remove());
        Done(sheet, found);
    }

    static void Done(Worksheet sheet, Found found)
    {
        Write(sheet, found);
        sheet.Touch();
    }

    static IEnumerable<XElement> Lines(XElement group) => Children(group, "sparklines").SelectMany(e => Children(e, "sparkline"));

    static bool In(XElement sparkline, RangeRef range) => Cell(sparkline) is { } cell && range.Contains(cell.Row, cell.Column);

    static (Found Found, XElement Line) At(Worksheet sheet, CellRef cell) =>
        Find(sheet) is { } found ? (found, At(cell, found)) : throw new InvalidOperationException($"{cell} has no sparkline.");

    static XElement At(CellRef cell, Found found) =>
        found.Groups.Descendants().FirstOrDefault(e => e.Name.LocalName == "sparkline" && Cell(e) == cell) ?? throw new InvalidOperationException($"{cell} has no sparkline.");
}
