using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// A sheet's sparklines (MS-XLSX 2.6.x, the sparkline groups of the worksheet's extension list): small line, column and
/// win/loss charts, each in a cell of its own, of the values of a row or column of cells. A group gives its sparklines
/// their type, their options and their colors.
/// </summary>
sealed class SheetSparklines
{
    static readonly XNamespace X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    static readonly XNamespace Xm = "http://schemas.microsoft.com/office/excel/2006/main";

    /// <summary>A sparkline's kind: a line through its values, a column for each, or a win/loss column for each sign.</summary>
    public enum Kind { Line, Column, WinLoss }

    /// <summary>What an empty cell among the values shows: zero, a gap in the line, or nothing the line goes across.</summary>
    public enum Blanks { Zero, Gap, Span }

    /// <summary>Where an end of the value axis lies: at the sparkline's own value, at its group's, or where the group says.</summary>
    public enum AxisKind { Individual, Group, Custom }

    /// <summary>
    /// What a sparkline shows: a number for each of its cells or null for none, and on a date axis the slots they stand in,
    /// of so many, from left to right; Slots is null where every value has its own.
    /// </summary>
    public sealed record Plot(double?[] Values, long[]? Slots, long Count)
    {
        /// <summary>The slot of a value.</summary>
        public long Slot(int k) => Slots != null ? Slots[k] : k;
    }

    /// <summary>A sparkline group: what its sparklines are and show, and in which colors.</summary>
    public sealed class Group
    {
        /// <summary>The cells of the dates its values stand at, one for each; null where they stand one after the other.</summary>
        public (Worksheet Sheet, RangeRef Range)? Dates;

        /// <summary>Those dates, read once; null for a cell without a number.</summary>
        public double?[]? Days;

        public Kind Type;
        public double LineWeight = 0.75;
        public bool Markers, High, Low, First, Last, Negative, Axis, ShowHidden, RightToLeft;
        public Blanks Blanks;
        public AxisKind MinAxis, MaxAxis;
        public double ManualMin, ManualMax;
        public StyleColor? Series, NegativeColor, AxisColor, MarkerColor, FirstColor, LastColor, HighColor, LowColor;
        public readonly List<Sparkline> Lines = [];

        /// <summary>The lowest and highest values of all the group's sparklines, worked out once; null where none has one.</summary>
        public (double Low, double High)? Extent;
        public bool ExtentKnown;
    }

    /// <summary>A sparkline: its group and the cells of its values (null where its reference names none).</summary>
    public sealed record Sparkline(Group Group, Worksheet? Source, RangeRef? Range);

    readonly Dictionary<(int Row, int Column), Sparkline> cells = [];

    /// <summary>The cells that show a sparkline.</summary>
    public IEnumerable<(int Row, int Column)> Cells => cells.Keys;

    /// <summary>The sparkline a cell shows, or null.</summary>
    public Sparkline? At(int row, int column) => cells.GetValueOrDefault((row, column));

    /// <summary>A sheet's sparklines, or null for a sheet without any.</summary>
    public static SheetSparklines? Read(Worksheet sheet)
    {
        SheetSparklines? found = null;
        foreach (var section in sheet.Sections)
        {
            if (section.Name != "extLst" || section.Markup is not { } markup || !markup.Contains("sparklineGroup", StringComparison.Ordinal))
                continue;
            foreach (var element in SheetConditions.Elements(markup))
            {
                foreach (var groupElement in element.DescendantsAndSelf(X14 + "sparklineGroup"))
                {
                    var group = ReadGroup(groupElement);
                    if ((string?)groupElement.Attribute("dateAxis") is "1" or "true" && Source(sheet, groupElement.Element(Xm + "f")?.Value) is ({ } from, { } at))
                        group.Dates = (from, at);
                    foreach (var item in groupElement.Elements(X14 + "sparklines").Elements(X14 + "sparkline"))
                    {
                        if (item.Element(Xm + "sqref")?.Value.Trim() is not { } place || !RangeRef.TryParse(place, out var cell))
                            continue;
                        var (source, range) = Source(sheet, item.Element(Xm + "f")?.Value);
                        var line = new Sparkline(group, source, range);
                        group.Lines.Add(line);
                        found ??= new SheetSparklines();
                        found.cells[(cell.Row, cell.Column)] = line;
                    }
                }
            }
        }
        return found;
    }

    static Group ReadGroup(XElement element)
    {
        bool Flag(string name) => (string?)element.Attribute(name) is "1" or "true";
        double? Number(string name) =>
            double.TryParse((string?)element.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : null;
        AxisKind End(string name) => (string?)element.Attribute(name) switch
        {
            "group" => AxisKind.Group,
            "custom" => AxisKind.Custom,
            _ => AxisKind.Individual,
        };
        var group = new Group
        {
            Type = (string?)element.Attribute("type") switch
            {
                "column" => Kind.Column,
                "stacked" => Kind.WinLoss,
                _ => Kind.Line,
            },
            LineWeight = Number("lineWeight") is { } weight and >= 0 ? weight : 0.75,
            Markers = Flag("markers"),
            High = Flag("high"),
            Low = Flag("low"),
            First = Flag("first"),
            Last = Flag("last"),
            Negative = Flag("negative"),
            Axis = Flag("displayXAxis"),
            ShowHidden = Flag("displayHidden"),
            RightToLeft = Flag("rightToLeft"),
            // Without the attribute an empty cell is zero (d-sparks' K1 F7), as the schema's default has it.
            Blanks = (string?)element.Attribute("displayEmptyCellsAs") switch
            {
                "gap" => Blanks.Gap,
                "span" => Blanks.Span,
                _ => Blanks.Zero,
            },
            MinAxis = End("minAxisType"),
            MaxAxis = End("maxAxisType"),
            ManualMin = Number("manualMin") ?? 0,
            ManualMax = Number("manualMax") ?? 0,
        };
        foreach (var child in element.Elements())
        {
            if (child.Name.Namespace != X14)
                continue;
            switch (child.Name.LocalName)
            {
                case "colorSeries": group.Series = SheetConditions.ReadColor(child); break;
                case "colorNegative": group.NegativeColor = SheetConditions.ReadColor(child); break;
                case "colorAxis": group.AxisColor = SheetConditions.ReadColor(child); break;
                case "colorMarkers": group.MarkerColor = SheetConditions.ReadColor(child); break;
                case "colorFirst": group.FirstColor = SheetConditions.ReadColor(child); break;
                case "colorLast": group.LastColor = SheetConditions.ReadColor(child); break;
                case "colorHigh": group.HighColor = SheetConditions.ReadColor(child); break;
                case "colorLow": group.LowColor = SheetConditions.ReadColor(child); break;
            }
        }
        return group;
    }

    /// <summary>The sheet and cells a sparkline's reference names ("Sheet1!A1:E1", "'My sheet'!$A$1:$E$1", "A1:E1"), or nulls.</summary>
    static (Worksheet? Sheet, RangeRef? Range) Source(Worksheet own, string? reference)
    {
        if (string.IsNullOrWhiteSpace(reference))
            return (null, null);
        var text = reference.Trim().TrimStart('=');
        var sheet = own;
        var bang = text.LastIndexOf('!');
        if (bang >= 0)
        {
            var name = text[..bang];
            if (name.Length >= 2 && name[0] == '\'' && name[^1] == '\'')
                name = name[1..^1].Replace("''", "'", StringComparison.Ordinal);
            sheet = own.Workbook.Sheet(name);
            text = text[(bang + 1)..];
        }
        return sheet != null && RangeRef.TryParse(text, out var range) ? (sheet, range) : (null, null);
    }

    /// <summary>What the cells of a range hold for a group, one after the other. Those of hidden rows and columns are left out unless the group shows them.</summary>
    static List<double?> Read(Group group, Worksheet sheet, RangeRef range, Func<CellValue, double?> number)
    {
        // A reference to whole rows or columns reads as far as the sheet has cells.
        if ((long)(range.LastRow - range.Row + 1) * (range.LastColumn - range.Column + 1) > 1 << 16)
        {
            if (sheet.UsedRange?.Intersect(range) is not { } used)
                return [];
            range = used;
        }
        var values = new List<double?>();
        for (var row = range.Row; row <= range.LastRow; row++)
        {
            if (!group.ShowHidden && sheet.Cells.Row(row) is { } stored && (stored.Flags & RowFlags.Hidden) != 0)
                continue;
            for (var column = range.Column; column <= range.LastColumn; column++)
            {
                if (!group.ShowHidden && sheet.ColumnPixels(column) == 0)
                    continue;
                values.Add(number(sheet[row, column]));
            }
        }
        return values;
    }

    /// <summary>
    /// What a sparkline shows, from left to right: a number, null for an empty cell (zero where such cells show zero), and NaN
    /// for #N/A, a place without a value that a line passes whatever empty cells show. All else counts as in a chart: TRUE and
    /// a check box with a tick 1, texts, FALSE, other errors, entities, links and pictures zero (v-sparks). On a date axis a value stands at the day of its date, whatever
    /// the order of the cells; those without a number for a date are left out, those of one day stand over each other in
    /// the order of their cells. The axis counts the days from the first date to the last; where no two dates lie less
    /// than four weeks apart it counts months, and years where no two lie less than one apart, as the axis of a chart does.
    /// </summary>
    public Plot Values(Sparkline line)
    {
        if (line.Source is not { } sheet || line.Range is not { } range)
            return new Plot([], null, 0);
        var group = line.Group;
        var values = Read(group, sheet, range, value => value.Kind switch
        {
            ValueKind.Number => value.Number,
            ValueKind.Empty => group.Blanks == Blanks.Zero ? 0 : null,
            ValueKind.Logical => value.Logical ? 1 : 0,
            ValueKind.Error when value.Error == CellError.NotAvailable => double.NaN,
            _ => 0,
        });
        if (group.Dates is not var (from, at))
        {
            if (group.RightToLeft)
                values.Reverse();
            return new Plot([.. values], null, values.Count);
        }
        var dates = group.Days ??= [.. Read(group, from, at, value => value.Kind == ValueKind.Number ? value.Number : null)];
        var dated = new List<(double Day, double? Value)>();
        for (var k = 0; k < Math.Min(values.Count, dates.Length); k++)
        {
            if (dates[k] is { } date && Math.Abs(date) < 1e9)
                dated.Add((Math.Floor(date), values[k]));
        }
        if (dated.Count == 0)
            return new Plot([], null, 0);
        dated = [.. dated.OrderBy(d => d.Day)];
        var (first, last, step) = (dated[0].Day, dated[^1].Day, double.PositiveInfinity);
        for (var k = 1; k < dated.Count; k++)
        {
            if (dated[k].Day > dated[k - 1].Day)
                step = Math.Min(step, dated[k].Day - dated[k - 1].Day);
        }
        long Unit(double day)
        {
            if (step is < 28 or double.PositiveInfinity || first < 0 || last > 2958465)
                return (long)day;
            var date = DateSerial.ToDate((int)day, from.Workbook.Date1904);
            return step < 365 ? date.Year * 12L + date.Month : date.Year;
        }
        var slots = dated.ConvertAll(d => Unit(d.Day) - Unit(first));
        var count = slots[^1] + 1;
        if (group.RightToLeft)
        {
            dated.Reverse();
            slots.Reverse();
            slots = slots.ConvertAll(s => count - 1 - s);
        }
        return new Plot([.. dated.Select(d => d.Value)], [.. slots], count);
    }

    /// <summary>The ends of a sparkline's value axis: its own lowest and highest values, its group's, or those the group sets.</summary>
    public (double Low, double High)? Axis(Sparkline line, double?[] values)
    {
        var group = line.Group;
        var own = Extent(values);
        if (group is { MinAxis: AxisKind.Group } or { MaxAxis: AxisKind.Group } && !group.ExtentKnown)
        {
            foreach (var other in group.Lines)
            {
                if (Extent(Values(other).Values) is not { } extent)
                    continue;
                group.Extent = group.Extent is { } known ? (Math.Min(known.Low, extent.Low), Math.Max(known.High, extent.High)) : extent;
            }
            group.ExtentKnown = true;
        }
        double? low = group.MinAxis switch
        {
            AxisKind.Custom => group.ManualMin,
            AxisKind.Group => group.Extent?.Low,
            _ => own?.Low,
        };
        double? high = group.MaxAxis switch
        {
            AxisKind.Custom => group.ManualMax,
            AxisKind.Group => group.Extent?.High,
            _ => own?.High,
        };
        return low is { } l && high is { } h ? (l, h) : null;
    }

    /// <summary>The lowest and highest of values, or null where there are none.</summary>
    public static (double Low, double High)? Extent(double?[] values)
    {
        (double Low, double High)? extent = null;
        foreach (var value in values)
        {
            if (value is { } v && !double.IsNaN(v))
                extent = extent is { } e ? (Math.Min(e.Low, v), Math.Max(e.High, v)) : (v, v);
        }
        return extent;
    }
}
