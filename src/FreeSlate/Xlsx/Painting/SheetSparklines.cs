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

    /// <summary>A sparkline group: what its sparklines are and show, and in which colors.</summary>
    public sealed class Group
    {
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
                    foreach (var item in groupElement.Elements(X14 + "sparklines").Elements(X14 + "sparkline"))
                    {
                        if (item.Element(Xm + "sqref")?.Value.Trim() is not { } at || !RangeRef.TryParse(at, out var cell))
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

    /// <summary>
    /// A sparkline's values, one for each of its cells, the first first (the last first from right to left): a number, null
    /// for an empty cell (zero where such cells show zero), and NaN for #N/A, a place without a value that a line passes
    /// whatever empty cells show. All else counts as in a chart: TRUE and a check box with a tick 1, texts, FALSE, other
    /// errors, entities, links and pictures zero (v-sparks). Cells of hidden rows and columns are left out unless the group shows them.
    /// </summary>
    public double?[] Values(Sparkline line)
    {
        if (line.Source is not { } sheet || line.Range is not { } range)
            return [];
        // A reference to whole rows or columns reads as far as the sheet has cells.
        if ((long)(range.LastRow - range.Row + 1) * (range.LastColumn - range.Column + 1) > 1 << 16)
        {
            if (sheet.UsedRange?.Intersect(range) is not { } used)
                return [];
            range = used;
        }
        var group = line.Group;
        var values = new List<double?>();
        for (var row = range.Row; row <= range.LastRow; row++)
        {
            if (!group.ShowHidden && sheet.Cells.Row(row) is { } stored && (stored.Flags & RowFlags.Hidden) != 0)
                continue;
            for (var column = range.Column; column <= range.LastColumn; column++)
            {
                if (!group.ShowHidden && sheet.ColumnPixels(column) == 0)
                    continue;
                var value = sheet[row, column];
                values.Add(value.Kind switch
                {
                    ValueKind.Number => value.Number,
                    ValueKind.Empty => group.Blanks == Blanks.Zero ? 0 : null,
                    ValueKind.Logical => value.Logical ? 1 : 0,
                    ValueKind.Error when value.Error == CellError.NotAvailable => double.NaN,
                    _ => 0,
                });
            }
        }
        if (group.RightToLeft)
            values.Reverse();
        return [.. values];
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
                if (Extent(Values(other)) is not { } extent)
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
