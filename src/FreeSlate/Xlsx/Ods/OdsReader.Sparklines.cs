using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Ods;

// Sparklines, which the standard has no words for: LibreOffice writes them in its own (calcext), as Excel's say them.
sealed partial class OdsReader
{
    const int MaxSparklines = 100_000;

    /// <summary>Puts a sheet's sparklines on it. A group that places its values by dates does not say which: they stand side by side then.</summary>
    void Sparklines(Worksheet sheet, XElement groups)
    {
        // They go behind the other parts of the sheet, which are read when it is asked for something.
        sheet.Load();
        var left = MaxSparklines;
        // Each group goes before those the sheet has.
        foreach (var group in groups.Elements(OdsNs.XCalcext + "sparkline-group").Reverse())
        {
            Try(() =>
            {
                var drawn = new List<(CellRef, string)>();
                foreach (var line in group.Descendants(OdsNs.XCalcext + "sparkline").Take(left))
                {
                    if (Addresses(Said(line, "cell-address")) is [var (_, cell), ..] && Said(line, "data-range") is { Length: > 0 } range && OdsReferences.ToExcel(range, renamed) is { } source)
                        drawn.Add((cell.First, source));
                }
                left -= drawn.Count;
                if (drawn.Count > 0)
                    RangeSparklines.Add(sheet, drawn, Look(group));
            });
        }

        static string? Said(XElement element, string name) => (string?)element.Attribute(OdsNs.XCalcext + name);

        static SparklineLook Look(XElement group)
        {
            bool Is(string name) => Said(group, name) == "true";
            SparklineBound End(string kind, string value) => Said(group, kind) switch
            {
                "group" => SparklineBound.Group,
                "custom" when double.TryParse(Said(group, value), NumberStyles.Float, CultureInfo.InvariantCulture, out var given) && double.IsFinite(given) => given,
                _ => SparklineBound.Own,
            };
            StyleColor? Tone(string name) => Paint(Said(group, "color-" + name));
            return new SparklineLook
            {
                Type = Said(group, "type") switch { "column" => SparklineType.Column, "stacked" => SparklineType.WinLoss, _ => SparklineType.Line },
                LineWeight = OdsUnits.Points(Said(group, "line-width")) is > 0 and <= 1584 and var width ? width : 0.75,
                Markers = Is("markers"), High = Is("high"), Low = Is("low"), First = Is("first"), Last = Is("last"), Negative = Is("negative"), Axis = Is("display-x-axis"),
                ShowHidden = Is("display-hidden"), RightToLeft = Is("right-to-left"),
                Blanks = Said(group, "display-empty-cells-as") switch { "gap" => SparklineBlanks.Gap, "span" => SparklineBlanks.Connect, _ => SparklineBlanks.Zero },
                Min = End("min-axis-type", "manual-min"), Max = End("max-axis-type", "manual-max"),
                Color = Tone("series"), NegativeColor = Tone("negative"), AxisColor = Tone("axis"), MarkerColor = Tone("markers"), FirstColor = Tone("first"), LastColor = Tone("last"),
                HighColor = Tone("high"), LowColor = Tone("low"),
            };
        }
    }
}
