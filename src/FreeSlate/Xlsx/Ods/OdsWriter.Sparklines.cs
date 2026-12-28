using System.Globalization;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Ods;

// Sparklines in the words LibreOffice has for them (calcext); the standard has none, and Excel passes them over.
sealed partial class OdsWriter
{
    void Sparklines(Worksheet sheet)
    {
        if (sheet.SparklineGroups is not { Count: > 0 } groups)
            return;
        var written = Xlsb.Markup.Piece();
        foreach (var (look, lines) in groups)
        {
            var drawn = lines.Select(l => (l.Cell, Source: l.Source is { } source ? Cells(sheet, source) : null)).Where(l => l.Source != null).ToList();
            if (drawn.Count == 0)
                continue;
            string? Flag(bool on) => on ? "true" : null;
            string? Tone(StyleColor? color) => color is { } given && book.Styles.Resolve(given) is { } rgb ? Hex(rgb) : null;
            static string Scale(SparklineBound end) => end.Scale switch { SparklineScale.Group => "group", SparklineScale.Custom => "custom", _ => "individual" };
            static string? Given(SparklineBound end) => end.Scale == SparklineScale.Custom ? end.Value.ToString("R", CultureInfo.InvariantCulture) : null;
            written.Start("calcext:sparkline-group").Attr("calcext:id", string.Create(CultureInfo.InvariantCulture, $"{{{++sparklines:X8}-0000-4000-8000-000000000000}}"))
                .Attr("calcext:type", look.Type switch { SparklineType.Column => "column", SparklineType.WinLoss => "stacked", _ => "line" }).Attr("calcext:line-width", Points(look.LineWeight))
                .Attr("calcext:date-axis", Flag(look.Dates != null))
                .Attr("calcext:display-empty-cells-as", look.Blanks switch { SparklineBlanks.Gap => "gap", SparklineBlanks.Connect => "span", _ => "zero" })
                .Attr("calcext:markers", Flag(look.Markers)).Attr("calcext:high", Flag(look.High)).Attr("calcext:low", Flag(look.Low)).Attr("calcext:first", Flag(look.First))
                .Attr("calcext:last", Flag(look.Last)).Attr("calcext:negative", Flag(look.Negative)).Attr("calcext:display-x-axis", Flag(look.Axis)).Attr("calcext:display-hidden", Flag(look.ShowHidden))
                .Attr("calcext:min-axis-type", Scale(look.Min)).Attr("calcext:max-axis-type", Scale(look.Max)).Attr("calcext:right-to-left", Flag(look.RightToLeft))
                .Attr("calcext:manual-max", Given(look.Max)).Attr("calcext:manual-min", Given(look.Min))
                .Attr("calcext:color-series", Tone(look.Color)).Attr("calcext:color-negative", Tone(look.NegativeColor)).Attr("calcext:color-axis", Tone(look.AxisColor))
                .Attr("calcext:color-markers", Tone(look.MarkerColor)).Attr("calcext:color-first", Tone(look.FirstColor)).Attr("calcext:color-last", Tone(look.LastColor))
                .Attr("calcext:color-high", Tone(look.HighColor)).Attr("calcext:color-low", Tone(look.LowColor))
                .Start("calcext:sparklines");
            foreach (var (cell, source) in drawn)
                written.Start("calcext:sparkline").Attr("calcext:cell-address", OdsFormulaWriter.Address(sheet, new RangeRef(cell.Row, cell.Column, cell.Row, cell.Column))).Attr("calcext:data-range", source).End();
            written.End().End();
        }
        if (written.Length > 0)
            body.Start("calcext:sparkline-groups").Raw(written.Written).End();
    }

    int sparklines;

    /// <summary>The cells a text names, or a name stands for (Sheet1!A1:E1), as OpenDocument names them; null where they are gone.</summary>
    static string? Cells(Worksheet sheet, string source) =>
        ControlCells.Find(sheet, source) is var (at, range) ? OdsFormulaWriter.Address(at, range) : null;
}
