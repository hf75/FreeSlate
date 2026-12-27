using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>Labels of charts in the form of shapes: what is written, what is told, what single labels and the drawing make of it.</summary>
sealed class LabelOutlineSteps : SmallSteps
{
    public override string Name => "labeloutlines";

    static readonly XNamespace C15 = "http://schemas.microsoft.com/office/drawing/2012/chart";

    public override void Run(string folder)
    {
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        var rows = new[] { "x|North|South", "a|30|52", "b|45|21", "c|22|64" };
        for (var row = 0; row < rows.Length; row++)
        {
            foreach (var (column, text) in rows[row].Split('|').Index())
                sheet.Enter(row, column, text);
        }
        var chart = sheet.AddChart(ChartKind.Column, "A1:C4", "E2");
        var series = chart.Series[0];
        Refused<InvalidOperationException>("without labels", () => series.LabelOutline = "ellipse");
        series.Labels = new DataLabels();
        Is("at first", null, series.LabelOutline);
        Refused<ArgumentException>("no shape", () => series.LabelOutline = "balloon");
        series.LabelOutline = "wedgeRectCallout";
        series.LabelLook.Fill = StyleColor.FromRgb(0xFFFFCC);
        series.LabelLook.LineColor = StyleColor.FromRgb(0xC00000);
        Is("of the series", "wedgeRectCallout", series.LabelOutline);
        Is("of a point", "wedgeRectCallout", series.Point(1).LabelOutline);
        series.Point(1).LabelOutline = "ellipse";
        Is("of the point alone", "ellipse", series.Point(1).LabelOutline);
        Is("of the others", "wedgeRectCallout", series.Point(0).LabelOutline);
        series.Point(2).LabelLook.Fill = StyleColor.FromRgb(0xC6E0B4);
        Is("kept by a point with a fill of its own", "wedgeRectCallout", series.Point(2).LabelOutline);
        chart.Series[1].Labels = new DataLabels();
        Is("beside", null, chart.Series[1].LabelOutline);

        var again = Workbook.Open(book.ToArray()).Sheets[0].Charts.First();
        Is("saved", "wedgeRectCallout ellipse wedgeRectCallout", $"{again.Series[0].LabelOutline} {again.Series[0].Point(1).LabelOutline} {again.Series[0].Point(2).LabelOutline}");
        Is("in the file", 3, again.Root.Descendants(C15 + "spPr").Count());

        // The drawing: paths in place of rectangles, whose tails leave the box.
        var labels = again.Layout.Parts.Where(p => p.Kind == ChartPartKind.DataLabel).ToList();
        Is("drawn", 6, labels.Count);

        series.LabelOutline = null;
        Is("taken away", null, series.LabelOutline);
        Is("but not from the point's own", "ellipse", series.Point(1).LabelOutline);
        chart.Series[0].Labels = null;
        Is("gone with the labels", 0, chart.Root.Descendants(C15 + "spPr").Count());
    }
}
