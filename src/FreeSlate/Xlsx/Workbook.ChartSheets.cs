using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

/// <summary>Sheets that hold a chart and nothing else.</summary>
public sealed partial class Workbook
{
    const string ChartsheetType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartsheet";
    const string ChartsheetContent = "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml";

    /// <summary>
    /// The kinds of the charts without series, by their parts, with what the parts say of them: whether lines have markers, or
    /// points lines, only series say. As long as a workbook is open Excel knows it all the same, for the series one adds.
    /// </summary>
    internal Dictionary<string, (ChartKind Said, ChartKind Kind)> EmptyCharts { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Gives a chart a sheet of its own before another sheet.</summary>
    /// <param name="moved">The object that shows the chart so far; it goes, the chart's part stays.</param>
    internal Worksheet AddChartSheet(string? name, Worksheet before, SheetDrawing moved)
    {
        if (name != null)
            CheckSheetName(name, null);
        CheckStructure();
        if (name == null)
        {
            var (word, number) = (ObjectNames.Chart(Culture), 1);
            while (Sheet(name = word + number.ToString(CultureInfo.InvariantCulture)) != null)
                number++;
        }
        var part = SheetParts.Free(Package, "/xl/chartsheets/sheet", ".xml");
        var drawing = SheetParts.Free(Package, "/xl/drawings/drawing", ".xml");
        var main = markup.Root!.Name.NamespaceName;
        var margin = Culture.Words.PageMargin.ToString(CultureInfo.InvariantCulture);
        SheetsChanging();
        SheetParts.Add(Package, this.part, part, Encoding.UTF8.GetBytes(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
            + $"<chartsheet xmlns=\"{main}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheetPr/>"
            + "<sheetViews><sheetView workbookViewId=\"0\" zoomToFit=\"1\"/></sheetViews><pageMargins left=\"0.7\" right=\"0.7\" top=\"" + margin + "\" bottom=\"" + margin + "\" header=\"0.3\" footer=\"0.3\"/><drawing r:id=\"rId1\"/></chartsheet>"),
            ChartsheetType, ChartsheetContent);
        var document = DrawingMarkup.Empty();
        SheetParts.Add(Package, part, drawing, PackageParts.Bytes(document), "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing", "application/vnd.openxmlformats-officedocument.drawing+xml");
        var xdr = document.Root!.Name.Namespace;
        document.Root.Add(new XElement(xdr + "absoluteAnchor", new XElement(xdr + "pos", new XAttribute("x", "0"), new XAttribute("y", "0")), new XElement(xdr + "ext", new XAttribute("cx", ExtendedMarkup.OwnWidth), new XAttribute("cy", ExtendedMarkup.OwnHeight)),
            moved.Frame(drawing, 2, ObjectNames.Chart(Culture) + " 1", true), new XElement(xdr + "clientData")));
        Package.Replace(drawing, PackageParts.Bytes(document));
        moved.Release();
        var sheet = new Worksheet(this, name!, SheetKind.Chart, SheetVisibility.Visible, part);
        sheets.Insert(sheets.IndexOf(before), sheet);
        SheetsChanged();
        return sheet;
    }
}
