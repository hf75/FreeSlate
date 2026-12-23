using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

// How a chart sheet is shown: what other sheets keep beside their cells it keeps in its part alone.
public sealed partial class Worksheet
{
    XElement? ChartViewElement => Part != null && Workbook.Package.Exists(Part)
        ? Workbook.Package.ReadXml(Part).Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetViews")?.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetView") : null;

    /// <summary>Changes the view of a chart sheet, which knows no more than its zoom, whether that is the window's, and whether its tab is chosen.</summary>
    void ChangeChartView(Action<XElement> change) => ChangeChartViews(views =>
    {
        var view = views.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetView");
        if (view == null)
            views.AddFirst(view = new XElement(views.Name.Namespace + "sheetView", new XAttribute("workbookViewId", "0")));
        change(view);
        view.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.LocalName is not ("tabSelected" or "zoomScale" or "workbookViewId" or "zoomToFit")).Remove();
    });

    void ChangeChartViews(Action<XElement> change)
    {
        if (Part == null || !Workbook.Package.Exists(Part))
            throw new InvalidOperationException($"{Name} has nothing to show.");
        var document = Workbook.Package.ReadXml(Part);
        var root = document.Root!;
        var views = root.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetViews");
        if (views == null)
        {
            views = new XElement(root.Name.Namespace + "sheetViews");
            if (root.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetPr") is { } before)
                before.AddAfterSelf(views);
            else
                root.AddFirst(views);
        }
        change(views);
        Workbook.Package.Replace(Part, PackageParts.Bytes(document));
        Workbook.Touched();
    }
}
