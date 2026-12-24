using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx.Editing;

/// <summary>What a chart sheet says beside its chart. It has no cells to be kept with, so its part itself is read and changed.</summary>
static class ChartSheetPart
{
    static readonly string[] Order =
    [
        "sheetPr", "sheetViews", "sheetProtection", "customSheetViews", "pageMargins", "pageSetup", "headerFooter", "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture",
        "webPublishItems", "extLst",
    ];

    public static bool Exists(Worksheet sheet) => sheet.Part != null && sheet.Workbook.Package.Exists(sheet.Part);

    public static XElement? Find(Worksheet sheet, string name) =>
        Exists(sheet) ? sheet.Workbook.Package.ReadXml(sheet.Part!).Root!.Elements().FirstOrDefault(e => e.Name.LocalName == name) : null;

    /// <summary>Changes one of the sheet's elements, made at its place where it is missing. One left without attributes and children goes.</summary>
    public static void Change(Worksheet sheet, string name, Action<XElement> change)
    {
        if (!Exists(sheet))
            throw new InvalidOperationException($"{sheet.Name} has nothing to show.");
        var package = sheet.Workbook.Package;
        var document = package.ReadXml(sheet.Part!);
        var element = SheetSections.Child(document.Root!, name, Order);
        change(element);
        if (!element.HasElements && !element.Attributes().Any(a => !a.IsNamespaceDeclaration))
            element.Remove();
        package.Replace(sheet.Part!, PackageParts.Bytes(document));
        sheet.Workbook.Touched();
    }
}
