using System.Text;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

// Macro sheets of Excel 4: cells whose formulas are the statements of macros. An application runs them (ExcelApplication.RunAsync); by itself a workbook only holds them.
public sealed partial class Workbook
{
    const string MacroSheetRelationship = "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet";
    const string MacroSheetContent = "application/vnd.ms-excel.macrosheet+xml";
    const string InternationalMacroSheetRelationship = "http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet";
    const string InternationalMacroSheetContent = "application/vnd.ms-excel.intlmacrosheet+xml";

    /// <summary>
    /// Adds a macro sheet as Excel 4 had them, before or after a sheet, at the end where neither is given. Formulas one below the other are a macro there, which begins at the cell a name of the workbook means
    /// (<see cref="DefinedNames.Set"/>) and ends with =RETURN() or =HALT(). A file has such a sheet only where it may have macros: .xlsm, .xlsb, .xls.
    /// </summary>
    public Worksheet AddMacroSheet(Worksheet? before = null, Worksheet? after = null) => AddMacroSheet(before, after, false);

    /// <summary>Whether a macro sheet is one of the international kind, which Excel 4 kept with names, dates and separators of the United States; Excel treats both alike today.</summary>
    internal bool IsInternational(Worksheet sheet) => sheet is { Kind: SheetKind.Macro, Part: { } part } && Package.ContentType(part) == InternationalMacroSheetContent;

    internal Worksheet AddMacroSheet(Worksheet? before, Worksheet? after, bool international)
    {
        var index = Place(before, after, false);
        CheckStructure();
        var name = NextName(Culture.Language.Name == "de" ? "Makro" : "Macro");
        var part = SheetParts.Free(Package, "/xl/macrosheets/sheet", ".xml");
        var main = markup.Root!.Name.NamespaceName;
        var digits = Culture.Words.ColumnDigits is not 8 and var wide ? $" baseColWidth=\"{wide.ToString(System.Globalization.CultureInfo.InvariantCulture)}\"" : "";
        var bytes = Encoding.UTF8.GetBytes(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
            + $"<xm:macrosheet xmlns=\"{main}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">"
            + $"<dimension ref=\"A1\"/><sheetViews><sheetView showFormulas=\"1\" workbookViewId=\"0\"/></sheetViews><sheetFormatPr{digits} defaultRowHeight=\"15\"/>"
            + "<sheetData/><pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/></xm:macrosheet>");
        SheetsChanging();
        SheetParts.Add(Package, this.part, part, bytes, international ? InternationalMacroSheetRelationship : MacroSheetRelationship, international ? InternationalMacroSheetContent : MacroSheetContent);
        var sheet = new Worksheet(this, name, SheetKind.Macro, SheetVisibility.Visible, part);
        sheets.Insert(index, sheet);
        SheetsChanged();
        return sheet;
    }

    /// <summary>A workbook with macro sheets is of a kind that may have macros: Excel opens it as no other.</summary>
    void SaveMacroSheets(Dictionary<string, byte[]?> parts)
    {
        if (sheets.Exists(static s => s.Kind == SheetKind.Macro) && Package.ContentType(part) is { } type && type.StartsWith(Plain, StringComparison.OrdinalIgnoreCase))
            PackageParts.Retype(Package, parts, part, Enabled + (type.Contains("template", StringComparison.OrdinalIgnoreCase) ? "template" : "sheet") + ".macroEnabled.main+xml");
    }
}
