using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;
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

    /// <summary>
    /// A file that holds no macros has a macro sheet as a sheet of cells, those empty that held formulas, and no names of macros; formulas that call them stay. So
    /// Excel saves such a workbook (measured), and it opens no file of this kind that has a macro sheet or names a macro.
    /// </summary>
    void LeaveMacroSheets(Dictionary<string, byte[]?> parts)
    {
        var there = sheets.Where(static s => s is { Kind: SheetKind.Macro, Part: not null }).Select(static s => s.Part!).ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var sheet in there)
        {
            var document = Markup(sheet);
            var root = document.Root!;
            var main = root.Elements().FirstOrDefault()?.Name.Namespace ?? markup.Root!.Name.Namespace;
            root.Name = main + "worksheet";
            foreach (var view in root.Element(main + "sheetViews")?.Elements(main + "sheetView") ?? [])
                view.SetAttributeValue("showFormulas", null);
            foreach (var cell in root.Element(main + "sheetData")?.Elements(main + "row").Elements(main + "c").Where(c => c.Element(main + "f") != null).ToList() ?? [])
            {
                cell.Elements().Remove();
                cell.SetAttributeValue("t", null);
            }
            parts[sheet] = PackageParts.Bytes(document);
        }
        PackageParts.Retype(Package, parts, there.Select(static s => (s, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")).ToList());
        PackageParts.Relate(Package, parts, part, there, "worksheet");
        if ((parts.TryGetValue(part, out var saved) ? saved : Package.ReadBytes(part)) is { } bytes && bytes.AsSpan().IndexOf(" xlm=\""u8) >= 0)
        {
            var book = Markup(part);
            book.Descendants().Where(static e => e.Name.LocalName == "definedName" && (string?)e.Attribute("xlm") is "1" or "true").Remove();
            book.Descendants().Where(static e => e.Name.LocalName == "definedNames" && !e.HasElements).Remove();
            parts[part] = PackageParts.Bytes(book);
        }

        XDocument Markup(string name)
        {
            using var stream = new MemoryStream((parts.TryGetValue(name, out var changed) ? changed : null) ?? Package.ReadBytes(name), false);
            return BoundedXml.Load(stream);
        }
    }

    /// <summary>A workbook with macro sheets is of a kind that may have macros: Excel opens it as no other.</summary>
    void SaveMacroSheets(Dictionary<string, byte[]?> parts)
    {
        if (sheets.Exists(static s => s.Kind == SheetKind.Macro) && Package.ContentType(part) is { } type && type.StartsWith(Plain, StringComparison.OrdinalIgnoreCase))
            PackageParts.Retype(Package, parts, part, Enabled + (type.Contains("template", StringComparison.OrdinalIgnoreCase) ? "template" : "sheet") + ".macroEnabled.main+xml");
    }
}
