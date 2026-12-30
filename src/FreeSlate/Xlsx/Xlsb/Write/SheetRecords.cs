using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// A sheet as the records of a binary part ([MS-XLSB] 2.1.7.62; chart sheets 2.1.7.7, dialog sheets 2.1.7.20, macro
/// sheets 2.1.7.32): its cells from what the sheet holds, everything beside them from its markup by the shapes that
/// describe both. What Excel writes into every sheet, though nothing is said of it, is written too.
/// </summary>
sealed partial class SheetRecords
{
    readonly XlsbWriter writer;
    readonly Worksheet sheet;
    readonly ExchangeContext context;
    readonly RecordWriter records = new(65536);

    /// <summary>The sheet's markup beside its cells.</summary>
    readonly XElement root;

    /// <summary>The height of rows nothing is said of, in twentieths of a point.</summary>
    int defaultHeight = 300;

    SheetRecords(XlsbWriter writer, Worksheet sheet, XElement root)
    {
        (this.writer, this.sheet, this.root, context) = (writer, sheet, root, writer.Context);
        // What markup gives in several versions is taken in the one this format can hold.
        root.ReplaceNodes(Exchange.Children(root).ToList());
        // The controls of forms stand in the old drawing alone. Only markup says the same once more, in parts of its own.
        if (Section("controls") is { } controls && sheet.Part is { } part)
        {
            controls.ReplaceNodes(Exchange.Children(controls).Where(c => Exchange.Attribute(c, "r:id") is not { } id || sheet.Workbook.Package.Relationship(part, id)?.Is("ctrlProp") != true).ToList());
            if (!controls.HasElements)
                controls.Remove();
        }
    }

    /// <summary>A sheet with cells.</summary>
    public static byte[] Write(XlsbWriter writer, Worksheet sheet)
    {
        sheet.Load();
        XElement root;
        try
        {
            root = XElement.Parse((sheet.RootStart.Length > 0 ? sheet.RootStart : "<worksheet>") + "</" + (sheet.RootStart.Length > 0 ? sheet.RootName : "worksheet") + ">");
        }
        catch (XmlException)
        {
            root = new XElement("worksheet");
        }
        foreach (var section in sheet.Sections)
        {
            if (sheet.Markup(section) is { Length: > 0 } markup && SheetMarkup.Parse(markup) is { } element)
                root.Add(element);
        }
        var part = new SheetRecords(writer, sheet, root);
        part.Cells();
        return part.records.ToArray();
    }

    /// <summary>A sheet without cells, from its part's markup: a chart sheet or a dialog sheet.</summary>
    public static byte[] Write(XlsbWriter writer, Worksheet sheet, XElement root)
    {
        var part = new SheetRecords(writer, sheet, root);
        if (sheet.Kind == SheetKind.Chart)
            part.Chart();
        else
            part.Dialog();
        return part.records.ToArray();
    }

    XElement? Section(string name)
    {
        foreach (var element in root.Elements())
        {
            if (element.Name.LocalName == name)
                return element;
        }
        return null;
    }

    static double? Number(XElement? element, string name) => SheetSections.Number(element, name);

    static bool Flag(XElement? element, string name) => SheetSections.Flag(element, name, false);

    /// <summary>Writes the elements a shape describes; where there is none, an empty one if Excel writes the record always.</summary>
    void Put(Shape shape, bool always = false)
    {
        var name = shape.Element[(shape.Element.IndexOf(':') + 1)..];
        var any = false;
        foreach (var element in root.Elements())
        {
            if (element.Name.LocalName != name)
                continue;
            shape.Write(records, element, context);
            any = true;
        }
        if (!any && always)
            shape.Write(records, new XElement(name), context);
    }

    void Put(params ReadOnlySpan<Shape> shapes)
    {
        foreach (var shape in shapes)
            Put(shape);
    }

    /// <summary>The records of the sheet with everything it has beside its cells, in the order the format wants.</summary>
    void Cells()
    {
        records.Empty(Brt.BeginSheet);
        Put(SheetShapes.Properties, always: true);
        records.Begin(Brt.WsDim);
        Exchange.Put(records, sheet.Cells.Bounds() ?? default);
        records.End();
        Views();
        Format();
        Columns();
        Data();
        Put(SheetShapes.FullCalculation);
        Protection();
        Put(SheetShapes.ProtectedRanges, SheetShapes.Scenarios, FilterShapes.Filter, FilterShapes.SortState, SheetShapes.Consolidation, SheetShapes.CustomViews,
            SheetShapes.MergedCells, SheetShapes.Phonetic, RuleShapes.Format, RuleShapes.Validations, SheetShapes.Links);
        Put(SheetShapes.PrintOptions, always: true);
        Put(SheetShapes.Margins, always: true);
        Put(SheetShapes.PageSetup, SheetShapes.HeaderFooter, SheetShapes.RowBreaks, SheetShapes.ColumnBreaks, SheetShapes.CustomProperties, SheetShapes.Watches,
            SheetShapes.IgnoredErrors, SheetShapes.Drawing, SheetShapes.LegacyDrawing, SheetShapes.LegacyDrawingHF, SheetShapes.Picture, SheetShapes.Objects, SheetShapes.Controls,
            SheetShapes.WebItems, SheetShapes.TableParts);
        End();
    }

    void Chart()
    {
        records.Empty(Brt.BeginSheet);
        Put(ChartSheetShapes.Properties, always: true);
        if (Section("sheetViews") == null)
            root.Add(new XElement("sheetViews", new XElement("sheetView")));
        Put(ChartSheetShapes.Views);
        if (Section("sheetProtection") is { } protection && Exchange.Attribute(protection, "algorithmName") != null)
            ChartSheetShapes.ProtectionIso.Write(records, protection, context);
        Put(ChartSheetShapes.Protection, always: true);
        Put(ChartSheetShapes.CustomViews);
        Put(SheetShapes.Margins, always: true);
        Put(ChartSheetShapes.PageSetup, SheetShapes.HeaderFooter, SheetShapes.Drawing, SheetShapes.LegacyDrawing, SheetShapes.LegacyDrawingHF, SheetShapes.Picture, SheetShapes.WebItems);
        End();
    }

    void Dialog()
    {
        records.Empty(Brt.BeginSheet);
        context.Dialog = true;
        Put(SheetShapes.Properties, always: true);
        context.Dialog = false;
        Views();
        Format();
        Protection();
        Put(SheetShapes.CustomViews);
        Put(SheetShapes.PrintOptions, always: true);
        Put(SheetShapes.Margins, always: true);
        Put(SheetShapes.PageSetup, SheetShapes.HeaderFooter, SheetShapes.Drawing, SheetShapes.LegacyDrawing, SheetShapes.LegacyDrawingHF, SheetShapes.Objects, SheetShapes.Controls);
        End();
    }

    void End()
    {
        SheetShapes.Extensions.WriteChildren(records, new XElement("worksheet", root.Elements().Where(e => e.Name.LocalName == "extLst")), context);
        // Sheets of macros and dialogs have the mark of a sheet under another prefix.
        foreach (var mark in (ReadOnlySpan<string>)["xr:uid", "xr6:uid"])
        {
            if (Exchange.Attribute(root, mark) != null)
            {
                Shape.WriteMark(records, root, context, 0x1000, mark);
                break;
            }
        }
        records.Empty(Brt.EndSheet);
    }

    void Views()
    {
        if (Section("sheetViews") == null)
            root.Add(new XElement("sheetViews", new XElement("sheetView")));
        Put(SheetShapes.Views);
    }

    void Protection()
    {
        // A hash of the newer kind stands in a record of its own before the one all versions read.
        if (Section("sheetProtection") is { } protection && Exchange.Attribute(protection, "algorithmName") != null)
            SheetShapes.ProtectionIso.Write(records, protection, context);
        Put(SheetShapes.Protection, always: true);
    }

    /// <summary>How rows and columns are where nothing is said of them.</summary>
    void Format()
    {
        var format = Section("sheetFormatPr");
        defaultHeight = Twips(Number(format, "defaultRowHeight") ?? 15);
        if (format != null && Exchange.Attribute(format, "x14ac:dyDescent") is { } descent)
        {
            Shape.Alternate(records, 0xE02);
            records.Begin(Brt.WsFmtInfoEx14).U16(Twips(Exchange.Number("dyDescent", descent))).End();
            records.Empty(Brt.ACEnd);
        }
        var levels = (Rows: (int)(Number(format, "outlineLevelRow") ?? 0), Columns: (int)(Number(format, "outlineLevelCol") ?? 0));
        if (sheet.HasCells)
        {
            for (var r = 0; r < sheet.Cells.RowCount; r++)
                levels.Rows = Math.Max(levels.Rows, sheet.Cells.Row(r)?.OutlineLevel ?? 0);
            foreach (var (_, _, look) in columns = ColumnList.Read(sheet).Runs)
                levels.Columns = Math.Max(levels.Columns, look.Level);
        }
        // A sheet that says nothing of its format has columns as wide as the user's Excel gives new sheets.
        var digits = (int)(Number(format, "baseColWidth") ?? (format == null ? sheet.Workbook.Culture.Words.ColumnDigits : 8));
        records.Begin(Brt.WsFmtInfo).U32(Number(format, "defaultColWidth") is { } width ? Width(width) : uint.MaxValue).U16(digits).U16(defaultHeight)
            .U16((Flag(format, "customHeight") ? 1 : 0) | (Flag(format, "zeroHeight") ? 2 : 0) | (Flag(format, "thickTop") ? 4 : 0) | (Flag(format, "thickBottom") ? 8 : 0))
            .U8(Math.Clamp(levels.Rows, 0, 7)).U8(Math.Clamp(levels.Columns, 0, 7)).End();
    }

    List<(int First, int Last, ColumnLook Look)> columns = [];

    /// <summary>A width in the 256ths of a digit the format counts in.</summary>
    static uint Width(double digits) => (uint)Math.Clamp(Math.Round(digits * 256), 0, ushort.MaxValue);

    void Columns()
    {
        if (columns.Count == 0)
            return;
        records.Empty(Brt.BeginColInfos);
        foreach (var (first, last, look) in columns)
        {
            records.Begin(Brt.ColInfo).I32(first).I32(last).U32(Width(look.Width ?? sheet.DefaultWidth)).I32(look.Style)
                .U16((look.Hidden ? 1 : 0) | (look.Custom ? 2 : 0) | (look.BestFit ? 4 : 0) | (look.Phonetic ? 8 : 0) | (look.Level & 7) << 8 | (look.Collapsed ? 0x1000 : 0)).End();
        }
        records.Empty(Brt.EndColInfos);
    }
}
