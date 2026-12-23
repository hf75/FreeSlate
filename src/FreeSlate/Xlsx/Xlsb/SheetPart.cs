using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>What the conversion of one sheet needs from the rest of the workbook.</summary>
sealed class SheetContext
{
    public required Book Book;
    public required IReadOnlyList<string> RunFonts;
    public required Diagnostics Diagnostics;

    /// <summary>The sheet's place among the workbook's sheets.</summary>
    public int Index;

    /// <summary>The root element: worksheet, xm:macrosheet or dialogsheet.</summary>
    public string Root = "worksheet";

    /// <summary>The part's kind for diagnostics.</summary>
    public string Kind = "worksheet";
}

/// <summary>
/// A worksheet, macro sheet or dialog sheet part ([MS-XLSB] 2.1.7.62, 2.1.7.32, 2.1.7.20) as the markup Excel writes for
/// it: the sheet's properties, views and format, its columns, the cells row by row with their formulas, then
/// protection, filters, merged cells, rules, validations, links, print settings and the parts the sheet refers to.
/// </summary>
static partial class SheetPart
{
    const int ShortBlank = 12, ShortRk = 13, ShortError = 14, ShortBool = 15, ShortReal = 16, ShortSt = 17, ShortIsst = 18;

    static readonly string[] Panes = ["bottomRight", "topRight", "bottomLeft", "topLeft"];

    static readonly string[] Views = ["normal", "pageBreakPreview", "pageLayout"];

    /// <summary>A formula cell waiting for the record after it, which may make it the first cell of a group.</summary>
    sealed class Master
    {
        public int Row, Column, Style;
        public bool Phonetic, AlwaysCalc;
        public int CellMeta, ValueMeta;
        public string? Type, Value;
    }

    public static byte[] ToXml(byte[] part, SheetContext context)
    {
        var book = context.Book;
        var diagnostics = context.Diagnostics;
        book.Sheet = context.Index;
        var xml = new Markup();
        xml.Start(context.Root);
        if (context.Root == "xm:macrosheet")
            xml.Attr("xmlns", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
        else
            xml.Attr("xmlns", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
        xml.Attr("xmlns:r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
            .Attr("xmlns:mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
            .Attr("mc:Ignorable", "x14ac xr xr2 xr3")
            .Attr("xmlns:x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac");
        if (context.Root == "xm:macrosheet")
            xml.Attr("xmlns:xm", "http://schemas.microsoft.com/office/excel/2006/main");
        xml.Attr("xmlns:xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision")
            .Attr("xmlns:xr2", "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2")
            .Attr("xmlns:xr3", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3")
            .Attr("xr:uid", SheetUid(part) ?? MadeUid(context.Index));
        var root = xml.Depth;

        var reader = new RecordReader(part);
        var depths = new Stack<int>();
        string? pendingUid = null, uid = null, pendingList = null;
        int? pendingDescent = null;
        string? sheetDescent = null;
        var defaultRowHeight = 300;
        int cellMeta = 0, valueMeta = 0;
        int row = -1, column = -1;
        var sheetData = -1;
        var hyperlinks = -1;
        Master? master = null;
        var shared = new Dictionary<(int, int), int>();
        var groups = new HashSet<(int, int)>();
        string? protectionIso = null;
        var extensions = new List<string>();
        var rule = new RuleState();
        while (reader.Read())
        {
            var type = reader.Type;
            var data = reader.Data;
            if (type is not (Brt.ACBegin or Brt.ACEnd or Brt.Uid or Brt.DValList))
            {
                uid = pendingUid;
                pendingUid = null;
            }
            if (hyperlinks >= 0 && type is not (Brt.HLink or Brt.ACBegin or Brt.ACEnd or Brt.Uid))
            {
                xml.EndTo(hyperlinks);
                hyperlinks = -1;
            }
            if (master != null && type is not (Brt.ShrFmla or Brt.ArrFmla or Brt.Table))
            {
                diagnostics.Note(context.Kind, "a formula refers to a group that is not there");
                Cell(xml, master.Row, master.Column, master.Style, master.Type, master.Value, null, master.CellMeta, master.ValueMeta, master.Phonetic);
                master = null;
            }
            switch (type)
            {
                case Brt.BeginSheet:
                case Brt.EndSheet:
                case Brt.ACBegin:
                case Brt.ACEnd:
                case Brt.FRTBegin:
                case Brt.FRTEnd:
                    break;
                case Brt.Uid:
                    if (data.Left >= 16)
                    {
                        var guid = new Guid(data.Bytes(16));
                        pendingUid = guid == Guid.Empty ? null : WorkbookPart.GuidText(guid);
                    }
                    break;
                case Brt.WsProp:
                    SheetProperties(xml, ref data);
                    break;
                case Brt.WsDim:
                    xml.Start("dimension").Attr("ref", Rfx(ref data)).End();
                    break;
                case Brt.BeginWsViews:
                    depths.Push(xml.Depth);
                    xml.Start("sheetViews");
                    break;
                case Brt.BeginWsView:
                    depths.Push(xml.Depth);
                    SheetView(xml, ref data);
                    break;
                case Brt.Pane:
                    Pane(xml, ref data);
                    break;
                case Brt.Sel:
                    Selection(xml, ref data);
                    break;
                case Brt.EndWsView:
                case Brt.EndWsViews:
                case Brt.EndColInfos:
                case Brt.EndMergeCells:
                case Brt.EndConditionalFormatting:
                case Brt.EndCFRule:
                case Brt.EndColorScale:
                case Brt.EndDatabar:
                case Brt.EndIconSet:
                case Brt.EndDVals:
                case Brt.EndHeaderFooter:
                case Brt.EndRwBrk:
                case Brt.EndColBrk:
                case Brt.EndCellIgnoreECs:
                case Brt.EndListParts:
                case Brt.EndAFilter:
                case Brt.EndFilterColumn:
                case Brt.EndFilters:
                case Brt.EndCustomFilters:
                case Brt.EndSortState:
                case Brt.EndScenMan:
                case Brt.EndSct:
                case Brt.EndCellWatches:
                case Brt.EndUserShViews:
                case Brt.EndUserShView:
                case Brt.EndOleObjects:
                case Brt.EndActiveXControls:
                case Brt.EndDCon:
                    if (depths.Count > 0)
                        xml.EndTo(depths.Pop());
                    break;
                case Brt.WsFmtInfoEx14:
                case Brt.RwDescent:
                    {
                        var descent = data.U16();
                        if (type == Brt.RwDescent)
                            pendingDescent = descent;
                        else
                            sheetDescent = Points(descent);
                        break;
                    }
                case Brt.WsFmtInfo:
                    defaultRowHeight = SheetFormat(xml, ref data, sheetDescent);
                    break;
                case Brt.BeginColInfos:
                    depths.Push(xml.Depth);
                    xml.Start("cols");
                    break;
                case Brt.ColInfo:
                    ColumnInfo(xml, ref data);
                    break;
                case Brt.BeginSheetData:
                    sheetData = xml.Depth;
                    xml.Start("sheetData");
                    break;
                case Brt.EndSheetData:
                    if (sheetData >= 0)
                        xml.EndTo(sheetData);
                    sheetData = -1;
                    break;
                case Brt.RowHdr:
                    if (sheetData < 0)
                        throw new InvalidDataException("A row stands outside the sheet's cells.");
                    xml.EndTo(sheetData + 1);
                    row = Row(xml, ref data, defaultRowHeight, pendingDescent);
                    pendingDescent = null;
                    column = -1;
                    break;
                case Brt.CellMeta:
                    cellMeta = data.I32();
                    break;
                case Brt.ValueMeta:
                    valueMeta = data.I32();
                    break;
                case Brt.CellBlank or Brt.CellRk or Brt.CellError or Brt.CellBool or Brt.CellReal or Brt.CellSt or Brt.CellIsst or Brt.CellRString:
                case ShortBlank or ShortRk or ShortError or ShortBool or ShortReal or ShortSt or ShortIsst:
                case Brt.FmlaString or Brt.FmlaNum or Brt.FmlaBool or Brt.FmlaError:
                    {
                        if (row < 0 || sheetData < 0)
                            throw new InvalidDataException("A cell stands outside a row.");
                        var isShort = type is >= ShortBlank and <= ShortIsst;
                        column = isShort ? column + 1 : data.I32();
                        if (column < 0 || column >= Grid.Columns)
                            throw new InvalidDataException("A cell stands outside the sheet's columns.");
                        var word = data.U32();
                        var style = (int)(word & 0xFFFFFF);
                        var phonetic = (word & 0x1000000) != 0;
                        master = CellRecord(xml, ref data, type, row, column, style, phonetic, cellMeta, valueMeta, context, shared, groups);
                        cellMeta = valueMeta = 0;
                        break;
                    }
                case Brt.ShrFmla:
                case Brt.ArrFmla:
                case Brt.Table:
                    {
                        if (master == null)
                        {
                            diagnostics.Note(context.Kind, "a formula group stands without its first cell");
                            break;
                        }
                        var m = master;
                        master = null;
                        var f = Group(ref data, type, m, context, shared, groups);
                        Cell(xml, m.Row, m.Column, m.Style, m.Type, m.Value, f, m.CellMeta, m.ValueMeta, m.Phonetic);
                        break;
                    }
                case Brt.SheetCalcProp:
                    if ((data.U8() & 1) != 0)
                        xml.Start("sheetCalcPr").Attr("fullCalcOnLoad", "1").End();
                    break;
                case Brt.SheetProtectionIso:
                    protectionIso = ProtectionIso(ref data);
                    break;
                case Brt.SheetProtection:
                    SheetProtection(xml, ref data, protectionIso);
                    protectionIso = null;
                    break;
                case Brt.RangeProtectionIso:
                    protectionIso = ProtectionIso(ref data);
                    break;
                case Brt.RangeProtection:
                    RangeProtection(xml, ref data, protectionIso, root);
                    protectionIso = null;
                    break;
                case Brt.BeginMergeCells:
                    depths.Push(xml.Depth);
                    xml.Start("mergeCells").Attr("count", data.U32());
                    break;
                case Brt.MergeCell:
                    {
                        var (r1, r2, c1, c2) = (data.I32(), data.I32(), data.I32(), data.I32());
                        xml.Start("mergeCell").Attr("ref", WorkbookPart.Range(r1, c1, r2, c2)).End();
                        break;
                    }
                case Brt.PhoneticInfo:
                    {
                        var font = data.U16();
                        var kind = data.U32();
                        var alignment = data.U32();
                        xml.Start("phoneticPr").Attr("fontId", font);
                        if (kind != 1)
                            xml.Attr("type", kind switch { 0 => "halfwidthKatakana", 2 => "Hiragana", _ => "noConversion" });
                        if (alignment != 1)
                            xml.Attr("alignment", alignment switch { 0 => "noControl", 2 => "center", _ => "distributed" });
                        xml.End();
                        break;
                    }
                case Brt.BeginConditionalFormatting:
                case Brt.BeginCFRule:
                case Brt.BeginColorScale:
                case Brt.BeginDatabar:
                case Brt.BeginIconSet:
                case Brt.CFVO:
                case Brt.Color:
                case Brt.CFRuleExt:
                    Rule(xml, ref data, type, context, depths, rule);
                    break;
                case Brt.BeginDVals:
                    {
                        depths.Push(xml.Depth);
                        var flags = data.U16();
                        var left = data.U32();
                        var top = data.U32();
                        data.Skip(4);
                        var count = data.U32();
                        xml.Start("dataValidations").Flag("disablePrompts", (flags & 1) != 0).Attr("xWindow", left, 0u).Attr("yWindow", top, 0u).Attr("count", count);
                        break;
                    }
                case Brt.DValList:
                    pendingList = data.Text();
                    break;
                case Brt.DVal:
                    Validation(xml, ref data, context, uid, pendingList);
                    pendingList = null;
                    break;
                case Brt.HLink:
                    {
                        if (hyperlinks < 0)
                        {
                            hyperlinks = xml.Depth;
                            xml.Start("hyperlinks");
                        }
                        var reference = Rfx(ref data);
                        var id = data.NullableText();
                        var location = data.Text();
                        var tooltip = data.Text();
                        var display = data.Text();
                        xml.Start("hyperlink").Attr("ref", reference).Attr("r:id", string.IsNullOrEmpty(id) ? null : id)
                            .Escaped("location", location.Length > 0 ? location : null).Escaped("tooltip", tooltip.Length > 0 ? tooltip : null)
                            .Escaped("display", display.Length > 0 ? display : null).Attr("xr:uid", uid).End();
                        break;
                    }
                case Brt.PrintOptions:
                    {
                        // Bit 4 says the grid lines were set (gridLinesSet, true unless written): alone it makes no element.
                        var flags = data.U16();
                        if ((flags & 0x1F) == 16)
                            break;
                        xml.Start("printOptions").Flag("horizontalCentered", (flags & 1) != 0).Flag("verticalCentered", (flags & 2) != 0)
                            .Flag("headings", (flags & 4) != 0).Flag("gridLines", (flags & 8) != 0).Flag("gridLinesSet", (flags & 16) != 0, true).End();
                        break;
                    }
                case Brt.Margins:
                    xml.Start("pageMargins").Attr("left", Markup.Margin(data.F64())).Attr("right", Markup.Margin(data.F64())).Attr("top", Markup.Margin(data.F64())).Attr("bottom", Markup.Margin(data.F64()))
                        .Attr("header", Markup.Margin(data.F64())).Attr("footer", Markup.Margin(data.F64())).End();
                    break;
                case Brt.PageSetup:
                    PageSetup(xml, ref data);
                    break;
                case Brt.BeginHeaderFooter:
                    {
                        depths.Push(xml.Depth);
                        var flags = data.U16();
                        xml.Start("headerFooter").Flag("differentOddEven", (flags & 1) != 0).Flag("differentFirst", (flags & 2) != 0)
                            .Flag("scaleWithDoc", (flags & 4) != 0, true).Flag("alignWithMargins", (flags & 8) != 0, true);
                        string[] names = ["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"];
                        foreach (var name in names)
                        {
                            var text = data.Left >= 4 ? data.NullableText() : null;
                            if (!string.IsNullOrEmpty(text))
                                xml.TextElement(name, text);
                        }
                        break;
                    }
                case Brt.BeginRwBrk:
                case Brt.BeginColBrk:
                    {
                        depths.Push(xml.Depth);
                        var count = data.U32();
                        var manual = data.U32();
                        xml.Start(type == Brt.BeginRwBrk ? "rowBreaks" : "colBreaks").Attr("count", count).Attr("manualBreakCount", manual);
                        break;
                    }
                case Brt.Brk:
                    {
                        var at = data.U32();
                        var first = data.U32();
                        var last = data.U32();
                        var manual = data.U32();
                        var pivot = data.U32();
                        xml.Start("brk").Attr("id", at, 0u).Attr("min", first, 0u).Attr("max", last, 0u).Flag("man", manual != 0).Flag("pt", pivot != 0).End();
                        break;
                    }
                case Brt.BeginCellIgnoreECs:
                    depths.Push(xml.Depth);
                    xml.Start("ignoredErrors");
                    break;
                case Brt.CellIgnoreEC:
                    {
                        var flags = data.U32();
                        var sqref = Sqref(ref data);
                        xml.Start("ignoredError").Attr("sqref", sqref).Flag("evalError", (flags & 1) != 0).Flag("twoDigitTextYear", (flags & 32) != 0)
                            .Flag("numberStoredAsText", (flags & 4) != 0).Flag("formula", (flags & 16) != 0).Flag("formulaRange", (flags & 8) != 0)
                            .Flag("unlockedFormula", (flags & 64) != 0).Flag("emptyCellReference", (flags & 2) != 0).Flag("listDataValidation", (flags & 128) != 0)
                            .Flag("calculatedColumn", (flags & 256) != 0).End();
                        break;
                    }
                case Brt.BeginCellWatches:
                    depths.Push(xml.Depth);
                    xml.Start("cellWatches");
                    break;
                case Brt.CellWatch:
                    {
                        var (r, c) = (data.I32(), data.I32());
                        xml.Start("cellWatch").Attr("r", WorkbookPart.Range(r, c, r, c)).End();
                        break;
                    }
                case Brt.Drawing:
                    xml.Start("drawing").Attr("r:id", data.Text()).End();
                    break;
                case Brt.LegacyDrawing:
                    xml.Start("legacyDrawing").Attr("r:id", data.Text()).End();
                    break;
                case Brt.LegacyDrawingHF:
                    xml.Start("legacyDrawingHF").Attr("r:id", data.Text()).End();
                    break;
                case Brt.BkHim:
                    xml.Start("picture").Attr("r:id", data.Text()).End();
                    break;
                case Brt.BeginListParts:
                    depths.Push(xml.Depth);
                    xml.Start("tableParts").Attr("count", data.U32());
                    break;
                case Brt.ListPart:
                    xml.Start("tablePart").Attr("r:id", data.Text()).End();
                    break;
                case Brt.BeginAFilter:
                case Brt.BeginFilterColumn:
                case Brt.BeginFilters:
                case Brt.Filter:
                case Brt.AFilterDateGroupItem:
                case Brt.BeginCustomFilters:
                case Brt.CustomFilter:
                case Brt.Top10Filter:
                case Brt.DynamicFilter:
                case Brt.ColorFilter:
                case Brt.IconFilter:
                case Brt.BeginSortState:
                case Brt.BeginSortCond:
                case Brt.EndSortCond:
                    Filter(xml, ref data, type, depths);
                    break;
                default:
                    if (!Extension(xml, ref data, type, context, extensions))
                        diagnostics.Skipped(context.Kind, type);
                    break;
            }
        }
        if (master != null)
            Cell(xml, master.Row, master.Column, master.Style, master.Type, master.Value, null, master.CellMeta, master.ValueMeta, master.Phonetic);
        xml.EndTo(root);
        if (extensions.Count > 0)
        {
            xml.Start("extLst");
            foreach (var extension in extensions)
                xml.Raw(extension);
            xml.End();
        }
        return xml.ToArray();
    }

    /// <summary>The sheet's own identifier: the BrtUid that stands last, before the sheet's end.</summary>
    /// <summary>
    /// The identity Excel gives a sheet whose part has none: its place among the workbook's sheets, counted from zero, in
    /// the ninth and tenth byte of an otherwise fixed one ({00000000-0001-0000-0100-000000000000} for the second sheet).
    /// </summary>
    internal static string? MadeUid(int index)
    {
        if (index < 0)
            return null;
        Span<byte> bytes = stackalloc byte[16];
        bytes[4] = 1;
        bytes[8] = (byte)index;
        bytes[9] = (byte)(index >> 8);
        return WorkbookPart.GuidText(new Guid(bytes));
    }

    internal static string? SheetUid(byte[] part)
    {
        var reader = new RecordReader(part);
        string? pending = null, found = null;
        while (reader.Read())
        {
            switch (reader.Type)
            {
                case Brt.Uid:
                    {
                        var data = reader.Data;
                        if (data.Left >= 16)
                        {
                            var guid = new Guid(data.Bytes(16));
                            pending = guid == Guid.Empty ? null : WorkbookPart.GuidText(guid);
                        }
                        break;
                    }
                case Brt.ACBegin:
                case Brt.ACEnd:
                    break;
                case Brt.EndSheet:
                    found = pending;
                    break;
                default:
                    pending = null;
                    break;
            }
        }
        return found;
    }

    static void SheetProperties(Markup xml, ref Fields data)
    {
        var b0 = data.U8();
        var b1 = data.U8();
        var b2 = data.U8();
        var flags = b0 | (b1 << 8) | (b2 << 16);
        var color = data.Bytes(8).ToArray();
        var syncRow = data.I32();
        var syncColumn = data.I32();
        var codeName = data.Left >= 4 ? data.Text() : "";
        var autoBreaks = (flags & 1) != 0;
        var published = (flags & 8) != 0;
        var applyStyles = (flags & 0x20) != 0;
        var summaryBelow = (flags & 0x40) != 0;
        var summaryRight = (flags & 0x80) != 0;
        var fitToPage = (flags & 0x100) != 0;
        var outlineSymbols = (flags & 0x400) != 0;
        var syncHorizontal = (flags & 0x1000) != 0;
        var syncVertical = (flags & 0x2000) != 0;
        var transitionEvaluation = (flags & 0x4000) != 0;
        var transitionEntry = (flags & 0x8000) != 0;
        var filterMode = (flags & 0x10000) != 0;
        var conditionsCalculation = (flags & 0x20000) != 0;
        var tab = !((color[0] >> 1) == 0 && color[1] == 64) && !((color[0] >> 1) == 1 && color[1] == 64);
        var outline = !summaryBelow || !summaryRight || applyStyles || !outlineSymbols;
        var setup = !autoBreaks || fitToPage;
        var attributes = syncHorizontal || syncVertical || transitionEvaluation || transitionEntry || !published || filterMode
            || !conditionsCalculation || codeName.Length > 0;
        if (!tab && !outline && !setup && !attributes)
            return;
        xml.Start("sheetPr").Flag("syncHorizontal", syncHorizontal).Flag("syncVertical", syncVertical);
        if ((syncHorizontal || syncVertical) && syncRow >= 0 && syncColumn >= 0)
            xml.Attr("syncRef", WorkbookPart.Range(syncRow, syncColumn, syncRow, syncColumn));
        xml.Flag("transitionEvaluation", transitionEvaluation).Flag("transitionEntry", transitionEntry).Flag("published", published, true)
            .Escaped("codeName", codeName.Length > 0 ? codeName : null).Flag("filterMode", filterMode)
            .Flag("enableFormatConditionsCalculation", conditionsCalculation, true);
        if (tab)
            StylesPart.Color(xml, "tabColor", color);
        if (outline)
            xml.Start("outlinePr").Flag("applyStyles", applyStyles).Flag("summaryBelow", summaryBelow, true).Flag("summaryRight", summaryRight, true)
                .Flag("showOutlineSymbols", outlineSymbols, true).End();
        if (setup)
            xml.Start("pageSetUpPr").Flag("autoPageBreaks", autoBreaks, true).Flag("fitToPage", fitToPage).End();
        xml.End();
    }

    static void SheetView(Markup xml, ref Fields data)
    {
        var flags = data.U16();
        var view = data.I32();
        var top = data.I32();
        var left = data.I32();
        var gridColor = data.U8();
        data.Skip(3);
        var scale = data.U16();
        var normal = data.U16();
        var breakPreview = data.U16();
        var layout = data.U16();
        var window = data.U32();
        xml.Start("sheetView").Flag("windowProtection", (flags & 1) != 0).Flag("showFormulas", (flags & 2) != 0)
            .Flag("showGridLines", (flags & 4) != 0, true).Flag("showRowColHeaders", (flags & 8) != 0, true).Flag("showZeros", (flags & 16) != 0, true)
            .Flag("rightToLeft", (flags & 32) != 0).Flag("tabSelected", (flags & 64) != 0).Flag("showRuler", (flags & 128) != 0, true)
            .Flag("showOutlineSymbols", (flags & 256) != 0, true).Flag("defaultGridColor", (flags & 512) != 0, true)
            .Flag("showWhiteSpace", (flags & 1024) == 0, true);
        if (view is > 0 and < 3)
            xml.Attr("view", Views[view]);
        if (top > 0 || left > 0)
            xml.Attr("topLeftCell", WorkbookPart.Range(top, left, top, left));
        xml.Attr("colorId", gridColor, 64).Attr("zoomScale", scale, 100).Attr("zoomScaleNormal", normal, 0)
            .Attr("zoomScaleSheetLayoutView", breakPreview, 0).Attr("zoomScalePageLayoutView", layout, 0).Attr("workbookViewId", window);
    }

    static void Pane(Markup xml, ref Fields data)
    {
        var x = data.F64();
        var y = data.F64();
        var top = data.I32();
        var left = data.I32();
        var active = data.I32();
        var flags = data.U8();
        xml.Start("pane").Attr("xSplit", x, 0).Attr("ySplit", y, 0);
        if (top > 0 || left > 0)
            xml.Attr("topLeftCell", WorkbookPart.Range(top, left, top, left));
        if (active is >= 0 and < 3)
            xml.Attr("activePane", Panes[active]);
        if ((flags & 1) != 0)
            xml.Attr("state", (flags & 2) != 0 ? "frozen" : "frozenSplit");
        xml.End();
    }

    static void Selection(Markup xml, ref Fields data)
    {
        var pane = data.I32();
        var row = data.I32();
        var column = data.I32();
        var index = data.I32();
        var sqref = Sqref(ref data);
        var active = WorkbookPart.Range(row, column, row, column);
        if (pane == 3 && active == "A1" && index == 0 && sqref == "A1")
            return;
        xml.Start("selection");
        if (pane is >= 0 and < 3)
            xml.Attr("pane", Panes[pane]);
        if (active != "A1")
            xml.Attr("activeCell", active);
        xml.Attr("activeCellId", index, 0);
        if (sqref != "A1")
            xml.Attr("sqref", sqref);
        xml.End();
    }

    /// <summary>The sheet's format; returns the default row height in twips.</summary>
    static int SheetFormat(Markup xml, ref Fields data, string? descent)
    {
        var width = data.U32();
        var baseWidth = data.U16();
        var height = data.U16();
        var flags = data.U16();
        var rowLevels = data.U8();
        var columnLevels = data.U8();
        xml.Start("sheetFormatPr").Attr("baseColWidth", baseWidth, 8);
        if (width != uint.MaxValue)
            xml.Attr("defaultColWidth", width / 256.0);
        xml.Attr("defaultRowHeight", height / 20.0).Flag("customHeight", (flags & 1) != 0).Flag("zeroHeight", (flags & 2) != 0)
            .Flag("thickTop", (flags & 4) != 0).Flag("thickBottom", (flags & 8) != 0).Attr("outlineLevelRow", rowLevels, 0)
            .Attr("outlineLevelCol", columnLevels, 0).Attr("x14ac:dyDescent", descent).End();
        return height;
    }

    static void ColumnInfo(Markup xml, ref Fields data)
    {
        var first = data.I32();
        var last = data.I32();
        var width = data.U32();
        var style = data.U32();
        var flags = data.U16();
        if (first < 0 || last < first || last >= Grid.Columns)
            throw new InvalidDataException("A column's range is out of the sheet.");
        xml.Start("col").Attr("min", first + 1).Attr("max", last + 1).Attr("width", width / 256.0).Attr("style", style, 0u)
            .Flag("hidden", (flags & 1) != 0).Flag("bestFit", (flags & 4) != 0).Flag("customWidth", (flags & 2) != 0)
            .Flag("phonetic", (flags & 8) != 0).Attr("outlineLevel", (flags >> 8) & 7, 0).Flag("collapsed", (flags & 0x1000) != 0).End();
    }

    /// <summary>A row's start tag; returns its index.</summary>
    static int Row(Markup xml, ref Fields data, int defaultHeight, int? descent)
    {
        var row = data.I32();
        var style = data.U32();
        var height = data.U16();
        var thick = data.U8();
        var flags = data.U8();
        var more = data.U8();
        var count = data.U32();
        if (row < 0 || row >= Grid.Rows)
            throw new InvalidDataException("A row is out of the sheet.");
        if (count > 16 || count * 8 > (uint)data.Left)
            throw new InvalidDataException("A row's column spans are damaged.");
        var spans = new StringBuilder();
        for (var i = 0; i < count; i++)
        {
            var first = data.I32();
            var last = data.I32();
            if (spans.Length > 0)
                spans.Append(' ');
            spans.Append((first + 1).ToString(CultureInfo.InvariantCulture)).Append(':').Append((last + 1).ToString(CultureInfo.InvariantCulture));
        }
        var level = flags & 7;
        var collapsed = (flags & 8) != 0;
        var hidden = (flags & 16) != 0;
        var customHeight = (flags & 32) != 0;
        var customFormat = (flags & 64) != 0;
        xml.Start("row").Attr("r", row + 1).Attr("spans", spans.Length > 0 ? spans.ToString() : null);
        if (customFormat)
            xml.Attr("s", style).Attr("customFormat", "1");
        if (customHeight || height != defaultHeight)
            xml.Attr("ht", height / 20.0);
        xml.Flag("hidden", hidden).Flag("customHeight", customHeight).Attr("outlineLevel", level, 0).Flag("collapsed", collapsed)
            .Flag("thickTop", (thick & 1) != 0).Flag("thickBot", (thick & 2) != 0).Flag("ph", (more & 1) != 0);
        if (descent is { } d)
            xml.Attr("x14ac:dyDescent", Points(d));
        return row;
    }

    /// <summary>Writes a cell, or returns it as the first cell of a formula group whose record follows.</summary>
    static Master? CellRecord(Markup xml, ref Fields data, int type, int row, int column, int style, bool phonetic, int cellMeta, int valueMeta,
        SheetContext context, Dictionary<(int, int), int> shared, HashSet<(int, int)> groups)
    {
        string? kind = null, value = null;
        switch (type)
        {
            case Brt.CellBlank:
            case ShortBlank:
                break;
            case Brt.CellRk:
            case ShortRk:
                value = Number(Rk(data.U32()));
                break;
            case Brt.CellError:
            case ShortError:
                kind = "e";
                value = FormulaReader.Error(data.U8());
                break;
            case Brt.CellBool:
            case ShortBool:
                kind = "b";
                value = data.U8() != 0 ? "1" : "0";
                break;
            case Brt.CellReal:
            case ShortReal:
                value = Number(data.F64());
                break;
            case Brt.CellIsst:
            case ShortIsst:
                kind = "s";
                value = data.U32().ToString(CultureInfo.InvariantCulture);
                break;
            case Brt.CellSt:
            case ShortSt:
                {
                    var text = data.Text();
                    xml.Start("c").Attr("r", WorkbookPart.Range(row, column, row, column)).Attr("s", style, 0).Attr("t", "inlineStr")
                        .Attr("cm", cellMeta, 0).Attr("vm", valueMeta, 0).Flag("ph", phonetic).Start("is").TextElement("t", text).End().End();
                    return null;
                }
            case Brt.CellRString:
                xml.Start("c").Attr("r", WorkbookPart.Range(row, column, row, column)).Attr("s", style, 0).Attr("t", "inlineStr")
                    .Attr("cm", cellMeta, 0).Attr("vm", valueMeta, 0).Flag("ph", phonetic).Start("is");
                StringsPart.RichText(xml, ref data, context.RunFonts);
                xml.End().End();
                return null;
            default:
                {
                    switch (type)
                    {
                        case Brt.FmlaString:
                            kind = "str";
                            value = data.Text();
                            break;
                        case Brt.FmlaNum:
                            value = Number(data.F64());
                            break;
                        case Brt.FmlaBool:
                            kind = "b";
                            value = data.U8() != 0 ? "1" : "0";
                            break;
                        default:
                            kind = "e";
                            value = FormulaReader.Error(data.U8());
                            break;
                    }
                    var flags = data.U16();
                    var alwaysCalc = (flags & 2) != 0;
                    var cce = data.Count();
                    var rgce = data.Bytes(cce);
                    var cb = data.Count();
                    var extra = data.Bytes(cb);
                    if (rgce.Length == 5 && rgce[0] == 0x01 && extra.Length >= 4)
                    {
                        // PtgExp: the cell belongs to a group whose first cell it names.
                        var firstRow = BinaryPrimitives.ReadInt32LittleEndian(rgce[1..]);
                        var firstColumn = BinaryPrimitives.ReadInt32LittleEndian(extra);
                        if (firstRow == row && firstColumn == column)
                            return new Master
                            {
                                Row = row, Column = column, Style = style, Phonetic = phonetic, AlwaysCalc = alwaysCalc,
                                CellMeta = cellMeta, ValueMeta = valueMeta, Type = kind, Value = value,
                            };
                        string? follower = null;
                        if (shared.TryGetValue((firstRow, firstColumn), out var si))
                            follower = "<f t=\"shared\"" + (alwaysCalc ? " ca=\"1\"" : "") + " si=\"" + si.ToString(CultureInfo.InvariantCulture) + "\"/>";
                        else if (!groups.Contains((firstRow, firstColumn)))
                            context.Diagnostics.Note(context.Kind, "a formula refers to a group that is not there");
                        Cell(xml, row, column, style, kind, value, follower, cellMeta, valueMeta, phonetic);
                        return null;
                    }
                    string formula;
                    try
                    {
                        formula = FormulaReader.Read(rgce, extra, context.Book, row, column, FormulaPlace.Cell);
                    }
                    catch (InvalidDataException e)
                    {
                        context.Diagnostics.Note(context.Kind, e.Message);
                        formula = "#REF!";
                    }
                    var markup = "<f" + (alwaysCalc ? " ca=\"1\"" : "") + ">" + WorkbookPart.FormulaContent(formula) + "</f>";
                    Cell(xml, row, column, style, kind, value, markup, cellMeta, valueMeta, phonetic);
                    return null;
                }
        }
        Cell(xml, row, column, style, kind, value, null, cellMeta, valueMeta, phonetic);
        return null;
    }

    /// <summary>The formula element of a group's first cell: a shared formula, an array formula or a data table.</summary>
    static string Group(ref Fields data, int type, Master master, SheetContext context, Dictionary<(int, int), int> shared, HashSet<(int, int)> groups)
    {
        var (r1, r2, c1, c2) = (data.I32(), data.I32(), data.I32(), data.I32());
        var reference = WorkbookPart.Range(r1, c1, r2, c2);
        var key = (master.Row, master.Column);
        var ca = master.AlwaysCalc ? " ca=\"1\"" : "";
        switch (type)
        {
            case Brt.ShrFmla:
                {
                    var si = shared.Count;
                    shared[key] = si;
                    var text = Formula(ref data, context, master.Row, master.Column, FormulaPlace.Shared);
                    return "<f t=\"shared\" ref=\"" + reference + "\"" + ca + " si=\"" + si.ToString(CultureInfo.InvariantCulture) + "\">"
                        + WorkbookPart.FormulaContent(text) + "</f>";
                }
            case Brt.ArrFmla:
                {
                    groups.Add(key);
                    var flags = data.U8();
                    var text = Formula(ref data, context, master.Row, master.Column, FormulaPlace.Cell);
                    return "<f t=\"array\"" + ((flags & 1) != 0 ? " aca=\"1\"" : "") + " ref=\"" + reference + "\"" + ca + ">"
                        + WorkbookPart.FormulaContent(text) + "</f>";
                }
            default:
                {
                    groups.Add(key);
                    var (row1, column1, row2, column2) = (data.I32(), data.I32(), data.I32(), data.I32());
                    var flags = data.U8();
                    var two = (flags & 2) != 0;
                    var markup = new StringBuilder("<f t=\"dataTable\" ref=\"").Append(reference).Append('"');
                    if (two)
                        markup.Append(" dt2D=\"1\"");
                    if ((flags & 1) != 0)
                        markup.Append(" dtr=\"1\"");
                    if ((flags & 4) != 0)
                        markup.Append(" del1=\"1\"");
                    if ((flags & 8) != 0)
                        markup.Append(" del2=\"1\"");
                    markup.Append(" r1=\"").Append(WorkbookPart.Range(row1, column1, row1, column1)).Append('"');
                    if (two)
                        markup.Append(" r2=\"").Append(WorkbookPart.Range(row2, column2, row2, column2)).Append('"');
                    if ((flags & 16) != 0 || master.AlwaysCalc)
                        markup.Append(" ca=\"1\"");
                    return markup.Append("/>").ToString();
                }
        }
    }

    /// <summary>A parsed formula of the form cce, rgce, cb, rgcb read as text for the given cell.</summary>
    internal static string Formula(ref Fields data, SheetContext context, int row, int column, FormulaPlace place)
    {
        var cce = data.Count();
        var rgce = data.Bytes(cce);
        var cb = data.Left >= 4 ? data.Count() : 0;
        var extra = data.Bytes(cb);
        try
        {
            return FormulaReader.Read(rgce, extra, context.Book, row, column, place);
        }
        catch (InvalidDataException e)
        {
            context.Diagnostics.Note(context.Kind, e.Message);
            return "#REF!";
        }
    }

    static void Cell(Markup xml, int row, int column, int style, string? kind, string? value, string? formula, int cellMeta, int valueMeta, bool phonetic)
    {
        xml.Start("c").Attr("r", WorkbookPart.Range(row, column, row, column)).Attr("s", style, 0).Attr("t", kind).Attr("cm", cellMeta, 0)
            .Attr("vm", valueMeta, 0).Flag("ph", phonetic);
        if (formula != null)
            xml.Raw(formula);
        if (value != null)
        {
            xml.Start("v");
            if (value.Length > 0)
                xml.Text(kind == "str" ? Strings.XString.Encode(value) : value);
            else
                xml.Raw("");
            xml.End();
        }
        xml.End();
    }

    static string? ProtectionIso(ref Fields data)
    {
        // The hash, salt and algorithm of a protection's password (IsoPasswordData).
        var spins = data.U32();
        var rest = data.Rest;
        return spins.ToString(CultureInfo.InvariantCulture) + "|" + Convert.ToBase64String(rest);
    }

    static void SheetProtection(Markup xml, ref Fields data, string? iso)
    {
        var password = data.U16();
        var values = new uint[16];
        for (var i = 0; i < values.Length && data.Left >= 4; i++)
            values[i] = data.U32();
        if (values[0] == 0 && password == 0 && iso == null)
            return;
        xml.Start("sheetProtection");
        if (password != 0)
            xml.Attr("password", password.ToString("X4", CultureInfo.InvariantCulture));
        IsoAttributes(xml, iso);
        // The record keeps what protection allows; the markup what it locks.
        xml.Flag("sheet", values[0] != 0).Flag("objects", values[1] == 0).Flag("scenarios", values[2] == 0)
            .Flag("formatCells", values[3] == 0, true).Flag("formatColumns", values[4] == 0, true).Flag("formatRows", values[5] == 0, true)
            .Flag("insertColumns", values[6] == 0, true).Flag("insertRows", values[7] == 0, true).Flag("insertHyperlinks", values[8] == 0, true)
            .Flag("deleteColumns", values[9] == 0, true).Flag("deleteRows", values[10] == 0, true).Flag("selectLockedCells", values[11] == 0)
            .Flag("sort", values[12] == 0, true).Flag("autoFilter", values[13] == 0, true).Flag("pivotTables", values[14] == 0, true)
            .Flag("selectUnlockedCells", values[15] == 0).End();
    }

    /// <summary>The hash of a password as the markup names it: algorithm, hash, salt and spin count.</summary>
    static void IsoAttributes(Markup xml, string? iso)
    {
        if (iso == null)
            return;
        var bar = iso.IndexOf('|');
        var spins = iso[..bar];
        var bytes = Convert.FromBase64String(iso[(bar + 1)..]);
        var data = new Fields(bytes);
        try
        {
            // IsoPasswordData: cbHash, cbSalt (four bytes each), the algorithm's name, the hash, the salt.
            var hashLength = data.Count();
            var saltLength = data.Count();
            var algorithm = data.Text();
            var hash = data.Bytes(hashLength).ToArray();
            var salt = data.Bytes(saltLength).ToArray();
            xml.Attr("algorithmName", algorithm).Attr("hashValue", Convert.ToBase64String(hash)).Attr("saltValue", Convert.ToBase64String(salt))
                .Attr("spinCount", spins);
        }
        catch (InvalidDataException)
        {
        }
    }

    static void RangeProtection(Markup xml, ref Fields data, string? iso, int root)
    {
        var password = data.U16();
        var sqref = Sqref(ref data);
        var title = data.Left >= 4 ? data.Text() : "";
        var descriptor = data.Left >= 4 ? data.Count() : 0;
        var security = descriptor > 0 ? Convert.ToBase64String(data.Bytes(descriptor)) : null;
        // The ranges stand together in protectedRanges, which the first of them opens.
        xml.Start("protectedRanges");
        xml.Start("protectedRange");
        if (password != 0)
            xml.Attr("password", password.ToString("X4", CultureInfo.InvariantCulture));
        IsoAttributes(xml, iso);
        xml.Attr("sqref", sqref).Escaped("name", title).Attr("securityDescriptor", security).End().End();
    }

    static void PageSetup(Markup xml, ref Fields data)
    {
        var paper = data.U32();
        var scale = data.U32();
        var horizontal = data.U32();
        var vertical = data.U32();
        var copies = data.U32();
        var firstPage = data.I32();
        var fitWidth = data.U32();
        var fitHeight = data.U32();
        var flags = data.U16();
        var id = data.Left >= 4 ? data.NullableText() : null;
        xml.Start("pageSetup").Attr("paperSize", paper, 1u).Attr("scale", scale, 100u).Attr("firstPageNumber", firstPage, 1)
            .Attr("fitToWidth", fitWidth, 1u).Attr("fitToHeight", fitHeight, 1u);
        if ((flags & 1) != 0)
            xml.Attr("pageOrder", "overThenDown");
        if ((flags & 64) == 0)
            xml.Attr("orientation", (flags & 2) != 0 ? "landscape" : "portrait");
        xml.Flag("blackAndWhite", (flags & 8) != 0).Flag("draft", (flags & 16) != 0);
        if ((flags & 32) != 0)
            xml.Attr("cellComments", (flags & 256) != 0 ? "atEnd" : "asDisplayed");
        xml.Flag("useFirstPageNumber", (flags & 128) != 0);
        var errors = (flags >> 9) & 3;
        if (errors != 0)
            xml.Attr("errors", errors switch { 1 => "blank", 2 => "dash", _ => "NA" });
        xml.Attr("horizontalDpi", horizontal, 600u).Attr("verticalDpi", vertical, 600u).Attr("copies", copies, 1u)
            .Attr("r:id", string.IsNullOrEmpty(id) ? null : id).End();
    }

    /// <summary>An UncheckedRfX as a reference.</summary>
    internal static string Rfx(ref Fields data)
    {
        var (r1, r2, c1, c2) = (data.I32(), data.I32(), data.I32(), data.I32());
        return WorkbookPart.Range(r1, c1, r2, c2);
    }

    /// <summary>An UncheckedSqRfX: references apart by blanks.</summary>
    internal static string Sqref(ref Fields data)
    {
        var count = data.Count(16);
        var text = new StringBuilder();
        for (var i = 0; i < count; i++)
        {
            if (i > 0)
                text.Append(' ');
            text.Append(Rfx(ref data));
        }
        return text.ToString();
    }

    /// <summary>The first row and the first column of the areas of an UncheckedSqRfX, which the relative references of its formulas count from.</summary>
    internal static (int Row, int Column) First(ReadOnlySpan<byte> sqrfx)
    {
        if (sqrfx.Length < 20 || BinaryPrimitives.ReadUInt32LittleEndian(sqrfx) is not (> 0 and var count))
            return (0, 0);
        var (row, column) = (Grid.Rows - 1, Grid.Columns - 1);
        for (var at = 4; count > 0 && at + 16 <= sqrfx.Length; at += 16, count--)
        {
            row = Math.Min(row, BinaryPrimitives.ReadInt32LittleEndian(sqrfx[at..]));
            column = Math.Min(column, BinaryPrimitives.ReadInt32LittleEndian(sqrfx[(at + 8)..]));
        }
        return (Math.Max(row, 0), Math.Max(column, 0));
    }

    /// <summary>An RkNumber: thirty bits of an integer or of a double's high bits, divided by 100 where it says so.</summary>
    static double Rk(uint rk)
    {
        double value = (rk & 2) != 0 ? (int)rk >> 2 : BitConverter.Int64BitsToDouble((long)(rk & 0xFFFFFFFC) << 32);
        return (rk & 1) != 0 ? value / 100 : value;
    }

    internal static string Number(double value) => Markup.Number(value);

    /// <summary>Twips as points.</summary>
    static string Points(int twips) => (twips / 20.0).ToString(CultureInfo.InvariantCulture);
}
