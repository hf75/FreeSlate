using System.Text;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// A sheet with cells as the markup Excel writes for it: a worksheet, a macro sheet or a dialog sheet ([MS-XLSB]
/// 2.1.7.62, 2.1.7.32, 2.1.7.20). Everything beside the cells is read by the shapes that describe it.
/// </summary>
static partial class SheetPart
{
    /// <summary>The markup of a sheet's part.</summary>
    /// <param name="part">The records.</param>
    /// <param name="root">What describes the kind of sheet.</param>
    /// <param name="context">What the sheet refers to.</param>
    public static byte[] ToXml(byte[] part, Shape root, ExchangeContext context)
    {
        var xml = root.ReadPart(part, context);
        // The mark of the sheet itself is the last thing in its part: it takes the place of the one a sheet without has.
        if (context.Mark is { Length: 38 } mark && context.MarkAt > 0)
            Encoding.ASCII.GetBytes(mark, xml.AsSpan(context.MarkAt, mark.Length));
        return xml;
    }

    /// <summary>
    /// Writes the identity Excel gives a sheet whose part has none: its place among the workbook's sheets, counted from
    /// zero, in the ninth and tenth byte of an otherwise fixed one ({00000000-0001-0000-0100-000000000000} for the
    /// second sheet). The one a sheet has stands at the end of its part and takes this place then.
    /// </summary>
    public static Action<Exchange> Identity(string attribute) => x =>
    {
        Span<byte> bytes = stackalloc byte[16];
        bytes[4] = 1;
        var index = Math.Max(0, x.Context.SheetIndex);
        (bytes[8], bytes[9]) = ((byte)index, (byte)(index >> 8));
        x.Markup.Attr(attribute, new Guid(bytes).ToString("B").ToUpperInvariant());
        x.Context.MarkAt = x.Markup.Length - 39;
    };

    // ----------------------------------------------------------------------------------------------------------------
    // What is written from the cells themselves

    static readonly Shape Dimension = new("dimension", Brt.WsDim, 0, x => x.Area("ref")) { Quiet = true };

    static readonly Shape Format = new("sheetFormatPr", Brt.WsFmtInfo, 0, x =>
    {
        var width = x.U32(null);
        x.U16("baseColWidth", 8);
        if (width != uint.MaxValue)
            x.Markup.Attr("defaultColWidth", width / 256.0);
        x.Context.RowHeight = x.U16(null);
        x.Markup.Attr("defaultRowHeight", x.Context.RowHeight / 20.0);
        var flags = x.U16(null);
        x.Markup.Flag("customHeight", (flags & 1) != 0).Flag("zeroHeight", (flags & 2) != 0).Flag("thickTop", (flags & 4) != 0).Flag("thickBottom", (flags & 8) != 0);
        // In a sheet that sets a height for its rows, a row that says none may be fitted (see Fitting.Opened): every one says its own.
        if ((flags & 1) != 0)
            x.Context.RowHeight = -1;
        x.U8("outlineLevelRow");
        x.U8("outlineLevelCol");
        if (x.Aside(Brt.WsFmtInfoEx14) is { } more)
            x.Markup.Attr("x14ac:dyDescent", Points(more.U16(null)));
    });

    static readonly Shape Columns = new("cols", Brt.BeginColInfos, Brt.EndColInfos, null, new Shape("col", Brt.ColInfo, 0, x =>
    {
        var (first, last) = (x.I32(null), x.I32(null));
        if (first < 0 || last < first || last >= Grid.Columns)
            throw new InvalidDataException("A column's range is out of the sheet.");
        x.Markup.Attr("min", first + 1).Attr("max", last + 1).Attr("width", x.U32(null) / 256.0);
        x.U32("style");
        x.Flags(2, "hidden customWidth bestFit phonetic -4 outlineLevel/3 - collapsed -3");
    }));

    static readonly Shape Data = new("sheetData", Brt.BeginSheetData, Brt.EndSheetData) { Reading = Cells };

    /// <summary>Twips as points.</summary>
    static string Points(int twips) => (twips / 20.0).ToString(System.Globalization.CultureInfo.InvariantCulture);

    // ----------------------------------------------------------------------------------------------------------------
    // The kinds of sheets

    static Shape Sheet(string element, string mark, string declares) => new(element, Brt.BeginSheet, Brt.EndSheet, Identity(mark),
    [
        SheetShapes.Properties, Dimension, SheetShapes.Views, Format, Columns, Data, SheetShapes.FullCalculation, SheetShapes.ProtectionIso, SheetShapes.Protection, SheetShapes.ProtectedRanges,
        SheetShapes.Scenarios, FilterShapes.Filter, FilterShapes.SortState, SheetShapes.Consolidation, SheetShapes.CustomViews, SheetShapes.MergedCells, SheetShapes.Phonetic, RuleShapes.Format,
        RuleShapes.Validations, SheetShapes.Links, SheetShapes.PrintOptions, SheetShapes.Margins, SheetShapes.PageSetup, SheetShapes.HeaderFooter, SheetShapes.RowBreaks, SheetShapes.ColumnBreaks,
        SheetShapes.CustomProperties, SheetShapes.Watches, SheetShapes.IgnoredErrors, SheetShapes.Drawing, SheetShapes.LegacyDrawing, SheetShapes.LegacyDrawingHF, SheetShapes.Picture, SheetShapes.Objects,
        SheetShapes.Controls, SheetShapes.WebItems, SheetShapes.TableParts, .. SheetShapes.Extensions.Children,
    ])
    { Declares = declares };

    /// <summary>A sheet of cells.</summary>
    public static readonly Shape Worksheet = Sheet("worksheet", "xr:uid", "r | x14ac xr xr2 xr3");

    /// <summary>A sheet of the macros of Excel 4, whose own element is one Excel added.</summary>
    public static readonly Shape MacroSheet = Sheet("xm:macrosheet", "xr6:uid", "xm r | x14ac xr xr2 xr3 xr6");

    /// <summary>A sheet that is a dialog of Excel 5.</summary>
    public static readonly Shape DialogSheet = Sheet("dialogsheet", "xr6:uid", "r | x14ac xr xr2 xr3 xr6");
}
