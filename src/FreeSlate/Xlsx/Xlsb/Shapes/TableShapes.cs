using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// Tables ([MS-XLSB] 2.1.7.51) and the single cells mapped to elements of XML (2.1.7.47), which the format keeps as
/// tables of one cell.
/// </summary>
static class TableShapes
{
    const uint None = uint.MaxValue;

    const string DataTypes = "xmlDataType/32=|string|normalizedString|token|byte|unsignedByte|base64Binary|hexBinary|integer|positiveInteger|negativeInteger|nonPositiveInteger|nonNegativeInteger"
        + "|int|unsignedInt|long|unsignedLong|short|unsignedShort|decimal|float|double|boolean|time|dateTime|duration|date|gMonth|gYear|gYearMonth|gDay|gMonthDay|Name|QName|NCName|anyURI"
        + "|language|ID|IDREF|IDREFS|ENTITY|ENTITIES|NOTATION|NMTOKEN|NMTOKENS|anyType";

    /// <summary>The formula of a column's cells, or of its total, counted from the first of them.</summary>
    static Shape Calculated(string element, int record, bool total) => new(element, record, 0, x =>
    {
        var place = (x.Flags(1, "- array -6") & 2) != 0 ? TokenPlace.Array : TokenPlace.Cell;
        var row = total ? x.Context.Last : x.Context.Origin.Row;
        if (x.Writes)
            x.Context.Put(x.Records, XString.Decode(x.Element.Value), place, row, x.Context.Origin.Column);
        else if (x.ReadFormula(place, row, x.Context.Origin.Column) is { } text)
            x.Later(markup => markup.Text(XString.Encode(text)));
    });

    /// <summary>The element of XML a column or a cell stands for.</summary>
    static readonly Shape Mapped = new("xmlColumnPr", Brt.BeginListXmlCPr, Brt.EndListXmlCPr, x =>
    {
        if (x.Writes)
        {
            x.U32("mapId", null);
            x.Flags(4, "- denormalized -30");
            x.Flags(4, DataTypes);
            x.Text("xpath");
            return;
        }
        var (map, flags, type, path) = (x.U32(null), x.U32(null), x.U32(null), x.Text(null));
        x.Markup.Attr("mapId", map).Escaped("xpath", path).Flag("denormalized", (flags & 2) != 0).Attr("xmlDataType", DataType(type));
    });

    static readonly string[] types = DataTypes[(DataTypes.IndexOf('=') + 1)..].Split('|');

    static string DataType(uint number) => number < types.Length && types[number].Length > 0 ? types[number] : "string";

    static readonly Shape Column = new("tableColumn", Brt.BeginListCol, Brt.EndListCol, x =>
    {
        x.Context.Origin = new CellRef(x.Context.Origin.Row, x.Context.Origin.Column + 1);
        x.U32("id", null);
        x.Flags(4, "totalsRowFunction/32=none|average|count|countNums|max|min|sum|stdDev|var|custom");
        x.U32("headerRowDxfId", None);
        x.U32("dataDxfId", None);
        x.U32("totalsRowDxfId", None);
        x.U32("queryTableFieldId");
        foreach (var name in (ReadOnlySpan<string>)["uniqueName", "name", "totalsRowLabel", "headerRowCellStyle", "dataCellStyle", "totalsRowCellStyle"])
            x.NullableText(name);
    }, Calculated("calculatedColumnFormula", Brt.ListCCFmla, total: false), Calculated("totalsRowFormula", Brt.ListTrFmla, total: true), Mapped)
    { Marked = 0x1003, Mark = "xr3:uid" };

    static readonly Shape Style = new("tableStyleInfo", Brt.TableStyleClient, 0, x =>
    {
        x.Flags(2, "showFirstColumn/1,* showLastColumn/1,* showRowStripes/1,* showColumnStripes/1,* -12");
        x.NullableText("name");
    });

    /// <summary>What describes a table to those who do not see it.</summary>
    public static readonly Shape Description = new Shape("x14:table", Brt.List14, 0, x =>
    {
        x.Header();
        x.NullableText("altText");
        x.NullableText("altTextSummary");
    }).Of(0xE02, "{504A1905-F514-4F6F-8877-14C23A59335A}");

    /// <summary>A table.</summary>
    public static readonly Shape Table = new("table", Brt.BeginList, Brt.EndList, x =>
    {
        var area = x.Area("ref");
        x.Flags(4, "tableType/32=worksheet||xml|queryTable");
        x.U32("id", null);
        var header = x.U32("headerRowCount", 1);
        x.U32("totalsRowCount");
        x.Flags(4, "!totalsRowShown - insertRow insertRowShift published -27");
        foreach (var format in (ReadOnlySpan<string>)["headerRowDxfId", "dataDxfId", "totalsRowDxfId", "tableBorderDxfId", "headerRowBorderDxfId", "totalsRowBorderDxfId"])
            x.U32(format, None);
        x.U32("connectionId");
        x.NullableText("name");
        x.NullableText("displayName");
        x.Text("comment", "");
        x.NullableText("headerRowCellStyle");
        x.NullableText("dataCellStyle");
        x.NullableText("totalsRowCellStyle");
        (x.Context.Origin, x.Context.Last) = (new CellRef(area.Row + (int)header, area.Column - 1), area.LastRow);
    }, FilterShapes.TableFilter, FilterShapes.SortState, new Shape("tableColumns", Brt.BeginListCols, Brt.EndListCols, x => x.Count("tableColumn"), Column), Style, Description)
    {
        Marked = 0x1000,
        Complete = Styled,
        Declares = "| xr xr3",
    };

    /// <summary>Excel says of every table which style it has, also that it has none.</summary>
    static XElement Styled(XElement table)
    {
        if (table.Elements().Any(e => e.Name.LocalName == "tableStyleInfo"))
            return table;
        var copy = new XElement(table);
        var style = new XElement("tableStyleInfo");
        if (copy.Elements().FirstOrDefault(e => e.Name.LocalName == "extLst") is { } extensions)
            extensions.AddBeforeSelf(style);
        else
            copy.Add(style);
        return copy;
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Single cells

    static readonly Shape CellMapping = new("xmlPr", Brt.BeginListXmlCPr, Brt.EndListXmlCPr, x =>
    {
        if (x.Writes)
        {
            x.U32("mapId", null);
            x.Records.I32(2);
            x.Flags(4, DataTypes);
            x.Text("xpath");
            return;
        }
        var (map, _, type, path) = (x.U32(null), x.U32(null), x.U32(null), x.Text(null));
        x.Markup.Attr("mapId", map).Escaped("xpath", path).Attr("xmlDataType", DataType(type));
    });

    static readonly Shape CellColumn = new("xmlCellPr", Brt.BeginListCol, Brt.EndListCol, x =>
    {
        x.U32("id", null);
        x.Marked("xr6:uid");
        x.Skip(4);
        if (x.Writes)
            x.Records.U32(None).U32(None).U32(None);
        else
            x.Skip(12);
        x.Skip(4);
        x.NullableText("uniqueName");
        for (var i = 0; i < 5; i++)
            x.NullableText(null);
    }, CellMapping)
    { Marked = 0x1003, Mark = "xr6:uid" };

    static readonly Shape SingleCell = new("singleXmlCell", Brt.BeginList, Brt.EndList, x =>
    {
        if (x.Writes)
        {
            x.Area("r");
            x.Records.I32(2);
            x.U32("id", null);
            x.Records.I32(0).I32(0).I32(2);
            for (var i = 0; i < 6; i++)
                x.Records.U32(None);
            x.U32("connectionId");
            for (var i = 0; i < 6; i++)
                x.NullableText(null);
            return;
        }
        var cell = x.Area(null);
        x.Skip(4);
        x.U32("id", null);
        x.Marked("xr6:uid");
        x.Markup.Attr("r", cell.ToMarkup());
        x.Skip(12 + 24);
        x.U32("connectionId", null);
    }, new Shape("", Brt.BeginListCols, Brt.EndListCols, null, CellColumn))
    {
        Marked = 0x1000, Mark = "xr6:uid",
        Inside = x =>
        {
            x.Records.Begin(Brt.BeginListCols).I32(1).End();
            foreach (var cell in Exchange.Children(x.Element))
            {
                if (cell.Name.LocalName == "xmlCellPr")
                    CellColumn.Write(x.Records, cell, x.Context);
            }
            x.Records.Empty(Brt.EndListCols);
        },
    };

    /// <summary>The cells of a sheet mapped to elements of XML.</summary>
    public static readonly Shape SingleCells = new("singleXmlCells", Brt.BeginSingleCells, Brt.EndSingleCells, null, SingleCell) { Declares = "| xr xr3 xr6" };
}
