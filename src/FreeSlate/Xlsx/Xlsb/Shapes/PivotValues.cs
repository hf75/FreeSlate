using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// What a pivot table without a sheet keeps for the charts that show it: the values of its lines (x15:pivotTableData) and the formats these name by
/// their places (x15:pivotTableServerFormats). The records are those of tables Excel saved in both formats, one with each kind of value among them.
/// </summary>
static class PivotValues
{
    /// <summary>What the error of a value the model does not have is in a record; in markup it says nothing.</summary>
    const int NoValue = 0x3A;

    public static readonly Shape Formats = new Shape("x15:pivotTableServerFormats", Brt.BeginPcdSFCIEntries, Brt.EndPCDSFCIEntries, x =>
    {
        x.Header();
        x.Count("serverFormat");
    }, new Shape("x15:serverFormat", Brt.PCDSFCIEntry, 0, x =>
    {
        x.Header();
        PivotCacheShapes.ServerFormat(x);
    })).Of(0xF03, "{C510F80B-63DE-4267-81D5-13C33094786E}");

    public static readonly Shape Values = new Shape("x15:pivotTableData", Brt.BeginSxvcells, Brt.EndSxvcells, x =>
    {
        x.Header();
        x.U32("rowCount");
        x.U32("columnCount");
        x.U32("cacheId");
    }, new Shape("x15:pivotRow", Brt.BeginSxRow, Brt.EndSxRow, x =>
    {
        x.Header();
        x.Count("c");
    }, Cell(Brt.SxvcellNum, "n"), Cell(Brt.SxvcellStr, "str"), Cell(Brt.SxvcellBool, "b"), Cell(Brt.SxvcellErr, "e"), Cell(Brt.SxvcellDate, "d"), Cell(Brt.SxvcellNil, "bl")))
        .Of(0xF03, "{44433962-1CF7-4059-B4EE-95C3D5FFCF73}");

    static Shape Cell(int record, string kind) => new("x15:c", record, 0, x =>
    {
        if (x.Writes)
            Write(x, kind);
        else
            Read(x, kind);
    }) { Fits = c => Kind(c) == kind };

    static string Kind(XElement cell) => (string?)cell.Attribute("t") switch
    {
        null or "n" => "n",
        "str" => "str",
        "b" => "b",
        "e" => "e",
        "d" => "d",
        _ => "bl",
    };

    // Behind the value stands whether it has a format, and which one. Logical values, errors and blanks that have none go without the header, too (measured).

    static void Write(Exchange x, string kind)
    {
        var text = x.Child("v")?.Value ?? "";
        var format = x.Child("x") is { } named ? Exchange.Attribute(named, "in") ?? "0" : null;
        if (format != null || kind is "n" or "d" or "str")
            x.Header();
        switch (kind)
        {
            case "n":
                x.Records.F64(double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0);
                break;
            case "d":
                x.Records.F64(PivotValue.ParseDate(text, x.Context.Date1904) ?? 0);
                break;
            case "str":
                x.Records.Text(XString.Decode(text));
                break;
            case "b":
                x.Records.U8(Exchange.Truth(text) ? 1 : 0);
                break;
            case "e":
                x.Records.U8(text.Length == 0 ? NoValue : PivotCacheShapes.ErrorCode(text));
                break;
        }
        x.Records.U8(format != null ? 1 : 0);
        if (format != null)
            x.Records.I32(int.TryParse(format, NumberStyles.Integer, CultureInfo.InvariantCulture, out var place) ? place : 0);
    }

    static void Read(Exchange x, string kind)
    {
        if (kind is "n" or "d" or "str" || x.Left > 4)
            x.Header();
        if (kind != "n")
            x.Markup.Attr("t", kind);
        x.Markup.TextElement("x15:v", kind switch
        {
            "n" => Markup.Number(x.F64(null)),
            "d" => Date(x.F64(null), x.Context.Date1904),
            "str" => x.Text(null),
            "b" => x.U8(null) != 0 ? "1" : "0",
            "e" => x.U8(null) is var code && code == NoValue ? "" : ((CellError)code).Text(),
            _ => "",
        });
        if (x.More() && x.U8(null) != 0)
            x.Markup.Element("x15:x", "in", x.I32(null));
    }

    /// <summary>A date as this markup has it, "2024-11-06T06:00:00.000".</summary>
    static string Date(double serial, bool date1904)
    {
        if (!double.IsFinite(serial) || serial is < 0 or > 2958466)
            serial = 0;
        return new DateTime(1899, 12, 30).AddDays(date1904 ? 1462 : 0).AddMilliseconds(Math.Round(serial * 86400000)).ToString("yyyy-MM-dd'T'HH:mm:ss.fff", CultureInfo.InvariantCulture);
    }
}
