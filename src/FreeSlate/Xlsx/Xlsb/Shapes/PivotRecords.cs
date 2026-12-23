using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The rows a pivot cache keeps of its source ([MS-XLSB] 2.1.7.39). A row is one record of as many values as the
/// source has fields, where each value is what its field says all are: the number of one of the field's own values, a
/// number, a date or a text. A row with any other value, one that is empty or a logical one, is a record without
/// data, which one record for each value follows. They are read and written one by one, as they can be many.
/// </summary>
static class PivotRecords
{
    /// <summary>What a row's record holds for a field.</summary>
    enum Holds : byte { Text, Number, Date, Index }

    const string Ml = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// <summary>What a field's values are, by what its record says occurs in it.</summary>
    static Holds Held(bool listed, bool numbers, bool dates, bool texts) =>
        listed ? Holds.Index : numbers ? Holds.Number : dates && !texts ? Holds.Date : Holds.Text;

    // ----------------------------------------------------------------------------------------------------------------
    // Writing

    /// <summary>The fields of the source, as the markup of the cache's definition has them.</summary>
    static List<Holds> Fields(XElement? definition)
    {
        var fields = new List<Holds>();
        foreach (var field in definition?.Elements().FirstOrDefault(e => e.Name.LocalName == "cacheFields")?.Elements() ?? [])
        {
            // One that groups another or is calculated is none of the source's.
            if (field.Name.LocalName != "cacheField" || !Told(field, "databaseField", true))
                continue;
            var shared = field.Elements().FirstOrDefault(e => e.Name.LocalName == "sharedItems");
            fields.Add(Held(shared?.HasElements == true, Told(shared, "containsNumber", false), Told(shared, "containsDate", false), Told(shared, "containsString", true)));
        }
        return fields;

        static bool Told(XElement? element, string name, bool otherwise) => (string?)element?.Attribute(name) is { } value ? Exchange.Truth(value) : otherwise;
    }

    /// <summary>The records of the rows; null where the part is no markup.</summary>
    public static byte[]? Write(byte[] part, XElement? definition)
    {
        var fields = Fields(definition);
        var records = new RecordWriter(Math.Max(part.Length / 3, 256));
        var row = new List<(char Kind, string? Value)>();
        var rows = 0;
        try
        {
            using var stream = new MemoryStream(part, false);
            using var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, IgnoreWhitespace = true, IgnoreComments = true });
            var counted = records.Begin(Brt.BeginPivotCacheRecords).Count;
            records.I32(0).End();
            while (reader.Read())
            {
                if (reader.Depth == 1 && reader is { NodeType: XmlNodeType.Element, LocalName: "r" })
                {
                    row.Clear();
                    if (reader.IsEmptyElement)
                        Row(records, row, fields, ref rows);
                }
                else if (reader.Depth == 1 && reader is { NodeType: XmlNodeType.EndElement, LocalName: "r" })
                    Row(records, row, fields, ref rows);
                else if (reader is { Depth: 2, NodeType: XmlNodeType.Element, LocalName.Length: 1 } && "xnsdbem".Contains(reader.LocalName[0]))
                    row.Add((reader.LocalName[0], reader.GetAttribute("v")));
            }
            records.Set32(counted, rows);
            records.Empty(Brt.EndPivotCacheRecords);
        }
        catch (XmlException)
        {
            return null;
        }
        return records.ToArray();
    }

    static void Row(RecordWriter records, List<(char Kind, string? Value)> row, List<Holds> fields, ref int rows)
    {
        rows++;
        var plain = row.Count == fields.Count;
        for (var i = 0; plain && i < row.Count; i++)
            plain = row[i].Kind == fields[i] switch { Holds.Index => 'x', Holds.Number => 'n', Holds.Date => 'd', _ => 's' };
        records.Begin(plain ? Brt.PCRRecord : Brt.PCRRecordDt);
        if (!plain)
            records.End();
        foreach (var (kind, value) in row)
        {
            if (!plain)
            {
                records.Begin(kind switch
                {
                    'x' => Brt.PCDIIndex, 'n' => Brt.PCDINumber, 's' => Brt.PCDIString, 'd' => Brt.PCDIDatetime, 'b' => Brt.PCDIBoolean, 'e' => Brt.PCDIError, _ => Brt.PCDIMissing,
                });
            }
            switch (kind)
            {
                case 'x':
                    records.U32(uint.TryParse(value, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out var index) ? index : 0);
                    break;
                case 'n':
                    records.F64(Exchange.Number("v", value ?? "0"));
                    break;
                case 's':
                    records.Text(XString.Decode(value ?? ""));
                    break;
                case 'd':
                    PivotCacheShapes.WriteDate(records, value);
                    break;
                case 'b':
                    records.U8(value != null && Exchange.Truth(value) ? 1 : 0);
                    break;
                case 'e':
                    records.U8(PivotCacheShapes.ErrorCode(value));
                    break;
            }
            if (!plain)
                records.End();
        }
        if (plain)
            records.End();
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Reading

    /// <summary>The fields of the source, as the records of the cache's definition have them.</summary>
    static List<Holds> Fields(byte[]? definition)
    {
        var fields = new List<Holds>();
        if (definition == null)
            return fields;
        var reader = new RecordReader(definition);
        while (reader.Read() && reader.Type != Brt.EndPCDFields)
        {
            var data = reader.Data;
            if (reader.Type == Brt.BeginPCDField && (data.U8() & 4) != 0)
                fields.Add(Holds.Text);
            else if (reader.Type == Brt.BeginPCDFAtbl && fields.Count > 0)
            {
                var flags = data.U16();
                fields[^1] = Held(data.I32() > 0, (flags & 0x40) != 0, (flags & 4) != 0, (flags & 8) != 0);
            }
        }
        return fields;
    }

    /// <summary>The markup of the rows.</summary>
    public static byte[] Read(byte[] part, byte[]? definition, Diagnostics diagnostics)
    {
        var fields = Fields(definition);
        var markup = new Markup();
        markup.Start("pivotCacheRecords").Attr("xmlns", Ml).Attr("xmlns:r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
        var reader = new RecordReader(part);
        var open = false;
        while (reader.Read() && reader.Type != Brt.EndPivotCacheRecords)
        {
            var data = reader.Data;
            switch (reader.Type)
            {
                case Brt.BeginPivotCacheRecords:
                    markup.Attr("count", data.U32());
                    break;
                case Brt.PCRRecord or Brt.PCRRecordDt:
                    if (open)
                        markup.End();
                    markup.Start("r");
                    open = true;
                    if (reader.Type == Brt.PCRRecordDt)
                        break;
                    foreach (var holds in fields)
                    {
                        switch (holds)
                        {
                            case Holds.Index:
                                markup.Start("x").Attr("v", data.U32()).End();
                                break;
                            case Holds.Number:
                                markup.Start("n").Attr("v", data.F64()).End();
                                break;
                            case Holds.Date:
                                markup.Start("d").Attr("v", PivotCacheShapes.DateText(data.Bytes(8))).End();
                                break;
                            default:
                                markup.Start("s").Escaped("v", data.Text()).End();
                                break;
                        }
                    }
                    break;
                case Brt.PCDIMissing:
                    markup.Start("m").End();
                    break;
                case Brt.PCDIIndex:
                    markup.Start("x").Attr("v", data.U32()).End();
                    break;
                case Brt.PCDINumber:
                    markup.Start("n").Attr("v", data.F64()).End();
                    break;
                case Brt.PCDIString:
                    markup.Start("s").Escaped("v", data.Text()).End();
                    break;
                case Brt.PCDIDatetime:
                    markup.Start("d").Attr("v", PivotCacheShapes.DateText(data.Bytes(8))).End();
                    break;
                case Brt.PCDIBoolean:
                    markup.Start("b").Attr("v", data.U8() != 0 ? 1 : 0).End();
                    break;
                case Brt.PCDIError:
                    markup.Start("e").Attr("v", ((CellError)data.U8()).Text()).End();
                    break;
                default:
                    diagnostics.Skipped("pivotCacheRecords", reader.Type);
                    break;
            }
        }
        if (open)
            markup.End();
        return markup.End().ToArray();
    }
}
