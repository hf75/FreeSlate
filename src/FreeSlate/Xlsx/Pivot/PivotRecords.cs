using System.Globalization;
using System.Text;
using System.Xml;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// The records of a pivot cache, field by field: for each record the item of the field's shared items it names, or a
/// value of its own. Only the fields of the source have values; fields grouping others and calculated ones have none.
/// </summary>
sealed class PivotRecords
{
    /// <summary>For each field: the shared item of each record (-1 where the record holds a value of its own); null for a field without values.</summary>
    readonly int[]?[] items;

    /// <summary>For each field the values records hold themselves; null where none does.</summary>
    readonly PivotValue[]?[] values;

    public int Count { get; }

    public int FieldCount => items.Length;

    PivotRecords(int count, int[]?[] items, PivotValue[]?[] values)
    {
        Count = count;
        this.items = items;
        this.values = values;
    }

    public static PivotRecords Empty(int fields) => new(0, new int[]?[fields], new PivotValue[]?[fields]);

    /// <summary>Whether a field has values in the records (a field of the source).</summary>
    public bool Holds(int field) => (uint)field < (uint)items.Length && items[field] != null;

    /// <summary>The shared item a record names for a field; -1 where it holds a value of its own or the field has none.</summary>
    public int Item(int record, int field) => items[field] is { } list ? list[record] : -1;

    /// <summary>A record's value of a field: the shared item it names or its own.</summary>
    public PivotValue Value(int record, int field, IReadOnlyList<PivotValue> shared)
    {
        if (items[field] is not { } list)
            return PivotValue.Missing;
        var item = list[record];
        if (item >= 0)
            return item < shared.Count ? shared[item] : PivotValue.Missing;
        return values[field] is { } own ? own[record] : PivotValue.Missing;
    }

    /// <summary>
    /// Reads the records part. The values of a record are those of the fields of the source in their order: the
    /// definition's fields with <paramref name="database"/> set.
    /// </summary>
    public static PivotRecords Read(byte[] part, int fieldCount, bool date1904, bool[]? database = null)
    {
        var fields = new List<int>();
        for (var f = 0; f < fieldCount; f++)
        {
            if (database == null || database[f])
                fields.Add(f);
        }
        var columns = new List<int>[fieldCount];
        var own = new List<PivotValue>?[fieldCount];
        foreach (var f in fields)
            columns[f] = [];
        var count = 0;
        var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, IgnoreWhitespace = true, IgnoreComments = true, XmlResolver = null };
        try
        {
            using var reader = XmlReader.Create(new MemoryStream(part, false), settings);
            reader.MoveToContent();
            if (reader.LocalName != "pivotCacheRecords")
                throw new InvalidDataException("The part is no pivot cache records.");
            if (reader.IsEmptyElement)
                return Make(0, fieldCount, columns, own);
            var depth = reader.Depth;
            reader.Read();
            while (!reader.EOF && reader.Depth > depth)
            {
                if (reader.NodeType != XmlNodeType.Element || reader.LocalName != "r")
                {
                    if (reader.NodeType == XmlNodeType.Element)
                        reader.Skip();
                    else
                        reader.Read();
                    continue;
                }
                var position = 0;
                if (reader.IsEmptyElement)
                {
                    reader.Read();
                }
                else
                {
                    var recordDepth = reader.Depth;
                    reader.Read();
                    while (!reader.EOF && reader.Depth > recordDepth)
                    {
                        if (reader.NodeType != XmlNodeType.Element)
                        {
                            reader.Read();
                            continue;
                        }
                        if (position < fields.Count)
                        {
                            var field = fields[position];
                            var name = reader.LocalName;
                            var v = reader.GetAttribute("v");
                            if (name == "x")
                            {
                                columns[field].Add(int.TryParse(v, NumberStyles.Integer, CultureInfo.InvariantCulture, out var index) && index >= 0 ? index : 0);
                            }
                            else
                            {
                                var value = Value(name, v, date1904);
                                var list = own[field] ??= [];
                                while (list.Count < count)
                                    list.Add(PivotValue.Missing);
                                list.Add(value);
                                columns[field].Add(-1);
                            }
                        }
                        position++;
                        reader.Skip();
                    }
                    reader.Read();
                }
                // A record with fewer values than fields: the rest are missing.
                for (; position < fields.Count; position++)
                {
                    var field = fields[position];
                    var list = own[field] ??= [];
                    while (list.Count < count)
                        list.Add(PivotValue.Missing);
                    list.Add(PivotValue.Missing);
                    columns[field].Add(-1);
                }
                count++;
            }
        }
        catch (XmlException e)
        {
            throw new InvalidDataException("The pivot cache records are no XML: " + e.Message, e);
        }
        return Make(count, fieldCount, columns, own);
    }

    static PivotRecords Make(int count, int fieldCount, List<int>[] columns, List<PivotValue>?[] own)
    {
        var items = new int[]?[fieldCount];
        var values = new PivotValue[]?[fieldCount];
        for (var f = 0; f < fieldCount; f++)
        {
            if (columns[f] == null)
                continue;
            items[f] = columns[f].ToArray();
            if (own[f] is { } list)
            {
                while (list.Count < count)
                    list.Add(PivotValue.Missing);
                values[f] = list.ToArray();
            }
        }
        return new PivotRecords(count, items, values);
    }

    static PivotValue Value(string name, string? v, bool date1904) => name switch
    {
        "n" => PivotValue.FromNumber(double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : 0),
        "s" => PivotValue.FromText(PivotMarkup.Decode(v) ?? ""),
        "b" => PivotValue.FromLogical(v is "1" or "true"),
        "e" => PivotValue.FromError(CellErrors.TryParse(v, out var error) ? error : CellError.NotAvailable),
        "d" => PivotValue.ParseDate(v ?? "", date1904) is { } serial ? PivotValue.FromDate(serial) : PivotValue.FromText(v ?? ""),
        _ => PivotValue.Missing,
    };

    /// <summary>Records made anew: for each field of the source the shared item of each record, or its own value where the field shares none.</summary>
    public static PivotRecords Make(int count, int[]?[] items, PivotValue[]?[] values) => new(count, items, values);

    /// <summary>The records with a field's values named by the items its records come to share.</summary>
    public PivotRecords With(int field, int[] shared)
    {
        var (named, own) = (items.ToArray(), values.ToArray());
        (named[field], own[field]) = (shared, null);
        return new PivotRecords(Count, named, own);
    }

    /// <summary>The records with the items of a field named by other places.</summary>
    public PivotRecords Renamed(int field, Func<int, int> place)
    {
        var named = items.ToArray();
        if (named[field] is { } own)
            named[field] = [.. own.Select(i => i < 0 ? i : place(i))];
        return new PivotRecords(Count, named, values);
    }

    /// <summary>The records for more fields: those without values, which are not of the source.</summary>
    public PivotRecords With(int fields)
    {
        var (named, own) = (items.ToArray(), values.ToArray());
        Array.Resize(ref named, fields);
        Array.Resize(ref own, fields);
        return new PivotRecords(Count, named, own);
    }

    /// <summary>The records without some of the fields.</summary>
    public PivotRecords Without(HashSet<int> gone) =>
        new(Count, items.Where((_, f) => !gone.Contains(f)).ToArray(), values.Where((_, f) => !gone.Contains(f)).ToArray());

    /// <summary>The records part as Excel writes it.</summary>
    public byte[] Write(string mainNamespace, bool date1904)
    {
        var text = new StringBuilder(64 + Count * 16 * Math.Max(1, items.Length));
        text.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n");
        text.Append("<pivotCacheRecords xmlns=\"").Append(mainNamespace)
            .Append("\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" count=\"")
            .Append(Count.ToString(CultureInfo.InvariantCulture)).Append("\">");
        for (var r = 0; r < Count; r++)
        {
            text.Append("<r>");
            for (var f = 0; f < items.Length; f++)
            {
                if (items[f] is not { } list)
                    continue;
                var item = list[r];
                if (item >= 0)
                {
                    text.Append("<x v=\"").Append(item.ToString(CultureInfo.InvariantCulture)).Append("\"/>");
                }
                else
                    Append(text, values[f] is { } own ? own[r] : PivotValue.Missing, date1904);
            }
            text.Append("</r>");
        }
        text.Append("</pivotCacheRecords>");
        return Encoding.UTF8.GetBytes(text.ToString());
    }

    /// <summary>A value as a cache writes it among its items or in a record.</summary>
    internal static void Append(StringBuilder text, PivotValue value, bool date1904)
    {
        switch (value.Kind)
        {
            case PivotValueKind.Number:
                text.Append("<n v=\"").Append(value.Number.ToString("R", CultureInfo.InvariantCulture)).Append("\"/>");
                break;
            case PivotValueKind.Text:
                text.Append("<s v=\"").Append(Escape(PivotMarkup.Encode(value.Text))).Append("\"/>");
                break;
            case PivotValueKind.Logical:
                text.Append("<b v=\"").Append(value.Logical ? '1' : '0').Append("\"/>");
                break;
            case PivotValueKind.Error:
                text.Append("<e v=\"").Append(Escape(CellErrors.Text(value.Error))).Append("\"/>");
                break;
            case PivotValueKind.Date:
                text.Append("<d v=\"").Append(PivotValue.DateText(value.Number, date1904)).Append("\"/>");
                break;
            default:
                text.Append("<m/>");
                break;
        }
    }

    static string Escape(string text)
    {
        if (text.AsSpan().IndexOfAny("&<>\"\r\n\t") < 0)
            return text;
        var escaped = new StringBuilder(text.Length + 8);
        foreach (var c in text)
        {
            escaped.Append(c switch
            {
                '&' => "&amp;",
                '<' => "&lt;",
                '>' => "&gt;",
                '"' => "&quot;",
                '\r' => "&#xD;",
                '\n' => "&#xA;",
                '\t' => "&#x9;",
                _ => c.ToString(),
            });
        }
        return escaped.ToString();
    }
}
