using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xlsb;

/// <summary>
/// The names in the formulas of a pivot cache: a calculated field's formula names fields (Units*'Unit price'), a
/// calculated item's the items of a field (Region[North]), by their place (Region[1]) or their distance (Region[-1])
/// too. In the tokens a name is a number (PtgSxName, [MS-XLSB] 2.5.98.76): that of a record behind the one with the
/// formula, which says what is named; a name that stands several times has one record.
/// </summary>
sealed class PivotNames
{
    /// <summary>What these are the names of: the definition that is written, or the bytes of the part that is read.</summary>
    readonly object source;

    /// <summary>The fields of the cache with their items, as formulas name them.</summary>
    readonly List<(string Name, List<string> Items)> fields = [];

    /// <summary>What the formula written last names, in the order it does: a field, or a field's item and how it is given (1 by its place, 3 by its distance).</summary>
    readonly List<(int Field, int Item, int How)> used = [];

    PivotNames(object source) => this.source = source;

    // ----------------------------------------------------------------------------------------------------------------
    // Writing

    /// <summary>The names of the cache an element belongs to.</summary>
    static PivotNames Of(XElement element, ExchangeContext context)
    {
        var root = element.AncestorsAndSelf().Last();
        if (context.Fields is { } known && known.source == (object)root)
            return known;
        var names = new PivotNames(root);
        foreach (var field in root.Elements().FirstOrDefault(e => e.Name.LocalName == "cacheFields")?.Elements() ?? [])
        {
            // A field that groups another has items of its own.
            var items = field.Elements().FirstOrDefault(e => e.Name.LocalName == "fieldGroup")?.Elements().FirstOrDefault(e => e.Name.LocalName == "groupItems")
                ?? field.Elements().FirstOrDefault(e => e.Name.LocalName == "sharedItems");
            names.fields.Add((XString.Decode((string?)field.Attribute("name") ?? ""), [.. items?.Elements().Where(e => e.Name.LocalName is "s" or "n" or "b" or "d" or "e" or "m").Select(Label) ?? []]));
        }
        return context.Fields = names;
    }

    /// <summary>An item as a formula names it.</summary>
    static string Label(XElement item)
    {
        var value = (string?)item.Attribute("v") ?? "";
        return item.Name.LocalName switch
        {
            "s" => XString.Decode(value),
            "b" => Exchange.Truth(value) ? "TRUE" : "FALSE",
            "m" => "",
            _ => value,
        };
    }

    /// <summary>The field a calculated item belongs to: the one its area names.</summary>
    static int FieldOf(XElement calculated) =>
        calculated.Descendants().FirstOrDefault(e => e.Name.LocalName == "reference") is { } reference && (int?)reference.Attribute("field") is { } field ? field : -1;

    int Numbered(string name) => fields.FindIndex(f => string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>The formula of a calculated field, or of a calculated item: an attribute in markup.</summary>
    public static void Formula(Exchange x, string attribute, bool item)
    {
        if (!x.Writes)
        {
            x.Context.Book!.Named = Ahead(x.Reader!, x.Context);
            if (x.ReadFormula(TokenPlace.Cell, 0, 0) is { } read)
                x.Markup.Escaped(attribute, read);
            x.Context.Book.Named = null;
            return;
        }
        var names = Of(x.Element, x.Context);
        names.used.Clear();
        var own = item ? FieldOf(x.Element) : -1;
        var places = new Dictionary<string, int>(StringComparer.Ordinal);
        string? Put((int Field, int Item, int How) name)
        {
            var index = names.used.IndexOf(name);
            if (index < 0)
            {
                index = names.used.Count;
                names.used.Add(name);
            }
            var place = "_named_" + index.ToString(CultureInfo.InvariantCulture);
            places[place] = index;
            return place;
        }
        // Each name stands for itself no longer but for its number, so that the formula can be read as any other.
        var formula = PivotFormula.Items(XString.Decode(x.Attribute(attribute) ?? ""), (field, name, placed) =>
        {
            if (!item)
                return names.Numbered(name) is >= 0 and var number ? Put((number, -1, 0)) : null;
            var of = field == null ? own : names.Numbered(field);
            if (of < 0)
                return null;
            if (placed)
            {
                var distance = int.Parse(name, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
                return Put((of, name[0] is '+' or '-' ? distance : distance - 1, name[0] is '+' or '-' ? 3 : 1));
            }
            return names.fields[of].Items.FindIndex(i => string.Equals(i, name, StringComparison.OrdinalIgnoreCase)) is >= 0 and var index ? Put((of, index, 0)) : null;
        });
        if (formula == null)
        {
            // It names what the cache has not (any more).
            names.used.Clear();
            formula = "#NAME?";
        }
        x.Context.Tokens!.Places = places;
        x.Context.Put(x.Records, formula, TokenPlace.Cell, 0, 0);
        x.Context.Tokens.Places = null;
    }

    /// <summary>Writes the records of what the formula before them names.</summary>
    public static void Write(Exchange x)
    {
        if (x.Attribute("formula") == null || x.Context.Fields is not { used.Count: > 0 } names)
            return;
        x.Records.Begin(Brt.BeginPNames).I32(names.used.Count).End();
        foreach (var (field, item, how) in names.used)
        {
            // The sum of the field, which is what a formula calculates with.
            x.Records.Begin(Brt.BeginPName).I32(item < 0 && how == 0 ? field : -1).U8(1).U8(0).End();
            if (item >= 0 || how != 0)
            {
                x.Records.Begin(Brt.BeginPNPairs).I32(1).End();
                x.Records.Begin(Brt.BeginPNPair).U8(how).I32(field).I32(item).End();
                x.Records.Empty(Brt.EndPNPair);
                x.Records.Empty(Brt.EndPNPairs);
            }
            x.Records.Empty(Brt.EndPName);
        }
        x.Records.Empty(Brt.EndPNames);
        names.used.Clear();
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Reading

    /// <summary>The names' records where they stand: they were read with the formula.</summary>
    public static readonly Shape Records = new("", Brt.BeginPNames, Brt.EndPNames, null,
        new Shape("", Brt.BeginPName, Brt.EndPName, null, new Shape("", Brt.BeginPNPairs, Brt.EndPNPairs, null, new Shape("", Brt.BeginPNPair, Brt.EndPNPair))));

    /// <summary>The names of the cache whose part is read.</summary>
    static PivotNames Of(RecordReader reader, ExchangeContext context)
    {
        if (context.Fields is { } known && known.source == reader.Part)
            return known;
        var names = new PivotNames(reader.Part);
        var records = new RecordReader(reader.Part);
        List<string>? items = null;
        while (records.Read() && records.Type != Brt.EndPCDFields)
        {
            var data = records.Data;
            switch (records.Type)
            {
                case Brt.BeginPCDField:
                    data.Skip(20);
                    names.fields.Add((data.Text(), items = []));
                    break;
                case Brt.BeginPCDFGItems:
                    // A field that groups another has items of its own.
                    items?.Clear();
                    break;
                case Brt.PCDIMissing or Brt.PCDIAMissing:
                    items?.Add("");
                    break;
                case Brt.PCDIString or Brt.PCDIAString:
                    items?.Add(data.Text());
                    break;
                case Brt.PCDINumber or Brt.PCDIANumber:
                    items?.Add(Markup.Number(data.F64()));
                    break;
                case Brt.PCDIBoolean or Brt.PCDIABoolean:
                    items?.Add(data.U8() != 0 ? "TRUE" : "FALSE");
                    break;
                case Brt.PCDIError or Brt.PCDIAError:
                    items?.Add(((CellError)data.U8()).Text());
                    break;
                case Brt.PCDIDatetime or Brt.PCDIADatetime:
                    items?.Add(PivotCacheShapes.DateText(data.Bytes(8)));
                    break;
                case Brt.BeginPCDIRun:
                    {
                        var kind = data.U16();
                        var count = data.U32();
                        for (var i = 0u; i < count && data.Left > 0; i++)
                            items?.Add(kind switch { 1 => Markup.Number(data.F64()), 2 => data.Text(), 0x10 => ((CellError)data.U8()).Text(), _ => PivotCacheShapes.DateText(data.Bytes(8)) });
                        break;
                    }
            }
        }
        return context.Fields = names;
    }

    /// <summary>What the formula of the record that is read names: the records that say it follow, a calculated item's behind the area it stands in.</summary>
    static List<string> Ahead(RecordReader reader, ExchangeContext context)
    {
        var named = new List<string>();
        var back = reader.Offset;
        var calculated = reader.Type == Brt.BeginPCDCalcItem;
        while (reader.Read() && reader.Type is not (Brt.EndPNames or Brt.EndPCDField or Brt.EndPCDCalcItem or Brt.BeginPCDFAtbl))
        {
            var data = reader.Data;
            if (reader.Type == Brt.BeginPName)
            {
                var field = data.I32();
                var names = Of(reader, context);
                named.Add(field >= 0 && field < names.fields.Count ? PivotFormula.Quoted(names.fields[field].Name) : "#NAME?");
            }
            else if (reader.Type == Brt.BeginPNPair && calculated && named.Count > 0)
            {
                var (how, field, item) = (data.U8() & 3, data.I32(), data.I32());
                var names = Of(reader, context);
                if (field < 0 || field >= names.fields.Count)
                    continue;
                var text = how switch
                {
                    1 => (item + 1L).ToString(CultureInfo.InvariantCulture),
                    3 => (item >= 0 ? "+" : "") + item.ToString(CultureInfo.InvariantCulture),
                    _ => item >= 0 && item < names.fields[field].Items.Count ? PivotFormula.Quoted(names.fields[field].Items[item]) : null,
                };
                named[^1] = text == null ? "#NAME?" : $"{PivotFormula.Quoted(names.fields[field].Name)}[{text}]";
            }
        }
        reader.Seek(back);
        reader.Read();
        return named;
    }
}
