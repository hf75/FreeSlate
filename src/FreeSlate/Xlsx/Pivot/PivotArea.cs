using System.Xml.Linq;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>Which cells of a part of a pivot table are meant.</summary>
public enum PivotAreaCells
{
    /// <summary>The labels of the part and its values.</summary>
    LabelsAndValues,

    /// <summary>The labels alone: the items' captions, those of the totals.</summary>
    Labels,

    /// <summary>The values alone.</summary>
    Values,

    /// <summary>The cells of the corner, above the labels of the rows and beside those of the columns.</summary>
    Corner,

    /// <summary>The headers right of the column fields' names, above the labels of the columns.</summary>
    TopRight,

    /// <summary>The cell with a field's name.</summary>
    Button,
}

/// <summary>
/// A part of a pivot table, as its formats, its conditional formats and its sorting name one: all of it, the values and
/// labels of items of some of its fields, their totals, the grand totals, the corner. A part is no fixed range: it takes
/// the cells the report shows it in, however the report is laid out (<see cref="PivotTable.Ranges"/>).
/// </summary>
public sealed class PivotArea
{
    internal enum Kind { None, Normal, Data, All, Origin, Button, TopRight }

    internal Kind Type { get; init; } = Kind.Normal;

    /// <summary>The field of a button, or the one a total belongs to.</summary>
    internal int? Field { get; init; }

    /// <summary>Whether only values are meant, or only labels; both where neither is.</summary>
    internal bool DataOnly { get; init; } = true;
    internal bool LabelOnly { get; init; }

    internal bool GrandRow { get; init; }
    internal bool GrandColumn { get; init; }

    /// <summary>Whether items are named by the places of the cache's items, not by those of the table's.</summary>
    internal bool CacheIndex { get; init; }

    /// <summary>Whether the first line of an item alone is meant: its heading where it has one above those inside it.</summary>
    internal bool Outline { get; init; } = true;

    /// <summary>Whether the line of an item's total is meant (collapsedLevelsAreSubtotals).</summary>
    internal bool Collapsed { get; init; }

    /// <summary>A part of a rectangle of labels or values, counted in it; the last column and row there are 255.</summary>
    internal RangeRef? Offset { get; init; }

    /// <summary>The axis as the file names it: axisRow, axisCol, axisPage, axisValues.</summary>
    internal string? Axis { get; init; }
    internal int? FieldPosition { get; init; }

    internal IReadOnlyList<Reference> References { get; init; } = [];

    /// <summary>Items of a field a part is of; -2 for the data fields.</summary>
    internal sealed class Reference
    {
        public int Field { get; init; }

        /// <summary>The items by their places among the field's items, the data fields by theirs; none for all.</summary>
        public IReadOnlyList<int> Items { get; init; } = [];

        /// <summary>Whether the field's labels are meant; else its items only say which cells.</summary>
        public bool Selected { get; init; } = true;

        /// <summary>The totals of the items that are meant, not the items' own lines: the automatic one, and those of functions of their own.</summary>
        public bool Automatic { get; init; }
        public IReadOnlyList<PivotFunction> Functions { get; init; } = [];

        public bool Totals => Automatic || Functions.Count > 0;

        /// <summary>
        /// Whether the items' own lines are meant beside their totals. Excel knows such a part while the workbook is open and
        /// writes it as one of the totals alone (measured: they alone have the format when the file is read back).
        /// </summary>
        public bool WithItems { get; init; }

        public Reference With(bool? selected = null, bool? items = null, bool? totals = null) => new()
        {
            Field = Field, Items = Items, Selected = selected ?? Selected, WithItems = items ?? WithItems,
            Automatic = totals != false && Automatic, Functions = totals != false ? Functions : [],
        };

        public bool Has(int item) => Items.Count == 0 || Items.Contains(item);
    }

    /// <summary>The part in parts a file can tell: items and their totals each by themselves.</summary>
    internal IEnumerable<PivotArea> Told()
    {
        var at = 0;
        while (at < References.Count && !References[at].WithItems)
            at++;
        return at == References.Count ? [this]
            : new[] { References[at].With(items: false, totals: false), References[at].With(items: false) }.SelectMany(r => With([.. References.Take(at), r, .. References.Skip(at + 1)]).Told());
    }

    /// <summary>Whether two parts name the values of the same items, one of them the items' own lines and the other one their totals.</summary>
    internal bool IsBeside(PivotArea other)
    {
        return !LabelOnly && !other.LabelOnly && References.Any(r => r.Totals) != other.References.Any(r => r.Totals) && Plain(this) == Plain(other);

        static string Plain(PivotArea area) => area.With([.. area.References.Select(r => r.With(totals: false))]).ToString();
    }

    internal PivotArea With(IReadOnlyList<Reference> references) => new()
    {
        Type = Type, Field = Field, DataOnly = DataOnly, LabelOnly = LabelOnly, GrandRow = GrandRow, GrandColumn = GrandColumn, CacheIndex = CacheIndex, Outline = Outline,
        Collapsed = Collapsed, Offset = Offset, Axis = Axis, FieldPosition = FieldPosition, References = references,
    };

    /// <summary>The part without its offset: all the cells of its labels.</summary>
    internal PivotArea OfAll() => new()
    {
        Type = Type, Field = Field, DataOnly = DataOnly, LabelOnly = LabelOnly, GrandRow = GrandRow, GrandColumn = GrandColumn, CacheIndex = CacheIndex, Outline = Outline,
        Collapsed = Collapsed, Axis = Axis, FieldPosition = FieldPosition, References = References,
    };

    /// <summary>
    /// Whether the part lies in another one by what both name: a format given to that one takes the place of this one's
    /// (measured: a value made bold and then its row not leaves the row's format alone, but all values do not take the
    /// place of one, p1 and p3).
    /// </summary>
    internal bool Within(PivotArea other)
    {
        if (other is { Type: Kind.All, DataOnly: false, LabelOnly: false })
            return true;
        if (Type != other.Type || LabelOnly != other.LabelOnly || DataOnly != other.DataOnly || CacheIndex != other.CacheIndex || Outline != other.Outline || other.Offset is { } offset && offset != Offset
            || other.References.Count == 0 && References.Count > 0)
            return false;
        if (Type is Kind.Button)
            return Field == other.Field;
        if (Type != Kind.Normal)
            return true;
        if (other.GrandRow && !GrandRow || other.GrandColumn && !GrandColumn || Axis != other.Axis && (Axis == "axisValues" || other.Axis == "axisValues"))
            return false;
        foreach (var named in other.References)
        {
            if (References.FirstOrDefault(r => r.Field == named.Field) is not { } own || own.Totals != named.Totals || own.Automatic != named.Automatic || !own.Functions.SequenceEqual(named.Functions)
                || named.Items.Count > 0 && (own.Items.Count == 0 || !own.Items.All(named.Items.Contains)))
                return false;
        }
        return true;
    }

    /// <summary>What stands for the data fields where a reference names a field.</summary>
    const uint DataFields = unchecked((uint)-2);

    internal const int LastOffset = 255;

    internal static PivotArea Read(XElement element)
    {
        var main = element.Name.Namespace;
        var references = new List<Reference>();
        foreach (var reference in element.Element(main + "references")?.Elements(main + "reference") ?? [])
        {
            if (PivotMarkup.UInt(reference, "field") is not { } field)
                continue;
            references.Add(new Reference
            {
                Field = field == DataFields ? -2 : field > int.MaxValue ? -1 : (int)field,
                Items = [.. reference.Elements(main + "x").Select(x => PivotMarkup.Int(x, "v") ?? 0)],
                Selected = PivotMarkup.Flag(reference, "selected", true),
                Automatic = PivotMarkup.Flag(reference, "defaultSubtotal", false),
                Functions = PivotDefinition.SubtotalsOf(reference),
            });
        }
        return new PivotArea
        {
            Type = (string?)element.Attribute("type") switch
            {
                "none" => Kind.None, "data" => Kind.Data, "all" => Kind.All, "origin" => Kind.Origin, "button" => Kind.Button, "topRight" => Kind.TopRight,
                _ => Kind.Normal,
            },
            Field = PivotMarkup.UInt(element, "field") is { } own ? own == DataFields ? -2 : own > int.MaxValue ? -1 : (int)own : PivotMarkup.Int(element, "field"),
            DataOnly = PivotMarkup.Flag(element, "dataOnly", true),
            LabelOnly = PivotMarkup.Flag(element, "labelOnly", false),
            GrandRow = PivotMarkup.Flag(element, "grandRow", false),
            GrandColumn = PivotMarkup.Flag(element, "grandCol", false),
            CacheIndex = PivotMarkup.Flag(element, "cacheIndex", false),
            Outline = PivotMarkup.Flag(element, "outline", true),
            Collapsed = PivotMarkup.Flag(element, "collapsedLevelsAreSubtotals", false),
            Offset = (string?)element.Attribute("offset") is { } offset && RangeRef.TryParse(offset, out var range) ? range : null,
            Axis = (string?)element.Attribute("axis"),
            FieldPosition = PivotMarkup.Int(element, "fieldPosition"),
            References = references,
        };
    }

    /// <summary>The part as a file has it, with what Excel writes in Excel's order.</summary>
    internal XElement Write(XNamespace main)
    {
        var area = new XElement(main + "pivotArea");
        if (Field is { } field)
            area.SetAttributeValue("field", field == -2 ? "-2" : PivotMarkup.Text(field));
        if (Type != Kind.Normal)
            area.SetAttributeValue("type", Type switch { Kind.None => "none", Kind.Data => "data", Kind.All => "all", Kind.Origin => "origin", Kind.Button => "button", _ => "topRight" });
        PivotMarkup.SetFlag(area, "dataOnly", DataOnly, true);
        PivotMarkup.SetFlag(area, "labelOnly", LabelOnly, false);
        PivotMarkup.SetFlag(area, "grandRow", GrandRow, false);
        PivotMarkup.SetFlag(area, "grandCol", GrandColumn, false);
        PivotMarkup.SetFlag(area, "cacheIndex", CacheIndex, false);
        PivotMarkup.SetFlag(area, "outline", Outline, true);
        PivotMarkup.SetFlag(area, "collapsedLevelsAreSubtotals", Collapsed, false);
        if (Offset is { } offset)
            area.SetAttributeValue("offset", offset.ToString());
        area.SetAttributeValue("axis", Axis);
        if (FieldPosition is { } position)
            area.SetAttributeValue("fieldPosition", PivotMarkup.Text(position));
        if (References.Count > 0)
        {
            var references = new XElement(main + "references", new XAttribute("count", References.Count));
            foreach (var reference in References)
            {
                var element = new XElement(main + "reference", new XAttribute("field", unchecked((uint)reference.Field)), new XAttribute("count", reference.Items.Count));
                PivotMarkup.SetFlag(element, "selected", reference.Selected, true);
                PivotMarkup.SetFlag(element, "defaultSubtotal", reference.Automatic, false);
                foreach (var (attribute, function) in PivotDefinition.SubtotalAttributes)
                    PivotMarkup.SetFlag(element, attribute, reference.Functions.Contains(function), false);
                foreach (var item in reference.Items)
                    element.Add(new XElement(main + "x", new XAttribute("v", item)));
                references.Add(element);
            }
            area.Add(references);
        }
        return area;
    }

    /// <summary>The part as text, to tell two of them apart.</summary>
    public override string ToString() => string.Join(" ", Write(XNamespace.None).DescendantsAndSelf().Where(e => e.Name.LocalName is "pivotArea" or "reference")
        .Select(e => string.Join(" ", e.Attributes().Where(a => a.Name.LocalName != "count").Select(a => $"{a.Name.LocalName}={a.Value}")) + (e.HasElements && e.Name.LocalName == "reference" ? ":" + string.Join(",", e.Elements().Select(x => x.Attribute("v")!.Value)) : "")));
}
