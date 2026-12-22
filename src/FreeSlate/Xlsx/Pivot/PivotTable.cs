using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// A pivot table: a summary of a pivot cache's records on a sheet, its fields on rows, columns and filters and its data
/// fields in the body. The table is a view of its definition part: what it is changed in is written into the package at once.
/// </summary>
public sealed partial class PivotTable
{
    internal PivotTable(Worksheet sheet, string part)
    {
        Sheet = sheet;
        Part = part;
    }

    public Worksheet Sheet { get; }

    public Workbook Workbook => Sheet.Workbook;

    internal string Part { get; }

    OpcPackage Package => Workbook.Package;

    byte[]? read;
    XDocument? document;
    PivotDefinition? definition;

    internal XDocument Document
    {
        get
        {
            Fresh();
            return document!;
        }
    }

    internal XElement Root => Document.Root!;

    internal XNamespace Main => Root.Name.Namespace;

    void Fresh()
    {
        byte[] bytes;
        try
        {
            bytes = Package.ReadBytes(Part, keep: true);
        }
        catch (KeyNotFoundException)
        {
            throw new InvalidOperationException("The pivot table is no longer part of the workbook.");
        }
        if (document != null && ReferenceEquals(bytes, read))
            return;
        try
        {
            document = Package.ReadXml(Part);
        }
        catch (XmlException e)
        {
            throw new InvalidDataException($"The pivot table {Part} is no XML: {e.Message}", e);
        }
        if (document.Root?.Name.LocalName != "pivotTableDefinition")
            throw new InvalidDataException($"The part {Part} is no pivot table definition.");
        read = bytes;
        definition = null;
    }

    /// <summary>Writes the markup of the definition into the package.</summary>
    internal void Write()
    {
        var bytes = PackageParts.Bytes(document!);
        Package.Replace(Part, bytes);
        read = bytes;
        definition = null;
    }

    /// <summary>Writes the definition anew from what was read of it.</summary>
    internal void Rewrite()
    {
        Fresh();
        Write();
    }

    /// <summary>Lays the table out anew from its definition and its cache, as Excel's refresh does once it has read the source.</summary>
    internal void Layout() => PivotLayout.Apply(this);

    /// <summary>What the definition says, read once for each state of it.</summary>
    internal PivotDefinition Definition
    {
        get
        {
            Fresh();
            return definition ??= PivotDefinition.Read(Root);
        }
    }

    /// <summary>The table's name, unique among the sheet's pivot tables.</summary>
    public string Name => PivotMarkup.Decode((string?)Root.Attribute("name")) ?? "";

    /// <summary>The cache the table summarizes; null where the file names none the workbook has.</summary>
    public PivotCache? CacheOrNull
    {
        get
        {
            var relationship = Package.Relationships(Part).FirstOrDefault(r => r.Is("pivotCacheDefinition") && !r.External && Package.Exists(r.Target));
            if (relationship != null)
                return Workbook.CacheOf(relationship.Target);
            // A table that names its cache by number only.
            var id = PivotMarkup.Int(Root, "cacheId");
            return id == null ? null : Workbook.PivotCaches.FirstOrDefault(c => c.Id == id);
        }
    }

    /// <summary>The cache the table summarizes.</summary>
    public PivotCache Cache => CacheOrNull ?? throw new InvalidOperationException($"The pivot table {Name} has no pivot cache.");

    /// <summary>The cells of the table: its headers, labels and values, without the filters above it.</summary>
    public RangeRef Location => Definition.Location;

    /// <summary>The cells of the table with its filters above it.</summary>
    public RangeRef TableRange
    {
        get
        {
            var definition = Definition;
            var location = definition.Location;
            if (definition.PageFields.Count == 0 || definition.RowPageCount <= 0)
                return location;
            var top = Math.Max(0, location.Row - 1 - definition.RowPageCount);
            var right = Math.Max(location.LastColumn, location.Column + 3 * Math.Max(1, definition.ColumnPageCount) - 2);
            return new RangeRef(new CellRef(top, location.Column), new CellRef(location.LastRow, right));
        }
    }

    /// <summary>The rows of the header above the labels and values, counted from the table's first row (location firstHeaderRow).</summary>
    public int FirstHeaderRow => Definition.FirstHeaderRow;

    /// <summary>The first row of values, counted from the table's first row (location firstDataRow).</summary>
    public int FirstDataRow => Definition.FirstDataRow;

    /// <summary>The first column of values, counted from the table's first column (location firstDataCol).</summary>
    public int FirstDataColumn => Definition.FirstDataColumn;

    /// <summary>The table's fields, one for each field of its cache, in the cache's order.</summary>
    public IReadOnlyList<PivotField> Fields
    {
        get
        {
            var count = Definition.Fields.Count;
            var list = new List<PivotField>(count);
            for (var i = 0; i < count; i++)
                list.Add(new PivotField(this, i));
            return list;
        }
    }

    /// <summary>A field by its name in the cache or its caption (letters in either case); null where the table has none such.</summary>
    public PivotField? Field(string name)
    {
        var fields = Fields;
        return fields.FirstOrDefault(f => string.Equals(f.SourceName, name, StringComparison.OrdinalIgnoreCase))
            ?? fields.FirstOrDefault(f => string.Equals(f.Caption, name, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>The fields on the rows, outermost first; the values field where the data fields stand on the rows.</summary>
    public IReadOnlyList<PivotField> RowFields => Definition.RowFields.Select(i => i == -2 ? PivotField.Values(this) : new PivotField(this, i)).ToList();

    /// <summary>The fields on the columns, outermost first; the values field where the data fields stand on the columns.</summary>
    public IReadOnlyList<PivotField> ColumnFields => Definition.ColumnFields.Select(i => i == -2 ? PivotField.Values(this) : new PivotField(this, i)).ToList();

    /// <summary>The filters above the table, top first.</summary>
    public IReadOnlyList<PivotField> PageFields => Definition.PageFields.Select(p => new PivotField(this, p.Field)).ToList();

    /// <summary>The data fields: the values summarized in the table's body, in their order.</summary>
    public IReadOnlyList<PivotDataField> DataFields
    {
        get
        {
            var count = Definition.DataFields.Count;
            var list = new List<PivotDataField>(count);
            for (var i = 0; i < count; i++)
                list.Add(new PivotDataField(this, i));
            return list;
        }
    }

    /// <summary>A data field by its caption (letters in either case); null where the table has none such.</summary>
    public PivotDataField? DataField(string caption) => DataFields.FirstOrDefault(d => string.Equals(d.Caption, caption, StringComparison.OrdinalIgnoreCase));

    /// <summary>Whether the table shows a grand total for each row (a column at its right).</summary>
    public bool RowGrandTotals => Definition.RowGrandTotals;

    /// <summary>Whether the table shows a grand total for each column (a row at its bottom).</summary>
    public bool ColumnGrandTotals => Definition.ColumnGrandTotals;

    /// <summary>Whether the data fields stand on the rows (else on the columns).</summary>
    public bool DataOnRows => Definition.DataOnRows;

    /// <summary>The caption of the grand totals; null for the workbook language's word.</summary>
    public string? GrandTotalCaption => Definition.GrandTotalCaption;

    /// <summary>The caption above the row labels in compact form; null for the workbook language's word.</summary>
    public string? RowHeaderCaption => Definition.RowHeaderCaption;

    /// <summary>The caption above the column labels in compact form; null for the workbook language's word.</summary>
    public string? ColumnHeaderCaption => Definition.ColumnHeaderCaption;

    /// <summary>The text shown for values that are errors where <see cref="ShowErrorCaption"/> is set.</summary>
    public string? ErrorCaption => Definition.ErrorCaption;

    public bool ShowErrorCaption => Definition.ShowError;

    /// <summary>The text shown in empty cells where <see cref="ShowMissingCaption"/> is set.</summary>
    public string? MissingCaption => Definition.MissingCaption;

    public bool ShowMissingCaption => Definition.ShowMissing;

    /// <summary>The steps of indent of each level of the row labels in compact form.</summary>
    public int CompactRowIndent => Definition.Indent + 1;

    XElement? StyleInfo => Root.Element(Main + "pivotTableStyleInfo");

    bool StyleFlag(string attribute) => (string?)StyleInfo?.Attribute(attribute) is "1" or "true";

    /// <summary>
    /// The name of the style that formats the table, one of Excel's (<see cref="Styles.TableStyle.Names"/>) or of the
    /// workbook's own; null for none. The cells' own formats lie over it.
    /// </summary>
    /// <exception cref="ArgumentException">There is no style of the name.</exception>
    public string? StyleName
    {
        get => (string?)StyleInfo?.Attribute("name") is { Length: > 0 } name ? name : null;
        set
        {
            if (value != null && Workbook.Styles.TableStyle(value) == null)
                throw new ArgumentException($"The workbook has no table style {value}.", nameof(value));
            Restyle("name", value);
        }
    }

    /// <summary>Whether the style's formats for the labels of the rows show, for the headers, its stripes of rows and of columns, and the grand totals at the right.</summary>
    public bool ShowRowHeaders
    {
        get => StyleFlag("showRowHeaders");
        set => Restyle("showRowHeaders", value ? "1" : "0");
    }

    public bool ShowColumnHeaders
    {
        get => StyleFlag("showColHeaders");
        set => Restyle("showColHeaders", value ? "1" : "0");
    }

    public bool ShowRowStripes
    {
        get => StyleFlag("showRowStripes");
        set => Restyle("showRowStripes", value ? "1" : "0");
    }

    public bool ShowColumnStripes
    {
        get => StyleFlag("showColStripes");
        set => Restyle("showColStripes", value ? "1" : "0");
    }

    public bool ShowLastColumn
    {
        get => StyleFlag("showLastColumn");
        set => Restyle("showLastColumn", value ? "1" : "0");
    }

    /// <summary>Writes a setting of the table's style into its definition.</summary>
    void Restyle(string attribute, string? value)
    {
        if (Refusals.Protection(Sheet) != null)
            throw new InvalidOperationException(Refusals.Protected);
        if (StyleInfo is not { } info)
        {
            info = new XElement(Main + "pivotTableStyleInfo", new XAttribute("showRowHeaders", "1"), new XAttribute("showColHeaders", "1"),
                new XAttribute("showRowStripes", "0"), new XAttribute("showColStripes", "0"), new XAttribute("showLastColumn", "1"));
            PivotMarkup.Replace(Root, "pivotTableStyleInfo", info, PivotMarkup.TableOrder);
        }
        info.SetAttributeValue(attribute, value);
        Write();
        Workbook.Revision++;
    }

    public override string ToString() => $"PivotTable {Name} {Sheet.Name}!{Location}";

    /// <summary>The element of a table field, by its place.</summary>
    internal XElement FieldElement(int index)
    {
        var field = Definition.Fields;
        if ((uint)index >= (uint)field.Count)
            throw new ArgumentOutOfRangeException(nameof(index));
        return field[index].Element!;
    }
}

/// <summary>A field of a pivot table: a field of its cache as the table shows it.</summary>
public sealed partial class PivotField
{
    internal PivotField(PivotTable table, int index)
    {
        Table = table;
        Index = index;
    }

    /// <summary>The field that stands for the data fields where there are several of them on an axis.</summary>
    internal static PivotField Values(PivotTable table) => new(table, -2);

    public PivotTable Table { get; }

    /// <summary>The field's place among the cache's fields; -2 for the values field.</summary>
    public int Index { get; }

    /// <summary>Whether the field stands for the data fields on an axis.</summary>
    public bool IsValues => Index == -2;

    internal FieldDefinition? Definition => Index >= 0 && Index < Table.Definition.Fields.Count ? Table.Definition.Fields[Index] : null;

    internal PivotCacheField? CacheField => Index >= 0 && Table.CacheOrNull is { } cache && Index < cache.Fields.Count ? cache.Fields[Index] : null;

    /// <summary>The field's name in the cache (the column's header in the source).</summary>
    public string SourceName => IsValues ? Table.Definition.DataCaption : CacheField?.Name ?? "";

    /// <summary>The field's caption in the table: its own where it has one, else its name.</summary>
    public string Caption => IsValues ? Table.Definition.DataCaption : Definition?.Caption ?? SourceName;

    /// <summary>The axis the field stands on.</summary>
    public PivotAxis Orientation
    {
        get
        {
            if (IsValues)
                return Table.Definition.DataOnRows ? PivotAxis.Row : PivotAxis.Column;
            return Definition?.Axis ?? PivotAxis.None;
        }
    }

    /// <summary>The field's place on its axis, counted from 1; 0 for a field on no axis.</summary>
    public int Position
    {
        get
        {
            var definition = Table.Definition;
            var list = Orientation switch
            {
                PivotAxis.Row => definition.RowFields,
                PivotAxis.Column => definition.ColumnFields,
                PivotAxis.Page => definition.PageFields.Select(p => p.Field).ToList(),
                _ => [],
            };
            return list.IndexOf(Index) + 1;
        }
    }

    /// <summary>Whether a data field summarizes the field.</summary>
    public bool IsDataField => Definition?.DataField ?? false;

    /// <summary>The field's items as the table lists them, in the table's order.</summary>
    public IReadOnlyList<PivotItem> Items
    {
        get
        {
            if (Definition is not { } definition)
                return [];
            var list = new List<PivotItem>();
            for (var i = 0; i < definition.Items.Count; i++)
            {
                if (definition.Items[i].Type == "data")
                    list.Add(new PivotItem(this, i));
            }
            return list;
        }
    }

    /// <summary>An item by its name (letters in either case); null where the field has none such.</summary>
    public PivotItem? Item(string name) => Items.FirstOrDefault(i => string.Equals(i.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>Whether the field shows its automatic subtotal.</summary>
    public bool AutomaticSubtotal => Definition?.DefaultSubtotal ?? false;

    /// <summary>The functions of the field's subtotals beside the automatic one.</summary>
    public IReadOnlyList<PivotFunction> Subtotals => Definition?.Subtotals ?? [];

    /// <summary>Whether the field's items are sorted ("ascending", "descending"); "manual" for the order the table keeps.</summary>
    public string SortType => Definition?.SortType ?? "manual";

    public override string ToString() => Caption;
}

/// <summary>An item of a pivot field: one of the values its records have, or a group of them.</summary>
public sealed class PivotItem
{
    internal PivotItem(PivotField field, int place)
    {
        Field = field;
        Place = place;
    }

    public PivotField Field { get; }

    /// <summary>The item's place among the field's items in the definition (subtotal items counted).</summary>
    internal int Place { get; }

    internal ItemDefinition Definition => Field.Definition!.Items[Place];

    /// <summary>The item's place among the cache field's items (shared or group items); -1 where it names none.</summary>
    public int CacheIndex => Definition.Index;

    /// <summary>The item's value in the cache.</summary>
    public PivotValue Value
    {
        get
        {
            var items = Field.CacheField?.TableItems;
            var index = Definition.Index;
            return items != null && (uint)index < (uint)items.Count ? items[index] : PivotValue.Missing;
        }
    }

    /// <summary>The item's name: its caption where it has one, else its value as the table shows it.</summary>
    public string Name => Definition.Caption ?? PivotText.Label(Value, Field.Table.Workbook);

    /// <summary>Whether the table shows the item (not filtered out).</summary>
    public bool Visible => !Definition.Hidden;

    /// <summary>Whether the item shows the items of the fields inside it (not collapsed).</summary>
    public bool ShowDetail => Definition.ShowDetail;

    /// <summary>Whether the item no longer is in the source (kept by the table until a refresh drops it).</summary>
    public bool Missing => Definition.Missing;

    /// <summary>Whether the item is calculated by a formula.</summary>
    public bool IsCalculated => Definition.Formula;

    public override string ToString() => Name;
}

/// <summary>A data field of a pivot table: a field's values summarized in the body.</summary>
public sealed partial class PivotDataField
{
    internal PivotDataField(PivotTable table, int index)
    {
        Table = table;
        Index = index;
    }

    public PivotTable Table { get; }

    /// <summary>The data field's place among the table's data fields.</summary>
    public int Index { get; }

    internal DataDefinition Definition => Table.Definition.DataFields[Index];

    /// <summary>The caption of the data field, as the table shows it ("Sum of Amount").</summary>
    public string Caption => Definition.Name;

    /// <summary>The field whose values are summarized.</summary>
    public PivotField SourceField => new(Table, Definition.Field);

    public PivotFunction Function => Definition.Function;

    public PivotShowAs ShowAs => Definition.ShowAs;

    /// <summary>The field the values are shown relative to; null for none.</summary>
    public PivotField? BaseField => Definition.ShowAs == PivotShowAs.Normal || Definition.BaseField < 0 ? null : new PivotField(Table, Definition.BaseField);

    /// <summary>The number format of the values; null for the general one.</summary>
    public string? NumberFormat => Definition.NumberFormatId is { } id ? Table.Workbook.Styles.Code(id) : null;

    public override string ToString() => Caption;
}
