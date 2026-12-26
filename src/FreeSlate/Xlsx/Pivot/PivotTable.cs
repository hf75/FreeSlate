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

    /// <summary>The sheet the table stands on; for a table without a sheet (<see cref="Workbook.SheetlessPivotTables"/>) one of its own that shows its cells and is none of the workbook's.</summary>
    public Worksheet Sheet { get; }

    /// <summary>Whether the table stands on a sheet of the workbook.</summary>
    public bool OnSheet => Sheet.Sheetless == null;

    public Workbook Workbook => Sheet.Workbook;

    KeptAnswers? kept;

    /// <summary>
    /// What gives the table its items and values where its cache keeps no records: what the workbook is told to ask
    /// (<see cref="Workbook.PivotAnswers"/>), else what a table without a sheet keeps in its part; null for a table of records.
    /// </summary>
    internal PivotAnswers? Answers => Workbook.PivotAnswers?.Invoke(this) ?? (PivotAnswers?)answered ?? (OnSheet || Cache.HasRecords ? null : kept ??= new KeptAnswers(this));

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
        (definition, answered, kept) = (null, null, null);
    }

    /// <summary>Writes the markup of the definition into the package.</summary>
    internal void Write()
    {
        var bytes = PackageParts.Bytes(document!);
        Package.Replace(Part, bytes);
        read = bytes;
        definition = null;
    }

    /// <summary>
    /// Notes that today's Excel's rules have laid the table out: what an older version said beyond its own knowledge goes
    /// (measured: a table of Excel 2007 or older loses its settings of Excel 2010 when it is refreshed).
    /// </summary>
    internal void Modernize()
    {
        var root = Root;
        if (PivotMarkup.Int(root, "updatedVersion") is not >= 4 && root.Element(Main + "extLst") is { } list)
        {
            list.Elements().Where(e => e.Elements().Any(x => x.Name == PivotDefinition.X14 + "pivotTableDefinition")).Remove();
            if (!list.HasElements)
                list.Remove();
        }
        if (PivotMarkup.Int(root, "updatedVersion") is not >= 8)
            root.SetAttributeValue("updatedVersion", "8");
        // What other programs leave out and Excel always writes, and a field's automatic subtotal, which one of its own switches off anyway.
        foreach (var field in root.Element(Main + "pivotFields")?.Elements(Main + "pivotField") ?? [])
        {
            if (PivotDefinition.SubtotalsOf(field).Count > 0)
                field.SetAttributeValue("defaultSubtotal", null);
            if (PivotMarkup.Int(field, "itemPageCount") == 0)
                field.SetAttributeValue("itemPageCount", null);
        }
        foreach (var data in root.Element(Main + "dataFields")?.Elements(Main + "dataField") ?? [])
        {
            data.SetAttributeValue("baseField", (string?)data.Attribute("baseField") ?? "0");
            data.SetAttributeValue("baseItem", (string?)data.Attribute("baseItem") ?? "0");
        }
        foreach (var page in root.Element(Main + "pageFields")?.Elements(Main + "pageField") ?? [])
            page.SetAttributeValue("hier", (string?)page.Attribute("hier") ?? "0");
        if (root.Element(Main + "pivotTableStyleInfo") is { } style)
        {
            foreach (var flag in new[] { "showRowHeaders", "showColHeaders", "showRowStripes", "showColStripes", "showLastColumn" })
                style.SetAttributeValue(flag, (string?)style.Attribute(flag) ?? "0");
        }
    }

    /// <summary>Makes the definition one of today's version, where its cache asks for it (upgradeOnRefresh).</summary>
    internal void Upgrade()
    {
        Root.SetAttributeValue("createdVersion", "8");
        Root.SetAttributeValue("minRefreshableVersion", (string?)Root.Attribute("minRefreshableVersion") ?? "3");
        Root.SetAttributeValue("showItems", null);
    }

    /// <summary>Writes the definition anew from what was read of it.</summary>
    internal void Rewrite()
    {
        Fresh();
        Write();
    }

    /// <summary>What the definition holds, for a change that may have to be taken back.</summary>
    internal byte[] Keep() => Package.ReadBytes(Part, keep: true);

    internal void Restore(byte[] kept)
    {
        Package.Replace(Part, kept);
        (document, definition, read) = (null, null, null);
    }

    /// <summary>Forgets what was read of the definition, whose markup changed.</summary>
    internal void Changed() => definition = null;

    /// <summary>Lays the table out anew from its definition and its cache, as Excel's refresh does once it has read the source.</summary>
    internal void Layout() => PivotLayout.Apply([(this, Filled)]);

    /// <summary>What the definition says, read once for each state of it.</summary>
    internal PivotDefinition Definition
    {
        get
        {
            Fresh();
            return definition ??= Named(PivotDefinition.Read(Root));
        }
    }

    /// <summary>
    /// Data fields without a name of their own have that of their measure in tables on a data model or a server; in others they show none
    /// (measured with the corpus).
    /// </summary>
    PivotDefinition Named(PivotDefinition read)
    {
        if (read.DataFields.Exists(d => d.Name.Length == 0) && CacheOrNull is { Fields: { } fields } cache && cache.Root.Element(cache.Main + "cacheHierarchies") != null)
        {
            foreach (var data in read.DataFields)
            {
                if (data.Name.Length == 0 && (uint)data.Field < (uint)fields.Count)
                    data.Name = fields[data.Field].Caption;
            }
        }
        return read;
    }

    Painting.PivotFrame? frame;

    /// <summary>The table's rows and columns as its definition lists them.</summary>
    internal Painting.PivotFrame Frame => frame is { } known && ReferenceEquals(known.Definition, Definition) ? known : frame = new Painting.PivotFrame(this);

    /// <summary>The table's name, unique among the sheet's pivot tables.</summary>
    public string Name
    {
        get => PivotMarkup.Decode((string?)Root.Attribute("name")) ?? "";
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (string.Equals(value, Name, StringComparison.Ordinal))
                return;
            if (!string.Equals(value, Name, StringComparison.OrdinalIgnoreCase))
                PivotMaker.CheckName(Sheet, value);
            Slicers.SlicerSync.Renamed(this, value);
            if (OnSheet)
                PivotCharts.Renamed(Workbook, Sheet.Name, Sheet.Name, (Name, value));
            Root.SetAttributeValue("name", PivotMarkup.Encode(value));
            Write();
            Workbook.QueryTableParts.Reports();
            Workbook.Edited();
        }
    }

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
            if (definition.RowPageCount <= 0)
                return location;
            var top = Math.Max(0, location.Row - 1 - definition.RowPageCount);
            var right = Math.Max(location.LastColumn, location.Column + 3 * Math.Max(1, definition.ColumnPageCount) - 2);
            return new RangeRef(new CellRef(top, location.Column), new CellRef(location.LastRow, right));
        }
    }

    /// <summary>The cells of the filters above the table: of each its name and what it shows.</summary>
    internal IEnumerable<RangeRef> FilterCells
    {
        get
        {
            var (definition, place) = (Definition, TableRange);
            for (var i = 0; i < definition.PageFields.Count && definition.RowPageCount > 0; i++)
            {
                var (down, across) = definition.FilterPlace(i);
                yield return new RangeRef(place.Row + down, place.Column + 3 * across, place.Row + down, place.Column + 3 * across + 1);
            }
        }
    }

    /// <summary>All cells the table fills: its own and those of its filters. What stands beside the filters, or between them and the table, is the sheet's.</summary>
    internal List<RangeRef> Filled => Definition.FiltersAlone ? [.. FilterCells] : [Location, .. FilterCells];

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
            var names = CacheOrNull?.Fields;
            var list = new List<PivotField>(count);
            for (var i = 0; i < count; i++)
                list.Add(new PivotField(this, i, names != null && i < names.Count ? names[i].Name : null));
            return list;
        }
    }

    /// <summary>A field by its name in the cache or its caption (letters in either case); null where the table has none such.</summary>
    public PivotField? Field(string name)
    {
        var fields = Fields;
        return fields.FirstOrDefault(f => string.Equals(f.SourceName, name, StringComparison.OrdinalIgnoreCase))
            ?? fields.FirstOrDefault(f => string.Equals(f.Caption, name, StringComparison.OrdinalIgnoreCase))
            ?? (IsOnModel && ModelFields.Of(Cache).Find(name) is { } of ? fields.FirstOrDefault(f => string.Equals(f.SourceName, of.Entry.Field(of.Level), StringComparison.OrdinalIgnoreCase)) : null);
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
    public bool RowGrandTotals
    {
        // The file names the totals by where they stand: the last column is one of the columns (measured: p016).
        get => Definition.ColumnGrandTotals;
        set => SetFlag("colGrandTotals", value, true);
    }

    /// <summary>Whether the table shows a grand total for each column (a row at its bottom).</summary>
    public bool ColumnGrandTotals
    {
        get => Definition.RowGrandTotals;
        set => SetFlag("rowGrandTotals", value, true);
    }

    /// <summary>Whether the data fields stand on the rows (else on the columns); see <see cref="ValuesField"/>.</summary>
    public bool DataOnRows => Definition.DataOnRows;

    /// <summary>The caption of the grand totals; null for the workbook language's word.</summary>
    public string? GrandTotalCaption
    {
        get => Definition.GrandTotalCaption;
        set => SetText("grandTotalCaption", value);
    }

    /// <summary>The caption above the row labels in compact form; null for the workbook language's word.</summary>
    public string? RowHeaderCaption
    {
        get => Definition.RowHeaderCaption;
        set => SetText("rowHeaderCaption", value);
    }

    /// <summary>The caption above the column labels in compact form; null for the workbook language's word.</summary>
    public string? ColumnHeaderCaption
    {
        get => Definition.ColumnHeaderCaption;
        set => SetText("colHeaderCaption", value);
    }

    /// <summary>The text shown for values that are errors where <see cref="ShowErrorCaption"/> is set.</summary>
    public string? ErrorCaption
    {
        get => Definition.ErrorCaption;
        set => SetText("errorCaption", value);
    }

    public bool ShowErrorCaption
    {
        get => Definition.ShowError;
        set => SetFlag("showError", value, false);
    }

    /// <summary>The text shown in empty cells where <see cref="ShowMissingCaption"/> is set.</summary>
    public string? MissingCaption
    {
        get => Definition.MissingCaption;
        set => SetText("missingCaption", value);
    }

    public bool ShowMissingCaption
    {
        get => Definition.ShowMissing;
        set => SetFlag("showMissing", value, true);
    }

    /// <summary>The steps of indent of each level of the row labels in compact form, 0 to 127.</summary>
    public int CompactRowIndent
    {
        get => (Definition.Indent + 1) & 127;
        set
        {
            if (value is < 0 or > 127)
                throw new ArgumentOutOfRangeException(nameof(value), value, "The indent is 0 to 127 steps.");
            // The file counts from 1, and writes 127 for no indent.
            Change(() => Root.SetAttributeValue("indent", PivotMarkup.Text(value == 0 ? 127 : value - 1)));
        }
    }

    /// <summary>Whether the table shows the names of its fields above their items, with their buttons.</summary>
    public bool ShowHeaders
    {
        get => Definition.ShowHeaders;
        set => SetFlag("showHeaders", value, true);
    }

    /// <summary>Whether the labels of items with others inside them are merged over these, in tabular form.</summary>
    public bool MergeLabels
    {
        get => Definition.MergeItem;
        set => SetFlag("mergeItem", value, false);
    }

    /// <summary>Whether items have buttons that open and close what lies inside them.</summary>
    public bool ShowButtons
    {
        get => Definition.ShowDrill;
        set => SetFlag("showDrill", value, true);
    }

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
            // A table without a style has lines of its own around its cells, which one with a style has not (measured: p10).
            if (StyleName == null != (value == null) && CacheOrNull is { HasRecords: true } or { IsOnModel: true })
            {
                if (Refusals.Protection(Sheet) != null)
                    throw new InvalidOperationException(Refusals.Protected);
                Change(() => PutStyle("name", value));
            }
            else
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
        PutStyle(attribute, value);
        Write();
        Workbook.Revision++;
    }

    /// <summary>Gives the table another style where its own was deleted, on a protected sheet too.</summary>
    internal void Restyle(string name)
    {
        PutStyle("name", name.Length > 0 ? name : null);
        Write();
        Workbook.Revision++;
    }

    void PutStyle(string attribute, string? value)
    {
        if (StyleInfo is not { } info)
        {
            info = new XElement(Main + "pivotTableStyleInfo", new XAttribute("showRowHeaders", "1"), new XAttribute("showColHeaders", "1"),
                new XAttribute("showRowStripes", "0"), new XAttribute("showColStripes", "0"), new XAttribute("showLastColumn", "1"));
            PivotMarkup.Replace(Root, "pivotTableStyleInfo", info, PivotMarkup.TableOrder);
        }
        info.SetAttributeValue(attribute, value);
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
    internal PivotField(PivotTable table, int index) : this(table, index, index >= 0 && table.CacheOrNull is { } cache && index < cache.Fields.Count ? cache.Fields[index].Name : null)
    {
    }

    internal PivotField(PivotTable table, int index, string? name)
    {
        Table = table;
        place = index;
        this.name = name;
    }

    /// <summary>The field that stands for the data fields where there are several of them on an axis.</summary>
    internal static PivotField Values(PivotTable table) => new(table, -2, null);

    readonly string? name;
    int place;

    public PivotTable Table { get; }

    /// <summary>
    /// The field's place among the cache's fields; -2 for the values field. A refresh may have moved it: the field stays
    /// the one of its name.
    /// </summary>
    public int Index
    {
        get
        {
            if (name == null || Table.CacheOrNull?.Fields is not { } fields)
                return place;
            if ((uint)place >= (uint)fields.Count || !string.Equals(fields[place].Name, name, StringComparison.OrdinalIgnoreCase))
            {
                place = -1;
                for (var f = 0; f < fields.Count && place < 0; f++)
                {
                    if (string.Equals(fields[f].Name, name, StringComparison.OrdinalIgnoreCase))
                        place = f;
                }
            }
            return place >= 0 ? place : throw new InvalidOperationException($"The pivot table no longer has a field {name}.");
        }
    }

    /// <summary>Whether the field stands for the data fields on an axis.</summary>
    public bool IsValues => place == -2;

    internal FieldDefinition? Definition => Index is >= 0 and var index && index < Table.Definition.Fields.Count ? Table.Definition.Fields[index] : null;

    internal PivotCacheField? CacheField => Index is >= 0 and var index && Table.CacheOrNull is { } cache && index < cache.Fields.Count ? cache.Fields[index] : null;

    /// <summary>The field's name in the cache (the column's header in the source).</summary>
    public string SourceName => IsValues ? Table.Definition.DataCaption : CacheField?.Name ?? "";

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

    public override string ToString() => Caption;
}

/// <summary>An item of a pivot field: one of the values its records have, or a group of them.</summary>
public sealed partial class PivotItem
{
    internal PivotItem(PivotField field, int place)
    {
        Field = field;
        this.place = place;
        value = ValueAt(place);
        if (field.Table.CacheOrNull is { IsOnModel: true } && field.CacheField is { } cached)
            unique = ModelView.Names(cached).ElementAtOrDefault(Field.Definition!.Items[place].Index);
    }

    /// <summary>The member of the data model: several may have the same value, as the first quarters of two years.</summary>
    readonly string? unique;

    int place;
    readonly PivotValue value;

    public PivotField Field { get; }

    PivotValue ValueAt(int at)
    {
        var values = Field.CacheField?.TableItems;
        var items = Field.Definition!.Items;
        return values != null && (uint)at < (uint)items.Count && (uint)items[at].Index < (uint)values.Count ? values[items[at].Index] : PivotValue.Missing;
    }

    /// <summary>The item's place among the field's items in the definition (subtotal items counted): the one of its value, wherever it stands now.</summary>
    internal int Place
    {
        get
        {
            var items = Field.Definition!.Items;
            var names = unique != null ? ModelView.Names(Field.CacheField!) : null;
            bool Same(int at) => items[at].Type == "data" && (names != null ? names.ElementAtOrDefault(items[at].Index) == unique : PivotValueComparer.Instance.Equals(ValueAt(at), value));
            if ((uint)place < (uint)items.Count && Same(place))
                return place;
            for (var p = 0; p < items.Count; p++)
            {
                if (Same(p))
                    return place = p;
            }
            throw new InvalidOperationException($"The pivot field {Field.Caption} no longer has an item {PivotText.Label(value, Field.Table.Workbook)}.");
        }
    }

    internal ItemDefinition Definition => Field.Definition!.Items[Place];

    /// <summary>The item's place among the cache field's items (shared or group items); -1 where it names none.</summary>
    public int CacheIndex => Definition.Index;

    /// <summary>The item's value in the cache.</summary>
    public PivotValue Value => value;

    /// <summary>The item's name: its caption where it has one, else its value as the table shows it.</summary>
    public string Name => Definition.Caption ?? PivotText.Label(Value, Field.Table.Workbook);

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
        place = index;
        name = table.Definition.DataFields[index].Name;
        field = table.Definition.DataFields[index].Field;
    }

    int place;
    string name;
    readonly int field;

    public PivotTable Table { get; }

    /// <summary>The data field's place among the table's data fields: the one of its caption, wherever it stands now.</summary>
    public int Index
    {
        get
        {
            var fields = Table.Definition.DataFields;
            if ((uint)place < (uint)fields.Count && string.Equals(fields[place].Name, name, StringComparison.OrdinalIgnoreCase))
                return place;
            var found = fields.FindIndex(d => string.Equals(d.Name, name, StringComparison.OrdinalIgnoreCase));
            // One renamed by another way is the one at the same place that summarizes the same field.
            if (found < 0 && (uint)place < (uint)fields.Count && fields[place].Field == this.field)
                (found, name) = (place, fields[place].Name);
            return place = found >= 0 ? found : throw new InvalidOperationException($"The pivot table no longer has a data field {name}.");
        }
    }

    internal DataDefinition Definition => Table.Definition.DataFields[Index];

    /// <summary>The field whose values are summarized.</summary>
    public PivotField SourceField => new(Table, Definition.Field);

    public override string ToString() => Caption;
}
