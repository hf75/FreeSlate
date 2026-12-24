using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>Where a pivot cache takes its records from.</summary>
public enum PivotSourceKind
{
    /// <summary>A range of a sheet of the workbook.</summary>
    Range,
    /// <summary>A table (list object) of the workbook, by its name.</summary>
    Table,
    /// <summary>A defined name of the workbook.</summary>
    Name,
    /// <summary>A range of another workbook, a connection to a database, OLAP or the data model: nothing the engine refreshes.</summary>
    External,
    /// <summary>Ranges consolidated into one.</summary>
    Consolidation,
    /// <summary>The scenarios of a sheet.</summary>
    Scenario,
}

/// <summary>
/// A pivot cache: the records a workbook's pivot tables summarize, as they were when the cache was last refreshed from
/// its source, with the items each field's records share. Several pivot tables may share one cache.
/// </summary>
public sealed partial class PivotCache
{
    internal const string RelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    internal PivotCache(Workbook book, string part)
    {
        Workbook = book;
        Part = part;
    }

    public Workbook Workbook { get; }

    internal string Part { get; }

    OpcPackage Package => Workbook.Package;

    byte[]? read;
    XDocument? document;
    List<PivotCacheField>? fields;
    PivotRecords? records;
    byte[]? recordsRead;

    /// <summary>The markup of the cache definition, read again where another part of the engine rewrote it.</summary>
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
            throw new InvalidOperationException("The pivot cache is no longer part of the workbook.");
        }
        if (document != null && ReferenceEquals(bytes, read))
            return;
        try
        {
            document = Package.ReadXml(Part);
        }
        catch (XmlException e)
        {
            throw new InvalidDataException($"The pivot cache {Part} is no XML: {e.Message}", e);
        }
        if (document.Root?.Name.LocalName != "pivotCacheDefinition")
            throw new InvalidDataException($"The part {Part} is no pivot cache definition.");
        read = bytes;
        (fields, onModel) = (null, null);
        if (RecordsPart == null)
            (records, recordsRead) = (Unsaved.TryGetValue(bytes, out var held) ? held : null, null);
    }

    /// <summary>
    /// The records of caches whose file does not keep them, by the definitions they belong to: a change that is undone, or
    /// done again, finds the records again that were there then.
    /// </summary>
    static readonly System.Runtime.CompilerServices.ConditionalWeakTable<byte[], PivotRecords> Unsaved = [];

    /// <summary>Writes the markup of the definition into the package.</summary>
    internal void Write()
    {
        var bytes = PackageParts.Bytes(document!);
        Package.Replace(Part, bytes);
        read = bytes;
        if (records != null && RecordsPart == null)
            Unsaved.AddOrUpdate(bytes, records);
    }

    /// <summary>Writes the definition and the records anew from what was read of them.</summary>
    internal void Rewrite()
    {
        Fresh();
        Write();
        if (RecordsPart != null)
            SetRecords(Records);
    }

    /// <summary>The number the workbook gives the cache, by which pivot tables name it.</summary>
    public int Id
    {
        get
        {
            var relationship = Package.Relationships(Workbook.PartName).FirstOrDefault(r => !r.External && string.Equals(r.Target, Part, StringComparison.OrdinalIgnoreCase));
            if (relationship != null && Workbook.PivotCacheEntry(relationship.Id) is { } entry && PivotMarkup.Int(entry, "cacheId") is { } id)
                return id;
            return -1;
        }
    }

    // ----------------------------------------------------------------------------------------------------------
    // The source

    XElement? SourceElement => Root.Element(Main + "cacheSource");

    XElement? WorksheetSource => SourceElement?.Element(Main + "worksheetSource");

    public PivotSourceKind SourceKind
    {
        get
        {
            var source = SourceElement;
            var type = (string?)source?.Attribute("type");
            if (Root.Element(Main + "cacheHierarchies") != null)
                return PivotSourceKind.External;
            switch (type)
            {
                case "consolidation":
                    return PivotSourceKind.Consolidation;
                case "scenario":
                    return PivotSourceKind.Scenario;
                case "worksheet":
                    var worksheet = WorksheetSource;
                    if (worksheet == null || worksheet.Attribute(XName.Get("id", RelationshipsNamespace)) != null)
                        return PivotSourceKind.External;
                    if ((string?)worksheet.Attribute("name") is { } name)
                        return Workbook.Tables[name] != null || name.Contains('[', StringComparison.Ordinal) ? PivotSourceKind.Table : PivotSourceKind.Name;
                    return PivotSourceKind.Range;
                default:
                    return PivotSourceKind.External;
            }
        }
    }

    /// <summary>The sheet of a source range, as the cache names it; null for a source by name.</summary>
    public string? SourceSheet => PivotMarkup.Decode((string?)WorksheetSource?.Attribute("sheet"));

    /// <summary>The range of a source range; null for a source by name.</summary>
    public RangeRef? SourceRange => (string?)WorksheetSource?.Attribute("ref") is { } text && RangeRef.TryParse(text, out var range) ? range : null;

    /// <summary>The name of a table or a defined name the cache takes its records from; null for a range.</summary>
    public string? SourceName => PivotMarkup.Decode((string?)WorksheetSource?.Attribute("name"));

    /// <summary>The source as Excel names it in its dialogs and in PivotCache.SourceData: Data!A1:F61, a table's or a name's name.</summary>
    public string? Source
    {
        get
        {
            if (SourceName is { } name)
                return name;
            if (SourceRange is not { } range)
                return null;
            var sheet = SourceSheet ?? "";
            return Culture.EnUS.SheetName(sheet) + "!" + range;
        }
    }

    // ----------------------------------------------------------------------------------------------------------
    // Fields and records

    /// <summary>The cache's fields: the columns of its source, then the fields grouping others and the calculated ones.</summary>
    public IReadOnlyList<PivotCacheField> Fields
    {
        get
        {
            Fresh();
            if (fields == null)
            {
                var list = new List<PivotCacheField>();
                foreach (var element in Root.Element(Main + "cacheFields")?.Elements(Main + "cacheField") ?? [])
                    list.Add(new PivotCacheField(this, list.Count, element));
                fields = list;
            }
            return fields;
        }
    }

    /// <summary>The field of a name (letters in either case); null where the cache has none.</summary>
    public PivotCacheField? Field(string name) =>
        Fields.FirstOrDefault(f => string.Equals(f.Name, name, StringComparison.Ordinal)) ?? Fields.FirstOrDefault(f => string.Equals(f.Name, name, StringComparison.OrdinalIgnoreCase));

    static readonly XNamespace RichData = "http://schemas.microsoft.com/office/spreadsheetml/2022/pivotRichData";

    /// <summary>
    /// The part of the records, as the definition's relationship names it; null where the cache keeps none. Where values of the
    /// source are entities or pictures Excel keeps the records in a part older versions do not know (xprd:richInfo).
    /// </summary>
    internal string? RecordsPart
    {
        get
        {
            var id = (string?)Root.Attribute(XName.Get("id", RelationshipsNamespace))
                ?? (string?)Root.Element(Main + "extLst")?.Descendants(RichData + "richInfo").FirstOrDefault()?.Attribute(XName.Get("id", RelationshipsNamespace));
            if (id == null)
                return null;
            var relationship = Package.Relationships(Part).FirstOrDefault(r => r.Id == id && !r.External);
            return relationship != null && Package.Exists(relationship.Target) ? relationship.Target : null;
        }
    }

    /// <summary>The records as the cache keeps them; none where it keeps none (a cache whose data is not saved).</summary>
    internal PivotRecords Records
    {
        get
        {
            Fresh();
            var part = RecordsPart;
            // A cache whose data is not saved holds its records in memory once it was refreshed.
            if (part == null)
                return records ??= PivotRecords.Empty(Fields.Count);
            var bytes = Package.ReadBytes(part, keep: true);
            if (records == null || !ReferenceEquals(bytes, recordsRead))
            {
                records = PivotRecords.Read(bytes, Fields.Count, Workbook.Date1904, Fields.Select(f => f.IsDatabaseField).ToArray());
                recordsRead = bytes;
            }
            return records;
        }
    }

    /// <summary>Puts records in place of the cache's, written into the package at once.</summary>
    internal void SetRecords(PivotRecords made)
    {
        var part = RecordsPart;
        if (part == null && !SaveData)
        {
            (records, recordsRead) = (made, null);
            return;
        }
        var bytes = made.Write(Main.NamespaceName, Workbook.Date1904);
        if (part == null)
        {
            part = Editing.SheetParts.Free(Package, Part.Contains("/pivotCache/", StringComparison.OrdinalIgnoreCase)
                ? Part[..(Part.LastIndexOf('/') + 1)] + "pivotCacheRecords" : "/xl/pivotCache/pivotCacheRecords", ".xml");
            var id = Editing.SheetParts.Add(Package, Part, part, bytes, Workbook.PivotRelationship("pivotCacheRecords"),
                "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml");
            Root.SetAttributeValue(XName.Get("id", RelationshipsNamespace), id);
        }
        else
            Package.Replace(part, bytes);
        records = made;
        recordsRead = Package.ReadBytes(part, keep: true);
    }

    /// <summary>The number of records the cache holds.</summary>
    public int RecordCount => Records.Count;

    /// <summary>Whether the workbook holds the cache's records: a file may leave them out, to be read from the source when it is opened.</summary>
    internal bool HasRecords => RecordsPart != null || Records.Count > 0;

    /// <summary>Whether all values of a field are numbers, so that a data field sums them by itself (measured: p102, p103).</summary>
    internal bool IsNumeric(int field)
    {
        var all = Records;
        var shared = Fields[field].Items;
        for (var r = 0; r < all.Count; r++)
        {
            if (all.Value(r, field, shared).Kind != PivotValueKind.Number)
                return false;
        }
        return all.Count > 0;
    }

    /// <summary>A record's value of a field: its own or the item of the field's it names.</summary>
    public PivotValue Value(int record, int field)
    {
        var all = Records;
        if ((uint)record >= (uint)all.Count)
            throw new ArgumentOutOfRangeException(nameof(record));
        if ((uint)field >= (uint)Fields.Count)
            throw new ArgumentOutOfRangeException(nameof(field));
        return all.Value(record, field, Fields[field].Items);
    }

    /// <summary>Whether Excel refreshes the cache whenever it opens the workbook.</summary>
    public bool RefreshOnLoad
    {
        get => PivotMarkup.Flag(Root, "refreshOnLoad", false);
        set
        {
            PivotMarkup.SetFlag(Root, "refreshOnLoad", value, false);
            Write();
        }
    }

    /// <summary>The version of Excel that made the cache; 3 for Excel 2007.</summary>
    internal int CreatedVersion => PivotMarkup.Int(Root, "createdVersion") ?? 0;

    /// <summary>The pivot tables of the workbook that summarize this cache.</summary>
    public IReadOnlyList<PivotTable> PivotTables => Workbook.PivotTables.Concat(Workbook.SheetlessPivotTables).Where(t => t.CacheOrNull == this).ToList();

    public override string ToString() => $"PivotCache {Id} ({Source})";

    /// <summary>Forgets what was read of the fields, as after a refresh rewrote them.</summary>
    internal void FieldsChanged() => fields = null;
}

/// <summary>A field of a pivot cache: a column of its source, a field grouping another one's items, or a calculated field.</summary>
public sealed class PivotCacheField
{
    internal PivotCacheField(PivotCache cache, int index, XElement element)
    {
        Cache = cache;
        Index = index;
        Element = element;
    }

    public PivotCache Cache { get; }

    public int Index { get; }

    internal XElement Element { get; }

    XNamespace Main => Element.Name.Namespace;

    public string Name => PivotMarkup.Decode((string?)Element.Attribute("name")) ?? "";

    /// <summary>What tables call the field that have no name of their own for it: that of a field of a data model or a server is its caption, for its name reads "[Table].[Column].[Column]".</summary>
    internal string Caption => PivotMarkup.Decode((string?)Element.Attribute("caption")) ?? Name;

    Dictionary<int, string>? captions;

    /// <summary>What tables call an item of a field of a server, whose value is the name the server knows it by (c); null where it is its value.</summary>
    internal string? ItemCaption(int item) =>
        (captions ??= (SharedItems?.Elements() ?? []).Select((e, i) => (Text: PivotMarkup.Decode((string?)e.Attribute("c")), Index: i)).Where(x => x.Text != null).ToDictionary(x => x.Index, x => x.Text!))
        .GetValueOrDefault(item);

    /// <summary>A calculated field's formula as the file writes it ("=Amount/Units"); null for others.</summary>
    public string? Formula => PivotMarkup.Decode((string?)Element.Attribute("formula"));

    /// <summary>Whether the field is a column of the source: not a calculated field, not one that groups another.</summary>
    public bool IsDatabaseField => PivotMarkup.Flag(Element, "databaseField", true);

    public bool IsCalculated => Formula != null && !IsDatabaseField;

    /// <summary>The number format of the field's values, by its number among the workbook's formats.</summary>
    public int NumberFormatId => PivotMarkup.Int(Element, "numFmtId") ?? 0;

    List<PivotValue>? items;

    /// <summary>The items the field's records share, in the order the cache keeps them (that of their first record).</summary>
    public IReadOnlyList<PivotValue> Items => items ??= ReadItems(Element.Element(Main + "sharedItems"), Cache.Workbook.Date1904);

    /// <summary>What the data model calls the items (<see cref="ModelView.Names"/>), once somebody asked.</summary>
    internal string[]? Members { get; set; }

    /// <summary>The items' markup as the cache keeps it.</summary>
    internal XElement? SharedItems => Element.Element(Main + "sharedItems");

    HashSet<int>? lost;

    /// <summary>Whether an item is one the source no longer has, kept because tables list it (u).</summary>
    internal bool IsLost(int item) => (lost ??= Marked("u")).Contains(item);

    HashSet<int>? made;

    /// <summary>Whether an item is calculated by a formula (f).</summary>
    internal bool IsCalculatedItem(int item) => (made ??= Marked("f")).Contains(item);

    /// <summary>The places of the shared items an attribute marks; none where tables list groups in the items' place.</summary>
    HashSet<int> Marked(string attribute) =>
        Group is { Items.Count: > 0 } ? [] : [.. (SharedItems?.Elements() ?? []).Select((e, i) => (e, i)).Where(x => PivotMarkup.Flag(x.e, attribute, false)).Select(x => x.i)];

    /// <summary>Whether the field keeps its items for its records to share.</summary>
    internal bool Shares => SharedItems is { } list && (list.Attribute("count") != null || list.HasElements);

    /// <summary>Reads the items a list holds.</summary>
    internal static List<PivotValue> ReadItems(XElement? list, bool date1904)
    {
        var read = new List<PivotValue>();
        if (list == null)
            return read;
        foreach (var item in list.Elements())
            read.Add(Item(item, date1904));
        return read;
    }

    /// <summary>A value as the cache writes it: m (missing), n, b, e, s or d with its value in v.</summary>
    internal static PivotValue Item(XElement item, bool date1904)
    {
        var value = (string?)item.Attribute("v");
        switch (item.Name.LocalName)
        {
            case "n":
                return double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? PivotValue.FromNumber(number) : PivotValue.FromNumber(0);
            case "s":
                return PivotValue.FromText(PivotMarkup.Decode(value) ?? "");
            case "b":
                return PivotValue.FromLogical(value is "1" or "true");
            case "e":
                return CellErrors.TryParse(value ?? "", out var error) ? PivotValue.FromError(error) : PivotValue.FromError(CellError.NotAvailable);
            case "d":
                return PivotValue.ParseDate(value ?? "", date1904) is { } serial ? PivotValue.FromDate(serial) : PivotValue.FromText(value ?? "");
            default:
                return PivotValue.Missing;
        }
    }

    /// <summary>The grouping of the field's items: by ranges of numbers or dates, or into groups of items; null for a field not grouped.</summary>
    public PivotGroup? Group
    {
        get
        {
            var element = Element.Element(Main + "fieldGroup");
            return element == null ? null : group?.Element == element ? group : group = new PivotGroup(this, element);
        }
    }

    PivotGroup? group;

    /// <summary>The items of the field as pivot tables list them: the groups for a grouped field, else the shared items.</summary>
    internal IReadOnlyList<PivotValue> TableItems => Group is { Items.Count: > 0 } group ? group.Items : Items;

    internal void ItemsChanged() => (items, lost, made, group) = (null, null, null, null);

    public override string ToString() => Name;
}

/// <summary>What a field's items are grouped by.</summary>
public enum PivotGroupBy
{
    /// <summary>Into groups of items named one by one.</summary>
    Items,
    /// <summary>Numbers into ranges of a size.</summary>
    Range,
    Seconds,
    Minutes,
    Hours,
    Days,
    Months,
    Quarters,
    Years,
}

/// <summary>The grouping of a cache field: by ranges of numbers or of dates, or into groups of items.</summary>
public sealed class PivotGroup
{
    internal PivotGroup(PivotCacheField field, XElement element)
    {
        Field = field;
        Element = element;
    }

    public PivotCacheField Field { get; }

    internal XElement Element { get; }

    XNamespace Main => Element.Name.Namespace;

    XElement? Range => Element.Element(Main + "rangePr");

    /// <summary>The field whose values are grouped: the field itself, or the one a field added by grouping groups.</summary>
    public int BaseField => PivotMarkup.Int(Element, "base") ?? Field.Index;

    /// <summary>The field that groups this field's groups further (months into quarters); -1 for none.</summary>
    public int ParentField => PivotMarkup.Int(Element, "par") ?? -1;

    public PivotGroupBy By => Range is not { } range ? PivotGroupBy.Items : (string?)range.Attribute("groupBy") switch
    {
        "seconds" => PivotGroupBy.Seconds,
        "minutes" => PivotGroupBy.Minutes,
        "hours" => PivotGroupBy.Hours,
        "days" => PivotGroupBy.Days,
        "months" => PivotGroupBy.Months,
        "quarters" => PivotGroupBy.Quarters,
        "years" => PivotGroupBy.Years,
        _ => PivotGroupBy.Range,
    };

    public bool AutoStart => Range is { } range && PivotMarkup.Flag(range, "autoStart", true);

    public bool AutoEnd => Range is { } range && PivotMarkup.Flag(range, "autoEnd", true);

    /// <summary>Where the ranges begin: a number, or a date's number.</summary>
    public double Start => Range is not { } range ? 0
        : PivotMarkup.Double(range, "startNum") ?? (PivotValue.ParseDate((string?)range.Attribute("startDate") ?? "", Field.Cache.Workbook.Date1904) ?? 0);

    public double End => Range is not { } range ? 0
        : PivotMarkup.Double(range, "endNum") ?? (PivotValue.ParseDate((string?)range.Attribute("endDate") ?? "", Field.Cache.Workbook.Date1904) ?? 0);

    /// <summary>The size of a range: of numbers, or a number of days for days.</summary>
    public double Interval => Range is { } range ? PivotMarkup.Double(range, "groupInterval") ?? 1 : 1;

    List<PivotValue>? items;

    /// <summary>The groups, in order: for ranges the one before the start and the one after the end first and last.</summary>
    public IReadOnlyList<PivotValue> Items => items ??= PivotCacheField.ReadItems(Element.Element(Main + "groupItems"), Field.Cache.Workbook.Date1904);

    int[]? discrete;

    /// <summary>For a grouping into named groups: for each item of the base field the group it is in.</summary>
    internal int[] Discrete => discrete ??= (Element.Element(Main + "discretePr")?.Elements(Main + "x").Select(x => PivotMarkup.Int(x, "v") ?? 0).ToArray()) ?? [];
}
