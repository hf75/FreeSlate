using System.Globalization;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed record PdfCollectionField(string Key, string Name, string Subtype, int? Order, bool Visible, bool Editable)
{
    /// <summary>Exact column rank when an integer does not fit in Order.</summary>
    public string? WideOrder { get; init; }
    internal static IEnumerable<PdfCollectionField> Sorted(IEnumerable<PdfCollectionField> fields) =>
        fields.OrderBy(f => f.WideOrder ?? f.Order?.ToString(CultureInfo.InvariantCulture),
            Comparer<string?>.Create((a,b) => a == null ? b == null ? 0 : 1 :
                b == null ? -1 : PdfFile.CompareDigits(a,b)));
}
public sealed record PdfCollectionSort(string Key, bool Ascending);
public sealed record PdfCollectionValue(string Prefix, string Text, double? Number)
{
    public bool HasData { get; init; } = true;
    public string Display => Prefix + Text;
    internal long? DateOrder { get; init; }
    internal object? NumberObject { get; init; }
    internal static PdfCollectionValue Numeric(string prefix,object token) =>
        new(prefix,PdfFile.NumericText(token),(double)token) { NumberObject=token };
}
public sealed record PdfCollectionItem(string TreeName, string Name, int? AttachmentIndex,
    IReadOnlyDictionary<string, PdfCollectionValue> Values)
{
    /// <summary>Stable position in the source name tree, independent of sorting and the stream index.</summary>
    public int Id { get; init; }
    public int? FolderId { get; init; }
    public string FileName { get; init; } = Name;
    public string Description { get; init; } = "";
    public bool Tagged { get; init; }
}
public sealed record PdfCollectionFolder(int Id, int? ParentId, string Name, string Description,
    string CreationDate, string ModificationDate, IReadOnlyDictionary<string, PdfCollectionValue> Values)
{
    internal Dict? Source { get; init; }
    public bool HasThumbnail => Source?.Get("Thumb") != null;
}
public sealed record PdfCollection(string View, string? InitialDocument, int? InitialAttachmentIndex,
    IReadOnlyList<PdfCollectionField> Fields, IReadOnlyList<PdfCollectionSort> Sort,
    IReadOnlyList<PdfCollectionItem> Items, IReadOnlyList<PdfCollectionFolder> Folders)
{
    /// <summary>The effective initial choice, including the PDF 2.0 fallback for a missing key.</summary>
    public int? InitialItemId { get; init; }
    public string InitialTarget { get; init; } = "Container";
    public bool DefaultFields { get; init; }
    public int? RootId => Folders.FirstOrDefault()?.Id;
    public IReadOnlyList<string> Layouts { get; init; } = [];
    public string Layout => Layouts.FirstOrDefault(CollectionNames.Layout) ??
        (View is "T" or "H" ? View : "D");
    public string Orientation => SplitDirection is "H" or "V" or "N" ? SplitDirection :
        View switch { "T" => "V", "H" or "C" => "N", _ => "H" };
    public double? Divider => Orientation == "N" ? null : Math.Clamp(SplitPosition ?? 50, 0, 100);
    public bool HasNavigator { get; init; }
    public string? SplitDirection { get; init; }
    public double? SplitPosition { get; init; }
    public IReadOnlyDictionary<string, double[]> Colors { get; init; } = new Dictionary<string, double[]>();
}

public sealed partial class PdfDocument
{
    PdfCollection? collection;

    /// <summary>Portable collection presentation data. No initial file or custom navigator is launched.
    /// InitialAttachmentIndex records only an exact byte-for-byte match. Use InitialTarget to open the view.</summary>
    public PdfCollection? Collection
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            if (file.Dictionary(file.Catalog.Get("Collection")) is not { } config) return null;
            return collection ??= ReadCollection(config);
        }
    }

    // ISO 32000-1, 7.11.6, 12.3.5. Collection membership and the default document
    // use keys in the EmbeddedFiles name tree, independent of user-facing filenames.
    PdfCollection ReadCollection(Dict config)
    {
        var fields = new List<PdfCollectionField>();
        if (file.Dictionary(config.Get("Schema")) is { } schema)
            foreach (var (key, value) in schema)
            {
                if (key == "Type" || file.Dictionary(value) is not { } d) continue;
                if (fields.Count >= 4096) throw new InvalidDataException("PDF collection schema limit.");
                string subtype = file.Name(d.Get("Subtype"));
                if (subtype.Length == 0 || file.Resolve(d.Get("N")) is not byte[])
                    file.Violation("12.3.5", "collection-field", "Collection field requires a Subtype name and an N text string.");
                var rank = file.Resolve(d.Get("O"));
                fields.Add(new(key, file.Text(d.Get("N")), subtype,
                    rank is double order && order is >= int.MinValue and <= int.MaxValue ? (int)order : null,
                    file.Resolve(d.Get("V")) is not false, file.Resolve(d.Get("E")) is true)
                    { WideOrder=rank is (> (double)int.MaxValue or < (double)int.MinValue) && file.IsInteger(rank)
                        ? PdfFile.NumericText(rank) : null });
            }
        else
            fields.AddRange([new("F", "Name", "F", 1, true, false), new("Size", "Size", "Size", 2, true, false),
                new("ModDate", "Modified", "ModDate", 3, true, false)]);
        var sort = new List<PdfCollectionSort>();
        if (file.Dictionary(config.Get("Sort")) is { } sortDict)
        {
            var names = file.Resolve(sortDict.Get("S"));
            var directions = file.Resolve(sortDict.Get("A"));
            object?[] list = names as object?[] ?? [names];
            if (list.Length > 256) throw new InvalidDataException("PDF collection sort limit.");
            for (int i = 0; i < list.Length; i++)
            {
                string key = file.Name(list[i]);
                if (key.Length == 0)
                {
                    file.Violation("12.3.5", "collection-sort", "Collection sort S requires a field name or an array of names.");
                    continue;
                }
                var direction = directions is object?[] a ? file.Resolve(a.ElementAtOrDefault(i)) : directions;
                sort.Add(new(key, direction is not false));
            }
        }

        int budget = 1_000_000;
        IReadOnlyDictionary<string, PdfCollectionValue> Values(Dict spec, PdfAttachment? info, string name, string description)
        {
            var values = new Dictionary<string, PdfCollectionValue>();
            var attributes = file.Dictionary(spec.Get("CI"));
            if ((budget -= fields.Count + sort.Count + 1) < 0) throw new InvalidDataException("PDF collection data limit.");
            foreach (var field in fields)
            {
                var stored = file.Resolve(attributes?.Get(field.Key));
                string prefix = "";
                if (stored is Dict { Stream: null } subitem)
                {
                    prefix = file.Text(subitem.Get("P"));
                    stored = file.Resolve(subitem.Get("D"));
                }
                // A prefix is a presentation hint for this specific column.
                // Always derive the sortable data from the authoritative entry.
                object? cell = field.Subtype switch
                {
                    "F" => name, "Desc" => description,
                    "Size" => (double?)info?.DeclaredSize,
                    "CompressedSize" => info == null ? null : file.Resolve(Inventory.Streams[info.Index].Get("Length")),
                    "CreationDate" => info?.CreationDate ?? file.Text(spec.Get("CreationDate")),
                    "ModDate" => info?.ModificationDate ?? file.Text(spec.Get("ModDate")),
                    _ => stored
                };
                if (cell == null)
                {
                    if (prefix.Length != 0) values[field.Key] = new(prefix, "", null) { HasData = false };
                    continue;
                }
                if (cell is double)
                {
                    values[field.Key] = PdfCollectionValue.Numeric(prefix,cell);
                    continue;
                }
                string text = file.Text(cell);
                values[field.Key] = new(prefix, text, null)
                {
                    DateOrder = field.Subtype is "D" or "CreationDate" or "ModDate" ? CollectionDate(text) : null
                };
            }
            return values.AsReadOnly();
        }

        var folders = new List<PdfCollectionFolder>();
        var visited = new HashSet<Dict>();
        var pending = new Stack<(object? Raw,int? Parent)>();
        pending.Push((config.Get("Folders"),null));
        while (pending.TryPop(out var item))
        {
            if (file.Dictionary(item.Raw) is not { } d) continue;
            if (!visited.Add(d))
            {
                file.Violation("12.3.5", "collection-folders", "Repeated or cyclic collection folder.");
                continue;
            }
            if (visited.Count > 65536) throw new InvalidDataException("PDF collection folder limit.");
            int id = (int)file.Num(d.Get("ID"));
            string name = file.Text(d.Get("Name")), description = file.Text(d.Get("Desc"));
            folders.Add(new(id, item.Parent, name, description, file.Text(d.Get("CreationDate")),
                file.Text(d.Get("ModDate")), Values(d, null, name, description)) { Source = d });
            if (d.Get("Next") is { } next) pending.Push((next,item.Parent));
            if (d.Get("Child") is { } child) pending.Push((child,id));
        }
        var ids = folders.Select(f => f.Id).ToHashSet();
        if (file.Validating)
            foreach (var f in folders)
                if (f.HasThumbnail) _ = Thumbnail(Page(1), f.Source!.Get("Thumb"));

        var items = new List<PdfCollectionItem>();
        byte[]? initial = file.Resolve(config.Get("D")) as byte[];
        int? initialIndex = null, initialItem = null;
        foreach (var (key, spec, entry) in Inventory.Members)
        {
            var primary = entry.Indices.Count == 0 ? null : Attachments[entry.Indices[0]];
            if (initial != null && initial.AsSpan().SequenceEqual(key))
            {
                initialIndex = primary?.Index;
                initialItem = items.Count;
            }
            string text = file.Text(key);
            var item = new PdfCollectionItem(text, entry.Name, primary?.Index, Values(spec, primary, entry.Name, entry.Description))
                { Id = items.Count, Description = entry.Description };
            if (folders.Count > 0)
            {
                var place = CollectionNames.Associate(text, folders[0].Id, ids, entry.Name);
                item = item with { FolderId = place.Folder, FileName = place.Name, Tagged = place.Tagged };
            }
            items.Add(item);
        }
        if (sort.Count > 0) items = items.OrderBy(i => i,
            Comparer<PdfCollectionItem>.Create((a, b) => CollectionNames.Compare(a.Values, b.Values, sort))).ToList();
        string target = initialItem.HasValue ? "Item" : "Container";
        if (initial != null && !initialItem.HasValue && Version == "2.0")
        {
            initialItem = items.FirstOrDefault()?.Id;
            target = initialItem.HasValue ? "Item" : "Empty";
        }
        var navigator = file.Dictionary(config.Get("Navigator"));
        var layouts = file.Resolve(navigator?.Get("Layout"));
        object?[] choices = layouts as object?[] ?? (layouts == null ? [] : [layouts]);
        if (choices.Length > 4096) throw new InvalidDataException("PDF collection layout limit.");
        var colors = new Dictionary<string, double[]>();
        if (file.Dictionary(config.Get("Colors")) is { } palette)
            foreach (string key in new[] { "Background", "CardBackground", "CardBorder", "PrimaryText", "SecondaryText" })
                if (file.Numbers(palette.Get(key)) is { Length: > 0 } rgb) colors[key] = rgb;
        var split = file.Dictionary(config.Get("Split"));
        return new(file.Name(config.Get("View"), "D"), initial == null ? null : file.Text(initial), initialIndex,
            PdfCollectionField.Sorted(fields).ToList().AsReadOnly(), sort.AsReadOnly(),
            items.AsReadOnly(), folders.AsReadOnly())
        {
            DefaultFields = file.Dictionary(config.Get("Schema")) == null,
            InitialItemId = initialItem,
            InitialTarget = target,
            Layouts = choices.Select(n => file.Name(n)).ToList().AsReadOnly(),
            HasNavigator = navigator != null,
            SplitDirection = file.Resolve(split?.Get("Direction")) as string,
            SplitPosition = file.Resolve(split?.Get("Position")) as double?,
            Colors = colors
        };
    }

    public PdfThumbnail? CollectionFolderThumbnail(int id)
    {
        if (Collection?.Folders.FirstOrDefault(f => f.Id == id) is not { } folder)
            throw new ArgumentOutOfRangeException(nameof(id));
        return Thumbnail(Page(1), folder.Source?.Get("Thumb"));
    }

    int portfolioDepth;
    long portfolioAncestors;

    /// <summary>Open a local member as a separate PDF session. Each level enforces its own
    /// password and permissions. No host paths or shell associations are used.</summary>
    public PdfDocument OpenCollectionItem(int id, string? password = null)
    {
        if (Collection == null || (uint)id >= Inventory.Members.Count)
            throw new ArgumentOutOfRangeException(nameof(id));
        var indices = Inventory.Members[id].Entry.Indices;
        if (indices.Count == 0) throw new NotSupportedException("No local collection member.");
        if (portfolioDepth >= 16) throw new InvalidDataException("PDF collection nesting limit.");
        return OpenCollectionBytes(ReadAttachment(indices[0]), password);
    }

    internal PdfDocument OpenCollectionBytes(byte[] data,string? password)
    {
        ObjectDisposedException.ThrowIf(disposed,this);
        long total = portfolioAncestors + file.Original.Length;
        if (portfolioDepth >= 16 || total > PdfFile.Limit)
            throw new InvalidDataException("PDF collection nesting limit.");
        if (total + data.Length > PdfFile.Limit) throw new InvalidDataException("PDF collection nesting limit.");
        if (data.AsSpan().IndexOf("%PDF-"u8) < 0)
            throw new InvalidDataException("The selected item has no PDF header.");
        using var buffer = new MemoryStream(data, false);
        var nested = Open(buffer, password, file.ReadingPolicy);
        nested.portfolioDepth = portfolioDepth + 1;
        nested.portfolioAncestors = total;
        return nested;
    }

    // Keep the original display precision. Sort by UTC with the PDF defaults.
    // Tolerate a missing prefix only when reading a legacy collection.
    static long? CollectionDate(string value)
    {
        if (value.Length is < 4 or > 32) return null;
        if (!value.StartsWith("D:", StringComparison.Ordinal)) value = "D:" + value;
        return PdfMetadataDate.Parse(value, pdfOnly: true)?.UtcTicks;
    }
}
