using System.Globalization;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A private portfolio workspace. Browsing, selection and temporary sorting do not
/// modify the document. Save writes a new copy retaining all earlier revisions.</summary>
public sealed partial class PdfCollectionSession
{
    readonly PdfDocument document;
    internal bool BelongsTo(PdfDocument source) => ReferenceEquals(document,source);
    internal readonly PdfCollection Original;
    internal sealed record Addition(byte[] Bytes,string MediaType,string Stamp,
        byte[] Stored,PdfLosslessFilter[] DecodeOrder,Association? Link = null);
    internal readonly Dictionary<int,Addition> Added = [];
    internal readonly Dictionary<int,PdfCollectionItem> Members;
    internal readonly Dictionary<int,PdfCollectionFolder> Nodes;
    internal readonly Dictionary<string,PdfCollectionField> Schema;
    internal readonly List<(int Low,int High)> Free;
    internal readonly HashSet<int> Touched = [];
    internal readonly Dictionary<int,Dictionary<string,PdfCollectionValue?>> FileChanges = [], FolderChanges = [];
    internal bool HierarchyChanged, IndexChanged, SchemaChanged, SortChanged, ViewChanged, InitialChanged, SplitChanged;
    internal int? Preferred;
    internal string? Direction;
    internal double? Position;
    internal int? Top;
    internal string DisplayMode;
    internal IReadOnlyList<PdfCollectionSort> Sort;
    bool authorized;
    int next;
    long byteBudget = PdfFile.Limit,storedBudget = PdfFile.Limit;
    IReadOnlyList<PdfCollectionSort>? transient;

    internal PdfCollectionSession(PdfDocument document, PdfCollection collection, List<(int,int)> free)
    {
        this.document = document;
        Original = collection;
        Members = collection.Items.ToDictionary(i => i.Id);
        Schema = collection.Fields.ToDictionary(f => f.Key, StringComparer.Ordinal);
        // Preserve the readable part of a damaged hierarchy. Saving requires unambiguous IDs.
        Nodes = [];
        foreach (var folder in collection.Folders) Nodes.TryAdd(folder.Id, folder);
        Free = free;
        DisplayMode = collection.Layout;
        Direction = collection.SplitDirection;
        Position = collection.SplitPosition;
        Top = collection.RootId;
        next = Members.Count;
        Sort = collection.Sort;
        SelectedItemId = Preferred = collection.InitialItemId;
        CurrentFolderId = SelectedItemId is int i ? Members[i].FolderId : Top;
    }

    public bool Modified => HierarchyChanged || IndexChanged || SchemaChanged || SortChanged ||
        ViewChanged || InitialChanged || SplitChanged || Groups.Count > 0 || FileChanges.Count > 0 || FolderChanges.Count > 0;
    public int? CurrentFolderId { get; private set; }
    public int? SelectedItemId { get; private set; }
    public int? RootFolderId => Top;
    public string Layout => DisplayMode;
    public IReadOnlyList<PdfCollectionSort> Ordering => transient ?? Sort;
    public IReadOnlyList<PdfCollectionField> Fields => PdfCollectionField.Sorted(Schema.Values).ToArray();
    public PdfCollectionItem Item(int id) => Members.TryGetValue(id, out var item) ? item :
        throw new ArgumentOutOfRangeException(nameof(id));
    public PdfCollectionFolder Folder(int id) => Nodes.TryGetValue(id, out var folder) ? folder :
        throw new ArgumentOutOfRangeException(nameof(id));

    IEnumerable<PdfCollectionItem> Sorted(IEnumerable<PdfCollectionItem> entries) =>
        entries.OrderBy(i => i.Id).OrderBy(i => i, Comparer<PdfCollectionItem>.Create((a, b) =>
            CollectionNames.Compare(a.Values, b.Values, Ordering)));

    /// <summary>Every folder in the edited hierarchy, including newly allocated destinations.</summary>
    public IReadOnlyList<PdfCollectionFolder> AllFolders => Nodes.Values.ToArray();

    /// <summary>Open an existing or newly added PDF member in its own bounded session.</summary>
    public PdfDocument OpenItem(int id, string? password = null)
    {
        _ = Item(id);
        return Added.TryGetValue(id, out var item) ? document.OpenCollectionBytes(item.Bytes,password)
            : document.OpenCollectionItem(id,password);
    }

    public IReadOnlyList<PdfCollectionItem> Items(bool recursive = false, string? search = null)
    {
        var scope = Scope(recursive);
        var visible = Fields.Where(f => f.Visible).Select(f => f.Key).ToHashSet();
        return Sorted(Members.Values.Where(i => scope.Contains(i.FolderId) &&
            (string.IsNullOrEmpty(search) || i.FileName.Contains(search, StringComparison.OrdinalIgnoreCase) ||
             i.Values.Any(pair => visible.Contains(pair.Key) &&
                pair.Value.Display.Contains(search, StringComparison.OrdinalIgnoreCase))))).ToArray();
    }

    public IReadOnlyList<PdfCollectionFolder> Folders(bool recursive = false)
    {
        var scope = Scope(recursive);
        return OrderedFolders(Nodes.Values.Where(f => f.ParentId.HasValue && scope.Contains(f.ParentId)), Ordering).ToArray();
    }

    internal static IEnumerable<PdfCollectionFolder> OrderedFolders(IEnumerable<PdfCollectionFolder> entries,
        IReadOnlyList<PdfCollectionSort> order) =>
        entries.OrderBy(f => f, Comparer<PdfCollectionFolder>.Create((a, b) =>
            order.Count == 0 ? string.CompareOrdinal(a.Name,b.Name) : CollectionNames.Compare(a.Values,b.Values,order)));

    HashSet<int?> Scope(bool recursive)
    {
        HashSet<int?> scope = [CurrentFolderId];
        if (!recursive || !CurrentFolderId.HasValue) return scope;
        var children = Nodes.Values.ToLookup(f => f.ParentId);
        var stack = new Stack<int?>();
        stack.Push(CurrentFolderId);
        while (stack.TryPop(out var parent))
            foreach (var child in children[parent])
                if (scope.Add(child.Id)) stack.Push(child.Id);
        return scope;
    }

    public void Navigate(int? folder)
    {
        if (folder == null) folder = Top;
        if (folder is int id) Folder(id);
        CurrentFolderId = folder;
        SelectedItemId = null;
    }

    public void Select(int? item)
    {
        if (item is int id) CurrentFolderId = Item(id).FolderId;
        SelectedItemId = item;
    }

    public void OrderBy(IEnumerable<PdfCollectionSort> order, bool persist = false)
    {
        ArgumentNullException.ThrowIfNull(order);
        var fields = order.Take(257).ToList();
        if (fields.Count > 256 || fields.Any(f => f == null || !Schema.ContainsKey(f.Key)))
            throw new ArgumentException("Expected up to 256 schema keys.", nameof(order));
        if (!persist) { transient = fields.AsReadOnly(); return; }
        Authorize();
        transient = null;
        Sort = fields.AsReadOnly();
        SortChanged = true;
        if (Original.DefaultFields) SchemaChanged = true;
    }

    public void SetInitial(int? item)
    {
        if (item is int id) Item(id);
        Authorize();
        Preferred = item;
        InitialChanged = true;
    }

    public void SetLayout(string layout)
    {
        if (!CollectionNames.Layout(layout) || document.Version != "2.0" && layout is not ("H" or "D" or "T"))
            throw new ArgumentException("Unsupported layout in this PDF version.", nameof(layout));
        Authorize();
        DisplayMode = layout;
        ViewChanged = true;
    }

    public void SetSplit(string direction, double? position = null)
    {
        if (document.Version != "2.0" || direction is not ("H" or "V" or "N") ||
            position is double n && (!double.IsFinite(n) || n < 0 || n > 100))
            throw new ArgumentException("Expected a PDF 2.0 split and a position from 0 to 100.");
        Authorize();
        Direction = direction;
        Position = direction == "N" ? null : position;
        SplitChanged = true;
    }

    public void SetColumn(string key, string title, int order, bool visible)
    {
        var field = Schema[key];
        _ = PdfFile.TextBytes(title);
        Authorize();
        Schema[key] = field with { Name = title, Order = order, WideOrder = null, Visible = visible };
        SchemaChanged = true;
    }

    public void AddColumn(string key, string title, string type, int order, bool visible = true, bool editable = true)
    {
        if (string.IsNullOrEmpty(key) || key.Length > 127 || key == "Type" || key.Any(c => c is < '!' or > '~') ||
            Schema.ContainsKey(key) || type is not ("S" or "D" or "N" or "F" or "Desc" or "CreationDate" or "ModDate"
                or "Size" or "CompressedSize") || type == "CompressedSize" && document.Version != "2.0")
            throw new ArgumentException("Expected a new field name and a supported column type.");
        CheckSize(Members.Count, Nodes.Count, Schema.Count + 1);
        _ = PdfFile.TextBytes(title);
        Authorize();
        Schema.Add(key, new(key, title, type, order, visible, editable));
        SchemaChanged = true;
        if (type is not ("S" or "D" or "N"))
        {
            foreach (var item in Members.Values.ToArray())
                Members[item.Id] = item with { Values = WithValue(item.Values, key, Related(item, type)) };
            foreach (var node in Nodes.Values.ToArray()) Nodes[node.Id] = FolderValues(node);
        }
    }

    void Authorize()
    {
        if (!authorized) document.AuthorizeCollection(Original);
        authorized = true;
    }

    static void CheckSize(int members, int folders, int fields)
    {
        if (folders > 65536 || fields > 4096 || (long)(members + folders) * (fields + 1) > 1_000_000)
            throw new InvalidDataException("PDF collection data limit.");
    }

    static PdfCollectionValue? Typed(string type, string? text, string? prefix = null)
    {
        if (prefix != null) _ = PdfFile.TextBytes(prefix);
        if (text == null) return string.IsNullOrEmpty(prefix) ? null : new(prefix, "", null) { HasData = false };
        if (type == "N") return PdfCollectionValue.Numeric(prefix ?? "",PdfFile.ParseCollectionNumber(text));
        _ = PdfFile.TextBytes(text);
        if (type is "D" or "CreationDate" or "ModDate")
        {
            if (PdfMetadataDate.Parse(text, pdfOnly: true) is not { } date)
                throw new FormatException("Invalid PDF date.");
            return new(prefix ?? "", date.ForPdfOutput(text), null) { DateOrder = date.UtcTicks };
        }
        return new(prefix ?? "", text, null);
    }

    static IReadOnlyDictionary<string,PdfCollectionValue> WithValue(IReadOnlyDictionary<string,PdfCollectionValue> original,
        string key, PdfCollectionValue? value)
    {
        var map = new Dictionary<string,PdfCollectionValue>(original);
        if (value == null) map.Remove(key);
        else map[key] = value;
        return map.AsReadOnly();
    }

    static PdfCollectionValue? Number(long? value) =>
        value is long size ? new("", size.ToString(CultureInfo.InvariantCulture), size) : null;

    PdfCollectionValue? Related(PdfCollectionItem item, string type)
    {
        var info = item.AttachmentIndex is int index ? document.Attachments[index] : null;
        Added.TryGetValue(item.Id, out var added);
        if (FileChanges.TryGetValue(item.Id, out var changes))
            foreach (var (key, value) in changes)
                if (Schema[key].Subtype == type) return value;
        return type switch
        {
            "F" => new("", item.Name, null), "Desc" => new("", item.Description, null),
            "Size" => Number(added?.Bytes.LongLength ?? info?.DeclaredSize),
            "CompressedSize" => Number(added == null && info != null ? document.CollectionLength(info.Index) :
                added == null ? null : document.NewEmbeddedLength(added.Stored.Length)),
            "CreationDate" or "ModDate" => DateValue((type=="ModDate" ? added?.Link?.Modified : null) ?? added?.Stamp ??
                (type == "CreationDate" ? info?.CreationDate : info?.ModificationDate)),
            _ => null
        };
    }

    static PdfCollectionValue? DateValue(string? text) => text == null ? null :
        new("", text, null) { DateOrder = PdfMetadataDate.Parse(text, pdfOnly: true)?.UtcTicks };

    PdfCollectionFolder FolderValues(PdfCollectionFolder node)
    {
        var map = new Dictionary<string,PdfCollectionValue>(node.Values);
        foreach (var field in Schema.Values)
        {
            PdfCollectionValue? value = field.Subtype switch
            {
                "F" => new("", node.Name, null), "Desc" => new("", node.Description, null),
                "CreationDate" => DateValue(node.CreationDate), "ModDate" => DateValue(node.ModificationDate),
                _ => null
            };
            if (value != null) map[field.Key] = value with { Prefix = map.GetValueOrDefault(field.Key)?.Prefix ?? "" };
        }
        return node with { Values = map.AsReadOnly() };
    }

    static void CheckName(string name)
    {
        if (!CollectionNames.Valid(name)) throw new ArgumentException("Invalid portable file or folder name.", nameof(name));
        _ = PdfFile.TextBytes(name);
    }

    void Unique(int parent, string name, int? exceptFolder = null, int? exceptFile = null)
    {
        string folded = CollectionNames.Fold(name);
        if (Nodes.Values.Any(f => f.ParentId == parent && f.Id != exceptFolder && CollectionNames.Fold(f.Name) == folded) ||
            Members.Values.Any(i => i.FolderId == parent && i.Id != exceptFile && CollectionNames.Fold(i.FileName) == folded))
            throw new ArgumentException("A file or folder with that name already exists.", nameof(name));
    }

    static string Now() => DateTime.UtcNow.ToString("'D:'yyyyMMddHHmmss'Z'", CultureInfo.InvariantCulture);

    void Touch(int? id)
    {
        if (id is not int parent) return;
        Touched.Add(parent);
        Nodes[parent] = FolderValues(Folder(parent) with { ModificationDate = Now() });
    }

    /// <summary>A root folder can be introduced into a flat PDF 2.0 collection.
    /// Each existing item keeps its stream and gets a tagged name tree key.</summary>
    public int AddFolder(string name, int? parent = null)
    {
        if (document.Version != "2.0") throw new NotSupportedException("Folders require PDF 2.0.");
        CheckName(name);
        CheckSize(Members.Count, Nodes.Count + 1, Schema.Count);
        Authorize();
        parent ??= CurrentFolderId;
        if (parent is int owner)
        {
            Folder(owner);
            Unique(owner, name);
        }
        else
        {
            var names = new HashSet<string>();
            foreach (var item in Members.Values)
            {
                CheckName(item.Name);
                if (!names.Add(CollectionNames.Fold(item.Name)))
                    throw new InvalidDataException("A flat collection contains duplicate names.");
            }
        }
        if (Free.Count == 0) throw new InvalidOperationException("No free collection folder ID.");
        var (id, high) = Free[0];
        if (id == high) Free.RemoveAt(0);
        else Free[0] = (id + 1, high);
        var date = Now();
        Nodes.Add(id, FolderValues(new(id, parent, name, "", date, date,
            new Dictionary<string,PdfCollectionValue>())));
        if (parent == null)
        {
            Top = CurrentFolderId = id;
            foreach (var item in Members.Values.ToArray())
                Members[item.Id] = item with { FolderId = id, FileName = item.Name, Tagged = true,
                    TreeName = CollectionNames.Key(id, item.Name) };
            IndexChanged = Members.Count > 0;
        }
        else
        {
            // A previously unresolved tag might become valid for the newly assigned ID.
            // Keep its file at the root instead of moving it implicitly.
            HashSet<int> allocated = [id];
            foreach (var item in Members.Values.Where(i => !i.Tagged).ToArray())
                if (CollectionNames.Associate(item.TreeName, Top!.Value, allocated, item.Name).Tagged)
                {
                    Members[item.Id] = item with { TreeName = CollectionNames.Key(Top.Value, item.FileName), Tagged = true };
                    IndexChanged = true;
                }
        }
        Touch(parent);
        HierarchyChanged = true;
        return id;
    }

    public void MoveFolder(int id, int parent)
    {
        var node = Folder(id);
        if (node.ParentId == null) throw new ArgumentException("Cannot move the collection root.");
        Folder(parent);
        Authorize();
        if (parent == node.ParentId) return;
        // A valid source and earlier edits form a tree. Only this ancestry
        // changes, so testing it is sufficient even for a very deep subtree.
        for (int? n = parent; n.HasValue; n = Folder(n.Value).ParentId)
            if (n == id) throw new ArgumentException("Cannot move a folder into its own subtree.");
        Unique(parent, node.Name, exceptFolder: id);
        Nodes[id] = node with { ParentId = parent };
        Touch(node.ParentId);
        Touch(parent);
        HierarchyChanged = true;
    }

    public void RenameFolder(int id, string name)
    {
        var node = Folder(id);
        CheckName(name);
        Authorize();
        if (node.Name == name) return;
        if (node.ParentId is int parent) Unique(parent, name, exceptFolder: id);
        Nodes[id] = FolderValues(node with { Name = name });
        Touch(node.ParentId);
        HierarchyChanged = true;
    }

    public void RemoveEmptyFolder(int id)
    {
        var node = Folder(id);
        if (node.ParentId == null || Nodes.Values.Any(f => f.ParentId == id) || Members.Values.Any(i => i.FolderId == id))
            throw new InvalidOperationException("Only empty non-root folders can be removed.");
        Authorize();
        Nodes.Remove(id);
        FolderChanges.Remove(id);
        Touched.Remove(id);
        Free.Add((id, id));
        Free.Sort();
        Touch(node.ParentId);
        HierarchyChanged = true;
    }

    PdfCollectionItem Place(PdfCollectionItem item, int parent, string name)
    {
        var key = CollectionNames.Key(parent, name);
        if (Members.Values.Any(other => other.Id != item.Id && other.TreeName == key))
            throw new ArgumentException("A collection key already has that name.");
        return item with { FolderId = parent, FileName = name, TreeName = key, Tagged = true };
    }

    public void MoveItem(int id, int folder, string? name = null)
    {
        var item = Item(id);
        Folder(folder);
        Authorize();
        name ??= item.FileName;
        CheckName(name);
        Unique(folder, name, exceptFile: id);
        if (item.FolderId == folder && item.FileName == name) return;
        Members[id] = Place(item, folder, name);
        Touch(item.FolderId);
        Touch(folder);
        if (SelectedItemId == id) CurrentFolderId = folder;
        IndexChanged = true;
    }

    /// <summary>Remove one membership. Existing associations and the original bytes remain in the file.</summary>
    public void RemoveItem(int id)
    {
        var item = Item(id);
        Authorize();
        Members.Remove(id);
        FileChanges.Remove(id);
        if (Added.Remove(id, out var added)) ReleaseFile(added);
        if (Groups.Remove(id,out var group))
        {
            relatedCount-=group.Count;
            foreach (var part in group.New.Values) ReleaseFile(part);
        }
        Touch(item.FolderId);
        if (Preferred == id) { Preferred = null; InitialChanged = true; }
        if (SelectedItemId == id) SelectedItemId = null;
        IndexChanged = true;
    }

    static void CheckMedia(string mediaType)
    {
        // RFC 6838 section 4.2, with the EC3 prohibition on a hash
        // inside a decoded PDF 2.0 media name. Each part has its own limit.
        if (mediaType is not { Length: > 2 and <= 255 } || !PdfFile.EmbeddedType(mediaType,true) ||
            mediaType.Split('/').Any(part => part.Length > 127 || !char.IsAsciiLetterOrDigit(part[0]) ||
                part.Any(c => !char.IsAsciiLetterOrDigit(c) && !"!$&^_+.-".Contains(c))))
            throw new ArgumentException("Expected a media type and subtype without parameters.", nameof(mediaType));
    }

    Addition PrepareFile(ReadOnlySpan<byte> content,string mediaType,IReadOnlyList<PdfLosslessFilter> filters,
        CancellationToken cancellationToken)
    {
        if (content.Length > byteBudget) throw new InvalidDataException("Added collection data limit.");
        var order=FilterWriter.Snapshot(filters);
        var original=content.ToArray();
        var stored=FilterWriter.Encode(original,order,cancellationToken);
        if (stored.Length>storedBudget) throw new InvalidDataException("Stored collection data limit.");
        cancellationToken.ThrowIfCancellationRequested();
        byteBudget -= content.Length;
        storedBudget -= stored.Length;
        return new(original,mediaType,Now(),stored,order);
    }

    void ReleaseFile(Addition added)
    {
        associationTargets-=added.Link?.Targets.Length ?? 0;
        byteBudget += added.Bytes.Length;
        storedBudget += added.Stored.Length;
    }

    public int AddFile(string name, ReadOnlySpan<byte> content, string mediaType = "application/octet-stream",
        string description = "", int? folder = null) =>
        AddFilteredFile(name,content,[],mediaType,description,folder);

    /// <summary>Add a member encoded with the specified PDF filters in decoding order.
    /// Input bytes, size and checksum describe the original file. Unsupported or incomplete
    /// transformations leave the collection unchanged.</summary>
    public int AddFilteredFile(string name,ReadOnlySpan<byte> content,IReadOnlyList<PdfLosslessFilter> filters,
        string mediaType = "application/octet-stream",string description = "",int? folder = null,
        CancellationToken cancellationToken = default) =>
        AddMember(name,content,filters,mediaType,description,folder,null,cancellationToken);

    int AddMember(string name,ReadOnlySpan<byte> content,IReadOnlyList<PdfLosslessFilter> filters,
        string mediaType,string description,int? folder,Association? link,CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        CheckName(name);
        _ = PdfFile.TextBytes(description);
        CheckMedia(mediaType);
        Authorize();
        folder ??= CurrentFolderId;
        CheckSize(Members.Count + 1, Nodes.Count, Schema.Count);
        var item = new PdfCollectionItem(name, name, null, new Dictionary<string,PdfCollectionValue>())
            { Id = next, Description = description };
        if (folder is int owner)
        {
            Folder(owner);
            Unique(owner, name);
            item = Place(item, owner, name);
        }
        else if (Members.Values.Any(i => i.TreeName == name))
            throw new ArgumentException("A file already has that collection key.", nameof(name));
        Added.Add(next,PrepareFile(content,mediaType,filters,cancellationToken) with { Link=link });
        var map = new Dictionary<string,PdfCollectionValue>();
        foreach (var field in Schema.Values)
            if (Related(item, field.Subtype) is { } value) map[field.Key] = value;
        Members.Add(next, item with { Values = map.AsReadOnly() });
        IndexChanged = true;
        Touch(folder);
        return next++;
    }

    /// <summary>Assign an editable schema cell. Null removes the data. A prefix is display-only.
    /// Size and CompressedSize always reflect the embedded stream.</summary>
    public void SetValue(int id, string key, string? text, string? prefix = null, bool folder = false)
    {
        if (!Schema.TryGetValue(key, out var field)) throw new ArgumentException("Unknown collection field.", nameof(key));
        string type = field.Subtype;
        if (!field.Editable || type is not ("S" or "D" or "N" or "F" or "Desc" or "CreationDate" or "ModDate"))
            throw new InvalidOperationException("The selected collection field is read-only.");
        bool local = type is "S" or "D" or "N";
        if (!local && !string.IsNullOrEmpty(prefix))
            throw new ArgumentException("Only a collection subitem can have a prefix.");
        var value = Typed(type, text, prefix);
        if (type == "F")
        {
            if (text == null) throw new ArgumentNullException(nameof(text));
            CheckName(text);
        }
        Authorize();
        if (folder)
        {
            var node = Folder(id);
            if (type == "F") { RenameFolder(id, text!); return; }
            node = type switch
            {
                "Desc" => node with { Description = text ?? "" },
                "CreationDate" => node with { CreationDate = text ?? "" },
                "ModDate" => node with { ModificationDate = text ?? "" },
                _ => node with { Values = WithValue(node.Values, key, value) }
            };
            Nodes[id] = FolderValues(node);
            Touch(node.ParentId);
        }
        else
        {
            var item = Item(id);
            if (type=="ModDate" && value==null && (Added.TryGetValue(id,out var added)
                ? added.Link!=null : document.RequiresModificationDate(id)))
                throw new InvalidOperationException("An associated file must keep its source modification date.");
            if (type == "F")
            {
                var group=ForEdit(id,true);
                group?.CheckRename(text!);
                if (item.FolderId is int parent)
                {
                    Unique(parent, text!, exceptFile: id);
                    item = Place(item, parent, text!);
                    IndexChanged = true;
                }
                if (group!=null) Track(id,group);
                item = item with { Name = text!, FileName = text! };
            }
            if (type == "Desc") item = item with { Description = text ?? "" };
            var map = new Dictionary<string,PdfCollectionValue>(item.Values);
            foreach (var column in Schema.Values)
            {
                if (local ? column.Key != key : column.Subtype != type) continue;
                var previous = map.GetValueOrDefault(column.Key);
                if (!local && previous is { Prefix.Length: > 0 })
                    map[column.Key] = value == null ? new(previous.Prefix,"",null) { HasData = false } :
                        value with { Prefix = previous.Prefix };
                else if (value == null) map.Remove(column.Key);
                else map[column.Key] = value;
            }
            Members[id] = item with { Values = map.AsReadOnly() };
            Touch(item.FolderId);
        }
        var changes = folder ? FolderChanges : FileChanges;
        if (!changes.TryGetValue(id, out var edits)) changes.Add(id, edits = []);
        if (!local)
            foreach (var old in edits.Keys.Where(k => Schema[k].Subtype == type).ToArray()) edits.Remove(old);
        edits[key] = value;
    }

    /// <summary>Write to an empty destination. Does not close, replace or mutate the source.</summary>
    public void Save(Stream output) => document.SaveCollection(output, this);
}
