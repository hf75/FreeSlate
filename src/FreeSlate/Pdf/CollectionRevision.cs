using System.Security.Cryptography;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    /// <summary>Open an independent portfolio session. Optionally add a collection presentation
    /// to the existing EmbeddedFiles name tree of a PDF 1.7 or 2.0 document.</summary>
    public PdfCollectionSession EditCollection(bool create = false)
    {
        var config = Collection;
        if (config == null && !create) throw new InvalidOperationException("The document has no collection.");
        var data = config ?? ReadCollection(new Dict());
        var root = data.Folders.FirstOrDefault()?.Source;
        if (!CollectionNames.FreeRanges(file, root ?? new Dict(), data.Folders.Select(f => f.Id), out var free))
            free = [];
        var session = new PdfCollectionSession(this, data, free);
        if (config == null) session.SetLayout("D");
        return session;
    }

    internal long? CollectionLength(int index) =>
        file.Resolve(Inventory.Streams[index].Get("Length")) is double n && n >= 0 ? (long)n : null;
    internal int NewEmbeddedLength(int count) => file.EmbeddedLength(count);

    internal void AuthorizeCollection(PdfCollection source)
    {
        ObjectDisposedException.ThrowIf(disposed, this);
        RequireDocumentChange();
        if (Version is not ("1.7" or "2.0")) throw new NotSupportedException("Collections require PDF 1.7 or 2.0.");
        var config = file.Dictionary(file.Catalog.Get("Collection"));
        if (config == null && file.Resolve(file.Catalog.Get("Collection")) != null ||
            config?.Stream != null || Version != "2.0" && (source.HasNavigator || source.RootId.HasValue))
            throw new InvalidDataException("Unsupported collection dictionary.");
        if (Inventory.Members.Any(m => m.Spec.Get("EP") != null || m.Entry.Relationship == "EncryptedPayload"))
            throw new UnauthorizedAccessException("Encrypted payload wrappers have a fixed collection.");
        if (file.Resolve(file.Catalog.Get("Names")) is { } namesValue && namesValue is not Dict { Stream: null })
            throw new InvalidDataException("Invalid Names dictionary.");
        int n = 0;
        byte[]? last = null;
        var root = file.Dictionary(file.Catalog.Get("Names"))?.Get("EmbeddedFiles");
        foreach (var step in file.LookupNodes(root,static (_,_)=>throw new InvalidDataException("Invalid embedded file tree."),indirect:true))
        {
            var node = step.Node;
            var names = file.Resolve(node.Get("Names"));
            if (file.Resolve(node.Get("Kids")) is { } children)
            {
                if (children is not object?[] { Length: > 0 } || names != null)
                    throw new InvalidDataException("Ambiguous embedded file tree.");
            }
            else
            {
                if (names is not object?[] pairs || pairs.Length % 2 != 0)
                    throw new InvalidDataException("Invalid embedded file name pairs.");
                for (int i = 0; i < pairs.Length; i += 2)
                {
                    if (file.Resolve(pairs[i]) is not byte[] key || last != null && last.AsSpan().SequenceCompareTo(key) >= 0 ||
                        n >= Inventory.Members.Count || pairs[i + 1] is not Reference ||
                        file.Dictionary(pairs[i + 1]) != Inventory.Members[n].Spec ||
                        Inventory.Members[n].Entry.Indices.Count == 0)
                        throw new InvalidDataException("Invalid or ambiguous embedded file.");
                    last = key;
                    n++;
                }
            }
        }
        if (n != Inventory.Members.Count) throw new InvalidDataException("Inconsistent collection index.");
        if (config?.Get("Folders") is not { } tree || file.Resolve(tree) == null) return;
        var nodes = new Dictionary<int,Dict>();
        var seen = new HashSet<Dict>();
        var used = new HashSet<(int,string)>();
        var pending = new Stack<(object? Raw,int? Parent)>();
        pending.Push((tree,null));
        while (pending.TryPop(out var link))
        {
            var (raw,parent) = link;
            if (file.Resolve(raw) == null) continue;
            if (raw is not Reference || file.Dictionary(raw) is not { Stream: null } folder || !seen.Add(folder) ||
                !file.IntegerValue(file.Resolve(folder.Get("ID"))) || file.Resolve(folder.Get("Name")) is not byte[] ||
                parent == null && (file.Resolve(folder.Get("Parent")) != null || file.Resolve(folder.Get("Next")) != null) ||
                parent is int id && (folder.Get("Parent") is not Reference || file.Dictionary(folder.Get("Parent")) != nodes[id]))
                throw new InvalidDataException("Invalid collection folder link.");
            int key = (int)file.Num(folder.Get("ID"));
            string name = file.Text(folder.Get("Name"));
            if (!nodes.TryAdd(key,folder) || !CollectionNames.Valid(name) ||
                !used.Add((parent ?? -1, CollectionNames.Fold(name))))
                throw new InvalidDataException("Duplicate or invalid folder.");
            if (folder.Get("Next") is { } next) pending.Push((next,parent));
            if (folder.Get("Child") is { } child) pending.Push((child,key));
        }
        if (nodes.Count != source.Folders.Count ||
            !CollectionNames.FreeRanges(file, file.Dictionary(tree)!, nodes.Keys, out _))
            throw new InvalidDataException("Invalid folder ID allocation.");
        foreach (var item in source.Items)
            if (item.FolderId is not int id || !nodes.ContainsKey(id) || !CollectionNames.Valid(item.FileName) ||
                !used.Add((id, CollectionNames.Fold(item.FileName))))
                throw new InvalidDataException("Duplicate or invalid file in folder.");
    }

    internal void SaveCollection(Stream output, PdfCollectionSession session) =>
        WriteIncrementalCopy(output,new PdfRevisionEdit { Collection = session });

    sealed class PortfolioWriter(PdfDocument document, PdfCollectionSession session, ObjectPlan plan)
    {
        readonly PdfFile file = document.file;
        readonly Dictionary<int,byte[]> keys = [];
        readonly Dictionary<int,Reference> specs = [];
        static byte[] Text(string value) => PdfFile.TextBytes(value);
        Dict? Map(Dict? parent, string key) =>
            file.Resolve(parent?.Get(key)) switch
            {
                null => null,
                Dict { Stream: null } d => d,
                _ => throw new InvalidDataException("Invalid collection " + key + " dictionary.")
            };

        public void Apply(DateTime utc,CancellationToken token)
        {
            var original = Map(file.Catalog, "Collection");
            var config = ObjectPlan.Copy(original);
            var catalog = plan.Patch(file.Catalog);
            catalog["Collection"] = original?.Number == null ? config : plan.Add(config);
            if (session.ViewChanged)
            {
                bool basic = session.DisplayMode is "D" or "T" or "H";
                config["View"] = basic ? session.DisplayMode : "C";
                if (basic) config.Remove("Navigator");
                else
                {
                    var navigator = ObjectPlan.Copy(Map(original,"Navigator"));
                    navigator["Type"] = "Navigator";
                    navigator["Layout"] = session.DisplayMode;
                    config["Navigator"] = plan.Add(navigator);
                }
            }
            if (session.SplitChanged)
            {
                var split = ObjectPlan.Copy(Map(original, "Split"), "Position");
                split["Direction"] = session.Direction;
                if (session.Position.HasValue) split["Position"] = session.Position;
                config["Split"] = split;
            }
            if (session.SchemaChanged)
            {
                var schema = ObjectPlan.Copy(Map(original, "Schema"));
                foreach (var field in session.Schema.Values)
                {
                    var entry = ObjectPlan.Copy(Map(schema,field.Key));
                    entry["Subtype"] = field.Subtype;
                    entry["N"] = Text(field.Name);
                    if (field.Order.HasValue) entry["O"] = field.Order;
                    else if (field.WideOrder is { } rank) entry["O"] = PdfFile.ParseCollectionNumber(rank);
                    entry["E"] = field.Editable;
                    entry["V"] = field.Visible;
                    schema[field.Key] = entry;
                }
                config["Schema"] = schema;
            }
            if (session.SortChanged)
            {
                config.Remove("Sort");
                if (session.Sort.Count > 0)
                {
                    var sort = ObjectPlan.Copy(Map(original,"Sort"));
                    sort["S"] = session.Sort.Select(s => (object)s.Key).ToArray();
                    sort["A"] = session.Sort.Select(s => (object)s.Ascending).ToArray();
                    config["Sort"] = sort;
                }
            }
            WriteMembers(catalog);
            document.WriteAssociations(session,plan,specs,utc,token);
            if (session.InitialChanged)
            {
                if (session.Preferred is int id) config["D"] = keys[id];
                else config.Remove("D");
            }
            else if (session.Original.InitialAttachmentIndex.HasValue && session.Preferred is int id)
                config["D"] = keys[id];
            if (session.Top.HasValue && (session.HierarchyChanged || session.Touched.Count > 0 ||
                session.FolderChanges.Count > 0 || session.SortChanged))
                WriteFolders(config);
        }

        Reference WriteEmbedded(PdfCollectionSession.Addition added,out Dict parameters)
        {
            parameters = new Dict
            {
                ["Size"] = added.Bytes.Length,
                ["CreationDate"] = Text(added.Stamp),
                ["ModDate"] = Text(added.Link?.Modified ?? added.Stamp),
                // Table 45's accidental-corruption check, not an authentication decision.
                ["CheckSum"] = MD5.HashData(added.Bytes)
            };
            var stream = new Dict
            {
                ["Type"] = "EmbeddedFile", ["Subtype"] = added.MediaType,
                ["Params"] = parameters, Stream = added.Stored
            };
            FilterWriter.Describe(stream,added.DecodeOrder);
            return plan.Add(stream);
        }

        void WriteCompanions(PdfCollectionSession.Companions group,string name,Dict target)
        {
            var pairs=new List<object>(group.Count*2);
            void Append(string extension,Reference stream)
            {
                string companion=PdfCollectionSession.Companions.FileName(name,extension);
                pairs.Add(Encoding.ASCII.GetBytes(companion));
                pairs.Add(stream);
            }
            foreach (var (extension,existing) in group.Original) Append(extension,existing);
            foreach (var (extension,part) in group.New) Append(extension,WriteEmbedded(part,out _));
            var shared=plan.Add(pairs.ToArray());
            var rf=new Dict { ["F"]=shared };
            if (group.HasUnicode) rf["UF"]=shared;
            target["RF"]=rf;
        }

        void WriteMembers(Dict catalog)
        {
            var members = document.Inventory.Members;
            var aliases = members.CountBy(m => m.Spec).ToDictionary();
            var streams = document.Inventory.Streams.CountBy(s => s).ToDictionary();
            bool rebuild = session.IndexChanged;
            foreach (var item in session.Members.Values)
            {
                int id = item.Id;
                session.Groups.TryGetValue(id,out var group);
                if (session.Added.TryGetValue(id, out var added))
                {
                    keys[id] = Text(item.TreeName);
                    var reference=WriteEmbedded(added,out var parameters);
                    var extra = new Dict
                    {
                        ["Type"] = "Filespec", ["EF"] = new Dict { ["F"] = reference, ["UF"] = reference }
                    };
                    Name(extra, item.Name);
                    if (added.Link!=null) extra["AFRelationship"]=added.Link.Relationship;
                    if (item.Description.Length > 0) extra["Desc"] = Text(item.Description);
                    if (session.FileChanges.TryGetValue(id, out var changes)) Cells(extra, extra, changes, parameters);
                    if (group!=null) WriteCompanions(group,item.Name,extra);
                    specs[id] = plan.Add(extra);
                    continue;
                }
                var (key, spec, entry) = members[id];
                keys[id] = file.Text(key) == item.TreeName ? key : Text(item.TreeName);
                specs[id] = file.ReferenceTo(spec);
                if (!session.FileChanges.TryGetValue(id, out var edits) && group==null) continue;
                edits ??= [];
                var copy = ObjectPlan.Copy(spec);
                var dates = edits.Where(p => session.Schema[p.Key].Subtype is "ModDate" or "CreationDate").ToArray();
                Dict? data = null;
                if (dates.Length > 0)
                {
                    var embedded = document.Inventory.Streams[entry.Indices[0]];
                    file.CheckAssetGrant(embedded);
                    if (embedded.Stream == null || embedded.OpenEmbedded != null)
                        throw new UnauthorizedAccessException("Cannot replace the selected embedded stream.");
                    // Keep the original encoded (decrypted) stream, including
                    // its filters and any non-edited parameter keys. A fresh
                    // reference isolates aliases of the original stream.
                    var fresh = ObjectPlan.Copy(embedded, "Length");
                    data = ObjectPlan.Copy(Map(embedded,"Params"));
                    fresh["Params"] = data;
                    fresh.Stream = embedded.Stream;
                    fresh.ExplicitCryptFilter = embedded.ExplicitCryptFilter;
                    if (aliases[spec] == 1 && streams[embedded] == 1)
                    {
                        var update = plan.Patch(embedded);
                        update.Stream = embedded.Stream;
                        update["Params"] = data;
                    }
                    else
                    {
                        var target = plan.Add(fresh);
                        var ef = ObjectPlan.Copy(Map(spec,"EF"));
                        foreach (var name in ef.Keys.ToArray())
                            if (file.Dictionary(ef.Get(name)) == embedded) ef[name] = target;
                        copy["EF"] = ef;
                    }
                }
                Cells(spec, copy, edits, data);
                if (group!=null) WriteCompanions(group,item.Name,copy);
                if (aliases[spec] == 1)
                {
                    // Keep all AF, annotation and action references pointing
                    // at this same file specification.
                    var patch = plan.Patch(spec);
                    foreach (var name in spec.Keys.Union(copy.Keys))
                        if (!Equals(spec.Get(name), copy.Get(name))) patch[name] = copy.Get(name);
                }
                else
                {
                    // A change to one of several tree aliases must not also
                    // rename or replace its siblings.
                    specs[id] = plan.Add(copy);
                    rebuild = true;
                }
            }
            if (!rebuild) return;
            var directory = ObjectPlan.Copy(Map(file.Catalog,"Names"), "EmbeddedFiles");
            if (keys.Count > 0)
                directory["EmbeddedFiles"] = PdfFile.MakeNameTree(plan, keys.Select(p => (p.Value, (object)specs[p.Key])),
                    file.Dictionary(file.Dictionary(file.Catalog.Get("Names"))?.Get("EmbeddedFiles")));
            catalog["Names"] = directory;
        }

        static void Name(Dict target, string value)
        {
            target["UF"] = Text(value);
            // F is a byte string. Provide a portable ASCII fallback for processors without UF.
            target["F"] = Encoding.ASCII.GetBytes(PdfCollectionSession.Companions.Fallback(value));
        }

        void Cells(Dict source, Dict target, Dictionary<string,PdfCollectionValue?> edits, Dict? parameters,
            bool folder = false, string? touched = null)
        {
            Dict? ci = null;
            foreach (var (key, value) in edits)
            {
                string type = session.Schema[key].Subtype;
                if (type == "F")
                {
                    if (file.Name(source.Get("FS")) == "URL")
                        throw new NotSupportedException("A URL file specification cannot be renamed as a local path.");
                    Name(target, value!.Text);
                }
                else if (type == "Desc" || type is "CreationDate" or "ModDate")
                {
                    var owner = type == "Desc" || folder ? target : parameters!;
                    if (value == null) owner.Remove(type);
                    else owner[type] = Text(value.Text);
                }
                else
                {
                    ci ??= ObjectPlan.Copy(Map(source,"CI"));
                    if (value == null) { ci.Remove(key); continue; }
                    object? data = !value.HasData ? null : value.NumberObject ?? (value.Number.HasValue ? (object)value.Number.Value : Text(value.Text));
                    var old = file.Dictionary(ci.Get(key));
                    if (old == null && value.Prefix.Length == 0) ci[key] = data;
                    else
                    {
                        var sub = ObjectPlan.Copy(old, "P", "D");
                        if (data != null) sub["D"] = data;
                        if (value.Prefix.Length > 0) sub["P"] = Text(value.Prefix);
                        ci[key] = sub;
                    }
                }
            }
            if (touched != null) target["ModDate"] = Text(touched);
            // Some producers store a copy of a file-derived column in
            // CI. Keep all existing copies synchronized, including subitem
            // prefixes and duplicate columns. Never mutate a shared CI.
            if (Map(source,"CI") is { } original)
            {
                var changed = edits.Keys.Select(key => session.Schema[key].Subtype).ToHashSet();
                foreach (var column in session.Schema.Values)
                {
                    string type = column.Subtype;
                    if (type is not ("F" or "Desc" or "CreationDate" or "ModDate") ||
                        (!folder && !changed.Contains(type)) || original.Get(column.Key) == null) continue;
                    var actual = type switch
                    {
                        "F" => folder ? target.Get("Name") : target.Get("UF") ?? target.Get("F"),
                        "Desc" => target.Get("Desc"),
                        _ => (folder ? target : parameters)?.Get(type)
                    };
                    if (file.Dictionary(original.Get(column.Key)) is { Stream: null } old)
                    {
                        if (old.Get("D") == null) continue;
                        var sub = ObjectPlan.Copy(old, "D");
                        if (actual != null) sub["D"] = actual;
                        ci ??= ObjectPlan.Copy(original);
                        ci[column.Key] = sub;
                    }
                    else
                    {
                        ci ??= ObjectPlan.Copy(original);
                        if (actual == null) ci.Remove(column.Key);
                        else ci[column.Key] = actual;
                    }
                }
            }
            if (ci != null) target["CI"] = plan.Add(ci);
        }

        void WriteFolders(Dict config)
        {
            var source = session.Nodes;
            var target = source.Values.ToDictionary(f => f.Id, f =>
                ObjectPlan.Copy(f.Source, "Parent", "Child", "Next", "Free"));
            var references = target.ToDictionary(p => p.Key, p => plan.Add(p.Value));
            int top = session.Top!.Value;
            config["Folders"] = references[top];
            target[top]["Free"] = session.Free.SelectMany(p => new object[] { p.Low, p.High }).ToArray();
            foreach (var node in source.Values)
            {
                var copy = target[node.Id];
                copy["ID"] = node.Id;
                if (node.Source == null || file.Text(node.Source.Get("Name")) != node.Name)
                    copy["Name"] = Text(node.Name);
                if (node.Source == null) copy["CreationDate"] = Text(node.CreationDate);
                if (node.ParentId is int parent) copy["Parent"] = references[parent];
                string? touched = node.Source == null || session.Touched.Contains(node.Id) ? node.ModificationDate : null;
                if (session.FolderChanges.TryGetValue(node.Id, out var edits) || node.Source?.Get("CI") != null)
                    Cells(node.Source ?? new(), copy, edits ?? [], null, true, touched);
                else if (touched != null) copy["ModDate"] = Text(touched);
            }
            foreach (var group in source.Values.Where(n => n.ParentId != null).GroupBy(n => n.ParentId!.Value))
            {
                int? previous = null;
                foreach (var node in PdfCollectionSession.OrderedFolders(group, session.Sort))
                {
                    target[previous ?? group.Key][previous == null ? "Child" : "Next"] = references[node.Id];
                    previous = node.Id;
                }
            }
        }
    }
}
