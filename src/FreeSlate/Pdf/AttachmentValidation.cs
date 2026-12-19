using System.Security.Cryptography;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // Collect only dictionaries reached in a file-specification role. Private
    // dictionaries can use the same keys with entirely unrelated meanings.
    readonly Dictionary<Dict, int?> specificationOwners = [];
    readonly HashSet<Dict> associatedSpecifications = [];
    internal void NoteFileSpec(Dict spec, int? owner, bool associated = false)
    {
        if (!specificationOwners.TryAdd(spec, owner) && owner!=null) specificationOwners[spec] ??= owner;
        if (associated) associatedSpecifications.Add(spec);
    }

    internal static string? MacCode(object? value)
    {
        if (value is not double number || number < 0 || number > int.MaxValue || number != Math.Truncate(number))
            return null;
        int bits = (int)number;
        if ((bits & 0x00808080) != 0) return null;
        return new string([(char)(bits >> 24), (char)(bits >> 16 & 255), (char)(bits >> 8 & 255), (char)(bits & 255)]);
    }

    // ISO 32000, 7.11, 12.3.5 and 14.13. Inspect the PDF objects only. Never
    // resolve a path, launch a navigator or open the contents as a document.
    internal void CheckAttachments(CancellationToken token)
    {
        var saved = (diagnostics!.ObjectNumber, diagnostics.Page);
        var check=new AttachmentChecks(this,token);
        try { check.Run(); }
        finally
        {
            diagnostics.Attachments=check.Summary();
            (diagnostics.ObjectNumber,diagnostics.Page)=saved;
        }
    }

    sealed partial class AttachmentChecks(PdfFile file, CancellationToken token)
    {
        const string Spec = "7.11.3", Embedded = "7.11.4.1", Related = "7.11.4.2";
        const string Items = "7.11.6", Collection = "12.3.5", Wrapper = "7.6.7";
        readonly PdfDiagnostics report = file.diagnostics!;
        readonly bool modern = file.Version == "2.0";
        readonly HashSet<Dict> checkedFiles = [], checkedStreams = [], checkedItems = [];
        readonly HashSet<Dict> catalogFiles = [], payloads = [];
        readonly HashSet<Dict> linked = [], typedStreams = [], richMediaFiles = [];
        readonly Dictionary<string, string> fields = new(StringComparer.Ordinal);
        int budget = 2_000_000;
        long keyBudget = Limit;
        Dict? collection, initial;
        int embeddedEntries;
        readonly HashSet<int> folderIds = [];
        readonly HashSet<(int Parent, string Folded)> siblings = [];
        int? rootId;
        byte[]? defaultKey;
        bool schemaPresent;
        int comparedValues;

        void Step()
        {
            token.ThrowIfCancellationRequested();
            if (--budget < 0) throw new InvalidDataException("PDF attachment validation work limit.");
        }

        object? Get(Dict d, string key) => file.Resolve(d.Get(key));
        void Error(string clause, string code, string message) => report.Add(clause, "attachment." + code, message);

        Dict? Map(Dict d, string key, string clause)
        {
            if (Get(d, key) is not { } raw) return null;
            if (raw is Dict { Stream: null } dict) return dict;
            Error(clause, "dictionary", $"/{key} must be a dictionary.");
            return null;
        }

        void Type(Dict d, string type, string clause)
        {
            if (Get(d, "Type") is { } actual && !Equals(actual, type))
                Error(clause, "type", $"Expected /Type /{type}.");
        }

        public void Run()
        {
            report.ObjectNumber = file.Catalog.Number;
            if (modern) richMediaFiles.UnionWith(file.mediaFileDefinitions);
            collection = Map(file.Catalog, "Collection", Collection);
            if (collection != null) Portfolio(collection);
            foreach (var value in file.Array(file.Catalog.Get("AF")))
            {
                Step();
                if (file.Dictionary(value) is { Stream: null } spec) catalogFiles.Add(spec);
            }
            if (file.Dictionary(file.Catalog.Get("Names")) is { } names)
                Tree(names.Get("EmbeddedFiles"));
            if (defaultKey != null && initial == null)
            {
                report.ObjectNumber = collection?.Number ?? file.Catalog.Number;
                report.Add(Collection,"attachment.unknownInitial",
                    "The initial collection key has no exact match in the EmbeddedFiles name tree.","Warning");
            }
            foreach (var (spec, owner) in file.specificationOwners)
            {
                Step();
                report.ObjectNumber = owner;
                FileSpec(spec);
            }
            foreach (var spec in catalogFiles)
            {
                report.ObjectNumber = file.Catalog.Number;
                FileSpec(spec);
            }
            // CheckIndexedObjects has populated the cache. Use index keys so
            // resolving additional dictionaries cannot invalidate iteration.
            foreach (var id in file.index.Keys)
            {
                Step();
                if (!file.cache.TryGetValue(id, out var value) || value is not Dict d) continue;
                report.ObjectNumber = id;
                if (d.Stream != null && Get(d, "F") is Dict { Stream: null } source) FileSpec(source);
                report.ObjectNumber = id;
                if (d.Get("Type") == null && d.Get("Subtype") == null) continue;
                var type = file.Name(d.Get("Type"));
                if (type == "Filespec") FileSpec(d);
                else if (type == "EmbeddedFile")
                {
                    if (d.Stream != null) typedStreams.Add(d);
                    Stream(d);
                }
                else if (modern && Get(d, "Subtype") is "RichMedia" && d.Get("Rect") != null &&
                         file.Dictionary(d.Get("RichMediaContent")) is { } content) RichMedia(content);
                else if (file.Name(d.Get("Subtype")) == "FileAttachment" && d.Get("Rect") != null &&
                    file.Dictionary(d.Get("FS")) is { Stream: null } attachment) FileSpec(attachment);
            }
            if (modern)
            {
                foreach (var stream in typedStreams)
                    if (!linked.Contains(stream))
                    {
                        report.ObjectNumber = stream.Number;
                        Error(Embedded, "unlinked", "An embedded file stream requires an EF or RF entry in a file specification.");
                    }
                // Apply the conditions after locating every use. A specification
                // can be shared by the name tree, an association and a media asset.
                foreach (var spec in file.associatedSpecifications.Concat(richMediaFiles).Distinct())
                    LinkedMetadata(spec);
            }
            // EC3 #529 removed the one-entry restriction in 7.6.7. The
            // parallel paragraph in 12.3.5.1 still has the original wording.
            if (modern && embeddedEntries > 1 && initial != null && payloads.Contains(initial))
                report.Advise("WrapperMembers",
                    "Other files accompany the encrypted payload. Readers applying the original single-entry rule may reject this wrapper.",
                    collection?.Number ?? file.Catalog.Number, "12.3.5.1");
            if (modern && initial != null && payloads.Contains(initial) &&
                Get(file.Catalog,"Requirements") is object?[] requested)
            {
                if (requested.Length > 65536) throw new InvalidDataException("PDF wrapper requirement limit.");
                foreach (var entry in requested)
                    if (file.Dictionary(entry) is { } requirement && Get(requirement,"S") is "Collection" or "Encryption")
                        report.Advise("WrapperRequirement",
                            "Requiring collections or encryption can prevent readers from showing the wrapper.",
                            requirement.Number ?? file.Catalog.Number, "12.11.2");
            }
            foreach (var payload in payloads)
                if (payload != initial || collection == null || Get(collection, "View") is not "H")
                {
                    report.ObjectNumber = payload.Number ?? file.Catalog.Number;
                    Error(Wrapper, "payloadCollection", "The wrapper requires a hidden collection identifying the payload by its EmbeddedFiles key.");
                }
        }

        void RichMedia(Dict content)
        {
            void Asset(object? raw)
            {
                Step();
                if (file.Dictionary(raw) is not { Stream: null } asset || !richMediaFiles.Add(asset)) return;
                FileSpec(asset);
            }
            var pending = new Stack<object?>();
            var seen = new HashSet<Dict>();
            pending.Push(content.Get("Assets"));
            while (pending.TryPop(out var raw))
            {
                Step();
                if (file.Dictionary(raw) is not { } node || !seen.Add(node)) continue;
                foreach (var kid in file.Array(node.Get("Kids"))) { Step(); pending.Push(kid); }
                var pairs = file.Array(node.Get("Names"));
                for (int i = 1; i < pairs.Length; i += 2) Asset(pairs[i]);
            }
            foreach (var raw in file.Array(content.Get("Configurations")))
            {
                Step();
                foreach (var item in file.Array(file.Dictionary(raw)?.Get("Instances")))
                    Asset(file.Dictionary(item)?.Get("Asset"));
            }
        }

        void Tree(object? raw)
        {
            foreach (var step in file.LookupNodes(raw,token:token))
            {
                Step();
                var node = step.Node;
                var pairs = file.Array(node.Get("Names"));
                embeddedEntries += pairs.Length/2;
                for (int i = 0; i + 1 < pairs.Length; i += 2)
                {
                    Step();
                    if (file.Dictionary(pairs[i + 1]) is not { Stream: null } d) continue;
                    if (defaultKey != null && file.Resolve(pairs[i]) is byte[] key && key.Length == defaultKey.Length)
                    {
                        if ((keyBudget -= key.Length) < 0) throw new InvalidDataException("Collection key comparison limit.");
                        if (key.AsSpan().SequenceEqual(defaultKey)) initial = d;
                    }
                    report.ObjectNumber = node.Number ?? file.Catalog.Number;
                    if (modern && file.Resolve(pairs[i]) is byte[] entry) CheckEntryName(entry,d);
                    if (string.CompareOrdinal(file.Version,"1.6")>=0 && Get(d,"Desc")==null)
                        report.Advise("EmbeddedDescription","Include a description for a document-level attachment.",
                            d.Number,Embedded);
                    if (rootId is int root && file.Resolve(pairs[i]) is byte[] tag)
                    {
                        var name = file.CheckedText(tag);
                        var place = CollectionNames.Associate(name, root, folderIds, file.Text(d.Get("UF") ?? d.Get("F")));
                        Sibling(place.Folder, place.Name);
                    }
                    FileSpec(d);
                }
            }
        }

        long nameComparisons = Limit;
        bool reportedNameMismatch;
        void CheckEntryName(byte[] entry,Dict spec)
        {
            // The recommendation concerns public names only. A matching
            // F/UF cannot prove that a wrapper conceals the source name.
            if (reportedNameMismatch) return;
            var f=Get(spec,"F") as byte[];
            var uf=Get(spec,"UF") as byte[];
            if (f==null && uf==null) return;
            if ((nameComparisons-=1L+entry.Length+(f?.Length??0)+(uf?.Length??0))<0)
                throw new InvalidDataException("Embedded file name comparison limit.");
            if (f!=null && entry.AsSpan().SequenceEqual(f) || uf!=null && entry.AsSpan().SequenceEqual(uf)) return;
            var key=file.Text(entry);
            if (rootId is int root)
            {
                var place=CollectionNames.Associate(key,root,folderIds,"");
                if (place.Tagged) key=place.Name;
            }
            if (uf!=null && key==file.Text(uf) || f!=null && key==file.Text(f)) return;
            reportedNameMismatch=true;
            report.Advise("EmbeddedFileKey","Use the public file specification name as the embedded file key.",
                spec.Number,"7.7.4");
        }

        void FileSpec(Dict d)
        {
            if (!checkedFiles.Add(d)) return;
            report.ObjectNumber = d.Number ?? report.ObjectNumber;
            Type(d, "Filespec", Spec);
            FileAdvice(d);
            if (d.Stream != null)
                Error(Spec, "specification", "Expected a file specification dictionary without a stream.");
            if (Get(d, "F") is not byte[] && Get(d, "DOS") is not byte[] &&
                Get(d, "Mac") is not byte[] && Get(d, "Unix") is not byte[])
                Error(Spec, "filename", "Expected a file name in F or a platform-specific entry.");
            foreach (string key in new[] { "F", "UF", "DOS", "Mac", "Unix", "Desc" })
                if (Get(d, key) is not (null or byte[]))
                    Error(Spec, "string", $"/{key} must be a string.");
            foreach (var key in new[] { "UF", "Desc" })
                if (Get(d, key) is byte[] text) file.CheckedText(text);
            if (Get(d, "FS") is "URL")
            {
                var url = Get(d, "F") as byte[];
                if (url != null && (keyBudget -= url.Length) < 0)
                    throw new InvalidDataException("PDF file URL validation limit.");
                if (url == null || !IsFileUrl(url,modern))
                    Error("7.11.5", "url", "Expected an absolute ASCII URL with valid percent escapes in F.");
            }
            if (modern && Get(d, "Thumb") is { } thumb && thumb is not Dict { Stream: not null })
                Error(Spec, "thumbnail", "Thumb must reference a thumbnail stream.");
            if (Get(d, "V") is not (null or bool) || Get(d, "FS") is not (null or string))
                Error(Spec, "attributes", "Expected a boolean V and a name for FS.");
            if (Get(d, "ID") is { } ids && (ids is not object?[] { Length: 2 } pair ||
                file.Resolve(pair[0]) is not byte[] || file.Resolve(pair[1]) is not byte[]))
                Error(Spec, "id", "File specification ID must contain two byte strings.");
            Relationship(d);
            if (Map(d, "CI", Spec) is { } item)
            {
                if (d.Get("CI") is not Reference)
                    Error(Spec, "indirectItem", "CI in a file specification must be an indirect reference.");
                Item(item,d);
            }

            var ef = Map(d, "EF", Spec);
            var rf = Map(d, "RF", Spec);
            if (modern && (d.Get("EP") != null || Get(d, "AFRelationship") is "EncryptedPayload"))
            {
                if (Get(d, "EP") != null && Get(d, "Type") is not "Filespec")
                    Error(Spec, "specType", "EP requires Type Filespec.");
                payloads.Add(d);
                var ep = Map(d, "EP", Wrapper);
                if (ep != null) Type(ep, "EncryptedPayload", Wrapper);
                if (ep == null || Get(ep, "Subtype") is not string { Length: > 0 } ||
                    Get(ep, "Version") is not (null or string))
                    Error(Wrapper, "payload", "Expected an encrypted payload dictionary with a Subtype name and optional Version name.");
                if (ef == null || Get(d, "AFRelationship") is not "EncryptedPayload" || !catalogFiles.Contains(d))
                    Error(Wrapper, "payloadAssociation", "The encrypted payload must be embedded and associated through the catalog AF array.");
            }
            if (ef == null && rf == null) { externalFiles++; return; }
            if (Get(d, "Type") is not "Filespec")
                Error(Spec, "specType", "EF and RF require Type Filespec.");
            if (d.Number == null)
                Error(Spec, "indirectSpec", "A file specification with EF or RF must be indirect.");
            if (ef == null || ef.Count == 0)
                Error(Spec, "empty", "Expected an EF dictionary with an embedded stream.");
            if (ef != null)
                foreach (var (key, target) in ef)
                {
                    Step();
                    if (key is not ("F" or "UF") && (modern || key is not ("Mac" or "Unix" or "DOS")) ||
                        Get(d, key) is not byte[])
                        Error(Spec, "key", "EF keys must correspond to file names in the file specification.");
                    if (target is not Reference || file.Dictionary(target) is not { Stream: not null } embedded)
                        Error(Spec, "streamReference", "Expected an indirect reference to an embedded file stream.");
                    else { linked.Add(embedded); Stream(embedded); }
                }

            if (rf == null) return;
            foreach (var (key, raw) in rf)
            {
                Step();
                if (ef?.Get(key) == null)
                    Error(Related, "primary", "Related files require a corresponding entry in EF.");
                var primary=file.Dictionary(ef?.Get(key));
                var required=primary?.Stream==null ? null : file.security?.FileFilter(primary);
                if (file.Resolve(raw) is not object?[] pairs || (pairs.Length & 1) != 0)
                {
                    Error(Related, "pairs", "Expected an array of related file name and stream pairs.");
                    continue;
                }
                for (int i = 0; i < pairs.Length; i += 2)
                {
                    Step();
                    if (file.Resolve(pairs[i]) is not byte[] || pairs[i + 1] is not Reference ||
                        file.Dictionary(pairs[i + 1]) is not { Stream: not null } target)
                        Error(Related, "entry", "Expected a file name string and a reference to an embedded file stream.");
                    else
                    {
                        relatedEntries++;
                        if (required!=null && required!=file.security!.FileFilter(target))
                            Error(modern ? "7.6.6" : "7.6.5","relatedCryptFilter",
                                "A related file must use the same crypt filter as its primary file.");
                        if (ef?.Get(key)!=null) linked.Add(target);
                        Stream(target);
                    }
                }
            }
        }

        void Stream(Dict d)
        {
            if (!checkedStreams.Add(d)) return;
            int? saved = report.ObjectNumber;
            report.ObjectNumber = d.Number ?? saved;
            try
            {
                Type(d, "EmbeddedFile", Embedded);
                if (d.Stream == null)
                {
                    Error(Embedded, "stream", "EmbeddedFile must be a stream.");
                    return;
                }
                bool local=file.DataAvailable(d) && d.OpenEmbedded==null;
                if (local) available++;
                else unavailable++;
                if (Get(d, "Subtype") is { } subtype && (subtype is not string mime || !EmbeddedType(mime,modern)))
                    Error(Embedded, "mediaType", "Invalid embedded file media type.");
                if (Map(d, "Params", Embedded) is not { } p) return;
                if (Map(p, "Mac", Embedded) is { } mac && !modern)
                {
                    foreach (string key in new[] { "Subtype", "Creator" })
                        if (Get(mac, key) is { } code && (!file.IsInteger(code) || MacCode(code) == null))
                            Error(Embedded, "macCode", $"Mac {key} must encode four ASCII bytes in an integer.");
                    if (Get(mac, "ResFork") is { } fork && fork is not Dict { Stream: not null })
                        Error(Embedded, "resourceFork", "ResFork must refer to a stream.");
                }
                var size = Get(p, "Size");
                var checksum = Get(p, "CheckSum");
                if (size != null && (!file.IsInteger(size) || size is < 0.0))
                    Error(Embedded, "size", "Embedded file Size must be a non-negative integer.");
                if (checksum is not (null or byte[] { Length: 16 }))
                    Error(Embedded, "checksum", "CheckSum requires a 16-byte string.");
                CheckDates(p);
                if (!file.DataAvailable(d) || size == null && checksum == null) return;
                token.ThrowIfCancellationRequested();
                var bytes = file.Decode(d);
                checkedBytes+=bytes.Length;
                if (size is double declared && declared >= 0 && file.IsInteger(size))
                {
                    checkedSizes++;
                    if (declared != bytes.LongLength)
                        Error(Embedded, "sizeMismatch", "Size differs from the decoded embedded file length.");
                }
                // Table 45 specifies MD5 only as an accidental-corruption check.
                if (checksum is byte[] { Length: 16 } digest)
                {
                    checkedDigests++;
                    if (!MD5.HashData(bytes).AsSpan().SequenceEqual(digest))
                        Error(Embedded, "checksumMismatch", "CheckSum differs from the digest of the decoded embedded file.");
                }
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
            finally { report.ObjectNumber = saved; }
        }

        void Portfolio(Dict d)
        {
            report.ObjectNumber = d.Number ?? file.Catalog.Number;
            Type(d, "Collection", Collection);
            if (Get(d, "D") is { } key)
            {
                defaultKey = key as byte[];
                if (defaultKey == null) Error(Collection, "default", "D must be a byte string.");
            }
            if (Get(d, "View") is not (null or "D" or "T" or "H" or "C"))
                Error(Collection, "view", "Invalid collection view.");
            if (Map(d, "Navigator", "12.3.5.3") is { } navigator)
            {
                if (d.Get("Navigator") is not Reference)
                    Error("12.3.5.3", "navigator", "Navigator requires an indirect reference.");
                Type(navigator, "Navigator", "12.3.5.3");
                var layout = Get(navigator, "Layout");
                object?[] choices = layout as object?[] ?? [layout];
                foreach (var choice in choices)
                {
                    Step();
                    if (file.Resolve(choice) is not string)
                        Error("12.3.5.3", "navigatorLayout", "Each navigator layout must be a name.");
                }
                if (!CollectionNames.Layout(file.Name(choices.LastOrDefault())))
                    Error("12.3.5.3", "navigatorFallback", "The last navigator layout must identify a standard layout.");
            }
            else if (Get(d, "View") is "C")
                Error(Collection, "navigator", "A custom collection view requires a Navigator dictionary.");
            if (Map(d, "Schema", Collection) is { } schema)
            {
                schemaPresent = true;
                Type(schema, "CollectionSchema", Collection);
                foreach (var (name, value) in schema)
                {
                    Step();
                    if (name == "Type") continue;
                    if (file.Dictionary(value) is not { Stream: null } field)
                    {
                        Error(Collection, "schema", "Collection schema entries must be field dictionaries.");
                        continue;
                    }
                    Type(field, "CollectionField", Collection);
                    var subtype = file.Name(field.Get("Subtype"));
                    fields[name] = subtype;
                    if (Get(field, "N") is byte[] label) file.CheckedText(label, owner: field.Number);
                    if (subtype is not ("S" or "D" or "N" or "F" or "Desc" or "ModDate" or "CreationDate" or "Size" or "CompressedSize"))
                        Error(Collection, "fieldType", "Unsupported collection field subtype.");
                    if (Get(field, "N") is not byte[] || Get(field, "V") is not (null or bool) ||
                        Get(field, "E") is not (null or bool) || Get(field, "O") is { } order &&
                        !file.IsInteger(order))
                        Error(Collection, "field", "Expected an N string, integer O and boolean V and E flags.");
                }
            }
            if (Map(d, "Sort", Collection) is { } sort)
            {
                Type(sort, "CollectionSort", Collection);
                var sortKey = Get(sort, "S");
                object?[] keys = sortKey as object?[] ?? [sortKey];
                if (keys.Length == 0) Error(Collection, "sortKeys", "Sort requires field names.");
                foreach (var entry in keys)
                {
                    Step();
                    if (file.Resolve(entry) is not string name || !fields.ContainsKey(name))
                        Error(Collection, "sortKeys", "Each sort key must identify a collection field.");
                }
                if (Get(sort, "A") is object?[] directions)
                {
                    if (sortKey is not object?[])
                        Error(Collection, "directions", "An array of directions requires an array of sort keys.");
                    foreach (var entry in directions)
                    {
                        Step();
                        if (file.Resolve(entry) is not bool)
                            Error(Collection, "directions", "Each sort direction must be a boolean.");
                    }
                }
                else if (Get(sort, "A") is not (null or bool))
                    Error(Collection, "directions", "Expected a boolean or array of booleans.");
            }
            if (Map(d, "Colors", Collection) is { } colors)
            {
                Type(colors, "CollectionColors", Collection);
                foreach (string name in new[] { "Background", "CardBackground", "CardBorder", "PrimaryText", "SecondaryText" })
                    if (Get(colors, name) is { } raw && (raw is not object?[] { Length: 3 } rgb ||
                        rgb.Any(v => file.Resolve(v) is not double c || c is < 0 or > 1)))
                        Error(Collection, "color", "Collection colors must be RGB triples in the unit interval.");
            }
            if (Map(d, "Split", Collection) is { } split)
            {
                Type(split, "CollectionSplit", Collection);
                if (Get(split, "Direction") is not (null or "H" or "V" or "N") ||
                    Get(split, "Position") is { } position && position is not (double and >= 0 and <= 100))
                    Error(Collection, "split", "Expected Direction H, V or N and Position in the interval 0 to 100.");
            }
            if (Get(d,"Folders") != null) Folders(d.Get("Folders"));
        }

        void CheckDates(Dict d)
        {
            foreach (string key in new[] { "CreationDate", "ModDate" })
                if (Get(d, key) is { } raw && !file.ValidDate(raw))
                    Error("7.9.4", "date", $"Expected a PDF date for {key}.");
        }

        // A CI dictionary may be shared. Validate its shape once, but check
        // stored file-derived values against each member's own source objects.
        void Item(Dict d, Dict owner, bool folder = false)
        {
            bool first = checkedItems.Add(d);
            if (first) Type(d, "CollectionItem", Items);
            Dict? stream = null;
            if (!folder && file.Dictionary(owner.Get("EF")) is { } ef)
            {
                foreach (string key in new[] { "UF", "F", "Unix", "DOS", "Mac" })
                    if (file.Dictionary(ef.Get(key)) is { Stream: not null } target) { stream = target; break; }
            }
            var parameters = file.Dictionary(stream?.Get("Params"));
            foreach (var (key, raw) in d)
            {
                Step();
                if (key == "Type" || file.Resolve(raw) is not { } cell) continue;
                string? fieldType = fields.GetValueOrDefault(key);
                if (first && fieldType == null)
                {
                    if (schemaPresent) Error(Items,"unknownField","Collection value has no corresponding field in the schema.");
                    else report.Add(Items,"attachment.noSchema","No schema is available for this collection value.","Warning");
                }
                if (cell is Dict { Stream: null } sub)
                {
                    if (first)
                    {
                        Type(sub, "CollectionSubitem", Items);
                        if (Get(sub,"P") is byte[] prefix) file.CheckedText(prefix);
                        else if (Get(sub,"P") != null) Error(Items,"prefix","Collection subitem P must be a text string.");
                    }
                    if (Get(sub,"D") is not { } value) continue;
                    cell = value;
                }
                if (first)
                {
                    if (fieldType is "S" or "F" or "Desc" && cell is byte[] text) file.CheckedText(text);
                    if (fieldType is "D" or "ModDate" or "CreationDate" && cell is byte[] date && !file.ValidDate(date))
                        Error("7.9.4", "date", "Invalid date in collection item.");
                }
                bool valid = fieldType switch
                {
                    "N" => cell is double,
                    "Size" or "CompressedSize" => file.IsInteger(cell) && cell is >= 0.0,
                    "S" or "D" or "F" or "Desc" or "CreationDate" or "ModDate" => cell is byte[],
                    _ => cell is double or byte[]
                };
                if (!valid)
                {
                    if (first) Error(Items, "item", "Collection value type does not match the field.");
                    continue;
                }
                if (fieldType is null or "S" or "N" or "D") continue;
                object? source = fieldType switch
                {
                    "F" => folder ? Get(owner,"Name") : Get(owner,"UF") ?? Get(owner,"F"),
                    "Desc" => Get(owner,"Desc"),
                    "CreationDate" or "ModDate" when folder => Get(owner,fieldType),
                    "CreationDate" or "ModDate" or "Size" when parameters != null => Get(parameters,fieldType),
                    "CompressedSize" when stream != null => Get(stream,"Length"),
                    _ => null
                };
                if (source == null)
                {
                    report.Add(Collection,"attachment.missingSource",
                        "The collection value has no source entry on the file or folder.","Warning");
                    continue;
                }
                comparedValues++;
                if (!Matches(source,cell,fieldType,folder || Get(owner,"UF") != null))
                    Error(Collection,"derivedValue","Collection value disagrees with its source entry for " + fieldType + ".");
            }
        }

        bool Matches(object source,object cell,string type,bool unicodeName)
        {
            if (source is double number) return cell is double value && number == value;
            if (source is not byte[] original || cell is not byte[] candidate) return false;
            if ((keyBudget -= (long)original.Length + candidate.Length) < 0)
                throw new InvalidDataException("Collection field comparison limit.");
            if (original.AsSpan().SequenceEqual(candidate)) return true;
            var expected = type == "F" && !unicodeName ? System.Text.Encoding.Latin1.GetString(original) : file.Text(original);
            var actual = file.Text(candidate);
            if (expected == actual) return true;
            return type is "CreationDate" or "ModDate" &&
                PdfMetadataDate.Parse(expected,pdfOnly:true) is { } date &&
                PdfMetadataDate.Parse(actual,pdfOnly:true)?.UtcTicks == date.UtcTicks;
        }

        void Sibling(int id, string name)
        {
            if (!CollectionNames.Valid(name))
                Error("12.3.5.2", "folderName", "Invalid portable file or folder name.");
            else if (!siblings.Add((id, CollectionNames.Fold(name))))
                Error("12.3.5.2", "folderCollision", "Sibling names must be distinct after Unicode case folding.");
        }

        void Folders(object? root)
        {
            var seen = new HashSet<Dict>();
            var pending = new Stack<(object? Raw, Dict? Parent)>();
            pending.Push((root, null));
            while (pending.TryPop(out var node))
            {
                Step();
                if (node.Raw is not Reference || file.Dictionary(node.Raw) is not { Stream: null } folder)
                {
                    Error(Collection, "folder", "Each collection folder must be an indirect dictionary.");
                    continue;
                }
                report.ObjectNumber = folder.Number;
                CheckDates(folder);
                if (!seen.Add(folder))
                {
                    Error(Collection, "folderCycle", "Repeated or cyclic collection folder.");
                    continue;
                }
                var folderId = Get(folder, "ID");
                Type(folder, "Folder", "12.3.5.2");
                if (folderId is not double id || !file.IntegerValue(folderId) || !folderIds.Add((int)id))
                    Error(Collection, "folderId", "Folder IDs must be unique non-negative integers.");
                else if (node.Parent == null) rootId ??= (int)id;
                if (Get(folder, "Name") is byte[] bytes)
                    Sibling(node.Parent == null ? -1 : (int)file.Num(node.Parent.Get("ID")), file.CheckedText(bytes));
                else Error(Collection, "folderName", "Each folder requires a name string.");
                if (Get(folder, "Desc") is byte[] desc) file.CheckedText(desc);
                else if (Get(folder, "Desc") != null) Error(Collection, "folderDescription", "Desc requires a text string.");
                if (Get(folder, "Thumb") is not (null or Dict { Stream: not null }))
                    Error(Collection, "folderThumb", "Folder Thumb must identify a thumbnail stream.");
                if (node.Parent == null && Get(folder, "Next") != null)
                    Error(Collection, "folderRoot", "A collection can have only one root folder.");
                if (node.Parent != null && Get(folder, "Free") != null)
                    Error(Collection, "folderFree", "Only the root folder can define the Free ranges.");
                if (node.Parent == null ? Get(folder,"Parent") != null :
                    folder.Get("Parent") is not Reference || file.Dictionary(folder.Get("Parent")) != node.Parent)
                    Error(Collection, "folderParent", "Incorrect collection folder parent.");
                if (Map(folder, "CI", Collection) is { } item) Item(item,folder,true);
                if (Get(folder,"Child") != null) pending.Push((folder.Get("Child"), folder));
                if (Get(folder,"Next") != null) pending.Push((folder.Get("Next"), node.Parent));
            }
            if (file.Dictionary(root) is { } top && !CollectionNames.FreeRanges(file, top, folderIds, out _))
            {
                report.ObjectNumber = top.Number;
                Error("12.3.5.2", "folderFree", "Free requires increasing pairs of unused folder IDs.");
            }
        }
    }
}
