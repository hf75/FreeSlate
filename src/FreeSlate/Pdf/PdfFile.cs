using System.Text;

namespace FreeSlate.Pdf;

/// <summary>ISO 32000, 7.5. Addresses are read newest first. Even a free entry hides an earlier definition.</summary>
sealed partial class PdfFile
{
    readonly byte[] data;
    internal ReadOnlyMemory<byte> Source => data;
    readonly record struct Address(int Offset, int Generation, int Container = 0, int NextFree = 0);
    readonly Dictionary<int, Address> index = [];
    readonly Dictionary<int, object?> cache = [];
    readonly HashSet<int> resolving = [];
    readonly Dictionary<int,Reference> aliases = [];
    int resolutionDepth;
    readonly HashSet<int> visited = [];
    readonly Dictionary<int, (byte[] Bytes, (int Id, int At)[] Entries)> packed = [];
    readonly Dict trailer = new();
    int lastTableTrailer = -1;
    public readonly HashSet<string> Warnings = [];
    public readonly Dict Catalog;
    public Dict? Info => Dictionary(trailer.Get("Info"));
    public string Version { get; }
    public const int Limit = 128 * 1024 * 1024;
    const long Budget = 512L * 1024 * 1024;
    long remaining = Budget;
    internal bool DecodeBudgetExceeded => remaining < 0;

    public void Charge(int bytes)
    {
        if (bytes < 0 || (remaining -= bytes) < 0) throw new InvalidDataException("PDF decode budget exceeded.");
    }

    readonly bool preview;
    readonly LinearizedInput? ranges;
    int FileLength => ranges?.Length ?? data.Length;
    public PdfFile(byte[] source, string? password, System.Security.Cryptography.X509Certificates.X509Certificate2? certificate,
        int? firstIndex = null, PdfDiagnostics? diagnostics = null, LinearizedInput? ranges = null, bool verifyPriorMacs = true,
        Dictionary<Reference,ExternalInput>? external = null, PdfPrivateSecurityHandler? handler=null, Security? authorized = null)
    {
        this.diagnostics = diagnostics;
        this.external = external;
        this.ranges = ranges;
        preview = firstIndex.HasValue;
        int last = preview ? 0 : source.AsSpan().LastIndexOf("startxref"u8);
        int header = FindHeader(source, last, out bool absolute);
        if (header > 0 && !absolute)
        {
            enclosing = source;
            data = source[header..];
            last -= header;
        }
        else
        {
            data = source;
            headerPosition = header;
        }
        Version = Encoding.ASCII.GetString(data, headerPosition + 5, 3);
        if (diagnostics != null)
        {
            diagnostics.Header = Version;
            diagnostics.HeaderByteOffset = header;
        }
        List<int>? containers = null;
        // A hybrid PDF 1.7 section can keep its indirect Prev integer in
        // a protected object stream. Authenticate only after its local
        // protection parameters are available. Do not retain credentials on
        // the document. Share the authorized handler with the ordinary reader.
        Security? bootstrap = null;
        Security? Protection()
        {
            if (bootstrap != null || authorized == null) return bootstrap ??= OpenProtection(password,certificate,handler);
            if (trailer.Get("Encrypt") is not { } settings) return null;
            // 7.6.2. Nothing in the encryption dictionary is encrypted. Read it before the other objects are taken for that.
            Load(settings,0);
            return bootstrap = authorized.For(this);
        }
        void Load(object? value,int depth)
        {
            if (depth > 16) throw new InvalidDataException("Invalid PDF encryption dictionary.");
            foreach (var item in Resolve(value) switch { object?[] items => items, Dict { Stream:null } dict => [..dict.Values], _ => [] }) Load(item,depth+1);
        }
        try
        {
            if (last < 0) throw new InvalidDataException("Missing startxref.");
            int offset = firstIndex ?? new Lexer(data, last + 9).Integer();
            if (Validating) CheckEnvelope(headerPosition, last, offset);
            ReadIndex(offset,protection:Protection);
            if (!preview) FinishRevisions(last);
            if (trailer.Get("Root") == null || trailer.Get("Root") is Reference root &&
                (!index.TryGetValue(root.Id, out var address) || address is { Offset: < 0, Generation: >= 0 }))
                throw new InvalidDataException("No catalog reference.");
        }
        // Exhausting an object, nesting or decode budget is not evidence
        // of a broken index. Scanning the file would lose revision identity.
        catch (InvalidDataException error) when (!preview && !PdfDiagnostics.IsProcessingLimit(error))
        {
            if (diagnostics != null)
            {
                diagnostics.Recovered = true;
                diagnostics.Add("7.5", "RecoveredIndex", error.Message);
                diagnostics.Add("7.5", "RecoveredRevision", "The original revision boundaries could not be verified.", "Limitation");
            }
            index.Clear();
            classicRows = null;
            cache.Clear();
            trailer.Clear();
            packed.Clear();
            sections.Clear();
            Revisions = [];
            bootstrap = null;
            containers = Recover();
        }
        security = Protection();
        if (containers != null) RecoverCompressed(containers);
        Catalog = Dictionary(trailer.Get("Root")) ?? throw new InvalidDataException("No PDF catalog.");
        VersionCompatibility = Compatibility(data.AsSpan(headerPosition + 5), Resolve(Catalog.Get("Version")));
        if (!VersionCompatibility.Supported)
            Warnings.Add("The declared PDF version is unsupported. Some content may be incomplete and incremental saving is disabled.");
        if (Name(Catalog.Get("Version")) is { Length: > 0 } requested && IsVersion(requested) &&
            string.CompareOrdinal(requested, Version) > 0) Version = requested;
        if (diagnostics != null)
        {
            diagnostics.SetEdition(Version);
            if (header > 0 && Version != "2.0")
                diagnostics.Add("7.5.2", "HeaderOffset", "A PDF 1.x file must start with its header.", offset: header);
            else if (absolute)
                diagnostics.Add("7.5.2", "HeaderOrigin", "PDF addresses must be relative to the header.", offset: header);
            CheckBinaryMarker(headerPosition);
            CheckTrailer();
            CheckEncryptionHistory();
            security?.CheckCryptFilters();
        }
        CheckMac(password, certificate, verifyPriorMacs);
        CheckExternalInputs();
    }

    bool LooksLikeIndex(int offset) => (uint)offset < data.Length && IndexStart(data.AsSpan(offset));

    // Table 15 specifies how to read an inconsistent file. Ignore numbers
    // strictly greater than Size. Equality already violates the required Size
    // calculation, but is outside that particular missing-object rule.
    int activeSize = int.MaxValue;
    int ReadableNumbers(Dict directory)
    {
        int limit = directory.Get("Size") is double n && n >= 1 && n <= int.MaxValue && n == Math.Truncate(n)
            ? (int)n : int.MaxValue;
        if (visited.Count == 1) activeSize = limit;
        return Math.Min(activeSize,limit);
    }

    void IgnoreExcess(int id)
    {
        // A missing entry still masks an earlier definition in the Prev chain.
        if (index.TryAdd(id,new Address(-1,-1)) && !excessReported)
        {
            excessReported = true;
            Violation("7.5.5","TrailerSize","An object number exceeds the declared Size and is treated as missing.");
        }
    }
    bool excessReported;

    int ReadIndex(int offset, bool supplemental = false, LocalPrevious? local = null, Func<Security?>? protection = null)
    {
        if (visited.Count > 128) throw new InvalidDataException("Revision limit.");
        if (!visited.Add(offset))
        {
            if (!supplemental)
            {
                cyclicHistory = true;
                Violation("7.5.6", "CyclicPrevious", "Circular reference in the cross-reference chain.");
            }
            return int.MaxValue;
        }
        if ((uint)offset >= FileLength) throw new InvalidDataException("Invalid xref address.");
        var lex = ObjectLexer(offset);
        int requiredEnd = offset + 1;
        Dict section;
        int? olderSection = null;
        if (lex.Take("xref"u8))
        {
            if (supplemental) throw lex.Error("Expected supplemental xref stream");
            if (Validating) CheckXrefLine(lex.Position);
            var entries = new List<(int Id, Address Address)>();
            var ids = Validating ? new HashSet<int>() : null;
            int subsections = 0;
            while (!lex.Take("trailer"u8))
            {
                subsections++;
                int start = lex.Position;
                int first = lex.Integer(), count = lex.Integer();
                if (Validating) CheckSubsection(start, lex.Position);
                int nextRow = Validating ? AfterSubsection(lex.Position) : 0;
                if (count > 2_000_000 - entries.Count || first > int.MaxValue - count) throw lex.Error("Xref size limit");
                for (int i = 0; i < count; i++)
                {
                    lex.Skip();
                    int row = lex.Position;
                    int at = lex.Integer(), gen = lex.Integer();
                    bool used = lex.Take("n"u8);
                    if (!used && !lex.Take("f"u8)) throw lex.Error("Bad xref flag");
                    if (ids != null)
                    {
                        CheckRow(row, nextRow, first + i, gen, used);
                        nextRow = row+20;
                        if (!ids.Add(first + i)) Violation("7.5.4", "DuplicateIndexEntry", "Duplicate object in a cross-reference section.");
                    }
                    entries.Add((first + i, used ? new Address(at, gen) : new Address(-1, gen, NextFree: at)));
                }
            }
            int trailerStart = lex.Position - 7;
            if (visited.Count == 1) lastTableTrailer = lex.Position;
            section = lex.Read() as Dict ?? throw lex.Error("Expected trailer");
            if (Validating)
            {
                CheckSection(section, false);
                if (!supplemental) NoteLinearIndex(offset, subsections, entries.Count == 0 ? -1 : entries[0].Id, entries.Count);
                // This span contains only the xref keyword, headers and rows.
                // A percent sign in a trailer string is outside the table.
                int begin = offset;
                int comment = data.AsSpan(begin, trailerStart - begin).IndexOf((byte)'%');
                if (comment >= 0) xrefComment ??= begin + comment;
                if (subsections == 0 || visited.Count == 1 && section.Get("Prev") == null &&
                    section.Get("XRefStm") == null && (subsections != 1 || entries.Count == 0 || entries[0].Id != 0))
                    Violation("7.5.4", "XrefSubsections", "Expected one subsection beginning at zero in an unmodified file, and at least one per update.");
            }
            foreach (var pair in section) trailer.TryAdd(pair.Key, pair.Value);
            int allowed = ReadableNumbers(section);
            LocalPrevious? prior = null;
            if (!preview && section.Get("Prev") is Reference reference)
            {
                if (visited.Count == 1) indirectPrevious = offset;
                prior = new(reference);
            }
            // A hybrid stream wins within the same revision. Its Prev must
            // never pull old entries ahead of this revision's classic table.
            if (section.Get("XRefStm") is double other)
            {
                if (Validating && visited.Count==1) classicRows = [];
                if (prior != null) prior.Ready = false;
                requiredEnd = Math.Max(requiredEnd, ReadIndex((int)other, supplemental:true,
                    local:IntegerValue(section.Get("XRefStm")) ? prior : null));
            }
            foreach (var entry in entries)
            {
                if (entry.Id > allowed) { IgnoreExcess(entry.Id); continue; }
                if (entry.Address.Offset >= FileLength) throw lex.Error("Invalid object offset");
                requiredEnd = Math.Max(requiredEnd, entry.Address.Offset + 1);
                index.TryAdd(entry.Id, entry.Address);
                classicRows?.TryAdd(entry.Id,entry.Address);
                if (Validating && sections.Count == 0 && section.Get("Prev") != null) revised.Add(entry.Id);
            }
            if (prior != null) olderSection = PreviousOffset(prior,entries,offset,allowed,section,protection);
        }
        else
        {
            section = Indirect(lex, null, readingIndex:true) as Dict ?? throw lex.Error("Missing xref stream");
            if (section.Get("Type") as string != "XRef") throw lex.Error("Not an xref stream");
            if (Validating) CheckSection(section, true);
            foreach (var pair in section) trailer.TryAdd(pair.Key, pair.Value);
            int allowed = ReadableNumbers(section);
            var widths = Numbers(section.Get("W"));
            var ranges = Numbers(section.Get("Index"));
            if (ranges.Length == 0) ranges = [0, Num(section.Get("Size"))];
            if (ranges.Length % 2 != 0 || ranges.Any(x => x < 0 || x > int.MaxValue || x != Math.Truncate(x)))
                throw lex.Error("Invalid xref ranges");
            if (widths.Length != 3 || widths.Any(w => w < 0 || w > int.MaxValue || w != Math.Truncate(w)) || widths.Sum() == 0)
                throw lex.Error("Invalid xref field sizes");
            var bytes = Decode(section);
            if (Validating)
            {
                CheckCrossStream(bytes.Length, widths, ranges);
                if (!supplemental) NoteLinearIndex(offset, ranges.Length / 2, (int)ranges[0], (int)ranges[1]);
            }
            int cursor = 0;
            int Field(int field, int fallback = 0)
            {
                int width = (int)widths[field];
                if (width == 0) return fallback;
                if (width > bytes.Length-cursor) throw lex.Error("Short xref stream");
                var encoded = bytes.AsSpan(cursor,width);
                cursor += width;
                // Field widths are independent of the host integer type.
                // Discard only proven leading zeros, never high-order bits.
                if (width > 4)
                {
                    if (encoded[..^4].IndexOfAnyExcept((byte)0)>=0) return -1;
                    encoded = encoded[^4..];
                }
                uint value = 0;
                foreach (byte octet in encoded) value = value * 256 + octet;
                return value > int.MaxValue ? -1 : (int)value;
            }
            static Address Row(int type, int a, int b) => type switch
            {
                0 => new Address(-1, b, NextFree:a),
                1 => new Address(a, b),
                2 => new Address(b, 0, a),
                _ => new Address(-1, -1)
            };
            for (int r = 0; r + 1 < ranges.Length; r += 2)
            {
                if (ranges[r + 1] > 2_000_000 - index.Count || ranges[r] + ranges[r + 1] > int.MaxValue)
                    throw lex.Error("Xref size limit");
                for (int j = 0; j < ranges[r + 1]; j++)
                {
                    int type = Field(0, 1), a = Field(1), b = Field(2);
                    int id = (int)ranges[r] + j;
                    if (id > allowed) { IgnoreExcess(id); continue; }
                    if (Validating)
                    {
                        if (type == 2 && widths[2] == 0)
                            Violation("7.5.8.3", "CrossReferenceMemberIndex", "A compressed entry needs an explicit object-stream index.");
                        if (type is not (0 or 1 or 2))
                            Violation("7.5.8.3", "CrossReferenceType", "Unknown cross-reference entry type. Read as null.");
                        if (type is 0 or 1 && (uint)b > 65535)
                            Violation("7.5.8.3", "XrefGeneration", "Invalid generation in a cross-reference stream.");
                        if (type == 0 && a < 0)
                            Violation("7.5.8.3", "FreeListTarget", "Free-list pointer exceeds the object number range.");
                    }
                    if (type is 1 or 2 && (a < 0 || b < 0 || (type == 1 ? a >= FileLength : a == 0)))
                        throw lex.Error("Invalid xref entry");
                    if (type == 1) requiredEnd = Math.Max(requiredEnd, a + 1);
                    if (Validating && sections.Count == 0 && (supplemental || section.Get("Prev") != null))
                    {
                        revised.Add(id);
                        if (supplemental) supplementalIds.Add(id);
                    }
                    index.TryAdd(id, Row(type,a,b));
                }
            }
            // Read only the two potential bootstrap rows from these exact
            // bytes. The merged index can already contain newer definitions.
            if (local != null && LocalDirectory(section)) local.Supplement(ranges,allowed,row =>
            {
                cursor = checked((int)(row*widths.Sum()));
                int type = Field(0,1);
                if (type == 2 && widths[2] == 0) return new Address(-1,-1);
                return Row(type,Field(1),Field(2));
            });
        }
        if (index.Count > 2_000_000) throw lex.Error("Xref size limit");
        if (!supplemental && !preview)
        {
            if (Validating) CheckRevision(section, offset);
            if (sections.Count == 0) latestAuthCode = section.Get("AuthCode");
            RecordSection(section, offset, lex, requiredEnd);
        }
        if (Validating)
        {
            int end = supplemental ? lex.Position : Math.Max(lex.Position, sections[^1].End);
            NoteIndexRange(offset, end, section);
        }
        if (preview && !supplemental && ranges?.Update is { } update)
            MergeLinearSection(update,section,offset,lex);
        if (!preview && !supplemental)
        {
            if (section.Get("Prev") is double prev) ReadIndex((int)prev,protection:protection);
            else if (olderSection is int at) ReadIndex(at,protection:protection);
        }
        return Math.Max(requiredEnd, lex.Position);
    }

    // Recovery only. Never use a token search to pick the current revision of a healthy file.
    internal bool RebuiltIndex { get; private set; }
    List<int> Recover()
    {
        RebuiltIndex=true;
        Warnings.Add("Rebuilt damaged cross-reference index");
        var containers = new List<int>();
        Reference? catalog = null;
        bool protectedInput = false, authenticated = false;
        // A broken dictionary can fail after a security key but before its
        // value. Observe parsed trailer keys, never text in arbitrary streams.
        void TrailerKey(string name)
        {
            protectedInput |= name == "Encrypt";
            authenticated |= name == "AuthCode";
        }
        var lex = new Lexer(data);
        int failed = 0;
        while (lex.Position < data.Length)
        {
            lex.Skip();
            int start = lex.Position;
            try
            {
                if (lex.Take("trailer"u8))
                {
                    lex.OuterDictionaryKey = TrailerKey;
                    try
                    {
                        if (lex.Read() is Dict trailerDict)
                            foreach (var pair in trailerDict) trailer[pair.Key] = pair.Value;
                    }
                    finally { lex.OuterDictionaryKey = null; }
                    continue;
                }
                if (lex.Peek is >= 48 and <= 57)
                {
                    int id = lex.Integer(), generation = lex.Integer();
                    if (lex.Take("obj"u8))
                    {
                        // Do not publish a torn final replacement over the last
                        // complete definition. Parse the entire object first.
                        var value = lex.Read();
                        if (value is Dict stream && lex.Take("stream"u8))
                            lex.Bytes(stream.Get("Length") is double n ? (int)n : -1, skip: true);
                        if (!lex.Take("endobj"u8) || id == 0 || generation > 65535) continue;
                        index[id] = new(start, generation);
                        if (index.Count > 2_000_000) throw lex.Error("Too many objects");
                        if (value is Dict dict)
                        {
                            if (dict.Get("Filter") is "Standard" && dict.Get("O") is byte[] && dict.Get("U") is byte[] ||
                                dict.Get("Filter") is "Adobe.PubSec" && dict.Get("SubFilter") is string)
                            {
                                protectedInput = true;
                                authenticated |= dict.ContainsKey("KDFSalt");
                            }
                            switch (dict.Get("Type") as string)
                            {
                                case "Catalog": catalog = new(id, generation); break;
                                case "XRef":
                                    authenticated |= dict.ContainsKey("AuthCode");
                                    foreach (var key in new[] { "Root", "Info", "Encrypt", "ID" })
                                        if (dict.TryGetValue(key, out var item)) trailer[key] = item;
                                    break;
                                case "ObjStm" when generation == 0: containers.Add(id); break;
                            }
                        }
                        continue;
                    }
                }
            }
            catch (InvalidDataException)
            {
                // An unterminated stream has no safe resynchronization point.
                if (lex.Position >= data.Length) break;
                if (++failed > 1024 || index.Count > 2_000_000) throw;
            }
            int next = data.AsSpan(start).IndexOfAny((byte)10, (byte)13);
            if (next < 0) break;
            lex.Position = start + next + 1;
        }
        if (authenticated)
        {
            Violation("7.5.5", "DocumentMac", "Recovered data cannot establish PDF MAC coverage.");
            throw new InvalidDataException("Cannot verify a recovered PDF MAC revision.");
        }
        if (protectedInput && trailer.Get("Encrypt") == null)
        {
            Violation("7.6", "RecoveredEncryption", "Recovery lost the encryption dictionary reference.");
            throw new InvalidDataException("Cannot open a protected file with missing encryption parameters.");
        }
        recoveryCatalog = catalog;
        return containers;
    }

    Reference? recoveryCatalog;

    // Decode only after the security handler has been initialized. A later
    // uncompressed replacement takes precedence over an object in a stream.
    void RecoverCompressed(List<int> containers)
    {
        int count = 0;
        var candidates = new List<Reference>();
        foreach (int id in containers.Distinct().OrderBy(i => index[i].Offset))
        {
            if (index[id].Generation != 0 || index[id].Container != 0) continue;
            (int Id, int At)[] entries;
            try { entries = ReadBlock(id).Entries; }
            catch (Exception ex) when (ex is InvalidDataException or NotSupportedException) { continue; }
            for (int i = 0; i < entries.Length; i++)
            {
                if (++count > 2_000_000) throw new InvalidDataException("Object stream recovery limit.");
                int key = entries[i].Id;
                if (key == 0 || key == id || packed.ContainsKey(key)) continue;
                if (index.TryGetValue(key, out var old) && old.Container == 0 && old.Offset > index[id].Offset) continue;
                cache.Remove(key);
                aliases.Remove(key);
                index[key] = new(i, 0, id);
                candidates.Add(new(key, 0));
            }
        }
        if (trailer.Get("Root") is Reference root && index.TryGetValue(root.Id, out var addr) &&
            addr.Generation == root.Generation) return;
        if (recoveryCatalog is { } direct) trailer["Root"] = direct;
        for (int i = candidates.Count - 1; i >= 0; i--)
        {
            try
            {
                if (recoveryCatalog is { } last && index[candidates[i].Id].Container is > 0 and var container &&
                    index[container].Offset < index[last.Id].Offset) break;
                if (Dictionary(candidates[i])?.Get("Type") as string != "Catalog") continue;
                trailer["Root"] = candidates[i];
                break;
            }
            catch (InvalidDataException) { }
        }
    }

    (byte[] Bytes, (int Id, int At)[] Entries) ReadBlock(int container)
    {
        if (packed.TryGetValue(container, out var block)) return block;
        var stream = Dictionary(new Reference(container, 0)) ?? throw new InvalidDataException("Missing object stream.");
        if (Validating && (stream.Stream == null || Name(stream.Get("Type")) != "ObjStm"))
            Violation("7.5.7", "ObjectStreamType", "A compressed object must be stored in a stream of type ObjStm.");
        var bytes = Decode(stream);
        var header = Lex(bytes);
        int n = (int)Num(stream.Get("N")), first = (int)Num(stream.Get("First"));
        if (n is < 0 or > 1_000_000 || n > bytes.Length || (uint)first > bytes.Length)
            throw header.Error("Bad object stream");
        var entries = new (int, int)[n];
        var objectIds = Validating ? new HashSet<int>() : null;
        for (int i = 0; i < n; i++)
        {
            int id = header.Identifier(), offset = header.Integer();
            if (objectIds != null && (id == container || !objectIds.Add(id)))
                Violation("7.5.7", "ObjectStreamNumber", "Duplicate or self-referential object number in object stream header.");
            if (Validating && (id == 0 || (i == 0 ? offset != 0 : first + (long)offset <= entries[i - 1].Item2)))
                Violation("7.5.7", "ObjectStreamOffset", "Invalid object number or offset in object stream header.");
            if (offset >= bytes.Length - first || header.Position > first) throw header.Error("Bad object stream offset");
            if (Validating && (Lexer.Space(bytes[first+offset]) || bytes[first+offset]=='%'))
                Violation("7.5.7", "ObjectStreamOffset", "A member offset points to padding instead of its object.");
            entries[i] = (id, first + offset);
        }
        if (Validating)
        {
            int afterPairs = header.Position;
            header.Skip();
            if (n>0 && afterPairs==first) unseparatedMembers.Add(container);
            if (header.Position != first || n == 0 && first != bytes.Length)
                Violation("7.5.7", "ObjectStreamHeader", "Expected a separated header ending at First.");
        }
        return packed[container] = (bytes, entries);
    }

    object? PackedValue((byte[] Bytes, (int Id, int At)[] Entries) block, int slot)
    {
        int begin = block.Entries[slot].At;
        int end = slot + 1 == block.Entries.Length ? block.Bytes.Length : block.Entries[slot + 1].At;
        if (begin < 0 || end <= begin || end > block.Bytes.Length)
            throw new InvalidDataException("Invalid compressed object interval.");
        var lex = Lex(block.Bytes, begin);
        lex.End = end;
        object? value;
        try { value = lex.Read(); }
        catch (InvalidDataException ex) when (lex.Position >= end && !ex.Message.Contains("limit", StringComparison.OrdinalIgnoreCase))
        {
            Violation("7.5.7", "CompressedBoundary", "A compressed object extends beyond its interval.");
            throw;
        }
        if (Validating)
        {
            if (value is Reference or Keyword)
                Violation("7.5.7", "CompressedValue", "Expected one direct object within the object stream.");
            lex.Skip();
            if (lex.Position != end)
                Violation("7.5.7", "CompressedBoundary", "Unexpected trailing data in a compressed object.");
        }
        return value;
    }

    readonly Security? security;
    public int? Permissions => security?.Permissions;
    internal bool UsesEncryption(Dict dictionary) => security != null &&
        Dictionary(trailer.Get("Encrypt")) is { Stream:null } current && SameDeclaration(current,dictionary);

    object? Indirect(Lexer lex, Reference? expected, bool readingIndex = false)
    {
        int offset = lex.Position;
        var reference = new Reference(lex.Identifier(), lex.Identifier());
        if (Validating) CheckObjectHeader(offset, reference);
        if (expected != null && expected != reference || !lex.Take("obj"u8)) throw lex.Error("Wrong indirect object");
        var value = lex.Read();
        if (value is Dict dict && lex.Take("stream"u8))
        {
            int begin = lex.Position;
            // In PDF 1.7 an xref stream may store Length indirectly.
            // At bootstrap its index is unavailable. Defer checking this
            // value until the ordinary indexed read of the stream, and do
            // not look it up in an unrelated, more recent revision.
            if (lex.IsFdf && !IntegerValue(dict.Get("Length")))
                throw lex.Error("FDF streams require a direct nonnegative integer Length");
            bool deferredLength = readingIndex && dict.Get("Length") is Reference;
            var rawLength = deferredLength ? null : Resolve(dict.Get("Length"));
            if (Validating && !deferredLength && !IntegerValue(rawLength))
                Violation("7.3.8.2", "StreamLengthType", "Length must resolve to a non-negative integer object.");
            if (Validating && !readingIndex && Resolve(dict.Get("DL")) is { } hint && !IntegerValue(hint))
                Violation("7.3.8.2", "StreamDecodedLength", "The optional decoded length hint must be a non-negative integer.");
            var length = rawLength is double n ? n : -1;
            dict.Stream = lex.Bytes((int)length);
            if (lex.IsFdf)
            {
                // A repaired PDF stream may still be useful for display. A
                // form import must only consume the declared byte interval.
                int start = begin;
                if (start < data.Length && data[start] == 13) start++;
                if (start >= data.Length || data[start] != 10 || dict.Stream.Length != length)
                    throw lex.Error("FDF stream boundary or Length mismatch");
                int stop = start + 1 + dict.Stream.Length;
                if (stop < data.Length && data[stop] == 13) stop++;
                if (stop < data.Length && data[stop] == 10) stop++;
                if (stop != lex.Position-9) throw lex.Error("Unexpected data after FDF stream");
            }
            if (Validating && !deferredLength) CheckStream(begin, lex.Position, length, dict.Stream);
            Charge(dict.Stream.Length);
        }
        if (Validating)
        {
            if (value is Keyword) Violation("7.3.10", "ObjectValue", "Expected an object value after obj.");
            int after = lex.Position;
            if (!lex.Take("endobj"u8)) Violation("7.3.10", "MissingEndObject", "Indirect object is missing endobj.");
            else
            {
                if (value is Dict { Stream: not null } && data.AsSpan(after, lex.Position - after - 6).Contains((byte)'%'))
                    Violation("7.3.8.1", "AfterStream", "Only white space may separate endstream from endobj.");
                if (lex.Position > 6 && data[lex.Position - 7] is not (10 or 13))
                    diagnostics!.RecoveryAdvice("EndObjectLine", "The endobj keyword does not start a line.", lex.Position - 6);
            }
            NoteObjectRange(offset, lex.Position, reference);
        }
        return security == null || PriorProtection(reference,value) ? value : security.Decrypt(value, reference);
    }

    // 7.3.10 permits a loose object whose entire body is another reference.
    // Resolve linear chains iteratively. The depth limit applies to actual
    // recursion, e.g. a stream whose Length needs another object to be read.
    public object? Resolve(object? value)
    {
        if (value is not Reference r) return value;
        if (resolutionDepth >= 64) throw new InvalidDataException("Object resolution depth limit.");
        int? previous = diagnostics?.ObjectNumber;
        int? active = null;
        List<int>? chain = null;
        object? found;
        resolutionDepth++;
        try
        {
            while (true)
            {
                if (mainRows != 0) ResolvePreviewRow(r.Id);
                if (!index.TryGetValue(r.Id,out var a) || a.Offset < 0 || a.Generation != r.Generation)
                {
                    // A revised Annex G session has every row. A freed or
                    // absent reference there has ordinary PDF null semantics.
                    if (preview && !completeRevisedIndex && r.Id != 0)
                        throw new InvalidDataException("Object outside the first-page section.");
                    found = null;
                    break;
                }
                if (cache.TryGetValue(r.Id,out found)) break;
                if (!resolving.Add(r.Id))
                {
                    Violation("7.3.10","ReferenceCycle","An indirect chain returns to an unresolved object.");
                    throw new InvalidDataException("Circular object reference.");
                }
                active = r.Id;
                if (diagnostics != null)
                {
                    diagnostics.ObjectNumber = r.Id;
                    diagnostics.Cancellation.ThrowIfCancellationRequested();
                }
                if (a.Container == 0)
                {
                    if (a.Offset >= FileLength) throw new InvalidDataException("Invalid object offset.");
                    found = Indirect(ObjectLexer(a.Offset),r);
                }
                else
                {
                    var block = ReadBlock(a.Container);
                    if (a.Offset >= block.Entries.Length || block.Entries[a.Offset].Id != r.Id ||
                        block.Entries[a.Offset].At >= block.Bytes.Length) throw new InvalidDataException("Invalid compressed object.");
                    found = PackedValue(block,a.Offset);
                }
                if (found is Dict dict) dict.Number = r.Id;
                if (found is not Reference next)
                {
                    cache[r.Id] = found;
                    break;
                }
                if (chain?.Count >= 65536) throw new InvalidDataException("Indirect reference chain limit.");
                aliases[r.Id] = next;
                (chain ??= []).Add(r.Id);
                active = null;
                r = next;
            }
            if (chain != null)
                foreach (int id in chain) cache[id] = found;
            return found;
        }
        finally
        {
            resolutionDepth--;
            if (active is int id) resolving.Remove(id);
            if (chain != null)
                foreach (int owner in chain) resolving.Remove(owner);
            if (diagnostics != null) diagnostics.ObjectNumber = previous;
        }
    }

    // Traversals of the physical graph (linearization and slot reuse)
    // need the edge as stored, including an alias that resolves to null.
    object? StoredValue(int id,object? resolved) => aliases.TryGetValue(id,out var target) ? target : resolved;

    public Dict? Dictionary(object? v) => Resolve(v) as Dict;
    public object?[] Array(object? v) => Resolve(v) as object?[] ?? [];
    public double[] Numbers(object? v) => Array(v).Select(x => Num(x)).ToArray();
    // 7.9.5. Either diagonal and either direction describe the same rectangle.
    // Resolve only the four coordinates. Preserve zero extent and the original array.
    public double[] Rectangle(object? value)
    {
        if (Array(value) is not [var a, var b, var c, var d] ||
            Resolve(a) is not double x1 || Resolve(b) is not double y1 ||
            Resolve(c) is not double x2 || Resolve(d) is not double y2) return [];
        return [Math.Min(x1, x2), Math.Min(y1, y2), Math.Max(x1, x2), Math.Max(y1, y2)];
    }

    public double Num(object? v, double fallback = 0) => Resolve(v) is double d ? d : fallback;
    public string Name(object? v, string fallback = "") => Resolve(v) as string ?? fallback;
    internal object? ActiveObject(int id)
    {
        if (id<=0 || !index.TryGetValue(id,out var entry) || entry.Offset<0)
            throw new ArgumentOutOfRangeException(nameof(id),"Expected a live object number.");
        return Resolve(new Reference(id,entry.Generation));
    }

    public string Text(object? v) => Resolve(v) switch
    {
        byte[] s => DecodeTextString(s),
        string name => name,
        _ => ""
    };
}
