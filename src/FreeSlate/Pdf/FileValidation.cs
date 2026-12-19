namespace FreeSlate.Pdf;

// Validation runs on a private reader with the usual resource limits. A tolerant
// read never silently turns a repaired index into a positive validation result.
sealed partial class PdfFile
{
    readonly PdfDiagnostics? diagnostics;
    internal PdfDiagnostics? Diagnostics => diagnostics;
    internal bool Validating => diagnostics != null;
    internal Lexer Lex(byte[] bytes, int start = 0) => new(bytes, start, diagnostics) { Owner=this };
    internal void Violation(string clause, string code, string message) => diagnostics?.Add(clause, code, message);
    internal void Advise(string code, string message, int? number = null) => diagnostics?.Advise(code, message, number);
    internal static bool IsVersion(string version) => version is "1.0" or "1.1" or "1.2" or "1.3" or "1.4" or "1.5" or "1.6" or "1.7" or "2.0";
    internal bool IsInteger(object? value) => value is double d && double.IsFinite(d) &&
        d == Math.Truncate(d) && !IsIntegralReal(value);
    internal bool IntegerValue(object? value, int min = 0) =>
        value is double d && d >= min && d <= int.MaxValue && IsInteger(value);

    void CheckEnvelope(int header, int last, int offset)
    {
        if (!IsVersion(Version) || header + 8 == data.Length || data[header + 8] is not (10 or 13))
            diagnostics!.Add("7.5.2", "HeaderVersion", "Expected a supported version and an end-of-line after %PDF-x.y.", offset: header);

        int end = data.Length;
        if (end > 0 && data[end - 1] == 10) end--;
        if (end > 0 && data[end - 1] == 13) end--;
        if (end < 6 || !data.AsSpan(0, end).EndsWith("%%EOF"u8) || data[end - 6] is not (10 or 13))
            Violation("7.5.5", "EndOfFile", "The last line must be the PDF end-of-file marker.");
        else
        {
            int i = last + 9;
            bool LineEnd()
            {
                if (i >= end || data[i] is not (10 or 13)) return false;
                if (data[i++] == 13 && i < end && data[i] == 10) i++;
                return true;
            }
            bool valid = last > 0 && data[last - 1] is 10 or 13 && LineEnd();
            while (i < end && data[i] is >= 48 and <= 57) i++;
            if (!valid || !LineEnd() || i != end - 5)
                diagnostics!.Add("7.5.5", "StartXrefLines", "Expected startxref, its offset and %%EOF on consecutive lines.", offset: last);
        }
        if (!LooksLikeIndex(offset))
            diagnostics!.Add("7.5.5", "StartXrefOffset", "startxref does not point to the beginning of a cross-reference section.", offset: last);
    }

    // The catalog can raise the effective edition. ISO 32000-1 allows
    // four binary bytes anywhere in the comment. The corrected 2.0
    // wording requires them at its start.
    void CheckBinaryMarker(int header)
    {
        int p = header + 8;
        if (p < data.Length && data[p] == 13) p++;
        if (p < data.Length && data[p] == 10) p++;
        if (p < data.Length && data[p] == '%')
        {
            int count = 0;
            for (int i = p + 1; i < data.Length && data[i] is not (10 or 13); i++)
            {
                if (data[i] >= 128)
                {
                    if (++count == 4) return;
                }
                else if (Version == "2.0") break;
            }
        }
        if (data.AsSpan(header).IndexOfAnyInRange((byte)128, byte.MaxValue) >= 0)
            diagnostics!.Add("7.5.2", "BinaryMarker", Version == "2.0"
                ? "The comment immediately after the header must start with four binary bytes."
                : "Expected a comment containing four binary bytes immediately after the header.", offset: p);
    }

    void CheckXrefLine(int end)
    {
        // A section starts on a line containing xref. Check the real token,
        // never a byte sequence in a content stream, string or comment.
        int at=end-4, i=at;
        while (i>0 && data[i-1] is 0 or 9 or 12 or 32) i--;
        if (i==0 || data[i-1] is not (10 or 13) || end>=data.Length || data[end] is not (10 or 13))
            diagnostics!.Add("7.5.4","XrefLine","Expected the xref keyword on its own line.",offset:at);
    }

    void CheckSubsection(int start, int end)
    {
        var line = data.AsSpan(start, end - start);
        int space = line.IndexOf((byte)' ');
        if (start == 0 || data[start-1] is not (10 or 13) ||
            space <= 0 || !Digits(line[..space]) || !Digits(line[(space + 1)..]) ||
            end == data.Length || data[end] is not (10 or 13))
            diagnostics!.Add("7.5.4", "XrefSubsection", "Expected two integers with one separating space and an EOL.", offset: start);
    }

    static bool Digits(ReadOnlySpan<byte> bytes) => !bytes.IsEmpty && bytes.IndexOfAnyExceptInRange((byte)48, (byte)57) < 0;

    int AfterSubsection(int afterCount)
    {
        // The header check already reports trailing horizontal space.
        // Anchor the first row at the real end of this header line.
        while (afterCount < data.Length && data[afterCount] is 0 or 9 or 12 or 32) afterCount++;
        if (afterCount < data.Length && data[afterCount] == 13) afterCount++;
        if (afterCount < data.Length && data[afterCount] == 10) afterCount++;
        return afterCount;
    }

    void CheckRow(int at, int expected, int id, int generation, bool used)
    {
        var bytes = data.AsSpan(at);
        if (at != expected || bytes.Length < 20 || !Digits(bytes[..10]) || bytes[10] != 32 || !Digits(bytes[11..16]) ||
            bytes[16] != 32 || bytes[17] is not (110 or 102) ||
            !(bytes[18] == 13 && bytes[19] == 10 || bytes[18] == 32 && bytes[19] is 10 or 13) ||
            bytes.Length > 20 && bytes[19] == 13 && bytes[20] == 10)
            diagnostics!.Add("7.5.4", "XrefRow", "An xref row must have fixed-width fields and be exactly 20 bytes, including EOL.", offset: at);
        if (generation > 65535 || id == 0 && (used || generation != 65535))
            diagnostics!.Add("7.5.4", "XrefGeneration", "Invalid generation or object zero entry.", offset: at);
    }

    int? xrefComment;
    bool xrefHasMetadata, omittedAddressWidth, indirectStreamField, externalIndex;
    readonly HashSet<int> unseparatedMembers = [];
    void CheckSection(Dict section, bool stream)
    {
        if (!IntegerValue(section.Get("Size"), 1))
            Violation("7.5.5", "TrailerSize", "The section requires a positive direct Size integer.");
        foreach (var key in new[] { "Prev", "XRefStm" })
            if (section.Get(key) is { } offset && !IntegerValue(offset) &&
                !(key == "Prev" && !stream && offset is Reference))
                Violation("7.5.5", "TrailerOffset", "Section offsets must be direct non-negative integers.");
        if (!stream) return;
        xrefHasMetadata |= section.Get("Metadata") != null || section.Get("AF") != null;
        if (section.Get("W") is not object?[] widths || widths.Length != 3 || !widths.All(w => IntegerValue(w)))
            Violation("7.5.8", "CrossReferenceWidths", "W must contain three non-negative integers.");
        if (section.Get("Index") is { } ranges && (ranges is not object?[] entries || entries.Length is 0 ||
            entries.Length % 2 != 0 || !entries.All(i => IntegerValue(i))))
            Violation("7.5.8", "CrossReferenceRanges", "Invalid cross-reference Index array.");
        if (section.Get("Filter") is "Crypt" || section.Get("Filter") is object?[] filters && filters.Contains("Crypt"))
            Violation("7.5.8", "EncryptedCrossReference", "A cross-reference stream must not be encrypted.");
        externalIndex |= section.Get("F") != null;
        static bool Indirect(object? value) => value switch
        {
            Reference => true,
            object?[] items => items.Any(Indirect),
            Dict dict => dict.Values.Any(Indirect),
            _ => false
        };
        foreach (var key in new[] { "Type", "W", "Index", "Size", "Prev" })
            if (Indirect(section.Get(key)))
                Violation("7.5.8", "IndirectCrossReference", $"Expected a direct value for {key} in a cross-reference stream.");
        foreach (var key in new[] { "Filter", "DecodeParms" })
            if (section.Get(key) is Reference)
                Violation("7.5.8", "IndirectCrossReference", $"Expected a direct value for {key} in a cross-reference stream.");
        // EC3 #246 extends this to all common stream entries, including
        // nested array and dictionary elements. A catalog may raise the
        // effective edition after the directories have been read.
        foreach (var key in new[] { "Length", "Filter", "DecodeParms", "DL", "FFilter", "FDecodeParms" })
            indirectStreamField |= Indirect(section.Get(key));
    }

    void CheckCrossStream(int length, double[] widths, double[] ranges)
    {
        omittedAddressWidth |= widths[1] == 0;
        double count = 0, end = 0;
        for (int i = 0; i < ranges.Length; i += 2)
        {
            if (ranges[i] < end) Violation("7.5.8", "CrossReferenceOrder", "Index ranges must be ordered and non-overlapping.");
            end = ranges[i] + ranges[i + 1];
            count += ranges[i + 1];
        }
        if (length != count * widths.Sum())
            Violation("7.5.8", "CrossReferenceLength", "Decoded length is inconsistent with W and Index.");
    }

    // A full rewrite can leave distinct identifiers and no Prev chain. Only
    // compare permanent identifiers actually available in successive trailers.
    byte[]? permanentId;
    void CheckRevision(Dict section, int offset)
    {
        if (section.Get("ID") is object?[] { Length: 2 } pair && pair[0] is byte[] original)
        {
            if (permanentId != null && !original.AsSpan().SequenceEqual(permanentId))
                diagnostics!.Add("14.4", "FileIdMismatch", "The permanent file identifier changed across revisions.", offset: offset);
            permanentId = original;
        }
    }

    // These are public, direct trailer values. A malformed identifier can
    // prevent legacy authentication itself, so diagnose the shape first.
    void CheckEncryptedIdentifiers()
    {
        // A compressed Encrypt dictionary or encrypted document catalog
        // could prevent authentication. Their public addresses are known
        // even when credentials are missing or invalid.
        if (trailer.Get("Encrypt") is Reference encryption && index.TryGetValue(encryption.Id, out var encryptionAddress) &&
            encryptionAddress.Generation==encryption.Generation && encryptionAddress.Container != 0)
            Violation("7.5.7","CompressedEncryption","An encryption dictionary cannot be compressed.");
        CheckEncryptedCatalog();
        if (trailer.Get("ID") is not { } raw)
            Violation("7.5.5", "MissingFileId", "PDF 2.0 and encrypted documents require file identifiers.");
        else if (raw is Reference || raw is object?[] items && items.Any(x => x is Reference))
            Violation("7.5.5", "IndirectFileId", "An encrypted document requires direct file identifiers.");
        else if (raw is not object?[] { Length:2 } pair || pair[0] is not byte[] || pair[1] is not byte[])
            Violation("7.5.5", "FileId", "ID must contain two byte strings.");
    }

    void CheckEncryptedCatalog()
    {
        if (Version == "2.0" && trailer.Get("Encrypt") != null && trailer.Get("Root") is Reference encryptedRoot &&
            index.TryGetValue(encryptedRoot.Id, out var address) && address.Generation==encryptedRoot.Generation && address.Container != 0)
            Violation("7.5.7", "CompressedCatalog", "An encrypted PDF 2.0 file cannot have its catalog in an object stream.");
    }

    void CheckTrailer()
    {
        if (indirectPrevious is int pos && Version == "2.0")
            diagnostics!.Add("7.5.5","TrailerOffset","PDF 2.0 requires a direct Prev offset.",offset:pos);
        if (indirectPrevious!=null && Version=="1.7")
            diagnostics!.Advise("IndirectPrevious","Some readers require the direct Prev integer of the worked examples instead of the indirect reference in Table 15.",clause:"7.5.5");
        // Apply the specific permission in PDF 2.0, 7.5.5 to second-class
        // names. E.1 still rules out private trailer additions. An earlier
        // save is checked against its own effective version.
        if (Revisions.Count > 0 && sectionDictionaries.TryGetValue(Revisions[^1].CrossReferenceOffset, out var latest))
            foreach (var (key,value) in latest)
            {
                string kind = PdfDeveloperRegistry.Classify(key,Version=="2.0");
                if (kind is not ("Second" or "Third") || Resolve(value) == null) continue;
                if (kind == "Second" && Version == "2.0")
                {
                    diagnostics!.Advise("DeveloperTrailerKey","PDF 2.0 clause 7.5.5 permits second-class names in the trailer. Check compatibility with readers applying the general rule in Annex E.",clause:"E.1");
                    continue;
                }
                diagnostics!.Add("E.1","DeveloperTrailerKey","This developer entry is not allowed in the trailer.",
                    offset: Revisions[^1].CrossReferenceOffset);
                break;
            }
        if (xrefComment is int where)
            diagnostics!.Add(Version == "2.0" ? "7.5.4" : "7.5.8.4", "XrefComment",
                "A cross-reference table cannot contain comments.", offset: where);
        if (Version == "2.0" && omittedAddressWidth)
            Violation("7.5.8.2", "CrossReferenceWidths", "PDF 2.0 requires a positive width for field two.");
        if (Version == "2.0" && indirectStreamField)
            Violation("7.5.8.2", "IndirectCrossReference", "PDF 2.0 requires direct common stream entries, including their contents.");
        if (Version == "2.0" && externalIndex)
            Violation("7.5.8.2", "ExternalCrossReference", "A PDF 2.0 cross-reference stream must be stored in this file.");
        if (Version == "2.0" && xrefHasMetadata)
            Violation("7.5.8.2", "CrossReferenceMetadata", "PDF 2.0 cross-reference streams cannot carry Metadata or associated files.");
        if (diagnostics!.Header != Version) CheckEncryptedCatalog();
        if (CurrentLinearization && Catalog.Number is int root &&
            index.TryGetValue(root, out var catalogAddress) && catalogAddress.Container != 0)
            Violation("7.5.7","CompressedCatalog","A linearized file must keep the catalog outside object streams.");
        if (trailer.Get("Root") is not Reference)
            Violation("7.5.5", "TrailerRoot", "Root must refer indirectly to the catalog.");
        // Check the union, after merging the supplemental and previous
        // sections. Gaps within a single incremental Index are permitted.
        long extent = index.Count > 0 ? (long)index.Keys.Max() + 1 : 0;
        if (extent > 0 && Num(trailer.Get("Size")) != extent)
            Violation("7.5.5", "TrailerSize", "Size must be one more than the highest object number.");
        if (!diagnostics!.Recovered && !cyclicHistory && extent > index.Count)
            Violation("7.5.4", "XrefGap", "Missing object numbers in the combined cross-reference table.");
        if (!index.TryGetValue(0, out var zero) || zero.Offset >= 0 || zero.Generation != 65535)
            Violation("7.5.4", "ObjectZero", "Missing or invalid free entry for object zero.");
        else CheckFreeList(zero);
        if (Version == "2.0" && trailer.Get("Encrypt") == null && trailer.Get("ID") == null)
            Violation("7.5.5", "MissingFileId", "PDF 2.0 and encrypted documents require file identifiers.");
        if (trailer.Get("ID") is { } ids)
        {
            var pair = Array(ids);
            if (pair.Length != 2 || Resolve(pair[0]) is not byte[] original || Resolve(pair[1]) is not byte[] current)
                Violation("7.5.5", "FileId", "ID must contain two byte strings.");
            else if (Version == "2.0")
            {
                if (original.Length < 16 || current.Length < 16)
                    Violation("7.5.5", "FileIdLength", "PDF 2.0 file identifiers must each have at least 16 bytes.");
            }
        }
        if (Name(Catalog.Get("Type")) != "Catalog")
            Violation("7.7.2", "CatalogType", "Expected a Catalog dictionary.");
        if (Resolve(Catalog.Get("Version")) is { } requested && !IsVersion(Name(requested)))
            Violation("7.7.2", "CatalogVersion", "Unrecognized catalog Version.");
        if (Catalog.Get("Pages") is not Reference)
            Violation("7.7.2", "CatalogPages", "Pages must be an indirect reference.");
    }

    // Walk the effective chain only, after applying hybrid precedence and
    // incremental replacements. Detached retired numbers need not be linked.
    void CheckFreeList(Address entry)
    {
        int remaining = index.Count;
        int linked = 0;
        while (entry.NextFree != 0)
        {
            diagnostics!.Cancellation.ThrowIfCancellationRequested();
            if (--remaining == 0)
            {
                Violation("7.5.4", "FreeListCycle", "Free-list links do not return to object zero.");
                return;
            }
            if (!index.TryGetValue(entry.NextFree, out entry) || entry.Offset >= 0 || entry.Generation < 0)
            {
                Violation("7.5.4", "FreeListTarget", "A free-list link must target another free entry or object zero.");
                return;
            }
            if (entry.Generation < 65535 || entry.NextFree != 0) linked++;
        }
        int required = index.Count(pair => pair.Key != 0 && pair.Value.Offset < 0 && pair.Value.Generation >= 0 &&
            (pair.Value.Generation < 65535 || pair.Value.NextFree != 0));
        if (linked < required)
            Violation("7.5.4", "FreeListDetached", "Only retired entries pointing to zero may be outside the free list.");
    }

    void CheckObjectHeader(int begin, Reference reference)
    {
        if (begin > 0 && data[begin - 1] is not (10 or 13))
            diagnostics!.RecoveryAdvice("ObjectLine", "An object identifier does not start a line.", begin);
        if (Lexer.Space(data[begin]) || data[begin]=='%' || reference.Id == 0 || reference.Generation > 65535)
            diagnostics!.Add("7.3.10", "ObjectNumber", "Invalid object number, generation or xref offset.", offset: begin);
    }

    void CheckStream(int begin, int end, double declared, ReadOnlySpan<byte> payload)
    {
        int actual = payload.Length;
        int start = begin;
        if (start < data.Length && data[start] == 13) start++;
        if (start >= data.Length || data[start] != 10)
            diagnostics!.Add("7.3.8", "StreamEol", "stream must be followed by LF or CRLF.", offset: begin);
        else start++;
        if (declared != actual || declared < 0)
            diagnostics!.Add("7.3.8", "StreamLength", "Length does not match the stored stream data.", offset: begin);
        else
        {
            int trailerStart = start + actual;
            if (trailerStart < end && data[trailerStart] == 13) trailerStart++;
            if (trailerStart < end && data[trailerStart] == 10) trailerStart++;
            if (trailerStart != end - 9)
                diagnostics!.Add("7.3.8", "StreamBoundary", "Unexpected data between stream bytes and endstream.", offset: begin);
            else
            {
                if (trailerStart > 0 && data[trailerStart - 1] is not (10 or 13))
                    diagnostics!.RecoveryAdvice("EndStreamLine", "The endstream keyword does not start a line.", trailerStart);
                // Only inspect stored bytes. Never scan decoded data for
                // syntax and never change the declared boundary on this basis.
                for (int i = 0; i < payload.Length;)
                {
                    int next = payload[i..].IndexOf("endstream"u8);
                    if (next < 0) break;
                    i += next;
                    if ((i == 0 || payload[i - 1] is 10 or 13) &&
                        (i + 9 == payload.Length || Lexer.Delimiter(payload[i + 9])))
                    {
                        diagnostics!.RecoveryAdvice("EndStreamInData",
                            "A line of stored stream data begins with the endstream keyword.", start + i);
                        break;
                    }
                    i += 9;
                }
            }
        }
    }

    internal void CheckIndexedObjects(CancellationToken token)
    {
        var report = diagnostics!;
        var checkedExtensions = new HashSet<Dict>();
        void CheckObjectStream(Dict stream)
        {
            if (Version == "2.0")
                foreach (var (name, value) in stream)
                    if (value is Reference reference && index.TryGetValue(reference.Id, out var address) &&
                        address.Generation == reference.Generation && address.Container != 0)
                        Violation("7.5.7", "CompressedStreamEntry", $"ObjStm /{name} refers to a compressed object.");
            // Extends is a singly linked graph. Inspect each edge at most once.
            if (checkedExtensions.Contains(stream) || stream.Get("Extends") == null) return;
            var path = new HashSet<Dict>();
            while (!checkedExtensions.Contains(stream))
            {
                token.ThrowIfCancellationRequested();
                if (!path.Add(stream))
                {
                    Violation("7.5.7", "CyclicObjectStreams", "The Extends graph of object streams contains a cycle.");
                    break;
                }
                if (stream.Get("Extends") is not { } target) break;
                if (target is not Reference || Dictionary(target) is not { Stream: not null } parent ||
                    Name(parent.Get("Type")) != "ObjStm")
                {
                    Violation("7.5.7", "ObjectStreamParent", "Extends must refer to another object stream.");
                    break;
                }
                stream = parent;
            }
            checkedExtensions.UnionWith(path);
        }
        foreach (var (id, location) in index)
        {
            if (location.Offset < 0) continue;
            token.ThrowIfCancellationRequested();
            report.ObjectNumber = id;
            report.Objects++;
            try
            {
                if (location.Container != 0 && (!index.TryGetValue(location.Container, out var parent) || parent.Container != 0))
                    Violation("7.5.7", "NestedObjectStream", "Invalid object stream container.");
                var obj = Resolve(new Reference(id, location.Generation));
                if (obj is Dict { OpenEmbedded: not null })
                    diagnostics!.Add("7.6", "CredentialsRequired", "Embedded file requires its own recipient certificate.", "Limitation");
                if (obj is not Dict d) continue;
                if (d.Stream != null)
                {
                    if (Resolve(d.Get("F")) is { } external)
                    {
                        if (external is not (byte[] or Dict { Stream:null }))
                            Violation("7.3.8.2","ExternalStreamType","The external stream requires a file specification.");
                        if (!DataAvailable(d))
                            report.Add("7.3.8", "ExternalStream", "External stream data was not opened.", "Limitation");
                    }
                    CheckFilters(d, "Filter", "DecodeParms");
                    CheckFilters(d, "FFilter", "FDecodeParms");
                    if (Name(d.Get("Type")) == "ObjStm")
                    {
                        if (location.Generation != 0)
                            Violation("7.5.7", "ObjectStreamGeneration", "An object stream requires generation zero.");
                        if (d.Get("Length") is Reference size && index.TryGetValue(size.Id, out var at) &&
                            at.Generation == size.Generation && at.Container != 0)
                            Violation("7.5.7", "CompressedStreamLength", "The Length of an object stream cannot be a compressed object.");
                        CheckObjectStream(d);
                        if (!IntegerValue(Resolve(d.Get("N"))) || !IntegerValue(Resolve(d.Get("First"))))
                            Violation("7.5.7", "ObjectStreamHeader", "Expected non-negative N and First values.");
                        var block = ReadBlock(id);
                        if (Version == "2.0" && unseparatedMembers.Contains(id))
                            Violation("7.5.7", "ObjectStreamHeader", "PDF 2.0 requires white space after the last header offset.");
                        for (int slot = 0; slot < block.Entries.Length; slot++)
                        {
                            token.ThrowIfCancellationRequested();
                            int member = block.Entries[slot].Id;
                            if (index.TryGetValue(member, out var current) && current.Container == id &&
                                current.Offset == slot) continue;
                            // The index can omit an entry or a later revision can
                            // supersede it. Its syntax is still part of this stream.
                            try { _ = PackedValue(block, slot); }
                            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { report.Failure(ex); }
                        }
                    }
                }
            }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex))
            {
                if (location.Container == 0) NoteUnreadObject(location.Offset);
                report.Failure(ex);
            }
            finally { report.ObjectNumber = null; }
        }
        CheckFileBody(token);
        CheckCatalogEntries(token);
    }

    // The stored page tree can differ from a dynamically generated XFA view.
    int storedPageCount;
    readonly record struct CheckedParent(Dict? Resources, object? Media, bool Crop, bool Rotate, int First);

    internal void CheckPageTree()
    {
        var report = diagnostics!;
        validatedPages.Clear();
        int page = 0;
        bool linearized = CurrentLinearization;
        void Invalid(object? node, Dict? d)
        {
            report.ObjectNumber = d?.Number;
            if (node is not Reference)
                Violation("7.7.3.2", "DirectPageNode", "A page tree node must be an indirect object.");
            if (Version == "2.0" && Resolve(node) == null)
                Violation("7.7.3.2", "NullPageKid", "A Kids array must not include a null object.");
            Violation("7.7.3.2", "InvalidPageNode", "Missing, duplicate or cyclic page tree node.");
            report.ObjectNumber = null;
        }
        CheckedParent Enter(object? node, Dict d, Dict? parent, object?[]? kids, CheckedParent inherited)
        {
            var (resources, media, haveCrop, haveRotate, _) = inherited;
            report.ObjectNumber = d.Number;
            if (node is not Reference) Violation("7.7.3.2", "DirectPageNode", "A page tree node must be an indirect object.");
            if (d.Stream != null) Violation("7.7.3", "PageStream", "Page tree dictionaries must not be stream objects.");
            bool branch = kids != null;
            if (!branch) report.Page = ++page;
            if (Name(d.Get("Type")) != (branch ? "Pages" : "Page") || parent == null && !branch)
                Violation("7.7.3", "PageType", "Unexpected Type in page tree.");
            if (parent == null ? Resolve(d.Get("Parent")) != null :
                d.Get("Parent") is not Reference || Dictionary(d.Get("Parent")) != parent)
                Violation("7.7.3", "PageParent", "Incorrect page tree parent.");
            if (linearized && !branch)
            {
                void Local(string key, bool inherited)
                {
                    if (inherited && Resolve(d.Get(key)) == null)
                        Violation("7.7.3.4","LinearizedInheritance",$"A linearized page must specify its own /{key}.");
                }
                Local("Resources", resources != null);
                Local("MediaBox", media != null);
                Local("CropBox", haveCrop);
                Local("Rotate", haveRotate);
            }
            CheckPageGeometry(d);
            if (Resolve(d.Get("Resources")) is { } res)
            {
                resources = res is Dict { Stream: null } dict ? dict : null;
                if (resources == null) Violation("7.7.3", "ResourceType", "Resources must be a dictionary.");
            }
            media = Resolve(d.Get("MediaBox")) ?? media;
            if (kids != null)
            {
                if (Resolve(d.Get("Kids")) is not object?[])
                    Violation("7.7.3.2", "PageKids", "Kids must be an array of indirect references.");
                else if (kids.Length == 0 && Version == "2.0")
                    Violation("7.7.3.2", "EmptyPageKids", "A PDF 2.0 page tree node requires at least one child.");
                haveCrop |= Resolve(d.Get("CropBox")) != null;
                haveRotate |= Resolve(d.Get("Rotate")) != null;
            }
            else
            {
                if (Version == "2.0" && resources != null && Resolve(d.Get("Resources")) == null)
                    report.Advise("InheritedPageResources","Prefer a local Resources entry on each PDF 2.0 page.",
                        d.Number,"7.8.3");
                validatedPages.Add((d,resources));
                livePages.TryAdd(d,page);
                if (resources == null) Violation("7.7.3.3", "MissingResources", "A page requires a local or inherited Resources dictionary.");
                if (media == null) Violation("7.7.3.3", "MissingMediaBox", "A page requires a local or inherited MediaBox.");
                else if (Version != "2.0" && Rectangle(media) is [var x, var y, var right, var top] &&
                    (right - x is < 3 or > 14400 || top - y is < 3 or > 14400))
                    Advise("PageExtent", "A MediaBox dimension is outside 3 to 14,400 default user space units.");
                if (linearized && d.Number is int number &&
                    index.TryGetValue(number,out var address) && address.Container != 0)
                    Violation("7.5.7","CompressedPage","A linearized file must keep pages outside object streams.");
                CheckPageEntries(d);
                CheckAnnotations(d);
            }
            report.Page = report.ObjectNumber = null;
            return new(resources, media, haveCrop, haveRotate, page);
        }
        void Leave(Dict d, CheckedParent state)
        {
            report.ObjectNumber = d.Number;
            int leaves = page - state.First;
            if (!IntegerValue(Resolve(d.Get("Count"))) || Num(d.Get("Count"), -1) != leaves || leaves == 0 && Version == "2.0")
                Violation("7.7.3.2", "PageCount", "Count must match the number of descendant pages.");
            report.ObjectNumber = null;
        }
        WalkPageTree(Catalog.Get("Pages"), default(CheckedParent), Enter, Leave, Invalid);
        storedPageCount = page;
    }

    void CheckAnnotations(Dict page)
    {
        if (Resolve(page.Get("Annots")) is not { } list) return;
        if (list is not object?[] annotations)
        {
            Violation("7.7.3.3", "AnnotationArray", "Annots must be an array.");
            return;
        }
        foreach (var item in annotations)
        {
            diagnostics!.Cancellation.ThrowIfCancellationRequested();
            if (item is not Reference)
                Violation("7.7.3.3", "DirectAnnotation", "Annots must contain indirect references to annotations.");
            if (Dictionary(item) is not { Stream: null } d)
            {
                Violation("12.5.2", "AnnotationDictionary", "Expected an annotation dictionary.");
                continue;
            }
            diagnostics!.ObjectNumber = d.Number ?? page.Number;
            if (Resolve(d.Get("Type")) is not (null or "Annot"))
                Violation("12.5.2", "AnnotationType", "Expected Annot as annotation Type.");
            string subtype = Name(d.Get("Subtype"));
            if (subtype.Length == 0) Violation("12.5.2", "AnnotationSubtype", "Annotation has no Subtype name.");
            if (d.Get("P") is { } owner && Resolve(owner) != null && (owner is not Reference || Dictionary(owner) != page))
                Violation("12.5.2", "AnnotationPage", "P must reference the page containing this annotation.");
            var rect = Array(d.Get("Rect"));
            if (rect.Length != 4 || rect.Any(v => Resolve(v) is not double))
                Violation("12.5.2", "AnnotationRectangle", "Expected a numeric Rect with four coordinates.");
            else if (Version == "2.0" && subtype is not ("Link" or "Popup" or "Projection") &&
                Resolve(d.Get("AP")) == null && (NumericText(Resolve(rect[0])!) != NumericText(Resolve(rect[2])!) ||
                    NumericText(Resolve(rect[1])!) != NumericText(Resolve(rect[3])!)))
                Violation("12.5.2", "MissingAppearance", "This PDF 2.0 annotation requires an AP dictionary.");
            if (Resolve(d.Get("AP")) is { } ap)
            {
                if (ap is not Dict { Stream: null } appearances || Dictionary(appearances.Get("N")) is not { } normal)
                    Violation("12.5.5", "NormalAppearance", "AP must supply a normal appearance.");
                else if (normal.Stream == null)
                {
                    if (Resolve(d.Get("AS")) is not string)
                        Violation("12.5.2", "AppearanceState", "Multiple appearance states require an AS name.");
                }
            }
            if (subtype == "Link" && Resolve(d.Get("A")) != null && Resolve(d.Get("Dest")) != null)
                Violation("12.5.6.5", "LinkTargets", "A link cannot specify both Dest and A.");
            diagnostics.ObjectNumber = page.Number;
        }
    }
}
