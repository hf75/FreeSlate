using System.Buffers.Binary;
using System.Text;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    readonly HashSet<Dict> mappingsToCheck = [];
    internal void NoteFontMappings(Dict font) => mappingsToCheck.Remove(font);

    internal void CheckUnusedFontMappings(CancellationToken token)
    {
        foreach (var font in mappingsToCheck.ToArray())
        {
            token.ThrowIfCancellationRequested();
            diagnostics!.ObjectNumber = font.Number;
            try { using var check = new PdfFont(this, font, checkMapsOnly: true); }
            catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { diagnostics.Failure(ex); }
            finally { diagnostics.ObjectNumber = null; }
        }
    }

    sealed partial class FontChecks
    {
        readonly record struct Collection(string Registry, string Ordering);
        readonly Dictionary<Dict, Collection?> systems = [];
        readonly HashSet<(Dict Stream, int Count)> checkedGlyphMaps = [];
        readonly HashSet<Dict> checkedCMaps = [];
        int gidWork = 16_000_000;

        Collection? SystemInfo(Dict owner)
        {
            if (systems.TryGetValue(owner, out var saved)) return saved;
            if (Get(owner, "CIDSystemInfo") is Dict { Stream: null } info &&
                Get(info, "Registry") is byte[] registry && Get(info, "Ordering") is byte[] ordering &&
                registry.Length != 0 && ordering.Length != 0 && registry.All(b => b < 128) && ordering.All(b => b < 128) &&
                file.IntegerValue(Get(info, "Supplement")))
            {
                var collection = new Collection(Encoding.ASCII.GetString(registry),Encoding.ASCII.GetString(ordering));
                if (file.Version=="2.0") CheckIssuer(owner,collection);
                return systems[owner] = collection;
            }
            Error(owner, "9.7.3", "cidSystem", "A CID collection requires ASCII Registry and Ordering strings and a nonnegative integer Supplement.");
            return systems[owner] = null;
        }

        void CheckIssuer(Dict owner,Collection collection)
        {
            // Keep the published identifiers used verbatim in 9.7.5.2
            // and by identity and Unicode CMaps. Table 114 prescribes
            // a registered prefix for identifiers chosen by other issuers.
            var registry=collection.Registry;
            if (registry=="Adobe" && collection.Ordering is "Identity" or "UCS" or
                "CNS1" or "GB1" or "Japan1" or "Japan2" or "Korea1" or "KR") return;
            int split=registry.Length>4 && registry[4]=='_' ? 4 :
                registry.Length>5 && registry[5]=='_' ? 5 : 0;
            if (split==0)
                Error(owner,"9.7.3","cidIssuer","The registry of a new collection requires a four- or five-character developer prefix followed by an underscore.");
            else if (PdfDeveloperRegistry.Lookup(registry[..split])!="PublicListing")
                file.Diagnostics?.Advise("CidIssuer","The collection prefix cannot be verified in the public four-character listing.",owner.Number,"9.7.3");
        }

        Dict? Embedded(Dict child)
        {
            if (Get(child,"FontDescriptor") is not Dict descriptor) return null;
            return (Get(descriptor,"FontFile2") ?? Get(descriptor,"FontFile3")) as Dict;
        }

        void Composite(Dict parent, Dict child)
        {
            var descendant = SystemInfo(child);
            bool embedded = Embedded(child) is { Stream: not null };
            object? encoding = Get(parent, "Encoding");
            string? cmapName = encoding is Dict mapEntry ? Get(mapEntry,"CMapName") as string : encoding as string;
            if (Get(child,"BaseFont") is string face && Get(parent,"BaseFont") is string compositeName &&
                (Get(child,"Subtype") is "CIDFontType0" ? cmapName != null && compositeName != face+"-"+cmapName :
                 compositeName != face))
                file.Diagnostics?.Advise("CompositeFontName","Prefer the descendant name, appending a hyphen and the CMap name for a Type 0 CIDFont.",parent.Number,"9.7.6.1");
            if (!embedded && encoding is "Identity-H" or "Identity-V")
                Error(parent, "9.7.5.2", "identityEmbedding", "An identity CMap requires an embedded CIDFont.");
            if (!embedded && Get(child,"Subtype") is "CIDFontType2" && encoding is Dict)
                Error(parent, "9.7.4.2", "externalCMap", "A non-embedded Type 2 CIDFont requires a predefined CMap.");
            var visited = new HashSet<Dict>();
            // Identity-H and Identity-V accept any character collection.
            // Supplement changes expand a collection without renaming it.
            while (encoding is Dict { Stream: not null } map)
            {
                Charge();
                if (!visited.Add(map))
                {
                    Error(map, "9.7.5.3", "cmapCycle", "Circular UseCMap reference.");
                    return;
                }
                if (visited.Count > 65536) throw new InvalidDataException("CMap inheritance limit.");
                if (checkedCMaps.Add(map))
                {
                    if (Get(map,"Type") is not "CMap" || Get(map,"CMapName") is not string { Length: > 0 })
                        Error(map,"9.7.5.3","cmapDictionary","An embedded CMap requires Type CMap and a CMapName.");
                    if (Get(map, "WMode") is { } mode && (!file.IsInteger(mode) || mode is not (0.0 or 1.0)))
                        Error(map,"9.7.5.3","cmapMode","WMode must be integer 0 or 1.");
                }
                if (SystemInfo(map) is { } owner && descendant is { } expected && owner != expected)
                    Error(map,"9.7.3","cidCollection","The CMap and CIDFont have different Registry or Ordering values.");
                encoding = Get(map, "UseCMap");
                if (encoding is not (null or string or Dict { Stream: not null }))
                    Error(map, "9.7.5.3", "cmapBase", "UseCMap requires a stream or a predefined CMap name.");
            }
            if (encoding is not string name || name is "Identity-H" or "Identity-V") return;
            if (PdfCMap.Find(name) is not { } known)
                Error(parent,"9.7.5.2","unknownCMap","The Encoding or UseCMap name does not identify a predefined CMap.");
            else if (descendant is { } pair && pair != new Collection("Adobe",known.Ordering))
                Error(parent,"9.7.3","cidCollection","The predefined CMap and descendant font have different character collections.");
        }

        void CheckCid(Dict font, bool type2)
        {
            SystemInfo(font);
            var mapping = Get(font, "CIDToGIDMap");
            if (!type2)
            {
                if (mapping != null)
                    Error(font,"9.7.4.2","cffGlyphMap","CIDToGIDMap is meaningful only on a Type 2 CIDFont.");
                return;
            }
            if (Embedded(font) is not { Stream: not null } program)
            {
                if (mapping != null && file.Version != "2.0")
                    Error(font,"9.7.4.2","externalGlyphMap","PDF 1.7 forbids a CIDToGIDMap for an external Type 2 CIDFont.");
                return;
            }
            int count = programs.GetValueOrDefault(program)?.Sfnt?.Advances.Length ?? 0;
            if (mapping == null)
            {
                // In 1.7 Table 117 supplies Identity as a default although
                // 9.7.4.2 requests an entry. Table 115 in 2.0 removes that
                // ambiguity. Both reader paths still recover with Identity.
                if (file.Version == "2.0")
                    Error(font,"9.7.4.2","missingGlyphMap","An embedded Type 2 CIDFont requires a CIDToGIDMap.");
                else file.ContentViolation("9.7.4.2","font.implicitGlyphMap",
                    "CIDToGIDMap defaults to Identity under Table 117. An explicit value avoids ambiguity.",font.Number,"Advice");
            }
            if (mapping is not Dict { Stream: not null } stream || !checkedGlyphMaps.Add((stream,count))) return;
            byte[] data = file.Decode(stream);
            if (data.Length is < 2 or > 131072 || (data.Length & 1) != 0)
                Error(stream,"9.7.4.2","glyphMapLength","Expected one pair of bytes per CID, up to 65,536 CIDs.");
            if (count == 0) return;
            int pairs = Math.Min(65536, data.Length/2);
            if ((gidWork -= pairs) < 0) throw new InvalidDataException("CIDToGIDMap validation limit.");
            for (int i = 0; i < pairs; i++)
            {
                int glyph = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(2*i));
                if (glyph < count) continue;
                Error(stream,"9.7.4.2","glyphIndex",$"CID {i} selects glyph {glyph} outside the embedded program.");
                break;
            }
        }
    }
}
