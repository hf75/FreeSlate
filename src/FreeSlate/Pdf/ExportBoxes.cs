using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using FreeSlate.Rendering;

namespace FreeSlate.Pdf;

// Retain the output geometry, without retaining every mark and image
// until Skia has finished the last page.
internal readonly record struct PdfExportPage(int Number, double Width, double Height, int? CanvasPage, object? Origin)
{
    internal static PdfExportPage From(PageScene scene)
    {
        var canvas = scene.Items is [VectorCanvas surface] ? surface : null;
        return new(scene.Number,scene.Width,scene.Height,canvas?.Page,canvas?.PdfOrigin);
    }
}

sealed partial class PdfFile
{
    internal object ExportIdentity { get; } = new();

    // Keep the dimensions in the traditional interoperable range (Annex C).
    // Page.UserUnit, introduced in PDF 1.6, scales both axes, including the artwork.
    internal static double ExportUnit(PdfExportPage page) =>
        Math.Max(1, Math.Ceiling(Math.Max(page.Width, page.Height) / 14400));

    // Only for the new, unsigned, single-revision stream just emitted by Skia. Read
    // real object addresses and dictionaries. Never search for tokens in image data.
    // A null version retains the archive backend's header, metadata and identifiers.
    internal static void WriteSkiaPages(byte[] bytes, IReadOnlyList<PdfExportPage> pages, Stream output, string? version,
        PdfDocument? navigation, byte[]? properties, CancellationToken token = default, Dict? print = null)
    {
        var file = new PdfFile(bytes, null, null);
        int last = bytes.AsSpan().LastIndexOf("startxref"u8);
        int xref = new Lexer(bytes, last + 9).Integer();
        int trailer = bytes.AsSpan(xref, last - xref).IndexOf("trailer"u8);
        if (trailer < 0 || !bytes.AsSpan(xref).StartsWith("xref"u8) || file.visited.Count != 1 ||
            file.trailer.Get("Root") is not Reference root || file.trailer.Get("Encrypt") != null ||
            !bytes.AsSpan().StartsWith("%PDF-"u8) || file.Warnings.Count != 0)
            throw new InvalidDataException("Unexpected PDF export cross-reference format.");
        trailer += xref;
        bool modern = version == "2.0";
        int count = (int)file.Num(file.trailer.Get("Size"));
        if (count is <= 1 or > 2_000_000) throw new InvalidDataException("Invalid export object count.");
        Reference? info = file.trailer.Get("Info") as Reference?;
        int metadata = version == null ? 0 : info?.Id ?? count++;
        if ((version != null) != (properties != null))
            throw new InvalidDataException("Missing or unexpected export properties.");
        var local = navigation == null ? null : new PdfDocument.ExportNavigation(navigation, count, modern, token);
        var boxes = new Dictionary<int, string>();
        int pageNumber = 0;
        (Reference? Id,int First) Enter(object? node, Dict page, Dict? parent, object?[]? kids,
            (Reference? Id,int First) inherited)
        {
            token.ThrowIfCancellationRequested();
            if (node is not Reference r || inherited.Id is { } id && !id.Equals(page.Get("Parent")))
                throw new InvalidDataException("Unexpected PDF export page tree.");
            if (kids != null)
            {
                if (page.Get("Kids") is not object?[])
                    throw new InvalidDataException("Unexpected PDF export page tree.");
                return (r,pageNumber);
            }
            if (pageNumber >= pages.Count || file.Numbers(page.Get("MediaBox")) is not [0, 0, _, var height])
                throw new InvalidDataException("Unexpected PDF export bounds.");
            var requested = pages[pageNumber++];
            double unit = version == null ? 1 : ExportUnit(requested);
            local?.AddPage(requested, r.Id, height, unit);
            // Keep the page's upper left corner, the device origin of the exported
            // scene. All paint operations, clipping and masks retain their coordinates.
            if (height <= 0 || !double.IsFinite(height) || height - requested.Height / unit >= height)
                throw new InvalidDataException("PDF export page dimensions are not representable.");
            static string Number(double n) => NumberText(n);
            boxes[r.Id] = $"[0 {Number(height - requested.Height / unit)} {Number(requested.Width / unit)} {Number(height)}]"
                + (unit == 1 ? "" : $"\n/UserUnit {Number(unit)}");
            return default;
        }
        void Leave(Dict page, (Reference? Id,int First) state)
        {
            if (pageNumber-state.First != file.Num(page.Get("Count")))
                throw new InvalidDataException("Export page count mismatch.");
        }
        file.WalkPageTree<(Reference?,int)>(file.Catalog.Get("Pages"),default,Enter,Leave);
        if (pageNumber != pages.Count) throw new InvalidDataException("Export page count mismatch.");
        if (local != null)
        {
            local.Build();
            count += local.Objects.Count;
        }

        var functions = new ExportFunctionPool(count,version != null);
        var offsets = new long[count];
        long written = 0;
        using var digest = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
        void Write(ReadOnlySpan<byte> part)
        {
            output.Write(part);
            written += part.Length;
            if (version != null) digest.AppendData(part);
        }
        void Ascii(FormattableString value) => Write(Encoding.ASCII.GetBytes(value.ToString(CultureInfo.InvariantCulture)));
        // Reuse the backend Info object number for the new dictionary
        // or, in PDF 2.0, for the XMP stream referenced by the catalog.
        void WriteMetadata()
        {
            offsets[metadata] = written;
            Ascii($"{metadata} 0 obj\n");
            if (modern) Ascii($"<< /Type /Metadata /Subtype /XML /Length {properties!.Length} >>\nstream\n");
            Write(properties);
            if (modern) Write("\nendstream"u8);
            Write("\nendobj\n"u8);
        }
        var entries = file.index.Where(pair => pair.Value.Offset >= 0).OrderBy(pair => pair.Value.Offset).ToArray();
        if (entries.Length == 0) throw new InvalidDataException("Empty PDF export.");
        int first = entries[0].Value.Offset;
        if (version == null) Write(bytes.AsSpan(0, first));
        else
        {
            Ascii($"%PDF-{version}\n");
            Write("%"u8);
            Write([0xd3, 0xeb, 0xe9, 0xe1, 10]);
        }

        for (int i = 0; i < entries.Length; i++)
        {
            token.ThrowIfCancellationRequested();
            var (id, address) = entries[i];
            int pos = address.Offset, end = i + 1 < entries.Length ? entries[i + 1].Value.Offset : xref;
            if (address.Container != 0 || address.Generation != 0 || id <= 0 || id >= count || pos >= end)
                throw new InvalidDataException("Unexpected export object address.");
            if (id == metadata) { WriteMetadata(); continue; }

            offsets[id] = written;
            var cursor = new Lexer(bytes, pos);
            if (cursor.Integer() != id || cursor.Integer() != 0 || !cursor.Take("obj"u8))
                throw cursor.Error("Export object header");
            if (version != null && file.ExportImagePeriod(id,cursor.Position,end,modern) is { } pattern)
            {
                using var buffer = new MemoryStream();
                ObjectPlan.WriteObject(buffer,pattern);
                Ascii($"{id} 0 obj\n");
                Write(buffer.GetBuffer().AsSpan(0,(int)buffer.Length));
                continue;
            }
            bool page = boxes.TryGetValue(id, out var box);
            void CopyTo(int to)
            {
                if (to < pos || to > end) throw cursor.Error("Invalid export dictionary boundary");
                Write(bytes.AsSpan(pos, to - pos));
                pos = to;
            }
            void Entries(bool resourceDictionary)
            {
                while (true)
                {
                    cursor.Skip();
                    int keyAt = cursor.Position;
                    if (cursor.Take(">>"u8))
                    {
                        if (!resourceDictionary && local != null)
                        {
                            if (id == root.Id)
                            {
                                CopyTo(keyAt);
                                if (local.Outlines is int outlines) Ascii($"\n/Outlines {outlines} 0 R\n");
                                if (local.Names is int names) Ascii($"\n/Names {names} 0 R\n");
                                if (local.LegacyDestinations is int dests) Ascii($"\n/Dests {dests} 0 R\n");
                                if (local.Labels is int labels) Ascii($"\n/PageLabels {labels} 0 R\n");
                            }
                            if (page && local.Annotations.TryGetValue(id, out var links))
                            {
                                CopyTo(keyAt);
                                Ascii($"\n/Annots [{links}]\n");
                            }
                        }
                        if (print != null && id == root.Id && !resourceDictionary)
                        {
                            CopyTo(keyAt);
                            Write("\n/ViewerPreferences "u8);
                            using var prefs = new MemoryStream();
                            new ValueWriter(prefs).Write(print);
                            Write(prefs.GetBuffer().AsSpan(0,(int)prefs.Length));
                            Write("\n"u8);
                        }
                        if (modern && id == root.Id && !resourceDictionary)
                        {
                            CopyTo(keyAt);
                            Ascii($"\n/Metadata {metadata} 0 R\n");
                        }
                        return;
                    }
                    if (cursor.Read() is not string key) throw cursor.Error("Export dictionary key");
                    if (print != null && !resourceDictionary && id == root.Id && key == "ViewerPreferences")
                        throw cursor.Error("Unexpected print preferences in backend document");
                    if (local != null && !resourceDictionary &&
                        (id == root.Id && key is "Outlines" or "Dests" or "Names" or "PageLabels" || page && key == "Annots"))
                        throw cursor.Error("Unexpected existing navigation in a static export");
                    cursor.Skip();
                    if (modern && !resourceDictionary && key == "Resources" && cursor.Take("<<"u8))
                    {
                        Entries(true);
                        continue;
                    }
                    int valueAt = cursor.Position;
                    var value = cursor.Read();
                    if (key == "Shading" && value is Dict shading && functions.Prepare(shading))
                    {
                        using var data = new MemoryStream();
                        new ValueWriter(data).Write(shading);
                        CopyTo(valueAt);
                        Write(data.GetBuffer().AsSpan(0,(int)data.Length));
                        pos = cursor.Position;
                    }
                    else if (!resourceDictionary && page && key == "MediaBox")
                    {
                        CopyTo(valueAt);
                        Ascii($"{box}");
                        pos = cursor.Position;
                    }
                    else if (modern && key == "ProcSet" && value is object?[] ||
                        version != null && page && !resourceDictionary && key == "StructParents" && file.Catalog.Get("StructTreeRoot") == null)
                    {
                        CopyTo(keyAt);
                        Write("\n"u8);
                        pos = cursor.Position;
                    }
                }
            }
            if (cursor.Take("<<"u8)) Entries(false);
            CopyTo(end);
        }
        if (metadata != 0 && info == null) WriteMetadata();
        if (local != null)
            for (int i = 0; i < local.Objects.Count; i++)
            {
                int id = count - local.Objects.Count + i;
                offsets[id] = written;
                Ascii($"{id} 0 obj\n{local.Objects[i]}\nendobj\n");
            }

        if (functions.Bodies.Count != 0)
        {
            System.Array.Resize(ref offsets,count + functions.Bodies.Count);
            foreach (var body in functions.Bodies)
            {
                offsets[count] = written;
                Ascii($"{count} 0 obj\n");
                Write(body);
                count++;
            }
        }

        // ISO 32000, 7.5.4. Every row occupies 20 bytes, including its EOL.
        // Object zero heads the linked list of free entries, which ends at zero.
        long table = written;
        int next = 0;
        for (int id = count - 1; id >= 0; id--)
            if (offsets[id] == 0) { offsets[id] = -next; next = id; }
        Ascii($"xref\n0 {count}\n");
        for (int id = 0; id < count; id++)
        {
            long at = offsets[id];
            if (at > 0) Ascii($"{at:D10} 00000 n \n");
            else Ascii($"{-at:D10} {(id == 0 ? 65535 : 0):D5} f \n");
        }
        if (version == null) Write(bytes.AsSpan(trailer, last - trailer));
        else
        {
            // 14.4. This is a new document, not another revision of the input.
            // Include entropy so two independent exports need not share an ID.
            digest.AppendData(RandomNumberGenerator.GetBytes(16));
            string identifier = Convert.ToHexString(digest.GetHashAndReset().AsSpan(0, 16));
            Ascii($"trailer\n<< /Size {count} /Root {root.Id} 0 R");
            if (!modern) Ascii($" /Info {metadata} 0 R");
            Ascii($" /ID [<{identifier}> <{identifier}>] >>\n");
        }
        Ascii($"startxref\n{table}\n%%EOF\n");
    }
}
