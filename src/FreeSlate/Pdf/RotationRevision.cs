using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        /// <summary>Write a copy with absolute clockwise page rotations, in multiples of 90 degrees.
        /// Keys are one-based. The current document and prior revisions remain unchanged. The output
        /// must be empty. This operation preserves old bytes, including any previously deleted data.
        /// It does not save in-memory fields or layer changes.</summary>
        public void WritePageRotations(Stream output, IReadOnlyDictionary<int, int> rotations)
        {
            ObjectDisposedException.ThrowIf(disposed,this);
            ArgumentNullException.ThrowIfNull(rotations);
            if (!AccessRights.CanAssemble) throw new UnauthorizedAccessException("PDF permissions prohibit page assembly.");
            if (rotations.Count > PageCount) throw new ArgumentOutOfRangeException(nameof(rotations));
            var pages = rotations.Select(item => new PdfPageEdit(item.Key) { Rotation = item.Value }).ToArray();
            WriteIncrementalCopy(output,new PdfRevisionEdit { Pages = pages });
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        // 7.5.6. Retain the exact source spellings of unchanged entries, including
        // encoded names, private data, large numbers and binary strings. Parsing
        // each value keeps nested keys and delimiter-like bytes inside their scope.
        static void CopyEntries(MemoryStream output, byte[] input, int at, HashSet<string> omit,
            Func<byte[], byte[]>? protect = null)
        {
            var lex = new Lexer(input, at);
            if (!lex.Take("<<"u8)) throw lex.Error("Expected a source dictionary");
            var keys = new HashSet<string>();
            int cursor = 0;
            void SyntaxUntil(int end)
            {
                if (end < cursor || output.Length + (long)end - cursor > Limit)
                    throw lex.Error("PDF update size limit");
                // Do not leak comments from a decrypted object stream.
                while (cursor < end)
                {
                    int comment = input.AsSpan(cursor, end - cursor).IndexOf((byte)'%');
                    int stop = comment < 0 ? end : cursor + comment;
                    output.Write(input.AsSpan(cursor, stop - cursor));
                    cursor = stop;
                    while (cursor < end && input[cursor] is not (10 or 13)) cursor++;
                }
            }
            void Rewrite(int begin, int end, byte[] bytes)
            {
                SyntaxUntil(begin);
                WriteString(output, protect!(bytes));
                cursor = end;
            }
            while (!lex.Take(">>"u8))
            {
                int begin = lex.Position;
                if (lex.Read() is not string key || !keys.Add(key) || keys.Count > 65536)
                    throw lex.Error("Invalid or duplicate dictionary key");
                bool keep = !omit.Contains(key);
                cursor = begin;
                if (keep) output.WriteByte(10);
                lex.StringRead = keep && protect != null ? Rewrite : null;
                if (lex.Read() is Keyword) throw lex.Error("Unexpected dictionary value");
                if (!keep) continue;
                if (protect != null) SyntaxUntil(lex.Position);
                else
                {
                    if (output.Length + lex.Position - begin > Limit) throw lex.Error("PDF update size limit");
                    output.Write(input.AsSpan(begin, lex.Position - begin));
                }
            }
        }

        static void WriteString(MemoryStream output, byte[] value)
        {
            if (output.Length + 2L * value.Length + 2 > Limit)
                throw new InvalidDataException("PDF update string size limit.");
            output.WriteByte((byte)'<');
            output.Write(Encoding.ASCII.GetBytes(Convert.ToHexString(value)));
            output.WriteByte((byte)'>');
        }

        internal static string PdfName(string value)
        {
            if (value.Length > 16384 || value.Any(c => c is (char)0 or > (char)255))
                throw new InvalidDataException("Invalid PDF name for update.");
            var text = new StringBuilder("/");
            foreach (char c in value)
            {
                if (c is >= '!' and <= '~' && !"#()<>[]{}/%".Contains(c)) text.Append(c);
                else text.Append('#').Append(((int)c).ToString("X2", CultureInfo.InvariantCulture));
            }
            return text.ToString();
        }

        static int DictionaryStart(byte[] input, int offset, int id, int generation)
        {
            var lex = new Lexer(input, offset);
            if (lex.Integer() != id || lex.Integer() != generation || !lex.Take("obj"u8))
                throw lex.Error("Invalid object header for incremental update");
            return lex.Position;
        }

        internal byte[] RevisionUpdate(DateTime utc, byte[]? xmp, ObjectPlan plan, bool touchInfo = true,
            CancellationToken token = default, string? targetVersion = null, bool compressObjects = false,
            bool legacyIndirectPrevious = false)
        {
            if (security?.PrivateHandler==true)
                throw new NotSupportedException("A private decryption handler cannot authorize incremental encryption.");
            string targetEdition = targetVersion ?? Version;
            if (!VersionCompatibility.Supported)
                throw new NotSupportedException("Cannot amend a document with an unsupported PDF version.");
            if (preview || headerPosition != 0 || enclosing != null && Version != "2.0" || inconsistentHistory || Revisions.Count == 0 ||
                visited.Count >= 128 || Revisions.Any(r => !r.Size.HasValue || !r.ByteLength.HasValue) ||
                Revisions[^1].ByteLength != data.Length)
                throw new InvalidDataException("A complete revision chain is required.");
            if (security != null && (trailer.Get("ID") == null || trailer.Get("Encrypt") == null))
                throw new InvalidDataException("An encrypted revision requires encryption parameters and a stable identifier.");
            if (trailer.Get("Root") is not Reference || trailer.Get("Size") is not double count ||
                count != index.Keys.Max() + 1L || count > 2_000_000 || lastTableTrailer < 0 && count == 2_000_000)
                throw new InvalidDataException("Cannot determine the active trailer size or catalog.");
            int size = (int)count;
            int previous = Revisions[^1].CrossReferenceOffset;
            if (compressObjects && string.CompareOrdinal(targetEdition,"1.5") < 0)
                throw new NotSupportedException("Object streams require PDF 1.5 or later.");
            bool stream = lastTableTrailer < 0 || compressObjects;
            // PDF 1.7 Table 15 describes an indirect Prev in the classic
            // trailer. Keep its scalar object in this update's own table,
            // so reading it cannot depend on the offset it provides.
            Reference? priorLink = null;
            if (legacyIndirectPrevious)
            {
                if (stream || targetEdition!="1.7")
                    throw new NotSupportedException("An indirect Prev requires a classic PDF 1.7 update.");
                priorLink=plan.Add(previous);
            }
            int original = lastTableTrailer;
            if (lastTableTrailer < 0)
            {
                var header = new Lexer(data, previous);
                int number = header.Integer(), generation = header.Integer();
                original = DictionaryStart(data, previous, number, generation);
            }
            var old = Array(trailer.Get("ID"));
            byte[] permanent;
            if (trailer.Get("ID") == null)
                permanent = SHA256.HashData(RevisionBytes(1).Span)[..16];
            else if (old.Length == 2 && Resolve(old[0]) is byte[] first && Resolve(old[1]) is byte[] &&
                     first.Length <= 65535 && (targetEdition != "2.0" || first.Length >= 16))
                permanent = first;
            else throw new InvalidDataException("Invalid file identifier array.");

            using var output = new MemoryStream();
            int Position() => checked(data.Length + (int)output.Length);
            void Ascii(FormattableString value) => output.Write(Encoding.ASCII.GetBytes(value.ToString(CultureInfo.InvariantCulture)));
            var offsets = new SortedDictionary<int, (int Offset, int Generation)>();
            void Begin(int number, int generation, bool dictionary = true)
            {
                token.ThrowIfCancellationRequested();
                if (output.Length > Limit || generation is < 0 or > 65535 ||
                    !offsets.TryAdd(number, (Position(), generation)))
                    throw new InvalidDataException("Invalid or repeated object in PDF update.");
                Ascii($"{number} {generation} obj\n");
                if (dictionary) output.Write("<<"u8);
            }
            void Replace(int number, HashSet<string> omit)
            {
                if (!index.TryGetValue(number, out var address) || address.Offset < 0)
                    throw new InvalidDataException("No current object to replace.");
                Begin(number, address.Generation);
                if (address.Container == 0)
                {
                    int start = DictionaryStart(data, address.Offset, number, address.Generation);
                    CopyEntries(output, data, start, omit, security?.FreshStrings == true
                        ? bytes => security.RefreshString(bytes, new(number, address.Generation)) : null);
                }
                else
                {
                    var block = ReadBlock(address.Container);
                    if (address.Offset >= block.Entries.Length || block.Entries[address.Offset].Id != number)
                        throw new InvalidDataException("Invalid compressed object index.");
                    CopyEntries(output, block.Bytes, block.Entries[address.Offset].At, omit,
                        security == null ? null : bytes => security.EncryptString(bytes, new(number, address.Generation)));
                }
            }
            if (data[^1] is not (10 or 13)) output.WriteByte(10);
            string date = utc.ToString("'D:'yyyyMMddHHmmss'Z'", CultureInfo.InvariantCulture);
            void WriteDate(int number)
            {
                if (security == null) Ascii($"({date})");
                else WriteString(output, security.EncryptString(Encoding.ASCII.GetBytes(date), new(number, index[number].Generation)));
            }
            if (touchInfo && targetEdition == "2.0" && Info is { Stream: null, Number: null } direct && plan.NewInfo == null)
            {
                var promoted = ObjectPlan.Copy(direct);
                promoted["ModDate"] = Encoding.ASCII.GetBytes(date);
                plan.NewInfo = plan.Add(promoted);
            }
            bool infoUpdated = plan.NewInfo != null || Info?.Number is int own && plan.Redefined.Keys.Any(r => r.Id == own);
            if (touchInfo && Info?.Number is int infoObject && plan.Changed.TryGetValue(infoObject, out var updated))
            {
                updated["ModDate"] = Encoding.ASCII.GetBytes(date);
                infoUpdated = true;
            }
            // An object-stream member inherits the container's protection.
            // Keep individual objects when stream and string grants differ.
            var packing = compressObjects && security?.SameObjectProtection != false
                ? new ObjectStreamWriter(plan,token) : null;
            if (plan.First != size || plan.Size > (stream ? 1_999_999 : 2_000_000))
                throw new InvalidDataException("PDF revision object number limit.");
            foreach (var (number,patch) in plan.Changed)
            {
                if (index.GetValueOrDefault(number).Offset < 0 ||
                    Dictionary(new Reference(number,index[number].Generation)) is not { } target ||
                    (target.Stream != null) != (patch.Stream != null))
                    throw new InvalidDataException("PDF update target type has changed.");
                var reference = new Reference(number,index[number].Generation);
                var omit = patch.Keys.ToHashSet(StringComparer.Ordinal);
                if (patch.Stream != null) omit.Add("Length");
                Replace(number,omit);
                var writer = new ValueWriter(output,security == null ? null : b => security.EncryptString(b,reference));
                writer.Entries(patch,patch:true);
                if (patch.Stream != null)
                {
                    byte[] payload = security == null ? patch.Stream : security.EncryptStream(patch.Stream,reference,
                        target.ExplicitCryptFilter,target.ClearMetadata,Name(target.Get("Type")) == "EmbeddedFile");
                    if (output.Length + payload.Length + 64 > Limit) throw new InvalidDataException("PDF stream update limit.");
                    Ascii($"\n/Length {payload.Length}\n>>\nstream\n");
                    output.Write(payload);
                    output.Write("\nendstream\nendobj\n"u8);
                }
                else output.Write("\n>>\nendobj\n"u8);
            }
            void NewDefinition(Reference r,object? item)
            {
                Begin(r.Id,r.Generation,false);
                if (item is SignatureSlot slot)
                {
                    slot.Write(output, data.Length, security == null ? null : b => security.EncryptString(b, r));
                    return;
                }
                ObjectPlan.WriteObject(output,item,
                    security == null ? null : b => security.EncryptString(b,r),
                    security == null ? null : b => security.EncryptStream(b,r,(item as Dict)?.ExplicitCryptFilter,
                        item is Dict { ClearMetadata:true },item is Dict value && Name(value.Get("Type")) == "EmbeddedFile"));
            }
            foreach (var (r,items) in plan.Arrays)
            {
                if (!index.TryGetValue(r.Id,out var prior) || prior.Offset < 0 ||
                    prior.Generation != r.Generation || Resolve(r) is not object?[])
                    throw new InvalidDataException("A replaced annotation list must be an existing array.");
                NewDefinition(r,items);
            }
            foreach (var (r,note) in plan.Reused) NewDefinition(r,note);
            foreach (var (r,value) in plan.Redefined)
            {
                if (!index.TryGetValue(r.Id,out var prior) || prior.Offset < 0 || prior.Generation != r.Generation)
                    throw new InvalidDataException("No current object to replace.");
                NewDefinition(r,value);
            }
            foreach (object? item in plan.Added)
            {
                int id = size++;
                if (packing != null && packing.Locations.TryGetValue(id,out var slot))
                    offsets.Add(id,slot);
                else NewDefinition(new(id,0),item);
            }
            if (touchInfo && !infoUpdated && Resolve(trailer.Get("Info")) != null)
            {
                if (Info is not { Number: int infoId, Stream: null })
                    throw new InvalidDataException("Info must refer to an indirect dictionary.");
                Replace(infoId, ["ModDate"]);
                output.Write("\n/ModDate "u8);
                WriteDate(infoId);
                output.Write("\n>>\nendobj\n"u8);
            }
            if (xmp != null)
            {
                if (Dictionary(Catalog.Get("Metadata")) is not { Number: int id, Stream: not null } metadata ||
                    Resolve(metadata.Get("F")) != null)
                    throw new InvalidDataException("Expected a local metadata stream.");
                Replace(id, ["Length", "DL", "Filter", "DecodeParms"]);
                if (security != null)
                {
                    // An explicit identity filter also keeps readers that ignore
                    // EncryptMetadata from trying to decrypt plaintext as AES.
                    if ((metadata.ExplicitCryptFilter ?? (metadata.ClearMetadata && security.NewMetadataClear ? "Identity" : null)) is { } filter)
                        Ascii($"\n/Filter /Crypt /DecodeParms << /Name {PdfName(filter)} >>");
                    xmp = security.EncryptStream(xmp, new(id, index[id].Generation),
                        metadata.ExplicitCryptFilter, metadata.ClearMetadata);
                }
                Ascii($"\n/Length {xmp.Length}\n>>\nstream\n");
                output.Write(xmp);
                output.Write("\nendstream\nendobj\n"u8);
            }

            // 14.4. Keep the permanent bytes and derive a fresh changing ID
            // from the original file and the actual appended object definitions.
            using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
            hash.AppendData(data);
            hash.AppendData(output.GetBuffer().AsSpan(0, (int)output.Length));
            string current = Convert.ToHexString(hash.GetHashAndReset().AsSpan(0, 16));
            var free = FreeUpdates(plan,token);
            foreach (var (id,row) in free)
                if (!offsets.TryAdd(id,row)) throw new InvalidDataException("Conflicting free and in-use object entries.");
            int xref = Position();
            if (stream) Begin(size++, 0);
            else output.Write("xref\n"u8);
            var ids = offsets.Keys.ToArray();
            if (stream) output.Write("\n/Type /XRef /W [1 4 2] /Index ["u8);
            for (int i = 0; i < ids.Length;)
            {
                int start = i++;
                while (i < ids.Length && ids[i] == ids[i - 1] + 1) i++;
                Ascii($"{ids[start]} {i - start}\n");
                if (!stream)
                    for (int j = start; j < i; j++)
                    {
                        var (offset, generation) = offsets[ids[j]];
                        char flag = free.ContainsKey(ids[j]) ? 'f' : 'n';
                        Ascii($"{offset:D10} {generation:D5} {flag} \n");
                    }
            }
            if (stream) output.Write("]"u8);
            else output.Write("trailer\n<<"u8);
            HashSet<string> exclude = ["Prev", "Size", "ID", "XRefStm", "AuthCode"];
            if (stream) exclude.UnionWith(["Type", "W", "Index", "Length", "Filter", "DecodeParms", "DL"]);
            if (plan.NewInfo != null) exclude.Add("Info");
            CopyEntries(output, data, original, exclude);
            if (plan.NewInfo is Reference created) Ascii($"\n/Info {created.Id} {created.Generation} R");
            var positions = ReserveMac(output);
            if (priorLink is Reference link) Ascii($"\n/Size {size} /Prev {link.Id} {link.Generation} R");
            else Ascii($"\n/Size {size} /Prev {previous}");
            // An earlier signed 1.x file can legitimately lack ID. Do not
            // invent a permanent identifier inside a form-only revision.
            if (touchInfo || targetEdition == "2.0" || trailer.Get("ID") != null)
                Ascii($" /ID [<{Convert.ToHexString(permanent)}> <{current}>]");
            if (stream)
            {
                Ascii($"\n/Length {ids.Length * 7}\n>>\nstream\n");
                Span<byte> entry = stackalloc byte[7];
                foreach (var (id,row) in offsets)
                {
                    var (offset,generation) = row;
                    int type = free.ContainsKey(id) ? 0 : packing?.Locations.ContainsKey(id) == true ? 2 : 1;
                    ObjectStreamWriter.Record(entry,type,offset,generation);
                    output.Write(entry);
                }
                output.Write("\nendstream\nendobj\n"u8);
            }
            else output.Write("\n>>\n"u8);
            Ascii($"startxref\n{xref}\n%%EOF\n");
            if (output.Length > Limit || Original.Length + output.Length > 256 * 1024 * 1024)
                throw new InvalidDataException("PDF update size limit.");
            token.ThrowIfCancellationRequested();
            SealMac(output, positions);
            return output.ToArray();
        }
    }
}
