using FreeSlate.Pdf;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate
{
    /// <summary>One save in the active Prev chain, in chronological order. ByteLength includes the
    /// optional line ending after %%EOF. It is null if the boundary cannot be established.
    /// For an embedded PDF 2.0 file, offsets and lengths start at the header.</summary>
    public sealed record PdfRevision(int Number, int CrossReferenceOffset, int? ByteLength,
        string CrossReferenceKind, int? Size, int? RootObject, int? SupplementalOffset);

    public sealed partial class PdfDocument
    {
        /// <summary>One-based saves in the active chain. No guessed revisions after xref recovery.</summary>
        public IReadOnlyList<PdfRevision> Revisions => file.Revisions;

        /// <summary>Open a read-only snapshot of all original bytes, including any data after
        /// the last EOF. This also works for files whose revision boundaries cannot be established.</summary>
        public Stream OpenSourceStream()
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            return file.SourceStream();
        }

        /// <summary>Number of bytes before the PDF header in the enclosing source.
        /// Source and revision streams include those bytes. PDF addresses exclude them.</summary>
        public int HeaderByteOffset => file.HeaderByteOffset;

        string? sourceDigest;
        /// <summary>SHA-256 of the original bytes, independent of in-memory field and layer changes.</summary>
        public string SourceSha256 => sourceDigest ??= Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(file.Original.Span));

        /// <summary>Open a read-only view over the original prefix, including any subsequently removed
        /// content. The stream retains the bytes independently of the document's lifetime.</summary>
        public Stream OpenRevisionStream(int number)
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            return file.RevisionStream(number);
        }

        /// <summary>Copy a revision through its own %%EOF to the caller's stream. The original bytes
        /// can include confidential data, scripts, attachments and changes later removed from view.</summary>
        public void WriteRevision(int number, Stream output)
        {
            ArgumentNullException.ThrowIfNull(output);
            using var prefix = OpenRevisionStream(number);
            prefix.CopyTo(output);
        }

        /// <summary>Read a historical save independently, including its own catalog and security settings.</summary>
        public PdfDocument OpenRevision(int number, string? password = null)
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            var previous = new PdfFile(file.OriginalRevision(number).ToArray(), password, null);
            return PreparePolicyDocument(previous, password, null, file.ReadingPolicy);
        }

        /// <summary>Check the objects effective at the end of one save, ignoring subsequent revisions.</summary>
        public PdfValidationReport ValidateRevision(int number, string? password = null, X509Certificate2? recipient = null,
            CancellationToken cancellationToken = default)
        {
            using var prefix = OpenRevisionStream(number);
            return ValidateCore(prefix, password, recipient, cancellationToken, checkVersionChain: false);
        }
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        // In a classic 1.7 table the literal wording of Table 15 describes an
        // indirect Prev, while common files and examples store an integer here.
        // Use the rows of this section and its own supplemental stream. Never
        // consult merged rows for the target, container or its decode parameters.
        int? PreviousOffset(LocalPrevious previous,List<(int Id, Address Address)> rows,int sectionStart,int limit,
            Dict section,Func<Security?>? protection)
        {
            try
            {
                if (LocalPreviousValue(previous,rows,sectionStart,limit,section,protection) is int value) return value;
            }
            catch (InvalidDataException ex) when (!PdfDiagnostics.IsProcessingLimit(ex)) { }
            inconsistentHistory = true;
            Violation("7.5.5","TrailerOffset","An indirect Prev could not be read as a local non-negative integer.");
            return null;
        }
        int? indirectPrevious;

        internal Stream SourceStream() => new MemoryStream(OriginalBytes, writable: false);
        internal IReadOnlyList<PdfRevision> Revisions { get; private set; } = [];
        readonly List<Section> sections = [];
        bool cyclicHistory, inconsistentHistory;
        sealed record Section(int Offset, string Kind, int? Size, int? Root, int? Supplement,
            int Marker, int Target, int End, int NextToken, bool HasId, bool HasEncryption, bool HasInfo, int RequiredEnd,
            Reference? Encryption);

        // Only accept a startxref immediately following the parsed trailer or xref stream.
        // Strings, stream payloads and comments may contain plausible-looking EOF markers.
        void RecordSection(Dict section, int offset, Lexer lex, int requiredEnd)
        {
            if (section.Stream != null && !Validating) lex.Take("endobj"u8);
            int marker = -1, target = -1, end = -1;
            if (lex.Take("startxref"u8))
            {
                marker = lex.Position - 9;
                try
                {
                    target = lex.Integer();
                    int p = lex.Position;
                    while (p < data.Length && Lexer.Space(data[p])) p++;
                    if (p > lex.Position && data[p - 1] is 10 or 13 && data.AsSpan(p).StartsWith("%%EOF"u8))
                    {
                        p += 5;
                        if (p == data.Length || data[p] is 10 or 13)
                        {
                            if (p < data.Length && data[p] == 13) p++;
                            if (p < data.Length && data[p] == 10) p++;
                            end = p;
                        }
                    }
                }
                catch (InvalidDataException) { /* A damaged older boundary must not break ordinary reading. */ }
            }
            int? supplement = section.Get("XRefStm") is double other && IntegerValue(section.Get("XRefStm")) ? (int)other : null;
            sections.Add(new(offset, section.Stream != null ? "Stream" : supplement.HasValue ? "Hybrid" : "Table",
                section.Get("Size") is double size && IntegerValue(section.Get("Size"), 1) ? (int)size : null,
                section.Get("Root") is Reference root ? root.Id : null, supplement, marker, target, end, lex.Position,
                section.Get("ID")!=null, section.Get("Encrypt")!=null, section.Get("Info") != null, requiredEnd,
                section.Get("Encrypt") as Reference?));
        }

        // A linearized initial save uses two sections. Its first-page section
        // has a forward Prev and the main trailer points back to the first.
        int? LinearizedLength()
        {
            var prefix = new Lexer(data.AsSpan(0, Math.Min(data.Length, 1024)).ToArray());
            try
            {
                int parameterNumber=prefix.Integer();
                if (parameterNumber > 0 && prefix.Integer() == 0 && prefix.Take("obj"u8) &&
                    prefix.Read() is Dict d && d.Get("Linearized") is >= 1.0 and < 2.0 &&
                    prefix.Take("endobj"u8))
                {
                    if (Validating && d.Get("L") is double length && length==data.Length && sections.Count==2 &&
                        index.TryGetValue(parameterNumber,out var address) && address.Container!=0)
                        Violation("7.5.7","CompressedLinearization",
                            "The first linearization dictionary must be indexed as an uncompressed object.");
                    return d.Get("L") is double n && n >= 0 && n <= int.MaxValue && Math.Truncate(n) == n ? (int)n : -1;
                }
            }
            catch (InvalidDataException) { }
            return null;
        }

        // Even a stale /L can have a valid paired xref. Only the current
        // file may use Annex F layout assumptions or any of its hint data.
        internal bool CurrentLinearization { get; private set; }

        void FinishRevisions(int lastMarker)
        {
            if (cyclicHistory)
            {
                sections.Clear();
                return;
            }
            sections.Reverse();
            var history = new List<PdfRevision>(sections.Count);
            Section? older = null;
            int previousEnd = 0;
            int requiredEnd = 0;
            // F.3.4. The intermediate startxref and EOF are optional and
            // their value is ignored. Trust only the final matching pointer.
            int? declared = sections.Count >= 2 && sections[0].Offset > sections[1].Offset &&
                sections[0].Target == sections[1].Offset ? LinearizedLength() : null;
            bool linearized = declared.HasValue;
            CurrentLinearization = sections.Count == 2 && declared == data.Length;
            if (linearized) requiredEnd = sections[0].RequiredEnd;
            for (int i = linearized ? 1 : 0; i < sections.Count; i++)
            {
                var part = sections[i];
                requiredEnd = Math.Max(requiredEnd, part.RequiredEnd);
                // Some hybrid writers append an adjacent compatibility trailer with
                // XRefStm and Prev after the ordinary table, with a single shared EOF.
                // Require adjacency at a parsed token boundary and the supplement
                // within this save. Never merge across a damaged startxref marker.
                if (part.Kind == "Table" && part.Marker < 0 && i + 1 < sections.Count &&
                    sections[i + 1] is { Supplement: int stream, Kind: "Hybrid" } hybrid &&
                    part.NextToken == hybrid.Offset && stream >= previousEnd &&
                    stream < part.Offset && hybrid.Target == hybrid.Offset && hybrid.End > 0)
                    part = sections[++i];
                var tail = linearized && i == 1 ? sections[0] : part;
                void Error(string code, string message)
                {
                    inconsistentHistory = true;
                    diagnostics?.Add("7.5.6", code, message, offset: part.Offset);
                }
                if (older != null)
                {
                    if (part.Size < older.Size)
                        Error("RevisionSize", "Trailer Size decreased in an incremental update.");
                    if (part.Offset < older.Offset || previousEnd > part.Offset)
                        Error("RevisionOrder", "Previous cross-reference section overlaps or follows its update.");
                    if (older.HasId && !part.HasId)
                        Error("RevisionFileId", "Incremental trailer omitted the file identifiers.");
                    if (older.HasInfo && !part.HasInfo)
                        Error("RevisionInfo", "Incremental trailer omitted the information dictionary reference.");
                    if (older.HasEncryption != part.HasEncryption)
                        Error("RevisionEncryption", "Incremental trailers disagree on the presence of Encrypt.");
                }
                if (part.Root == null)
                    Error("RevisionRoot", "This revision has no indirect catalog reference in its own trailer.");
                requiredEnd = Math.Max(requiredEnd, part.RequiredEnd);
                // A plausible EOF cannot delimit an independent prefix if any
                // active section needs object addresses from a later save.
                bool complete = requiredEnd <= tail.Marker && tail.End > previousEnd && tail.Target == part.Offset && tail.Marker > part.Offset &&
                    (i + 1 == sections.Count ? tail.Marker == lastMarker : tail.End <= sections[i + 1].Offset);
                if (!complete) Error("RevisionBoundary", "The cross-reference section lacks a matching startxref and EOF boundary.");
                if (complete && i+1<sections.Count && part.Encryption is Reference earlier &&
                    index.TryGetValue(earlier.Id,out var address) && address.Container==0 &&
                    address.Generation==earlier.Generation && address.Offset>=0 && address.Offset<tail.Marker)
                    (previousEncryptionDictionaries??=[]).Add(earlier);
                history.Add(new(history.Count + 1, part.Offset, complete ? tail.End : null,
                    linearized && i == 1 ? "Linearized" : part.Kind, part.Size, part.Root,
                    part.Supplement));
                previousEnd = Math.Max(previousEnd, tail.End);
                older = part;
            }
            Revisions = history.AsReadOnly();
            sections.Clear();
        }

        internal ReadOnlyMemory<byte> RevisionBytes(int number)
        {
            if (number < 1 || number > Revisions.Count) throw new ArgumentOutOfRangeException(nameof(number));
            if (Revisions[number - 1].ByteLength is not int length)
                throw new InvalidDataException("This PDF revision has no verified end boundary.");
            return Source[..length];
        }

        internal ReadOnlyMemory<byte> OriginalRevision(int number) =>
            Original[..(OriginalBytes.Length - data.Length + RevisionBytes(number).Length)];

        internal Stream RevisionStream(int number) =>
            new MemoryStream(OriginalBytes, 0, OriginalRevision(number).Length, writable: false, publiclyVisible: false);

        internal int? RevisionAt(int length)
        {
            foreach (var revision in Revisions)
            {
                if (revision.ByteLength is not int end) continue;
                if (end == length) return revision.Number;
                // The optional final EOL may have been introduced by the next save.
                if (end > length && end - length <= 2 && length >= 5 &&
                    data.AsSpan(length - 5, 5).SequenceEqual("%%EOF"u8) &&
                    data.AsSpan(length, end - length).IndexOfAnyExcept((byte)10, (byte)13) < 0)
                    return revision.Number;
            }
            return null;
        }
    }
}
