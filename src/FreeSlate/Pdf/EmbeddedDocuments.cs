using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal string? PayloadHandler => IsEncrypted ? Name(Dictionary(trailer.Get("Encrypt"))?.Get("Filter")) : null;
        internal bool CanExportAsset(Dict stream) =>
            AccessRights.CanCopy && (security == null || security.AllowsExport(stream.RawRecipientGrant));
    }
}

namespace FreeSlate
{
    /// <summary>Admission budget for a single explicit check, shared across all levels.
    /// Bytes count decoded files, including probes of untyped and octet-stream files.
    /// The ordinary per-stream and per-document decoder limits also apply.</summary>
    public sealed record PdfEmbeddedDocumentLimits(int MaxDepth = 1, int MaxFiles = 32, int MaxBytes = 32 * 1024 * 1024);

    /// <summary>Supplied independently for one attachment index path. Recipient opens
    /// the nested document. StreamRecipient authorizes only the outer EFOpen stream.
    /// The caller retains the certificates.</summary>
    public sealed class PdfEmbeddedDocumentCredentials
    {
        public string? Password { get; init; }
        public X509Certificate2? Recipient { get; init; }
        public X509Certificate2? StreamRecipient { get; init; }
    }

    /// <summary>Path is a sequence of zero-based attachment indices. A stream shared
    /// by several file specifications is checked once in its enclosing document.</summary>
    public sealed record PdfEmbeddedDocumentResult(IReadOnlyList<int> Path, int? ObjectNumber, int Aliases,
        bool DeclaredPdf, bool Payload, int Bytes, string Outcome, bool Completed, bool? Encrypted,
        string? Version, int Pages, int PagesExamined, int OmittedIssues, IReadOnlyList<string> Codes);

    public sealed record PdfEmbeddedDocumentReport(int AdmittedBytes, int SkippedMedia,
        int Unavailable, int BeyondDepth, int BeyondFileLimit, int BeyondByteLimit, int Restricted,
        IReadOnlyList<PdfEmbeddedDocumentResult> Documents)
    {
        public bool Completed => Unavailable + BeyondDepth + BeyondFileLimit + BeyondByteLimit + Restricted == 0 &&
            Documents.All(x => x.Completed);
        public string Outcome => Documents.Any(x => x.Outcome == "ViolationsFound") ? "ViolationsFound" :
            !Completed ? "Incomplete" : "NoViolationsDetected";
    }

    public sealed partial class PdfDocument
    {
        sealed record PendingDocument(int Slot, byte[] Data, PdfEmbeddedDocumentCredentials? Credentials,
            string[] ExpectedHandlers);

        /// <summary>Opt in to independent passive checks of local PDF members. The normal
        /// Validate call never recursively opens attachments. No automatic password reuse,
        /// file access, script execution or network retrieval. A non-null index selects
        /// one top-level attachment. Limits, unreadable files and non-PDF probes are explicit.</summary>
        public PdfEmbeddedDocumentReport ValidateEmbeddedDocuments(PdfEmbeddedDocumentLimits? limits = null,
            int? index = null, Func<IReadOnlyList<int>, PdfEmbeddedDocumentCredentials?>? credentials = null,
            CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            CheckExtraction();
            limits ??= new();
            if (limits.MaxDepth is < 1 or > 8 || limits.MaxFiles is < 1 or > 128 ||
                limits.MaxBytes is < 1 or > PdfFile.Limit) throw new ArgumentOutOfRangeException(nameof(limits));
            if (index is int selected && (uint)selected >= (uint)Attachments.Count)
                throw new ArgumentOutOfRangeException(nameof(index));

            var queue = new Queue<PendingDocument>();
            var results = new List<PdfEmbeddedDocumentResult>();
            int admitted = 0, skipped = 0, unavailable = 0, depth = 0, files = 0, bytes = 0, restricted = 0;

            void Collect(PdfDocument doc, IReadOnlyList<int> parent, int? only)
            {
                cancellationToken.ThrowIfCancellationRequested();
                EmbeddedInventory inventory;
                try { inventory = doc.Inventory; }
                catch (Exception ex) when (PdfDiagnostics.CanReport(ex)) { unavailable++; return; }
                if (only == null) unavailable += inventory.Unavailable.Count;
                var byStream = new Dictionary<Dict,List<int>>();
                for (int i = 0; i < inventory.Streams.Count; i++)
                {
                    if ((i & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
                    var stream = inventory.Streams[i];
                    if (only is int choice && inventory.Streams[choice] != stream) continue;
                    if (!byStream.TryGetValue(stream, out var group)) byStream.Add(stream, group = []);
                    group.Add(i);
                }
                foreach (var (stream, group) in byStream)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    int first = only ?? group[0];
                    var attachment = inventory.Attachments[first];
                    string mime = attachment.MediaType;
                    bool payload = group.Any(i => inventory.Attachments[i].EncryptedPayload != null ||
                        inventory.Attachments[i] is { RelatedTo: null, Relationship: "EncryptedPayload" });
                    bool declared = payload || mime.Equals("application/pdf", StringComparison.OrdinalIgnoreCase) ||
                        group.Any(i => inventory.Attachments[i].Name.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase));
                    if (!declared && (attachment.MediaOnly ||
                        mime.Length != 0 && !mime.Equals("application/octet-stream",StringComparison.OrdinalIgnoreCase)))
                    {
                        skipped++;
                        continue;
                    }
                    if (parent.Count >= limits.MaxDepth) { depth++; continue; }
                    if (results.Count >= limits.MaxFiles) { files++; continue; }
                    if (bytes != 0 || admitted == limits.MaxBytes) { bytes++; continue; }
                    if (!doc.file.CanExportAsset(stream)) { restricted++; continue; }

                    var path = Array.AsReadOnly<int>([..parent, first]);
                    var grant = credentials?.Invoke(path);
                    cancellationToken.ThrowIfCancellationRequested();
                    int slot = results.Count;
                    var item = new PdfEmbeddedDocumentResult(path,stream.Number,group.Count - 1,declared,payload,
                        0,"Incomplete",false,null,null,0,0,0,[]);
                    results.Add(item);
                    byte[] data;
                    try
                    {
                        data = grant?.StreamRecipient is { } recipient && stream.OpenEmbedded != null
                            ? doc.file.OpenAttachment(stream, recipient) : doc.file.Decode(stream);
                    }
                    catch (Exception ex) when (PdfDiagnostics.CanReport(ex))
                    {
                        var error = new PdfDiagnostics();
                        error.Failure(ex);
                        var report = error.Report();
                        results[slot] = item with { Outcome = report.Outcome,
                            Codes = report.Issues.Select(x => x.Code).ToArray() };
                        continue;
                    }
                    cancellationToken.ThrowIfCancellationRequested();
                    if (data.Length > limits.MaxBytes - admitted)
                    {
                        results[slot] = item with { Codes = ["ByteLimit"] };
                        bytes++;
                        continue;
                    }
                    admitted += data.Length;
                    results[slot] = item = item with { Bytes = data.Length };
                    if (data.AsSpan().IndexOf("%PDF-"u8) < 0)
                    {
                        results[slot] = item with { Outcome = declared ? "ViolationsFound" : "NotPdf",
                            Completed = true, Codes = declared ? ["MissingPdfHeader"] : [] };
                        continue;
                    }
                    string[] handlers = group.Select(i => inventory.Attachments[i].EncryptedPayload?.Subtype)
                        .OfType<string>().Distinct(StringComparer.Ordinal).ToArray();
                    queue.Enqueue(new(slot,data,grant,handlers));
                }
            }

            // Breadth first. No stack of live child documents, even for an
            // archive containing another archive at each permitted level.
            Collect(this, [], index);
            while (queue.TryDequeue(out var pending))
            {
                cancellationToken.ThrowIfCancellationRequested();
                var item = results[pending.Slot];
                bool? encrypted = null;
                string? payloadIssue = null;
                using var input = new MemoryStream(pending.Data,false);
                var report = ValidateCore(input,pending.Credentials?.Password,pending.Credentials?.Recipient,
                    cancellationToken,inspect: doc =>
                    {
                        encrypted = doc.file.IsEncrypted;
                        if (item.Payload)
                        {
                            if (!doc.file.IsEncrypted) payloadIssue = "UnencryptedPayload";
                            else if (pending.ExpectedHandlers.Any(handler => handler != doc.file.PayloadHandler))
                                payloadIssue = "PayloadHandlerMismatch";
                        }
                        Collect(doc,item.Path,null);
                    });
                var codes = report.Issues.Select(x => x.Code).ToHashSet(StringComparer.Ordinal);
                if (payloadIssue != null) codes.Add(payloadIssue);
                results[pending.Slot] = item with
                {
                    Outcome = payloadIssue == null ? report.Outcome : "ViolationsFound",
                    Completed = report.Completed, Encrypted = encrypted, Version = report.EffectiveVersion,
                    Pages = report.PageCount, PagesExamined = report.PagesExamined,
                    OmittedIssues = report.OmittedIssues, Codes = codes.Order(StringComparer.Ordinal).ToArray()
                };
            }
            return new(admitted,skipped,unavailable,depth,files,bytes,restricted,results.AsReadOnly());
        }
    }
}
