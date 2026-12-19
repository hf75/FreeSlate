using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>One application's private data dictionary. MatchesModification compares
/// the two timestamps for equality only. The private payload is never interpreted.</summary>
public sealed record PdfPagePiece(string Scope, int? Page, int? OwnerObject, string Application,
    int? DataObject, string LastModified, string OwnerModified, bool? MatchesModification,
    string? PrivateType, int? PrivateObject);

public sealed partial class PdfDocument
{
    IReadOnlyList<PdfPagePiece>? pagePieces;

    public IReadOnlyList<PdfPagePiece> PagePieces
    {
        get
        {
            CheckExtraction();
            if (pagePieces != null) return pagePieces;
            var pieces = new PieceIndex(file, null);
            foreach (var _ in MetadataOwners(default, pieces)) { }
            return pagePieces = pieces.Items.AsReadOnly();
        }
    }

    sealed class PieceIndex(PdfFile file, PdfDiagnostics? report)
    {
        public readonly List<PdfPagePiece> Items = [];
        readonly HashSet<Dict> visited = [];
        int left = 250000;
        long bytes = 16 * 1024 * 1024;
        void Debit(int count)
        {
            report?.Cancellation.ThrowIfCancellationRequested();
            if (--left < 0 || (bytes -= count) < 0) throw new InvalidDataException("Page-piece inspection limit.");
        }
        public void Add(Dict owner, int? page)
        {
            if (owner.Get("PieceInfo") == null && owner.Get("LastModified") == null || !visited.Add(owner)) return;
            bool document = owner == file.Catalog;
            string scope = document ? "Catalog" : file.Name(owner.Get("Type")) is "Page" or "Template" ? "Page" :
                owner.Stream != null && file.Name(owner.Get("Subtype")) == "Form" ? "Form" : "";
            if (scope.Length == 0) return;
            if (report != null) (report.Page, report.ObjectNumber) = (page, owner.Number);
            object? info = file.Resolve(owner.Get("PieceInfo"));
            object? date = file.Resolve(document ? file.Info?.Get("ModDate") : owner.Get("LastModified"));
            if (!document && (info != null || date != null) && !file.ValidDate(date))
                report?.Add(scope == "Page" ? "7.7.3.3" : "8.10.2", "PieceOwnerDate",
                    "Expected the resource modification date when PieceInfo is present.");
            if (info == null) return;
            if (info is not Dict { Stream: null } pieces)
            {
                report?.Add("14.5", "PieceDictionary", "PieceInfo requires a dictionary.");
                return;
            }
            string modified = date is byte[] { Length: <= 128 } ? file.Text(date) : "";
            var when = PdfMetadataDate.Parse(modified, true)?.UtcTicks;
            foreach (var (key, raw) in pieces)
            {
                Debit(key.Length);
                if (report != null) report.ObjectNumber = pieces.Number ?? owner.Number;
                if (file.Resolve(raw) is not { } target) continue;
                if (target is not Dict { Stream: null } data)
                {
                    report?.Add("14.5", "PieceData", "Each application entry must identify a data dictionary.");
                    continue;
                }
                if (report != null)
                {
                    report.ObjectNumber = data.Number ?? pieces.Number ?? owner.Number;
                    // EC3 issue 69 preserves legacy product and well-known
                    // data type names. The prefix convention is advisory.
                    if (file.Version=="2.0" && PdfDeveloperRegistry.Classify(key,true)!="Second")
                        report.Advise("PieceKey","Prefer a second-class name for a new PieceInfo key.",
                            pieces.Number ?? owner.Number,"14.5");
                }
                var stamp = file.Resolve(data.Get("LastModified"));
                if (!file.ValidDate(stamp)) report?.Add("14.5", "PieceDate", "A data dictionary requires a LastModified date.");
                var text = stamp is byte[] { Length: <= 128 } ? file.Text(stamp) : "";
                long? clock = PdfMetadataDate.Parse(text, true)?.UtcTicks;
                bool? equal = when != null && clock != null ? when == clock : null;
                object? value = data.Get("Private");
                string? type = file.Resolve(value) switch
                {
                    Dict { Stream: not null } => "Stream", Dict => "Dictionary", object?[] => "Array",
                    byte[] => "String", string => "Name", bool => "Boolean", double => "Number", _ => null
                };
                if (report == null) Items.Add(new(scope, page, owner.Number, key, data.Number, text,
                    modified, equal, type, type != null && value is Reference r ? r.Id : null));
            }
        }
    }
}
