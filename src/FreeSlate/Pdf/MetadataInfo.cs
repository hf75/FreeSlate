namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    internal object? InfoEntry => trailer.Get("Info");

    // Table 160/162 refers to the same entry syntax as trailer Info. Page
    // ownership and PieceInfo requirements still belong to the document.
    internal void CheckInformationValues(Dict info, PdfDiagnostics report, CancellationToken token,
        bool thread = false, Action? step = null)
    {
        void Issue(string clause,string code,string text) => report.Add(
            thread ? "12.4.3" : clause, thread ? "ThreadInfo" : code, text);

        foreach (var (key, raw) in info)
        {
            token.ThrowIfCancellationRequested();
            step?.Invoke();
            if (Resolve(raw) is not { } value) continue;
            if (key == "Trapped")
            {
                if (value is not ("True" or "False" or "Unknown"))
                    Issue("14.3.3", "InfoTrapped", "Trapped requires the name True, False or Unknown.");
            }
            else if (value is not byte[] bytes)
                Issue("14.3.3", "InfoText", "Info entries other than Trapped must be strings.");
            else if (key is "CreationDate" or "ModDate")
            {
                if (!ValidDate(bytes)) Issue("7.9.4", "InfoDate", $"Invalid information dictionary {key}.");
            }
            else CheckedText(bytes);
        }
    }

    // Validation has loaded the index already. A metadata stream may no
    // longer be linked by a current resource after an incremental update.
    internal IEnumerable<Dict> IndexedPieceOwners()
    {
        foreach (var id in index.Keys)
            if (cache.TryGetValue(id, out var item) && item is Dict d &&
                (d.Get("PieceInfo") != null || d.Get("LastModified") != null))
                yield return d;
    }

    internal IEnumerable<Dict> IndexedMetadata()
    {
        foreach (var id in index.Keys)
            if (cache.TryGetValue(id, out var item) && item is Dict d &&
                d.Get("Type") is "Metadata" or Reference && Name(d.Get("Type")) == "Metadata")
                yield return d;
    }
}
