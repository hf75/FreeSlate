namespace FreeSlate;

/// <summary>Reading decision for one pair of corresponding document properties.
/// Comparison is Equal, Different, Indeterminate, OnlyInfo or OnlyXmp. Selected
/// can be None when policy excludes the only source. The raw entries remain available.</summary>
public sealed record PdfMetadataChoice(string Name, string? Information, string? Xmp,
    string Comparison, string Selected, string Reason);

public sealed partial record PdfMetadataDate
{
    // Compare instants without rounding a sub-tick fraction. An XMP date with
    // no time zone cannot be ordered reliably against a PDF wall clock.
    internal static int? CompareClock(PdfMetadataDate? a, PdfMetadataDate? b)
    {
        if (a?.UtcTicks is not long x || b?.UtcTicks is not long y) return null;
        int order = x.CompareTo(y);
        if (order != 0) return order;
        var left = (a.Fraction ?? "").TrimEnd('0');
        var right = (b.Fraction ?? "").TrimEnd('0');
        return Math.Sign(string.CompareOrdinal(left, right));
    }
}

public sealed partial class PdfDocument
{
    static readonly (string Key, string Ns, string Property)[] Correspondence =
    [
        ("Title", DublinCore, "title"), ("Author", DublinCore, "creator"),
        ("Subject", DublinCore, "description"), ("Keywords", XmpPdf, "Keywords"),
        ("Creator", XmpBasic, "CreatorTool"), ("Producer", XmpPdf, "Producer"),
        ("CreationDate", XmpBasic, "CreateDate"), ("ModDate", XmpBasic, "ModifyDate"),
        ("Trapped", XmpPdf, "Trapped")
    ];

    string InfoOrXmp(string key)
    {
        var item = MetadataChoices.FirstOrDefault(c => c.Name == key);
        return item?.Selected switch
        {
            "Xmp" => item.Xmp ?? "",
            "Info" => item.Information ?? "",
            _ => ""
        };
    }

    IReadOnlyList<PdfMetadataChoice>? metadataChoices;
    public IReadOnlyList<PdfMetadataChoice> MetadataChoices
    {
        get
        {
            ObjectDisposedException.ThrowIf(disposed, this);
            return metadataChoices ??= ReconcileMetadata();
        }
    }

    IReadOnlyList<PdfMetadataChoice> ReconcileMetadata()
    {
        var result = new List<PdfMetadataChoice>();
        var modified = PdfMetadataDate.Parse(DocumentInfo.GetValueOrDefault("ModDate") ?? "", true);
        var stamp = PdfMetadataDate.Parse(XmpValue(XmpBasic, "MetadataDate") ?? "");
        int? order = PdfMetadataDate.CompareClock(stamp, modified);
        bool modern = Version == "2.0";
        bool restrictInfo = file.Suppresses(Pdf20ReadingPolicy.IgnoreLegacyDocumentInfo);
        foreach (var (key, ns, property) in Correspondence)
        {
            var info = DocumentInfo.GetValueOrDefault(key);
            var xmp = XmpValue(ns, property);
            if (info == null && xmp == null) continue;
            bool selectXmp = xmp != null && (string.IsNullOrEmpty(info) || modern || order >= 0);
            string reason = info == null || xmp == null ? "SingleSource" :
                modern ? "PreferXmp" : string.IsNullOrEmpty(info) ? "EmptyInfo" :
                order switch { 0 => "SameTimestamp", > 0 => "NewerMetadata",
                    < 0 => "NewerInfo", _ => "IncomparableTimestamps" };
            string comparison;
            if (info == null) comparison = "OnlyXmp";
            else if (xmp == null) comparison = "OnlyInfo";
            else if (key is "CreationDate" or "ModDate")
            {
                var a = PdfMetadataDate.Parse(info, true);
                var b = xmp.StartsWith("D:", StringComparison.Ordinal) ? null : PdfMetadataDate.Parse(xmp);
                // §14.3.4 leaves conflicting dates to the reader. A broken
                // XMP date need not mask a valid, permitted Info date.
                if (restrictInfo && a != null && b == null)
                {
                    selectXmp = false;
                    reason = "ValidInfoDate";
                }
                comparison = PdfMetadataDate.CompareClock(a, b) switch
                {
                    0 => "Equal", null => "Indeterminate", _ => "Different"
                };
            }
            else comparison = info == xmp ? "Equal" : "Different";
            if (restrictInfo && key is not ("CreationDate" or "ModDate") && xmp == null)
                result.Add(new(key, info, null, comparison, "None", "DeprecatedInfo"));
            else result.Add(new(key, info, xmp, comparison, selectXmp ? "Xmp" : "Info", reason));
        }
        return result.AsReadOnly();
    }

    void CheckMetadataChoices(PdfDiagnostics report)
    {
        if (file.Info == null || metadataProperties == null) return;
        foreach (var choice in MetadataChoices)
            if (choice.Comparison == "Different")
                report.Add(Version == "2.0" ? "14.3.4" : "14.3.2", "MetadataMismatch",
                    $"Info and XMP differ for {choice.Name}. The reader selected {choice.Selected}.", "Warning");
    }
}
