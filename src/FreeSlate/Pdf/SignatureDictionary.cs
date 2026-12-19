using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // Signature dictionary claims are independent of signer identity, trust and
    // proof of time. A document timestamp carries its time inside the token.
    void CheckSignatureProperties(PdfDiagnostics report, Dict d, Dict? owner, PdfSignature item)
    {
        bool modern = Version == "2.0", stamp = modern && item.SubFilter == "ETSI.RFC3161";
        void Problem(string code, string message) => report.Add("12.8.1", code, message);
        void Advice(string code, string message) => report.Advise(code, message, clause: "12.8.1");

        // EC3 #121 removes Filter inheritance from table 255. In 1.7 the
        // owning field may inherit the handler from a nonterminal field.
        var filter = d.Get("Filter") ?? (!modern && owner != null ? file.FieldAttribute(owner, "Filter") : null);
        if (filter is not string { Length: > 0 })
            Problem("SignatureFilter", "A signature needs the name of its preferred handler.");

        // EC3 #219 distinguishes the two old PKCS#7 subfilters.
        string? since = item.SubFilter switch
        {
            "adbe.x509.rsa_sha1" or "adbe.pkcs7.detached" => "1.3",
            "adbe.pkcs7.sha1" => "1.4",
            _ => null
        };
        if (since != null && string.CompareOrdinal(Version, since) < 0)
            Problem("FeatureVersion", $"The signature subfilter requires PDF {since} or later.");

        var build = d.Get("Prop_Build");
        if (build is not (null or Dict { Stream: null }))
            Problem("SignatureBuild", "Expected a signature build properties dictionary.");
        // With no Prop_Build the preferred handler is also the creator.
        // Otherwise the creating handler can differ from the preferred one.
        var standard = EditionModel.Roles[stamp ? "DocTimeStamp" : "Signature"].Rules;
        foreach (var (key, value) in d)
        {
            if (value == null || standard.ContainsKey(key) || key is "AF" or "Metadata") continue;
            bool qualified = build == null && filter is string handler
                ? key.Length > handler.Length + 1 && key[handler.Length] == '.' &&
                    key.StartsWith(handler, StringComparison.Ordinal)
                : key.IndexOf('.') > 0 && !key.EndsWith('.');
            if (!qualified)
                Problem("SignaturePrivateName", "A private signature key needs its creating handler name and a period.");
        }

        if (d.Get("R") is { } old && (!file.IsInteger(old) || string.CompareOrdinal(Version, "1.5") >= 0))
            Problem("SignatureHandlerVersion", "Use build properties to identify the handler version from PDF 1.5.");
        if (d.Get("V") is { } version && (!file.IsInteger(version) || version is not (0.0 or 1.0)))
            Problem("SignatureFormatVersion", "Expected signature dictionary format version 0 or 1.");
        if (stamp)
        {
            if (d.Get("V") is not (null or 0.0) || d.Get("Changes") != null ||
                d.Get("Prop_AuthTime") != null || d.Get("Prop_AuthType") != null)
                Problem("TimestampDictionary", "A document timestamp uses V 0 and omits Changes and authentication claims.");
            if (d.Get("M") != null || d.Get("Name") != null || d.Get("Location") != null ||
                d.Get("Reason") != null || d.Get("ContactInfo") != null)
                Advice("TimestampMetadata", "Ignore signer metadata in a document timestamp and consult the token.");
            return;
        }
        if (d.Get("Changes") is { } changes &&
            (changes is not object?[] { Length: 3 } counts || counts.Any(x => !file.IntegerValue(x))))
            Problem("SignatureChanges", "Expected three nonnegative integers for page, field and fill counts.");
        foreach (string key in new[] { "Name", "Reason", "Location", "ContactInfo" })
        {
            if (d.Get(key) is byte[] text) file.CheckedText(text);
            else if (d.Get(key) != null)
                Problem("SignatureText", $"Expected a text string for signature {key}.");
        }
        if (d.Get("M") is { } date && !file.ValidDate(date))
            Problem("SignatureDate", "Expected a PDF date for the claimed signing time.");
        if (d.Get("Prop_AuthTime") is { } seconds && !file.IntegerValue(seconds))
            Problem("SignatureAuthenticationTime", "Expected a nonnegative integer for the elapsed authentication time.");
        if (d.Get("Prop_AuthType") is not (null or "PIN" or "Password" or "Fingerprint"))
            Problem("SignatureAuthenticationType", "Expected PIN, Password or Fingerprint.");
    }
}
