namespace FreeSlate
{
    /// <summary>Active chains on indexed streams and inline image occurrences.
    /// The stage count records declarations, not successful decompressions.
    /// Unknown names are aggregated without exposing document data.</summary>
    public sealed record PdfFilterInspection(int Streams, int InlineImages, int Filtered, int Cascades,
        int LongestChain, int SuppliedExternal, int EmbeddedExternal, int UnavailableExternal,
        int UnknownStages, int OverLimit, IReadOnlyDictionary<string,int> Stages);

    sealed class FilterStatistics
    {
        public int Streams, Inline, Filtered, Cascades, Longest, Supplied, Embedded, Missing, Unknown, OverLimit;
        public readonly Dictionary<string,int> Stages = new(StringComparer.Ordinal);

        public void Chain(int length)
        {
            if (length > 0) Filtered++;
            if (length > 1) Cascades++;
            if (length > 16) OverLimit++;
            Longest = Math.Max(Longest,length);
        }

        public PdfFilterInspection Summary() => new(Streams,Inline,Filtered,Cascades,Longest,Supplied,Embedded,
            Missing,Unknown,OverLimit,Stages.AsReadOnly());
    }
}

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        // 7.3.8.2 and 7.4. Inspect even the stages after an unsupported or
        // malformed codec. Abbreviations are confined to inline image data.
        internal void CheckFilters(Dict d, string filterKey, string parametersKey, bool inline = false)
        {
            var report = diagnostics!;
            bool external = ExternalData(d);
            bool active = external == (filterKey == "FFilter");
            var totals = report.Filters;
            if (active)
            {
                if (inline) totals.Inline++;
                else totals.Streams++;
                if (external)
                {
                    if (EmbeddedExternal(d) != null) totals.Embedded++;
                    else if (SuppliedExternal(d) != null) totals.Supplied++;
                    else totals.Missing++;
                }
            }

            var value = Resolve(d.Get(filterKey));
            var parameters = Resolve(d.Get(parametersKey));
            if (value is null)
            {
                if (parameters is not (null or object?[] { Length:0 }))
                    Violation("7.3.8.2","FilterParameters",$"No {filterKey} entries correspond to {parametersKey}.");
                return;
            }
            if (value is not (string or object?[]))
            {
                Violation("7.3.8", "FilterType", "Expected a filter name or array of filter names.");
                return;
            }
            object?[] filters = value as object?[] ?? [value];
            if (active) totals.Chain(filters.Length);
            if (filters.Length > 16)
            {
                report.Add("6.3", "ProcessingLimit", "PDF filter chain limit exceeded.", "Limitation");
                return;
            }
            bool valid = parameters switch
            {
                null => true,
                Dict { Stream:null } => filters.Length == 1,
                object?[] entries when value is object?[] => entries.Length == filters.Length &&
                    entries.All(item => Resolve(item) is null or Dict { Stream:null }),
                _ => false
            };
            if (!valid)
                Violation("7.3.8", "FilterParameters", $"Expected {parametersKey} to match the {filterKey} entries.");
            // Table 5 discourages repeated stages in PDF 2.0. Preserve
            // the declared order and each stage's own parameters.
            HashSet<string>? seen = Version=="2.0" && filters.Length>1 ? new(StringComparer.Ordinal) : null;
            for (int i = 0; i < filters.Length; i++)
            {
                report.Cancellation.ThrowIfCancellationRequested();
                if (Resolve(filters[i]) is not string key)
                {
                    Violation("7.3.8", "FilterType", "Expected a filter name.");
                    continue;
                }
                string? name = key switch
                {
                    "AHx" => "ASCIIHexDecode", "A85" => "ASCII85Decode", "LZW" => "LZWDecode",
                    "Fl" => "FlateDecode", "RL" => "RunLengthDecode", "CCF" => "CCITTFaxDecode", "DCT" => "DCTDecode",
                    "ASCIIHexDecode" or "ASCII85Decode" or "LZWDecode" or "FlateDecode" or "RunLengthDecode"
                        or "CCITTFaxDecode" or "JBIG2Decode" or "DCTDecode" or "JPXDecode" or "Crypt" => key,
                    _ => null
                };
                if (name == null)
                {
                    if (active) totals.Unknown++;
                    report.Add("7.4", "UnknownFilter", "Unrecognized filter in the stream pipeline.", "Limitation");
                    continue;
                }
                if (seen!=null && !seen.Add(name))
                    report.Advise("RepeatedFilter","Avoid repeating a filter within one pipeline.",clause:"7.3.8.2");
                if (!inline && key != name)
                    Violation("7.4", "FilterAbbreviation", "Abbreviated filter names are reserved for inline images.");
                if (active) totals.Stages[name] = totals.Stages.GetValueOrDefault(name)+1;
                var p = Dictionary(parameters is object?[] a ? a.ElementAtOrDefault(i) : parameters);
                if (p?.Stream != null) p = null;
                switch (name)
                {
                    case "Crypt":
                        CheckCryptStage(p,i,filterKey=="FFilter",inline);
                        break;
                    case "FlateDecode" or "LZWDecode" when p != null:
                        CheckPredictorParameters(name, p);
                        break;
                    case "DCTDecode" when Resolve(p?.Get("ColorTransform")) is { } transform:
                        if (!IntegerValue(transform) || transform is not (0.0 or 1.0))
                            Violation("7.4.8", "DctColorTransform", "ColorTransform must be 0 or 1.");
                        break;
                    case "CCITTFaxDecode" when p != null:
                        CheckFaxParameters(p);
                        break;
                    case "JBIG2Decode":
                        if (inline)
                            Violation("7.4.7", "content.inline.jbig2", "JBIG2Decode is not permitted in an inline image.");
                        if (Resolve(p?.Get("JBIG2Globals")) is not (null or Dict { Stream:not null }))
                            Violation("7.4.7", "jbig2.globals", "JBIG2Globals must be a stream.");
                        break;
                    case "JPXDecode":
                        if (inline)
                            Violation("7.4.9", "content.inline.jpx", "JPXDecode is not permitted in an inline image.");
                        else if (Resolve(d.Get("Subtype")) is not "Image" &&
                            !(Resolve(d.Get("Subtype")) == null && d.Get("Width") != null && d.Get("Height") != null))
                            Violation("7.4.9", "JpxFilterOwner", "JPXDecode applies only to image XObjects.");
                        break;
                }
            }
        }


        void CheckCryptStage(Dict? parameters, int index, bool externalFile, bool inline)
        {
            if (index != 0)
                Violation("7.4.10", "CryptPosition", "Crypt must be the first filter.");
            if (inline && Version == "2.0")
                Violation("8.9.7", "content.inline.crypt", "Crypt is not permitted in a PDF 2.0 inline image.");
            if (Resolve(parameters?.Get("Type")) is not (null or "CryptFilterDecodeParms"))
                Violation("7.4.10", "CryptParameterType", "Expected /Type /CryptFilterDecodeParms.");
            // 7.6.5 / 7.6.6 places the DecodeParms requirement on a stream
            // object. An inline image in a 1.7 content stream has no such
            // object. In 2.0 the inline Crypt filter itself is disallowed.
            if (parameters!=null) CheckCryptNames(parameters,false);
            else if (!inline)
                Violation(Version=="2.0" ? "7.6.6" : "7.6.5","CryptParameters",
                    "Expected a decode parameters dictionary for an explicit Crypt filter.");
            var name = Resolve(parameters?.Get("Name"));
            if (name is null or "Identity") return;
            if (name is not string || security == null)
                Violation("7.4.10", "CryptFilterName", "Expected Identity or a declared crypt filter name.");
            if (externalFile)
                Violation("7.6.1", "ExternalCrypt", "An external stream cannot use document encryption.");
        }

        // Handler-private keys use the same name classes as other
        // extensions. Restricted registrations cannot be disproved by
        // absence from the public list. Never log the key or value.
        internal void CheckCryptNames(Dict parameters,bool declaration)
        {
            foreach (var (key,value) in parameters)
            {
                if (value==null || key=="Type" || (declaration
                    ? key is "CFM" or "Length" or "AuthEvent" or "Recipients" or "EncryptMetadata"
                    : key=="Name")) continue;
                string kind=PdfDeveloperRegistry.Classify(key,Version=="2.0");
                if (kind=="Third" || kind=="Second" && PdfDeveloperRegistry.Lookup(key[..4])=="PublicListing")
                    continue;
                diagnostics?.Advise("CryptPrivateNameUnverified",
                    "A private crypt parameter has no verifiable public or internal prefix.",clause:declaration ? (Version=="2.0" ? "7.6.6" : "7.6.5") : "7.4.10");
                break;
            }
        }

        void CheckFaxParameters(Dict p)
        {
            foreach (var key in new[] { "K", "Columns", "Rows", "DamagedRowsBeforeError" })
            {
                int minimum = key switch { "K" => int.MinValue, "Columns" => 1, _ => 0 };
                if (Resolve(p.Get(key)) is { } value && !IntegerValue(value, minimum))
                    Violation("7.4.6", "FaxParameters", $"Invalid CCITT integer /{key}.");
            }
            foreach (var key in new[] { "EndOfLine", "EncodedByteAlign", "EndOfBlock", "BlackIs1" })
                if (Resolve(p.Get(key)) is not (null or bool))
                    Violation("7.4.6", "FaxParameters", $"Expected a Boolean CCITT /{key}.");
        }
    }
}
