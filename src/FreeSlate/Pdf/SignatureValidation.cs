using FreeSlate.Pdf;

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        readonly HashSet<int> checkedSignatureExtensions = [];
        HashSet<int>? declaredSignatureExtensions;
        internal bool SignatureExtension(int level) =>
            (declaredSignatureExtensions ??= PdfDocument.DeclaredExtensions(this)
                .Where(e => e.MatchesKnownDeclaration == true && e.ExtensionLevel is 32001 or 32002)
                .Select(e => e.ExtensionLevel!.Value).ToHashSet()).Contains(level);

        internal void CheckSignatureExtension(int level, bool verified, bool parameters = false, bool incomplete = false)
        {
            ExtensionOperation(level, parameters ? null : verified, incomplete);
            if (!SignatureExtension(level))
                Violation("7.12.3", "SignatureExtension", $"This signature feature needs the ISO/TS {level}:2022 declaration.");
            else if (verified) checkedSignatureExtensions.Add(level);
        }

        // ISO 32000-2 tables 237 and 256, as extended by ISO/TS 32001.
        internal void CheckSignatureDigestName(string digest, string clause)
        {
            if (digest is "SHA3-256" or "SHA3-384" or "SHA3-512" or "SHAKE256")
                CheckSignatureExtension(32001, true, parameters:true);
            else if (digest is not ("MD5" or "SHA1" or "SHA256" or "SHA384" or "SHA512" or "RIPEMD160"))
                Violation(clause, "SignatureDigestName", "Unknown signature digest method.");
        }
    }
}

namespace FreeSlate
{
    public sealed partial class PdfDocument
    {
        void ValidateSignatures(PdfDiagnostics report, CancellationToken token)
        {
            static bool ModernHash(string? name) => name is "SHA3-256" or "SHA3-384" or "SHA3-512" or "SHAKE256";
            bool modern = Version == "2.0";
            int? saved = report.ObjectNumber;
            try
            {
                if (file.Catalog.Get("AcroForm") == null && file.Catalog.Get("Perms") == null) return;
                var records = Signatures;
                int budget = 100_000;
                for (int i = 0; i < records.Count; i++)
                {
                    token.ThrowIfCancellationRequested();
                    var item = records[i];
                    var d = signatures[i];
                    report.ObjectNumber = d.Number;
                    // EC3 #403. Metadata streams and associated files cannot occur here.
                    if (d.Get("ByteRange") != null && (d.Values.Any(v => v is Reference) ||
                        modern && (d.Get("AF") != null || d.Get("Metadata") != null)))
                        report.Add("12.8.1", "SignatureDirect", "A byte range signature requires direct dictionary values.");
                    CheckSignatureProperties(report, d, signatureOwners[i], item);
                    if (d.Get("SubFilter") is not (null or string))
                        report.Add("12.8.1", "SignatureSubFilter", "Expected a signature subfilter name.");
                    if (item.SubFilter == "ETSI.RFC3161")
                    {
                        if (d.Get("Type") is not "DocTimeStamp" || d.Get("Reference") != null)
                            report.Add("12.8.1", "TimestampDictionary", "A document timestamp requires DocTimeStamp and excludes Reference.");
                    }
                    else if (d.Get("Type") is not (null or "Sig"))
                        report.Add("12.8.1", "SignatureType", "Expected a Sig dictionary.");
                    if (item.SubFilter == "adbe.x509.rsa_sha1" ? d.Get("Cert") is not (byte[] or object?[]) :
                        item.SubFilter is "adbe.pkcs7.detached" or "adbe.pkcs7.sha1" or "ETSI.CAdES.detached" or "ETSI.RFC3161"
                        && d.Get("Cert") != null)
                        report.Add("12.8.1", "SignatureCertificate", "The location of the signer certificate must match the subfilter.");
                    if (item.Pades is { } profile)
                    {
                        foreach (string problem in profile.Findings)
                        {
                            if (problem == "PadesCertificate") continue; // SignatureCertificate above
                            string clause = problem switch
                            {
                                "PadesTimeConflict" => "12.8.3.4.2",
                                "PadesReasonConflict" or "PadesSignaturePolicy" => "12.8.3.4.4",
                                _ => "12.8.3.4.3"
                            };
                            report.Add(clause,problem,problem switch
                            {
                                "PadesTimeConflict" => "Signing time is present in both M and the signed attributes.",
                                "PadesLocationConflict" => "Location and the signed signer location are mutually exclusive.",
                                "PadesReasonConflict" => "Reason and the signed commitment type are mutually exclusive.",
                                "PadesForbiddenAttribute" => "This CAdES profile forbids a supplied CMS attribute.",
                                "PadesUnsignedAttribute" => "A signed CAdES attribute occurs in the unsigned set.",
                                "PadesDuplicateAttribute" => "A single-valued profile attribute occurs more than once.",
                                "PadesMissingBinding" => "The signed attributes must identify the signer certificate.",
                                "PadesSignerCount" => "A PAdES signature requires exactly one SignerInfo.",
                                "PadesContentType" => "The detached content type must be id-data.",
                                "PadesSignedAttributes" => "The signature requires signed content type and message digest.",
                                "PadesContentTimestamp" => "Invalid timestamp on the signed content.",
                                "PadesSignaturePolicy" => "Expected an explicit signature policy identifier and digest.",
                                _ => "Malformed signed attribute in a PAdES signature."
                            });
                        }
                        foreach (string limitation in profile.Limitations)
                            report.Add("12.8.3.4.3",limitation,"An embedded attribute needs further verification.","Limitation");
                        if (profile.ContentTimestamp is { } content) CheckAlgorithms(content);
                        if (profile.Policy != null)
                            report.Add("12.8.3.4.4","PadesPolicyRequired",
                                "An explicit signature policy requires independent local rules and verification.","Limitation");
                    }
                    if (d.Get("Reference") is object?[] references)
                    {
                        foreach (var reference in references)
                        {
                            if (--budget < 0) throw new InvalidDataException("Excessive signature references.");
                            if (file.Dictionary(reference) is not { Stream: null } definition)
                                report.Add("12.8.1", "SignatureReference", "Expected a signature reference dictionary.");
                            else if (file.Resolve(definition.Get("DigestMethod")) is string digest)
                            {
                                file.CheckSignatureDigestName(digest, "12.8.1");
                                if (modern)
                                    report.Advise("SignatureDigestDeprecated", "PDF 2.0 deprecates the optional signature reference digest.", clause: "12.8.1");
                                else if (digest == "MD5")
                                    report.Advise("SignatureMD5", "Avoid the legacy MD5 signature reference digest.", clause: "12.8.1");
                            }
                            else if (definition.Get("DigestMethod") != null)
                                report.Add("12.8.1", "SignatureDigestName", "Expected a signature digest method name.");
                        }
                    }
                    else if (d.Get("Reference") != null)
                        report.Add("12.8.1", "SignatureReference", "Expected an array of signature reference dictionaries.");
                    if (item.Integrity is "InvalidByteRange" or "Mismatch" or "Malformed")
                        report.Add("12.8.1", "Signature" + item.Integrity, "Failed signature integrity check (" + item.Integrity + ").");
                    else if (item.Integrity == "PartialMatch")
                        report.Add("12.8.1", "SignaturePartialCoverage", "The signature matches selected bytes only. No revision is authenticated.", "Limitation");
                    else if (item.Integrity != "Match")
                        report.Add("12.8.3", "SignatureNotVerified", "Could not verify the signature (" + item.Integrity + ").", "Limitation");
                    if (item.SignedLength > 0 && item.CoveredRevision == null)
                        report.Add("12.8.1", "SignatureCoverage", "The signed prefix does not end at a verified revision.",
                            (item.SubFilter is "ETSI.CAdES.detached" or "ETSI.RFC3161" ||
                                modern && records.Count > 1) && !report.Recovered ? "Error" : "Limitation");
                    if (modern && (item.SubFilter is "adbe.pkcs7.sha1" or "adbe.x509.rsa_sha1" ||
                        item.DigestAlgorithm == "SHA1" || item.ImprintAlgorithm == "SHA1"))
                        report.Add("12.8.3.1", "DeprecatedSignature", "PDF 2.0 deprecates this signature algorithm or subfilter.", "Warning");
                    // Table 260 and the EdDSA row added by ISO/TS 32002.
                    // A valid CMS signature does not establish that its family
                    // is permitted for this PDF encoding.
                    if (modern && item.SubFilter == "adbe.pkcs7.sha1" &&
                        item.SignatureAlgorithm is "ECDSA" or "Ed25519" or "Ed448")
                        report.Add("12.8.3.1","SignatureAlgorithmSubFilter",
                            "The encapsulated SHA-1 subfilter does not support ECDSA or EdDSA.");
                    CheckAlgorithms(item);
                    foreach (var stamp in item.SignatureTimestamps)
                    {
                        token.ThrowIfCancellationRequested();
                        if (stamp.Integrity is "Mismatch" or "Malformed")
                            report.Add("12.8.3", "SignatureTimestamp" + stamp.Integrity,
                                "A signature timestamp failed its independent integrity check.");
                        else if (stamp.Integrity != "Match")
                            report.Add("12.8.3", "SignatureTimestampNotVerified", "Could not verify the signature timestamp.", "Limitation");
                        CheckAlgorithms(stamp);
                    }
                }
                void CheckAlgorithms(PdfSignature item)
                {
                    bool incomplete = item.Integrity is not ("Match" or "Mismatch" or "Malformed");
                    if (ModernHash(item.DigestAlgorithm) || ModernHash(item.ImprintAlgorithm) ||
                        ModernHash(item.SigningCertificateDigestAlgorithm))
                        file.CheckSignatureExtension(32001, item.Integrity == "Match", incomplete:incomplete);
                    if (item.SignatureAlgorithm is "Ed25519" or "Ed448" ||
                        item.SigningCurve?.StartsWith("brainpool", StringComparison.Ordinal) == true ||
                        item.SignatureAlgorithm == "ECDSA" && (file.SignatureExtension(32002) || ModernHash(item.DigestAlgorithm)))
                    {
                        file.CheckSignatureExtension(32002, item.Integrity == "Match" && item.CurveDigestAllowed == true,
                            incomplete: incomplete || item.Integrity == "Match" && item.CurveDigestAllowed == null);
                        if (item.CurveDigestAllowed == false)
                            report.Add("12.8.3.1", "SignatureCurveDigest", "The curve and digest are not a pair defined by ISO/TS 32002.");
                    }
                }
            }
            finally { report.ObjectNumber = saved; }
        }
    }
}
