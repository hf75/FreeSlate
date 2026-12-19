using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using FreeSlate.Pdf;

namespace FreeSlate.Pdf
{
    sealed partial class PdfFile
    {
        internal CancellationToken ValidationToken => diagnostics?.Cancellation ?? default;

        // Physical owner of the definition. An entry carried forward into
        // another xref still belongs to the revision holding the actual bytes.
        internal int? ObjectRevision(int? number)
        {
            if (number == null || !index.TryGetValue(number.Value, out var address)) return null;
            if (address.Container != 0 && !index.TryGetValue(address.Container, out address)) return null;
            if (address.Offset < 0 || address.Container != 0 || inconsistentHistory) return null;
            foreach (var revision in Revisions)
            {
                if (revision.ByteLength == null) return null;
                if (revision.ByteLength > address.Offset) return revision.Number;
            }
            return null;
        }
    }
}

namespace FreeSlate
{
    public sealed record PdfValidationEvidence(string Kind, int ObjectNumber, int? Revision, string Sha256);

    public sealed record PdfValidationReference(string Key, string? SignatureField, int? Revision,
        IReadOnlyList<int> Certificates, IReadOnlyList<int> Crls, IReadOnlyList<int> OcspResponses,
        string? Created, PdfSignature? AuditTimestamp);

    /// <summary>Inventory of untrusted data from the catalog's document security store.
    /// This metadata does not grant trust or establish a validation date.</summary>
    public sealed record PdfDocumentSecurityStore(IReadOnlyList<PdfValidationEvidence> Items,
        IReadOnlyList<PdfValidationReference> References, IReadOnlyList<string> Findings);

    public sealed partial class PdfDocument
    {
        sealed class DocumentStore
        {
            internal readonly Dictionary<int,ReadOnlyMemory<byte>> Certificates = [], Crls = [], Ocsp = [];
            internal readonly Dictionary<int,(PdfSignature Signature,CmsPathInput? Input)> AuditTimestamps = [];
            internal readonly Dictionary<int,PdfValidationReference> Selected = [];
            internal PdfDocumentSecurityStore Info = new([], [], []);
        }

        DocumentStore? documentStore;
        public PdfDocumentSecurityStore? DocumentSecurityStore
        {
            get
            {
                ObjectDisposedException.ThrowIf(disposed, this);
                return Store?.Info;
            }
        }

        DocumentStore? Store => file.Catalog.Get("DSS") == null ? null : documentStore ??= ReadDocumentStore();

        static string SignatureReferenceKey(ReadOnlySpan<byte> signature)
        {
            var wrapper = new AsnWriter(AsnEncodingRules.DER);
            wrapper.WriteOctetString(signature);
            return Convert.ToHexString(SHA1.HashData(wrapper.Encode()));
        }

        // ISO 32000-2 12.8.4.3–4. A VRI key is an index, not authentication.
        // Match PDF signatures including all of their zero padding. CRLs
        // and OCSP responses use their signature octets with an ASN.1 wrapper.
        DocumentStore ReadDocumentStore()
        {
            var store = new DocumentStore();
            List<PdfValidationEvidence> inventory = [];
            List<PdfValidationReference> references = [];
            List<string> findings = [];
            store.Info = new(inventory.AsReadOnly(), references.AsReadOnly(), findings.AsReadOnly());
            void Error(string code, string message)
            {
                if (!findings.Contains(code)) findings.Add(code);
                file.Violation("12.8.4", code, message);
            }

            if (file.Dictionary(file.Catalog.Get("DSS")) is not { Stream: null } dss)
            {
                Error("DssDictionary", "The catalog DSS must be a dictionary.");
                return store;
            }
            if (file.Resolve(dss.Get("Type")) is not (null or "DSS"))
                Error("DssType", "Expected Type DSS on the document security store.");
            var matches = new Dictionary<string,int>(StringComparer.Ordinal);
            var auxiliary = new HashSet<string>(StringComparer.Ordinal);
            int bytes = 48 << 20, budget = 100_000, entries = 262_144;
            long timeStampBudget = 32L << 20;
            var token = file.ValidationToken;
            void Charge()
            {
                token.ThrowIfCancellationRequested();
                if (--budget < 0) throw new InvalidDataException("DSS reference limit.");
            }
            void Load(string key, Dictionary<int,ReadOnlyMemory<byte>> target, int maximum)
            {
                if (file.Resolve(dss.Get(key)) is not { } raw) return;
                if (raw is not object?[] items)
                {
                    Error("DssArray", $"Expected a {key} array in DSS.");
                    return;
                }
                int remaining = 16 << 20;
                foreach (var item in items)
                {
                    Charge();
                    if (item is not Reference r || file.Dictionary(r) is not { Stream: not null } stream)
                    {
                        Error("DssStream", $"Each DSS {key} item must reference a stream.");
                        continue;
                    }
                    if (target.ContainsKey(r.Id)) continue;
                    if (target.Count >= maximum) throw new InvalidDataException("DSS item count limit.");
                    try
                    {
                        var data = file.Decode(stream);
                        if ((bytes -= data.Length) < 0 || (remaining -= data.Length) < 0 ||
                            key == "Certs" && data.Length > 1_048_576)
                            throw new NotSupportedException("DSS data limit.");
                        if (key == "Certs")
                        {
                            using var cert = X509CertificateLoader.LoadCertificate(data);
                            if (!cert.RawDataMemory.Span.SequenceEqual(data))
                                throw new InvalidDataException("Not a single DER certificate.");
                        }
                        else if (key == "CRLs") auxiliary.Add(CrlEvidence.ReferenceKey(data, ref entries, token));
                        else auxiliary.Add(OcspEvidence.ReferenceKey(data, ref entries, token));
                        inventory.Add(new(key, r.Id, file.ObjectRevision(r.Id), Convert.ToHexString(SHA256.HashData(data))));
                        target.Add(r.Id, data);
                    }
                    catch (Exception ex) when (ex is AsnContentException or CryptographicException or ArgumentException or
                        InvalidDataException)
                    {
                        Error("DssEvidence", $"Cannot read the DER {key} item in object {r.Id}.");
                    }
                }
            }

            Load("Certs", store.Certificates, 128);
            Load("CRLs", store.Crls, 128);
            Load("OCSPs", store.Ocsp, 256);
            if (file.Resolve(dss.Get("VRI")) is not { } rawVri) return store;
            if (rawVri is not Dict { Stream: null } map)
            {
                Error("VriDictionary", "Expected a VRI dictionary in DSS.");
                return store;
            }
            var all = Signatures;
            long hashBudget = 256L << 20;
            for (int i = 0; i < signatures.Count; i++)
            {
                Charge();
                if (signatures[i].Get("Contents") is not byte[] data) continue;
                if ((hashBudget -= data.Length) < 0) throw new InvalidDataException("VRI hash budget.");
                var key = Convert.ToHexString(SHA1.HashData(data));
                if (!matches.TryAdd(key, i)) matches[key] = -1;
            }

            foreach (var (key, value) in map)
            {
                Charge();
                if (key.Length != 40 || key.Any(c => c is not (>= '0' and <= '9' or >= 'A' and <= 'F')))
                    Error("VriKey", "A VRI key requires 40 uppercase hexadecimal digits.");
                if (file.Dictionary(value) is not { Stream: null } vri)
                {
                    Error("VriDictionary", "A VRI entry must resolve to a dictionary.");
                    continue;
                }
                if (file.Resolve(vri.Get("Type")) is not (null or "VRI"))
                    Error("VriType", "Expected Type VRI.");
                int? revision = file.ObjectRevision(vri.Number ?? map.Number ?? dss.Number ?? file.Catalog.Number);
                int index = matches.GetValueOrDefault(key, -1);
                var signature = index < 0 ? null : all[index];
                if (signature == null && !auxiliary.Contains(key))
                    Error("VriUnmatched", "The VRI key cannot be associated with an available signature.");
                if (revision == null || revision < 2 || signature != null &&
                    (signature.CoveredRevision == null || signature.CoveredRevision >= revision))
                    Error("VriRevision", "A VRI must follow its signature in a later incremental update.");
                if (signature?.Integrity is "Mismatch" or "InvalidByteRange" or "Malformed")
                    Error("VriInvalidSignature", "A VRI must not record a failed validation.");
                string? date = null;
                if (file.Resolve(vri.Get("TU")) is { } time)
                {
                    if (time is not byte[] || !file.ValidDate(time)) Error("VriDate", "Invalid VRI creation date.");
                    else date = file.Text(time);
                }

                PdfSignature? stamp = null;
                if (vri.Get("TS") is { } timestamp)
                {
                    if (timestamp is not Reference r || file.Dictionary(r) is not { Stream: not null } stream)
                        Error("VriTimestamp", "Expected a VRI timestamp stream.");
                    else if (index >= 0 && signaturePaths.TryGetValue(index, out var input) && input.Value.Length > 0)
                    {
                        var tokenBytes = file.Decode(stream);
                        if ((timeStampBudget -= tokenBytes.Length) < 0 || tokenBytes.Length > 16_777_216)
                            throw new InvalidDataException("VRI timestamp budget.");
                        try
                        {
                            var audit = new PdfSignature(signature!.Field, "", "", "", "ETSI.RFC3161",
                                0, false, "Unsupported", "", "");
                            stamp = VerifyCms(audit, tokenBytes, input.Value, default, out var stampPath, 1);
                            if (stamp.Integrity != "Match") Error("VriTimestamp", "Cannot verify the VRI audit timestamp.");
                            store.AuditTimestamps[index] = (stamp, stampPath);
                        }
                        catch (Exception ex) when (ex is AsnContentException or CryptographicException or
                            InvalidDataException or ArgumentException)
                        {
                            Error("VriTimestamp", "Invalid VRI audit timestamp.");
                        }
                    }
                }
                IReadOnlyList<int> Subset(string name, Dictionary<int,ReadOnlyMemory<byte>> source)
                {
                    if (file.Resolve(vri.Get(name)) is not { } raw) return [];
                    if (raw is not object?[] { Length: > 0 } array)
                    {
                        Error("VriArray", $"VRI {name} must be a nonempty array when present.");
                        return [];
                    }
                    var result = new HashSet<int>();
                    foreach (var member in array)
                    {
                        Charge();
                        if (member is not Reference reference || !source.ContainsKey(reference.Id) ||
                            file.Dictionary(reference) is not { Stream: not null })
                            Error("VriMembership", $"A VRI {name} must reference a stream in the corresponding DSS array.");
                        else result.Add(reference.Id);
                    }
                    return result.ToList().AsReadOnly();
                }
                var item = new PdfValidationReference(key, signature?.Field, revision,
                    Subset("Cert", store.Certificates), Subset("CRL", store.Crls), Subset("OCSP", store.Ocsp), date, stamp);
                references.Add(item);
                if (index >= 0) store.Selected[index] = item;
            }
            return store;
        }
    }
}
