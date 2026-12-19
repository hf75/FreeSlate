using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // ISO 32000-2 12.8.3.3.2 and ETSI RevocationValues. Both use a
    // context-tagged sequence of CRLs and a second sequence of responses.
    // Attribute evidence has no influence on the trust anchor collection.
    static void ReadArchivedEvidence(AsnReader values, List<ReadOnlyMemory<byte>> crls,
        List<ReadOnlyMemory<byte>> ocsp, List<string>? adobeTypes = null)
    {
        var archived = values.ReadSequence();
        values.ThrowIfNotEmpty();
        for (int i = 0; i <= 2; i++)
        {
            var tag = new Asn1Tag(TagClass.ContextSpecific, i, true);
            if (!archived.HasData || archived.PeekTag() != tag) continue;
            var wrapper = archived.ReadSequence(tag);
            var sequence = wrapper.ReadSequence();
            wrapper.ThrowIfNotEmpty();
            if (i == 2)
            {
                if (adobeTypes == null)
                {
                    // ETSI RevocationValues has one OtherRevVals. Preserve no
                    // implied trust in the independently defined value.
                    if (sequence.PeekContentBytes().Length > 256)
                        throw new InvalidDataException("Excessive revocation type.");
                    sequence.ReadObjectIdentifier();
                    sequence.ReadEncodedValue();
                    sequence.ThrowIfNotEmpty();
                }
                else
                {
                    // Adobe OtherRevInfo is a sequence of typed byte strings.
                    while (sequence.HasData)
                    {
                        var item = sequence.ReadSequence();
                        if (adobeTypes.Count >= 128 || item.PeekContentBytes().Length > 256)
                            throw new InvalidDataException("Excessive revocation type.");
                        adobeTypes.Add(item.ReadObjectIdentifier());
                        if (!item.TryReadPrimitiveOctetString(out _))
                            throw new InvalidDataException("Invalid archived revocation data.");
                        item.ThrowIfNotEmpty();
                    }
                }
                continue;
            }
            var target = i == 0 ? crls : ocsp;
            while (sequence.HasData)
            {
                if (target.Count >= 128 || sequence.PeekTag() != Asn1Tag.Sequence)
                    throw new InvalidDataException("Invalid archived revocation values.");
                var encoded = sequence.ReadEncodedValue();
                if (i == 1)
                {
                    // OCSPResponse begins with responseStatus. The inner
                    // BasicOCSPResponse used by ETSI begins with ResponseData.
                    var response = new AsnReader(encoded, AsnEncodingRules.DER).ReadSequence();
                    if (response.PeekTag() != (adobeTypes == null ? Asn1Tag.Sequence : Asn1Tag.Enumerated))
                        throw new InvalidDataException("Incorrect OCSP archival form.");
                }
                target.Add(encoded);
            }
        }
        archived.ThrowIfNotEmpty();
    }

    sealed class PathEvidence : IDisposable
    {
        public readonly Dictionary<string, X509Certificate2> Issuers;
        public readonly HashSet<string> DssCerts = [];
        readonly HashSet<string> allStoreCertificates = [];
        HashSet<string> preferred = [];

        internal int Rank(string id) => preferred.Contains(id) ? 0 : allStoreCertificates.Contains(id) ? 1 : 2;

        internal void Prefer(DocumentStore? store, int index)
        {
            if (store == null || store.Selected.Count == 0) return;
            store.Selected.TryGetValue(index, out var choice);
            HashSet<int> certificates = choice == null ? [] : [..choice.Certificates];
            HashSet<int> responses = choice == null ? [] : [..choice.OcspResponses];
            HashSet<int> lists = choice == null ? [] : [..choice.Crls];
            preferred = [];
            HashSet<string> selected = [], selectedLists = [];
            foreach (var item in store.Info.Items)
            {
                if (item.Kind == "Certs" && certificates.Contains(item.ObjectNumber)) preferred.Add(item.Sha256);
                if (item.Kind == "OCSPs" && responses.Contains(item.ObjectNumber)) selected.Add(item.Sha256);
                if (item.Kind == "CRLs" && lists.Contains(item.ObjectNumber)) selectedLists.Add(item.Sha256);
            }
            Ocsp.Prefer(selected);
            Crls.Prefer(selectedLists);
        }
        public readonly CrlEvidence Crls;
        public readonly OcspEvidence Ocsp;

        public PathEvidence(Dictionary<string,X509Certificate2> intermediates, DateTimeOffset at, PdfSignaturePolicy rules,
            IEnumerable<ReadOnlyMemory<byte>>? supplied, DocumentStore? store, IEnumerable<CmsPathInput> inputs,
            CancellationToken token)
        {
            Issuers = new(intermediates);
            try
            {
                List<ReadOnlyMemory<byte>> certificates = [], crls = [], ocsp = [];
                if (store != null)
                {
                    certificates.AddRange(store.Certificates.Values);
                    crls.AddRange(store.Crls.Values);
                    ocsp.AddRange(store.Ocsp.Values);
                }
                if (rules.UseEmbeddedEvidence)
                {
                    int remaining = 512, budget = 32 << 20;
                    void Include(CmsPathInput input)
                    {
                        token.ThrowIfCancellationRequested();
                        if (--remaining < 0) throw new InvalidDataException("CMS evidence count limit.");
                        foreach (var list in input.Crls)
                        {
                            if ((budget -= list.Length) < 0) throw new InvalidDataException("CMS evidence size limit.");
                            crls.Add(list);
                        }
                        foreach (var response in input.Ocsp)
                        {
                            if ((budget -= response.Length) < 0) throw new InvalidDataException("CMS evidence size limit.");
                            ocsp.Add(response);
                        }
                        if (input.ContentTimestampPath is { } content) Include(content);
                        foreach (var stamp in input.TimestampPaths)
                            if (stamp != null) Include(stamp);
                    }
                    foreach (var input in inputs) Include(input);
                }
                foreach (var cert in certificates)
                {
                    token.ThrowIfCancellationRequested();
                    string id = Convert.ToHexString(SHA256.HashData(cert.Span));
                    allStoreCertificates.Add(id);
                    if (Issuers.ContainsKey(id)) continue;
                    Issuers[id] = X509CertificateLoader.LoadCertificate(cert.Span);
                    DssCerts.Add(id);
                }
                static IEnumerable<ReadOnlyMemory<byte>> Merge(IEnumerable<ReadOnlyMemory<byte>> added,
                    IEnumerable<ReadOnlyMemory<byte>> supplied)
                {
                    HashSet<string> seen = [];
                    int remaining = 1024;
                    foreach (var entry in added.Concat(supplied))
                    {
                        if (--remaining < 0 || entry.Length > 16_777_216)
                            throw new ArgumentException("Too much certificate status evidence.");
                        if (seen.Add(Convert.ToHexString(SHA256.HashData(entry.Span)))) yield return entry;
                    }
                }
                Crls = new CrlEvidence(Merge(crls, supplied ?? []), at, token);
                Ocsp = new OcspEvidence(Merge(ocsp, rules.OcspResponses), at, rules, Crls, token);
            }
            catch { Dispose(); throw; }
        }

        public void Dispose()
        {
            foreach (var id in DssCerts) Issuers[id].Dispose();
        }
    }
}
