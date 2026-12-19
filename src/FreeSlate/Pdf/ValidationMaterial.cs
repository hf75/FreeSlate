using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate;

// Only the dedicated DSS writer opts into collection. Share immutable DER
// across paths and independently reopened revisions. A selection records
// the exact items used by one path, including any delegated status signer.
sealed class PdfEvidencePool
{
    readonly Dictionary<(string Kind, string Id),ReadOnlyMemory<byte>> entries = [];
    readonly Dictionary<string,string> wrapped = [];
    int remaining = 48 << 20;
    public PdfEvidenceSelection Begin() => new(this);
    public ReadOnlyMemory<byte> Get((string Kind, string Id) key) => entries[key];

    internal (string Kind, string Id) Register(string kind, string id, ReadOnlyMemory<byte> data)
    {
        if (kind == "OCSPs")
        {
            if (wrapped.TryGetValue(id, out var saved)) return (kind, saved);
            // ETSI RevocationValues embeds a BasicOCSPResponse. DSS uses
            // the complete response, including status and response type.
            var value = new AsnReader(data, AsnEncodingRules.DER).ReadSequence();
            if (value.PeekTag() == Asn1Tag.Sequence)
            {
                var response = new AsnWriter(AsnEncodingRules.DER);
                using (response.PushSequence())
                {
                    response.WriteEncodedValue([0x0a, 0x01, 0x00]); // successful
                    using (response.PushSequence(new Asn1Tag(TagClass.ContextSpecific, 0, true)))
                    using (response.PushSequence())
                    {
                        response.WriteObjectIdentifier("1.3.6.1.5.5.7.48.1.1");
                        response.WriteOctetString(data.Span);
                    }
                }
                data = response.Encode();
                string key = Convert.ToHexString(SHA256.HashData(data.Span));
                wrapped[id] = key;
                id = key;
            }
        }
        var result = (kind, id);
        if (!entries.ContainsKey(result))
        {
            if (entries.Count >= 512 || (remaining -= data.Length) < 0)
                throw new InvalidDataException("Excessive evidence selected for the document security store.");
            entries.Add(result, data.ToArray());
        }
        return result;
    }
}

sealed class PdfEvidenceSelection(PdfEvidencePool pool)
{
    internal readonly HashSet<(string Kind, string Id)> Used = [];
    internal PdfEvidenceSelection Fork() => pool.Begin();
    internal void Include(PdfEvidenceSelection? other)
    {
        if (other != null) Used.UnionWith(other.Used);
    }
    internal void Add(string kind, string id, ReadOnlyMemory<byte> bytes) => Used.Add(pool.Register(kind, id, bytes));
    internal void Certificate(X509Certificate2 certificate) =>
        Add("Certs", certificate.GetCertHashString(HashAlgorithmName.SHA256), certificate.RawDataMemory);
}
