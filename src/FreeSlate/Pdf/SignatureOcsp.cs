using System.Formats.Asn1;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // RFC 6960 §§3.2 and 4.2. Only explicit offline evidence. No URL lookup,
    // implicit responder trust, recursion into another OCSP response or live nonce.
    sealed class OcspEvidence
    {
        sealed record Single(HashAlgorithmName Digest, byte[] Name, byte[] Key, string Serial, string Status,
            DateTimeOffset This, DateTimeOffset? Next, DateTimeOffset? Revoked, int Reason);

        sealed record Response(string Id, ReadOnlyMemory<byte> Tbs, string Algorithm, string Digest, byte[] Signature,
            ReadOnlyMemory<byte> Responder, bool ByKey, DateTimeOffset Produced, List<Single> Entries,
            List<ReadOnlyMemory<byte>> Certs, ReadOnlyMemory<byte> Encoded);

        readonly List<Response> responses = [];
        readonly Dictionary<(string,string),(string,string?,RevocationDetail?)> results = [];
        readonly DateTimeOffset at;
        readonly PdfSignaturePolicy rules;
        readonly CrlEvidence crls;
        readonly CancellationToken token;
        int verificationBudget = 1024, lookupBudget = 2_000_000;
        public bool HasInput { get; }

        internal OcspEvidence(IEnumerable<ReadOnlyMemory<byte>> inputs, DateTimeOffset time, PdfSignaturePolicy policy,
            CrlEvidence lists, CancellationToken cancellation)
        {
            (at, rules, crls, token) = (time, policy, lists, cancellation);
            int bytes = 16_777_216, items = 0, entries = 65_536;
            foreach (var encoded in inputs)
            {
                token.ThrowIfCancellationRequested();
                HasInput = true;
                if (++items > 256 || (bytes -= encoded.Length) < 0)
                    throw new ArgumentException("Supply at most 256 OCSP responses totalling at most 16 MiB.");
                try { responses.Add(Decode(encoded.ToArray(), ref entries, token)); }
                catch (Exception ex) when (ex is AsnContentException or InvalidDataException or ArgumentException or
                    NotSupportedException or CryptographicException)
                {
                    // Without a verifiable CertID this object supplies no status.
                }
            }
        }

        HashSet<string> preferred = [];

        internal void Prefer(HashSet<string> values)
        {
            if (preferred.SetEquals(values)) return;
            preferred = values;
            results.Clear();
        }

        public (string Status, string? Id, RevocationDetail? Detail) Check(X509ChainElementCollection path,
            int index, EvidenceWindow? window = null, PdfEvidenceSelection? selected = null)
        {
            if (!HasInput) return ("NotChecked", null, null);
            var instant = window?.At ?? at;
            var cert = path[index].Certificate;
            var issuer = path[index + 1].Certificate;
            var key = (cert.GetCertHashString(HashAlgorithmName.SHA256), issuer.GetCertHashString(HashAlgorithmName.SHA256));
            if (window == null && selected == null && results.TryGetValue(key, out var cached)) return cached;
            PdfEvidenceSelection? used = null, adverseEvidence = null;
            string serial = UnsignedHex(cert.SerialNumberBytes.Span);
            long skew = rules.MaximumClockSkew.Ticks;
            DateTimeOffset? best = null;
            (string, string?, RevocationDetail?) status = ("Unknown", null, null);
            RevocationDetail? adverse = null;
            string? adverseId = null;
            var hashes = new Dictionary<HashAlgorithmName, (byte[] Name, byte[] Key)>();
            // Prefer a VRI candidate at equal freshness. Every applicable
            // response is still checked for conflicting or adverse status.
            foreach (var response in responses.OrderByDescending(r => preferred.Contains(r.Id)))
            {
                token.ThrowIfCancellationRequested();
                if (response.Produced.UtcTicks > at.UtcTicks + skew ||
                    window != null && (response.Produced <= instant || !window.Available(response.Id, response.Produced)))
                    continue;
                bool? verified = null;
                var auxiliary = selected?.Fork();
                foreach (var entry in response.Entries)
                {
                    if (--lookupBudget < 0) return adverse == null ? ("Unknown", null, null)
                        : ("Revoked", adverseId, new(adverse.Value.When, 0));
                    if (entry.Serial != serial || entry.This.UtcTicks > at.UtcTicks + skew ||
                        entry.This.UtcTicks > response.Produced.UtcTicks + skew ||
                        entry.Revoked > entry.This || entry.Revoked > at ||
                        (entry.Next.HasValue ? entry.Next.Value <= instant || response.Produced >= entry.Next :
                            (window == null ? at : response.Produced) - entry.This > rules.MaximumOcspAgeWithoutNextUpdate))
                        continue;
                    if (!hashes.TryGetValue(entry.Digest, out var pair))
                    {
                        pair = (ComputeDigest(entry.Digest, cert.IssuerName.RawData),
                            ComputeDigest(entry.Digest, issuer.PublicKey.EncodedKeyValue.RawData));
                        hashes.Add(entry.Digest, pair);
                    }
                    if (!pair.Name.AsSpan().SequenceEqual(entry.Name) || !pair.Key.AsSpan().SequenceEqual(entry.Key))
                        continue;
                    if (!(verified ??= Verify(response, path, index + 1, auxiliary))) break;
                    // A valid revocation must not be hidden by response order,
                    // a later good response or a CRL reporting no revocation.
                    if (entry.Revoked is { } revoked && revoked <= instant)
                    {
                        adverse = RevocationDetail.Merge(adverse, new(revoked, entry.Reason));
                        adverseId = response.Id;
                        adverseEvidence = auxiliary;
                        continue;
                    }
                    var applicable = entry.Status == "Revoked" ? "Good" : entry.Status;
                    if (entry.This == best && status.Item1 != applicable)
                        status = ("Unknown", null, null);
                    else if (best == null || entry.This > best)
                    {
                        best = entry.This;
                        status = (applicable, response.Id, null);
                        used = auxiliary;
                    }
                }
            }
            if (adverse != null) status = ("Revoked", adverseId, adverse);
            if (window == null && selected == null) results[key] = status;
            if (selected != null && status.Item1 != "Unknown" && status.Item2 is string id)
            {
                selected.Include(adverse == null ? used : adverseEvidence);
                selected.Add("OCSPs", id, responses.First(r => r.Id == id).Encoded);
            }
            return status;
        }

        bool Verify(Response response, X509ChainElementCollection path, int issuerIndex,
            PdfEvidenceSelection? selected)
        {
            var issuer = path[issuerIndex].Certificate;
            bool IsSigner(X509Certificate2 c) => response.ByKey ?
                response.Responder.Span.SequenceEqual(SHA1.HashData(c.PublicKey.EncodedKeyValue.RawData)) :
                response.Responder.Span.SequenceEqual(c.SubjectName.RawData);

            bool SignedBy(X509Certificate2 c)
            {
                if (--verificationBudget < 0 || c.NotBefore.ToUniversalTime() > response.Produced ||
                    c.NotAfter.ToUniversalTime() < response.Produced) return false;
                var hash = new HashAlgorithmName(response.Digest);
                var record = new PdfSignature("", "", "", "", "", 0, false, "Unsupported", response.Digest, "")
                    { SignatureAlgorithm = response.Algorithm };
                return CheckSignatureValue(ref record, c, response.Signature, ComputeDigest(hash, response.Tbs.Span),
                    response.Tbs.Span, default);
            }

            try
            {
                if (IsSigner(issuer) && SignedBy(issuer)) return true;
                foreach (var encoded in response.Certs)
                {
                    token.ThrowIfCancellationRequested();
                    if (--verificationBudget < 0) return false;
                    using var signer = X509CertificateLoader.LoadCertificate(encoded.Span);
                    if (!signer.RawDataMemory.Span.SequenceEqual(encoded.Span) || !IsSigner(signer) ||
                        !signer.IssuerName.RawData.AsSpan().SequenceEqual(issuer.SubjectName.RawData) ||
                        signer.Extensions["2.5.29.19"] is X509BasicConstraintsExtension { CertificateAuthority: true } ||
                        signer.Extensions["2.5.29.15"] is X509KeyUsageExtension ku &&
                            !ku.KeyUsages.HasFlag(X509KeyUsageFlags.DigitalSignature) ||
                        signer.Extensions["2.5.29.37"] is not X509EnhancedKeyUsageExtension usage ||
                        !usage.EnhancedKeyUsages.Cast<Oid>().Any(x => x.Value == "1.3.6.1.5.5.7.3.9") || !SignedBy(signer))
                        continue;
                    // A delegated responder must chain directly to this exact
                    // issuer and follow the already selected path up to the root.
                    using var chain = new X509Chain();
                    var policy = chain.ChainPolicy;
                    policy.DisableCertificateDownloads = true;
                    policy.TrustMode = X509ChainTrustMode.CustomRootTrust;
                    policy.RevocationMode = X509RevocationMode.NoCheck;
                    policy.VerificationTime = response.Produced.UtcDateTime;
                    policy.ApplicationPolicy.Add(new Oid("1.3.6.1.5.5.7.3.9"));
                    policy.CustomTrustStore.Add(path[path.Count - 1].Certificate);
                    for (int i = issuerIndex; i < path.Count - 1; i++) policy.ExtraStore.Add(path[i].Certificate);
                    if (!chain.Build(signer) || chain.ChainElements.Count != 1 + path.Count - issuerIndex) continue;
                    bool same = true;
                    for (int i = issuerIndex; i < path.Count; i++)
                        same &= path[i].Certificate.RawDataMemory.Span.SequenceEqual(
                            chain.ChainElements[1+i-issuerIndex].Certificate.RawDataMemory.Span);
                    if (!same) continue;
                    if (signer.Extensions["1.3.6.1.5.5.7.48.1.5"] is { } noCheck)
                    {
                        if (noCheck.Critical || !noCheck.RawData.AsSpan().SequenceEqual("\x05\0"u8)) continue;
                    }
                    else if (crls.Check(signer, issuer, selected: selected).Status != "NotListed") continue;
                    selected?.Certificate(signer);
                    return true;
                }
            }
            catch (Exception ex) when (ex is AsnContentException or CryptographicException or NotSupportedException or
                InvalidDataException or ArgumentException) { }
            return false;
        }

        internal static string ReferenceKey(byte[] data, ref int remaining, CancellationToken token)
        {
            var wrapper = new AsnReader(data, AsnEncodingRules.DER).ReadSequence();
            if (wrapper.PeekTag() != Asn1Tag.Enumerated) throw new InvalidDataException("Expected an OCSPResponse.");
            return SignatureReferenceKey(Decode(data, ref remaining, token).Signature);
        }

        static Response Decode(byte[] encoded, ref int remaining, CancellationToken token)
        {
            static void Require(bool valid)
            {
                if (!valid) throw new InvalidDataException("Malformed or unsupported OCSP evidence.");
            }
            static Asn1Tag Context(int index, bool constructed = true) => new(TagClass.ContextSpecific, index, constructed);
            static void Extensions(AsnReader parent, int index)
            {
                if (!parent.HasData) return;
                var explicitValues = parent.ReadSequence(Context(index));
                var items = explicitValues.ReadSequence();
                explicitValues.ThrowIfNotEmpty();
                parent.ThrowIfNotEmpty();
                HashSet<string> ids = [];
                Require(items.HasData);
                while (items.HasData)
                {
                    var item = items.ReadSequence();
                    Require(ids.Count < 128 && item.PeekContentBytes().Length <= 128 && ids.Add(item.ReadObjectIdentifier()));
                    // No supported extension changes the meaning of the status.
                    // Reject critical extensions and explicit DEFAULT FALSE.
                    Require(item.TryReadPrimitiveOctetString(out _));
                    item.ThrowIfNotEmpty();
                }
            }

            var reader = new AsnReader(encoded, AsnEncodingRules.DER);
            var wrapper = reader.ReadSequence();
            reader.ThrowIfNotEmpty();
            // The Adobe archival attribute and PDF DSS hold OCSPResponse.
            // ETSI RevocationValues embeds the inner BasicOCSPResponse.
            if (wrapper.PeekTag() == Asn1Tag.Enumerated)
            {
                Require(wrapper.ReadEnumeratedBytes().Span.SequenceEqual("\0"u8));
                var explicitBody = wrapper.ReadSequence(Context(0));
                var body = explicitBody.ReadSequence();
                wrapper.ThrowIfNotEmpty();
                explicitBody.ThrowIfNotEmpty();
                Require(body.ReadObjectIdentifier() == "1.3.6.1.5.5.7.48.1.1");
                Require(body.TryReadPrimitiveOctetString(out var basic));
                body.ThrowIfNotEmpty();
                var basicReader = new AsnReader(basic, AsnEncodingRules.DER);
                wrapper = basicReader.ReadSequence();
                basicReader.ThrowIfNotEmpty();
            }
            var tbs = wrapper.PeekEncodedValue();
            var data = wrapper.ReadSequence();
            bool byKey = data.PeekTag() == Context(2);
            var responder = data.ReadSequence(Context(byKey ? 2 : 1));
            ReadOnlyMemory<byte> who;
            if (byKey)
            {
                who = responder.ReadOctetString();
                Require(who.Length == 20);
            }
            else
            {
                Require(responder.PeekTag() == Asn1Tag.Sequence);
                who = responder.ReadEncodedValue();
            }
            responder.ThrowIfNotEmpty();
            var produced = data.ReadGeneralizedTime();
            var items = data.ReadSequence();
            Extensions(data, 1);
            Require(items.HasData);
            List<Single> entries = [];
            while (items.HasData)
            {
                token.ThrowIfCancellationRequested();
                Require(--remaining >= 0);
                var item = items.ReadSequence();
                var id = item.ReadSequence();
                var hash = id.ReadSequence();
                Require(hash.PeekContentBytes().Length <= 128);
                var digest = HashName(hash.ReadObjectIdentifier());
                Require(digest.Name != null && digest.Name is not ("SHAKE256" or "RIPEMD160"));
                if (hash.HasData) hash.ReadNull();
                hash.ThrowIfNotEmpty();
                int length = SignatureDigest(digest).GetDigestSize();
                Require(id.PeekContentBytes().Length == length);
                var name = id.ReadOctetString();
                Require(id.PeekContentBytes().Length == length);
                var key = id.ReadOctetString();
                var serial = id.ReadIntegerBytes().Span;
                Require(serial.Length <= 20 && serial[0] < 128);
                id.ThrowIfNotEmpty();
                string status;
                DateTimeOffset? revoked = null;
                int reasonCode = 0;
                if (item.PeekTag() == Context(1))
                {
                    var reason = item.ReadSequence(Context(1));
                    revoked = reason.ReadGeneralizedTime();
                    if (reason.HasData)
                    {
                        var cause = reason.ReadSequence(Context(0));
                        var code = cause.ReadEnumeratedBytes().Span;
                        Require(code.Length == 1 && code[0] is not (7 or 8 or > 10));
                        reasonCode = code[0];
                        cause.ThrowIfNotEmpty();
                    }
                    reason.ThrowIfNotEmpty();
                    status = "Revoked";
                }
                else
                {
                    bool good = item.PeekTag() == Context(0, false);
                    item.ReadNull(Context(good ? 0 : 2, false));
                    status = good ? "Good" : "Unknown";
                }
                var current = item.ReadGeneralizedTime();
                DateTimeOffset? next = null;
                if (item.HasData && item.PeekTag() == Context(0))
                {
                    var update = item.ReadSequence(Context(0));
                    next = update.ReadGeneralizedTime();
                    update.ThrowIfNotEmpty();
                    Require(next > current);
                }
                Extensions(item, 1);
                entries.Add(new(digest, name, key, UnsignedHex(serial), status, current, next, revoked, reasonCode));
            }
            var algorithm = wrapper.ReadSequence();
            Require(algorithm.PeekContentBytes().Length <= 128);
            var oid = algorithm.ReadObjectIdentifier();
            string nameOfHash = oid switch
            {
                "1.2.840.113549.1.1.11" or "1.2.840.10045.4.3.2" => "SHA256",
                "1.2.840.113549.1.1.12" or "1.2.840.10045.4.3.3" => "SHA384",
                "1.2.840.113549.1.1.13" or "1.2.840.10045.4.3.4" or IdEd25519 => "SHA512",
                IdEd448 => "SHAKE256",
                "2.16.840.1.101.3.4.3.10" or "2.16.840.1.101.3.4.3.14" => "SHA3-256",
                "2.16.840.1.101.3.4.3.11" or "2.16.840.1.101.3.4.3.15" => "SHA3-384",
                "2.16.840.1.101.3.4.3.12" or "2.16.840.1.101.3.4.3.16" => "SHA3-512",
                _ => throw new NotSupportedException("Unsupported OCSP signature.")
            };
            var family = SignatureFamily(oid, nameOfHash)!;
            if (family == "RSA" && algorithm.HasData) algorithm.ReadNull();
            algorithm.ThrowIfNotEmpty();
            Require(wrapper.PeekContentBytes().Length <= 16385);
            var signature = wrapper.ReadBitString(out int unused);
            Require(unused == 0 && signature.Length != 0);

            List<ReadOnlyMemory<byte>> certs = [];
            if (wrapper.HasData)
            {
                var certificates = wrapper.ReadSequence(Context(0));
                var sequence = certificates.ReadSequence();
                certificates.ThrowIfNotEmpty();
                while (sequence.HasData)
                {
                    Require(certs.Count < 64 && sequence.PeekTag() == Asn1Tag.Sequence);
                    var cert = sequence.ReadEncodedValue();
                    Require(cert.Length <= 1_048_576);
                    certs.Add(cert);
                }
            }
            wrapper.ThrowIfNotEmpty();
            return new(Convert.ToHexString(SHA256.HashData(encoded)), tbs, family, nameOfHash,
                signature, who, byKey, produced, entries, certs, encoded);
        }
    }
}
