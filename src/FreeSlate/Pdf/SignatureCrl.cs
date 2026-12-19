using System.Formats.Asn1;
using System.Numerics;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // RFC 5280 §§5 and 6.3. Apply each delta to an eligible complete CRL
    // of exactly the same scope. Collect reason coverage across partitions.
    sealed class CrlEvidence
    {
        const int AllReasons = 0x1fe;
        sealed record Distribution(HashSet<string>? Names, HashSet<string>? Issuers, int Reasons);
        sealed record Scope(string Id, HashSet<string>? Names, int Reasons, bool OnlyUsers, bool OnlyCAs, bool Indirect);
        sealed record Crl(string Id, ReadOnlyMemory<byte> Tbs, string Issuer, byte[] KeyId, string Authority,
            BigInteger Number, BigInteger? Base, DateTimeOffset Issued, DateTimeOffset Next, Scope Scope,
            Dictionary<(string Issuer, string Serial),RevocationDetail> Entries, bool Rsa, HashAlgorithmName Algorithm,
            byte[] Signature, ReadOnlyMemory<byte> Encoded);
        readonly List<Crl> lists = [];
        readonly Dictionary<(string,string),bool> verified = [];
        readonly DateTimeOffset at;
        readonly bool unsupported;
        readonly CancellationToken cancellation;
        int verificationBudget = 1024, searchBudget = 1_000_000;
        public bool HasInput { get; }
        HashSet<string> preferred = [];
        internal void Prefer(HashSet<string> values) => preferred = values;

        public CrlEvidence(IEnumerable<ReadOnlyMemory<byte>>? crls, DateTimeOffset at, CancellationToken token)
        {
            this.at = at;
            cancellation = token;
            if (crls == null) return;
            int count = 0, bytes = 16_777_216, entries = 262_144;
            foreach (var crl in crls)
            {
                token.ThrowIfCancellationRequested();
                HasInput = true;
                if (++count > 128 || (bytes -= crl.Length) < 0)
                    throw new ArgumentException("Supply at most 128 DER CRLs totalling at most 16 MiB.", nameof(crls));
                try { lists.Add(Decode(crl.ToArray(), ref entries, token)); }
                catch (Exception ex) when (ex is AsnContentException or InvalidDataException or ArgumentException)
                {
                    // Unknown scope. Never report absence from a partial collection.
                    unsupported = true;
                }
            }
        }

        public (string Status, string? Id, string? BaseId, RevocationDetail? Detail) Check(
            X509Certificate2 certificate, X509Certificate2 issuer, X509ChainElementCollection? path = null,
            IEnumerable<X509Certificate2>? delegates = null, EvidenceWindow? window = null,
            PdfEvidenceSelection? selected = null)
        {
            var instant = window?.At ?? at;
            RevocationDetail? adverse = null;
            string? adverseId = null, adverseBaseId = null;
            (string, string?, string?, RevocationDetail?) Incomplete() => adverse == null
                ? ("Unknown", null, null, null) : ("Revoked", adverseId, adverseBaseId, new(adverse.Value.When, 0));
            if (lists.Count == 0) return Incomplete();
            try
            {
                var points = Points(certificate);
                string parent = Id(certificate.IssuerName.RawData);
                string serial = UnsignedHex(certificate.SerialNumberBytes.Span);
                bool ca = certificate.Extensions["2.5.29.19"] is X509BasicConstraintsExtension { CertificateAuthority: true };
                bool uncertain = unsupported;
                int coverage = 0;
                string? currentId = null, baseId = null;
                foreach (var scope in lists.OrderByDescending(c => preferred.Contains(c.Id))
                    .GroupBy(x => (x.Issuer, x.Scope.Id, x.Authority)))
                {
                    cancellation.ThrowIfCancellationRequested();
                    var example = scope.First();
                    var distribution = example.Scope;
                    if (ca && distribution.OnlyUsers || !ca && distribution.OnlyCAs) continue;
                    int relevant = 0;
                    foreach (var dp in points)
                    {
                        if (dp.Issuers != null ? !distribution.Indirect || !dp.Issuers.Contains(example.Issuer) :
                            example.Issuer != parent) continue;
                        if (distribution.Names != null && (dp.Names == null || !dp.Names.Overlaps(distribution.Names)))
                            continue;
                        relevant |= distribution.Reasons & dp.Reasons;
                    }
                    if (relevant == 0) continue;
                    var auxiliary = example.Issuer == parent ? null : selected?.Fork();
                    var signer = example.Issuer == parent ? issuer :
                        FindSigner(example, issuer, path, delegates, auxiliary);
                    if (signer == null) continue;
                    Crl? full = null, delta = null, previous = null;
                    bool ambiguous = false;
                    foreach (var list in scope.Where(c => c.Issued <= at &&
                        (window == null || window.Available(c.Id, c.Issued))).DistinctBy(c => c.Id).OrderBy(c => c.Number))
                    {
                        if (--searchBudget < 0) return Incomplete();
                        if (!Verify(list, signer))
                        {
                            if (instant < list.Next) uncertain = true;
                            continue;
                        }
                        if (previous != null && (list.Number == previous.Number || list.Issued <= previous.Issued))
                            ambiguous = true;
                        previous = list;
                        if (list.Base == null) full = list;
                        else delta = list;
                    }
                    if (ambiguous) { uncertain = true; continue; }
                    if (full == null)
                    {
                        if (delta != null && delta.Next > instant) uncertain = true;
                        continue;
                    }
                    if (delta != null && delta.Number <= full.Number) delta = null;
                    if (delta != null && (delta.Base > full.Number || delta.Next <= instant))
                    {
                        uncertain = true;
                        delta = null;
                    }
                    if (full.Next <= instant && delta == null) continue;
                    var entry = (parent, serial);
                    bool revoked = full.Entries.TryGetValue(entry, out var detail) && detail.When <= instant;
                    if (delta != null && delta.Entries.TryGetValue(entry, out var change) && change.When <= instant)
                    {
                        // removeFromCRL can release an intermediate hold absent
                        // from the base. It cannot undo a permanent revocation
                        // on an unexpired certificate.
                        if (change.Reason == 8)
                        {
                            if (revoked && detail.Reason != 6 && instant <= certificate.NotAfter.ToUniversalTime())
                                uncertain = true;
                            else revoked = false;
                        }
                        else
                        {
                            if (revoked && detail.Reason != 6 && detail != change) uncertain = true;
                            revoked = true;
                            detail = change;
                        }
                    }
                    if (currentId == null || revoked)
                    {
                        currentId = (delta ?? full).Id;
                        baseId = delta == null ? null : full.Id;
                    }
                    if (revoked)
                    {
                        adverse = RevocationDetail.Merge(adverse, detail);
                        adverseId = currentId;
                        adverseBaseId = baseId;
                    }
                    selected?.Add("CRLs", full.Id, full.Encoded);
                    if (delta != null) selected?.Add("CRLs", delta.Id, delta.Encoded);
                    if (signer != issuer)
                    {
                        selected?.Certificate(signer);
                        selected?.Include(auxiliary);
                    }
                    coverage |= relevant;
                }
                if (uncertain || coverage != AllReasons) return Incomplete();
                return adverse == null ? ("NotListed", currentId, baseId, null)
                    : ("Revoked", adverseId, adverseBaseId, adverse);
            }
            catch (Exception ex) when (ex is AsnContentException or InvalidDataException or CryptographicException or
                ArgumentException or NotSupportedException)
            {
                return Incomplete();
            }
        }

        X509Certificate2? FindSigner(Crl list, X509Certificate2 issuer, X509ChainElementCollection? path,
            IEnumerable<X509Certificate2>? delegates, PdfEvidenceSelection? selected)
        {
            if (!list.Scope.Indirect || path == null || delegates == null) return null;
            foreach (var candidate in delegates)
            {
                cancellation.ThrowIfCancellationRequested();
                if (--searchBudget < 0) return null;
                if (list.Issuer != Id(candidate.SubjectName.RawData) ||
                    candidate.Extensions["2.5.29.15"] is not X509KeyUsageExtension ku ||
                    !ku.KeyUsages.HasFlag(X509KeyUsageFlags.CrlSign) ||
                    !candidate.IssuerName.RawData.AsSpan().SequenceEqual(issuer.SubjectName.RawData) ||
                    !Verify(list, candidate)) continue;
                if (--verificationBudget < 0) return null;
                using var chain = new X509Chain();
                var policy = chain.ChainPolicy;
                policy.DisableCertificateDownloads = true;
                policy.TrustMode = X509ChainTrustMode.CustomRootTrust;
                policy.RevocationMode = X509RevocationMode.NoCheck;
                policy.VerificationTime = at.UtcDateTime;
                policy.CustomTrustStore.Add(path[path.Count - 1].Certificate);
                for (int i = 1; i < path.Count - 1; i++) policy.ExtraStore.Add(path[i].Certificate);
                var support = selected?.Fork();
                if (chain.Build(candidate) && chain.ChainElements.Count >= 2 &&
                    issuer.RawDataMemory.Span.SequenceEqual(chain.ChainElements[1].Certificate.RawDataMemory.Span) &&
                    Check(candidate, issuer, selected: support).Status == "NotListed")
                {
                    selected?.Include(support);
                    return candidate;
                }
            }
            return null;
        }

        bool Verify(Crl crl, X509Certificate2 signer)
        {
            var key = (crl.Id, signer.GetCertHashString(HashAlgorithmName.SHA256));
            if (verified.TryGetValue(key, out var ok)) return ok;
            if (--verificationBudget < 0 || crl.Issued < signer.NotBefore.ToUniversalTime() ||
                crl.Issued > signer.NotAfter.ToUniversalTime() ||
                signer.Extensions["2.5.29.15"] is X509KeyUsageExtension ku &&
                    (ku.KeyUsages & X509KeyUsageFlags.CrlSign) == 0 ||
                signer.Extensions["2.5.29.14"] is not X509SubjectKeyIdentifierExtension ski ||
                !crl.KeyId.AsSpan().SequenceEqual(ski.SubjectKeyIdentifierBytes.Span)) return false;
            if (crl.Rsa)
            {
                using var rsa = signer.GetRSAPublicKey();
                return verified[key] = rsa != null && rsa.KeySize <= 16384 &&
                    rsa.VerifyData(crl.Tbs.Span, crl.Signature, crl.Algorithm, RSASignaturePadding.Pkcs1);
            }
            using var ec = signer.GetECDsaPublicKey();
            return verified[key] = ec != null &&
                ec.VerifyData(crl.Tbs.Span, crl.Signature, crl.Algorithm, DSASignatureFormat.Rfc3279DerSequence);
        }

        static string Id(ReadOnlySpan<byte> bytes) => Convert.ToHexString(SHA256.HashData(bytes));
        static Asn1Tag Tag(int number, bool constructed = true) => new(TagClass.ContextSpecific, number, constructed);

        static HashSet<string> GeneralNames(AsnReader names, bool directories = false)
        {
            HashSet<string> result = [];
            int count = 0;
            while (names.HasData)
            {
                if (++count > 128 || names.PeekTag().TagClass != TagClass.ContextSpecific) throw new InvalidDataException();
                if (directories && names.PeekTag() == Tag(4))
                {
                    var name = names.ReadSequence(Tag(4));
                    if (name.PeekTag() != Asn1Tag.Sequence) throw new InvalidDataException();
                    result.Add(Id(name.ReadEncodedValue().Span));
                    name.ThrowIfNotEmpty();
                }
                else
                {
                    var encoded = names.ReadEncodedValue();
                    if (!directories) result.Add(Id(encoded.Span));
                }
            }
            if (result.Count == 0) throw new InvalidDataException();
            return result;
        }

        static HashSet<string>? FullName(AsnReader parent)
        {
            if (!parent.HasData || parent.PeekTag() != Tag(0)) return null;
            var wrapper = parent.ReadSequence(Tag(0));
            var names = GeneralNames(wrapper.ReadSequence(Tag(0)));
            wrapper.ThrowIfNotEmpty();
            return names;
        }

        static int Reasons(AsnReader parent, int field)
        {
            var tag = Tag(field, false);
            if (!parent.HasData || parent.PeekTag() != tag) return AllReasons;
            if (parent.PeekContentBytes().Length > 3) throw new InvalidDataException();
            var bits = parent.ReadBitString(out int unused, tag);
            int length = bits.Length * 8 - unused;
            if (length is < 2 or > 9 || (bits[0] & 128) != 0) throw new InvalidDataException();
            int mask = 0;
            for (int i = 1; i < length; i++)
                if ((bits[i >> 3] & (128 >> (i & 7))) != 0) mask |= 1 << i;
            return mask == 0 ? throw new InvalidDataException() : mask;
        }

        static List<Distribution> Points(X509Certificate2 certificate)
        {
            if (certificate.Extensions["2.5.29.31"] is not { } ext)
                return [new(null, null, AllReasons)];
            var der = new AsnReader(ext.RawData, AsnEncodingRules.DER);
            var sequence = der.ReadSequence();
            der.ThrowIfNotEmpty();
            List<Distribution> points = [];
            while (sequence.HasData)
            {
                if (points.Count >= 128) throw new InvalidDataException();
                var point = sequence.ReadSequence();
                var names = FullName(point);
                int reasons = Reasons(point, 1);
                var issuers = point.HasData ? GeneralNames(point.ReadSequence(Tag(2)), true) : null;
                if (names == null && issuers == null) throw new InvalidDataException();
                point.ThrowIfNotEmpty();
                points.Add(new(names, issuers, reasons));
            }
            return points;
        }

        static Scope ReadScope(ReadOnlyMemory<byte> value)
        {
            if (value.IsEmpty) return new("", null, AllReasons, false, false, false);
            var encoded = new AsnReader(value, AsnEncodingRules.DER);
            var data = encoded.ReadSequence();
            encoded.ThrowIfNotEmpty();
            if (!data.HasData) throw new InvalidDataException();
            bool Flag(int position)
            {
                var tag = Tag(position, false);
                if (!data.HasData || data.PeekTag() != tag) return false;
                return data.ReadBoolean(tag) ? true : throw new InvalidDataException();
            }
            var names = FullName(data);
            bool users = Flag(1), ca = Flag(2);
            int reasons = Reasons(data, 3);
            bool indirect = Flag(4);
            if (users && ca || Flag(5)) throw new InvalidDataException();
            data.ThrowIfNotEmpty();
            return new(Id(value.Span), names, reasons, users, ca, indirect);
        }

        static DateTimeOffset Time(AsnReader parent)
        {
            if (parent.PeekTag() == Asn1Tag.UtcTime) return parent.ReadUtcTime(2049);
            var time = parent.ReadGeneralizedTime();
            if (time.Year is >= 1950 and < 2050) throw new InvalidDataException();
            return time;
        }

        static Dictionary<string,ReadOnlyMemory<byte>> Extensions(AsnReader parent, bool entry)
        {
            var values = parent.ReadSequence();
            if (!values.HasData) throw new InvalidDataException();
            Dictionary<string,ReadOnlyMemory<byte>> result = [];
            while (values.HasData)
            {
                var item = values.ReadSequence();
                if (result.Count >= 128 || item.PeekContentBytes().Length > 64) throw new InvalidDataException();
                var oid = item.ReadObjectIdentifier();
                bool critical = item.PeekTag() == Asn1Tag.Boolean;
                if (critical && !item.ReadBoolean()) throw new InvalidDataException();
                if (critical != (entry ? oid == "2.5.29.29" : oid is "2.5.29.27" or "2.5.29.28") ||
                    !item.TryReadPrimitiveOctetString(out var data) || data.IsEmpty || !result.TryAdd(oid, data))
                    throw new InvalidDataException();
                item.ThrowIfNotEmpty();
            }
            return result;
        }

        static BigInteger Number(ReadOnlyMemory<byte> data)
        {
            var value = new AsnReader(data, AsnEncodingRules.DER);
            if (value.PeekContentBytes().Length > 20) throw new InvalidDataException();
            var integer = value.ReadInteger();
            value.ThrowIfNotEmpty();
            return integer.Sign < 0 ? throw new InvalidDataException() : integer;
        }

        internal static string ReferenceKey(byte[] data, ref int remaining, CancellationToken token) =>
            SignatureReferenceKey(Decode(data, ref remaining, token).Signature);

        static Crl Decode(byte[] der, ref int remaining, CancellationToken token)
        {
            var reader = new AsnReader(der, AsnEncodingRules.DER);
            var wrapper = reader.ReadSequence();
            reader.ThrowIfNotEmpty();
            var tbs = wrapper.PeekEncodedValue();
            var body = wrapper.ReadSequence();
            if (!body.TryReadInt32(out int version) || version != 1) throw new InvalidDataException();
            if (!body.ReadEncodedValue().Span.SequenceEqual(wrapper.PeekEncodedValue().Span))
                throw new InvalidDataException();
            var algorithm = wrapper.ReadSequence();
            var (rsa, hash) = algorithm.ReadObjectIdentifier() switch
            {
                "1.2.840.113549.1.1.11" => (true, HashAlgorithmName.SHA256),
                "1.2.840.113549.1.1.12" => (true, HashAlgorithmName.SHA384),
                "1.2.840.113549.1.1.13" => (true, HashAlgorithmName.SHA512),
                "1.2.840.10045.4.3.2" => (false, HashAlgorithmName.SHA256),
                "1.2.840.10045.4.3.3" => (false, HashAlgorithmName.SHA384),
                "1.2.840.10045.4.3.4" => (false, HashAlgorithmName.SHA512),
                _ => throw new InvalidDataException()
            };
            if (rsa && algorithm.HasData) algorithm.ReadNull();
            algorithm.ThrowIfNotEmpty();
            byte[] signature = wrapper.ReadBitString(out int unused);
            wrapper.ThrowIfNotEmpty();
            if (unused != 0 || signature.Length is 0 or > 16384) throw new InvalidDataException();
            var issuer = Id(body.ReadEncodedValue().Span);
            var issued = Time(body);
            var next = Time(body);
            if (issued >= next) throw new InvalidDataException();
            Dictionary<(string,string), RevocationDetail> revoked = [];
            string owner = issuer;
            bool indirect = false, removal = false;
            if (body.HasData && body.PeekTag() == Asn1Tag.Sequence)
            {
                var entries = body.ReadSequence();
                if (!entries.HasData) throw new InvalidDataException();
                while (entries.HasData)
                {
                    if (--remaining < 0) throw new InvalidDataException();
                    if ((remaining & 1023) == 0) token.ThrowIfCancellationRequested();
                    var entry = entries.ReadSequence();
                    var serial = entry.ReadIntegerBytes().Span;
                    var revokedAt = Time(entry);
                    if (serial.Length > 20 || serial[0] >= 128 || revokedAt > issued)
                        throw new InvalidDataException();
                    int code = 0;
                    if (entry.HasData)
                    {
                        var extensions = Extensions(entry, true);
                        if (extensions.TryGetValue("2.5.29.29", out var name))
                        {
                            var encoded = new AsnReader(name, AsnEncodingRules.DER);
                            var dirs = GeneralNames(encoded.ReadSequence(), true);
                            if (dirs.Count != 1) throw new InvalidDataException();
                            encoded.ThrowIfNotEmpty();
                            // The issuer continues to apply to subsequent entries.
                            owner = dirs.First();
                            indirect = true;
                        }
                        if (extensions.TryGetValue("2.5.29.21", out var reason))
                        {
                            var field = new AsnReader(reason, AsnEncodingRules.DER);
                            var value = field.ReadEnumeratedBytes().Span;
                            if (value.Length != 1 || value[0] is 7 or > 10) throw new InvalidDataException();
                            field.ThrowIfNotEmpty();
                            code = value[0];
                            removal |= code == 8;
                        }
                    }
                    entry.ThrowIfNotEmpty();
                    if (!revoked.TryAdd((owner, UnsignedHex(serial)), new(revokedAt, code))) throw new InvalidDataException();
                }
            }
            var explicitExtensions = body.ReadSequence(Tag(0));
            var ext = Extensions(explicitExtensions, false);
            explicitExtensions.ThrowIfNotEmpty();
            body.ThrowIfNotEmpty();
            if (!ext.TryGetValue("2.5.29.35", out var authority) || !ext.TryGetValue("2.5.29.20", out var number))
                throw new InvalidDataException();
            var authorityValue = new AsnReader(authority, AsnEncodingRules.DER);
            var aki = authorityValue.ReadSequence();
            var keyId = aki.ReadOctetString(Tag(0, false));
            if (keyId.Length is 0 or > 128) throw new InvalidDataException();
            if (aki.HasData)
            {
                GeneralNames(aki.ReadSequence(Tag(1)));
                var serial = aki.ReadIntegerBytes(Tag(2, false));
                if (serial.Length > 20 || serial.Span[0] > 127) throw new InvalidDataException();
            }
            aki.ThrowIfNotEmpty();
            authorityValue.ThrowIfNotEmpty();
            var sequence = Number(number);
            BigInteger? from = ext.TryGetValue("2.5.29.27", out var delta) ? Number(delta) : null;
            var scope = ReadScope(ext.GetValueOrDefault("2.5.29.28"));
            if (from >= sequence || removal && from == null || indirect && !scope.Indirect ||
                from != null && ext.ContainsKey("2.5.29.46")) throw new InvalidDataException();
            return new(Id(der), tbs, issuer, keyId, Id(authority.Span), sequence, from, issued, next,
                scope, revoked, rsa, hash, signature, der);
        }
    }
}
