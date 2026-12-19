using System.Security.Cryptography.X509Certificates;
using System.Text.Json;
using System.Text.Json.Serialization;
using FreeSlate;

// Local approval of exact assertion values for one named signer. This is
// an opt-in profile, never a generic authority for arbitrary claim types.
static class PdfAssertionProfile
{
    [JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
    sealed record Rule(string Kind, string? TypeId, string Sha256, byte[]? Authority = null);

    [JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
    sealed record Profile(string Signer, Rule[] Assertions);

    internal static PdfPadesAssertionEvaluator? Load(string? path)
    {
        if (path == null) return null;
        using var stream = File.OpenRead(path);
        if (stream.Length is < 2 or > 262144) throw new InvalidDataException("Invalid local assertion profile length.");
        var bytes = new byte[stream.Length];
        stream.ReadExactly(bytes);
        Profile? profile;
        try
        {
            profile = JsonSerializer.Deserialize<Profile>(bytes, new JsonSerializerOptions
                { AllowDuplicateProperties = false, MaxDepth = 5 });
        }
        catch (JsonException ex) { throw new InvalidDataException("Invalid local assertion profile.", ex); }
        static bool Digest(string? value) => value is { Length: 64 } && value.All(Uri.IsHexDigit);
        if (profile == null || !Digest(profile.Signer) || profile.Assertions is not { Length: > 0 and <= 128 })
            throw new InvalidDataException("Expected a signer and bounded list of approved assertion digests.");
        var accepted = new Dictionary<(string Kind, string? TypeId, string Digest),Rule>();
        foreach (var item in profile.Assertions)
        {
            if (item == null || !Digest(item.Sha256) ||
                item.Kind is not ("AttributeCertificate" or "OtherAttributeCertificate" or "SignedAssertion" or "SignedAttribute") ||
                (item.Kind == "AttributeCertificate"
                    ? item.Authority is not { Length: > 0 and <= 65536 } || item.TypeId != null
                    : item.Authority != null || item.TypeId is not { Length: > 0 and <= 1024 }) ||
                !accepted.TryAdd((item.Kind, item.TypeId, item.Sha256.ToUpperInvariant()), item))
                throw new InvalidDataException("Invalid or duplicate assertion rule.");
        }
        return (signed, descriptor, encoded, token) =>
        {
            token.ThrowIfCancellationRequested();
            if (!profile.Signer.Equals(signed.Signature.CertificateSha256, StringComparison.OrdinalIgnoreCase)) return false;
            if (!accepted.TryGetValue((descriptor.Kind, descriptor.TypeId, descriptor.Sha256), out var rule))
            {
                if (accepted.Keys.Any(key => key.Kind == descriptor.Kind && key.TypeId == descriptor.TypeId)) return false;
                return null;
            }
            if (rule.Authority == null) return true;
            using var issuer = X509CertificateLoader.LoadCertificate(rule.Authority);
            return issuer.RawDataMemory.Span.SequenceEqual(rule.Authority) &&
                descriptor.MatchesAttributeAuthority(issuer, signed.VerificationTimeUtc);
        };
    }
}
