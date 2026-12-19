using System.Text.Json;
using System.Text.Json.Serialization;
using FreeSlate;

// Local constraints for an explicitly reviewed policy version. Only a
// caller-supplied JSON file is accepted. No URI in SignedData is opened.
static class PdfPadesRules
{
    [JsonUnmappedMemberHandling(JsonUnmappedMemberHandling.Disallow)]
    sealed record Rule(string Id, string DigestAlgorithm, string DigestHex, string[] Signers,
        string[] Digests, string[]? Commitments = null, bool RequireRevocation = true,
        bool RequireSignatureTimestamp = false, bool RequireContentTimestamp = false,
        string[]? SupersededSeedValues = null);

    public static void Add(string path, Dictionary<string,PdfPadesPolicy> rules, ref int budget)
    {
        using var file = File.OpenRead(path);
        if (rules.Count >= 128 || file.Length is < 2 or > 131072 || file.Length > budget)
            throw new InvalidDataException("Invalid explicit policy count or size.");
        var bytes = new byte[file.Length];
        budget -= bytes.Length;
        file.ReadExactly(bytes);
        Rule? rule;
        try
        {
            rule = JsonSerializer.Deserialize<Rule>(bytes,new JsonSerializerOptions
            {
                AllowDuplicateProperties = false, MaxDepth = 5
            });
        }
        catch (JsonException ex) { throw new InvalidDataException("Invalid signature policy file.",ex); }
        if (rule == null || string.IsNullOrEmpty(rule.Id) ||
            rule.Signers is not { Length: >0 and <=128 } || rule.Signers.Any(s=>s is not { Length: 64 } || !s.All(Uri.IsHexDigit)) ||
            rule.Digests is not { Length: >0 and <=16 } || rule.Digests.Any(s=>s is not ("SHA1" or "RIPEMD160" or
                "SHA256" or "SHA384" or "SHA512" or "SHA3-256" or "SHA3-384" or "SHA3-512" or "SHAKE256")) ||
            rule.Commitments is { Length: 0 or >128 } || rule.Commitments?.Any(string.IsNullOrEmpty)==true)
            throw new InvalidDataException("Expected explicit signature policy ID, signers and digest algorithms.");
        bool Evaluate(PdfSignatureChain chain) =>
            chain.Signature.Pades is { Policy.Qualifiers.Count: 0, HasCommitmentQualifiers:false } pades &&
            rule.Signers.Contains(chain.Signature.CertificateSha256,StringComparer.OrdinalIgnoreCase) &&
            rule.Digests.Contains(chain.Signature.DigestAlgorithm) &&
            (rule.Commitments == null || pades.CommitmentType != null && rule.Commitments.Contains(pades.CommitmentType)) &&
            (!rule.RequireRevocation || chain.Revocation is "Good" or "NotListed") &&
            (!rule.RequireSignatureTimestamp || chain.HasVerifiedTimestamp) &&
            (!rule.RequireContentTimestamp || chain.ContentTimestamp is
                { Chain:"Valid", PolicyStatus:"Satisfied", TimestampPolicyStatus:"Satisfied", Revocation:"Good" or "NotListed" });
        if (!rules.TryAdd(rule.Id,new(rule.DigestAlgorithm,rule.DigestHex,Evaluate)
            { SupersededSeedValues = rule.SupersededSeedValues ?? [] }))
            throw new InvalidDataException("Duplicate explicit policy.");
    }
}
