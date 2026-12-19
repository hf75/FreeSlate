using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // A missing reason or inconsistent evidence cannot support an
    // exception for a timestamping certificate that has since been revoked.
    readonly record struct RevocationDetail(DateTimeOffset When, int Reason)
    {
        internal static RevocationDetail? Merge(RevocationDetail? left, RevocationDetail? right)
        {
            if (left == null || left == right) return right;
            if (right == null) return left;
            return new(left.Value.When < right.Value.When ? left.Value.When : right.Value.When, 0);
        }
    }

    sealed record EvidenceWindow(DateTimeOffset At, DateTimeOffset ObservedAt,
        IReadOnlyDictionary<string,DateTimeOffset> CaptureBounds, HashSet<string> SealedEvidence)
    {
        internal DateTimeOffset Expires { get; init; } = DateTimeOffset.MaxValue;

        // A signed time offers an independent upper bound for evidence
        // inside signed attributes. External capture times come only from
        // the caller. Issuance alone cannot prove when a list was captured.
        internal bool Available(string digest, DateTimeOffset issued)
        {
            var captured = ObservedAt;
            if (CaptureBounds.TryGetValue(digest, out var supplied) && supplied < captured) captured = supplied;
            if (SealedEvidence.Contains(digest) && At < captured) captured = At;
            return issued <= captured && captured < Expires;
        }
    }

    static bool ReliableTimestamp(PdfSignatureChain current)
    {
        if (current.Chain != "Valid" || current.PolicyStatus != "Satisfied" ||
            current.TimestampPolicyStatus != "Satisfied" || current.Signature.ImprintMatches != true ||
            current.Signature.TimestampUtc is not DateTimeOffset instant) return false;
        // ISO 32000-2 12.8.3.4.8. Check the TSA and every issuing CA
        // against current evidence before using a token as a clock.
        foreach (var node in current.Path.SkipLast(1))
        {
            if (node.Revocation is "Good" or "NotListed") continue;
            if (node.Revocation != "Revoked" || node.RevocationReason is not (3 or 4 or 5 or 6 or 9 or 10) ||
                node.RevokedAtUtc is not DateTimeOffset revoked || revoked <= instant)
                return false;
        }
        return true;
    }

    static PdfSignatureChain VerifyAtSignatureTime(PdfSignatureChain current, CmsPathInput input,
        IReadOnlyList<PdfSignatureChain> stamps, Dictionary<string,X509Certificate2> roots, PathEvidence material,
        DateTimeOffset observed, PdfSignaturePolicy rules, ref int remaining, CancellationToken token)
    {
        bool uncertain = false;
        foreach (var (stamp, index) in stamps.Select((s, i) => (s, i)).OrderBy(t => t.s.Signature.TimestampUtc))
        {
            token.ThrowIfCancellationRequested();
            if (!ReliableTimestamp(stamp) || stamp.Signature.TimestampUtc is not DateTimeOffset instant ||
                instant > observed || input.TimestampPaths[index] is not { } tsa) continue;
            if ((remaining -= 2) < 0)
                return current with { PolicyStatus = "NotChecked", Findings = [..current.Findings, "CertificateCheckLimit"] };
            var window = new EvidenceWindow(instant, observed, rules.EvidenceCaptureBounds, []);
            var proof = CheckPath(stamp.Signature, tsa, roots, material, instant, rules, token, window);
            if (proof.Chain != "Valid" || proof.PolicyStatus != "Satisfied" ||
                proof.Revocation is not ("Good" or "NotListed"))
            {
                uncertain = true;
                continue;
            }
            if (rules.UseEmbeddedEvidence)
                foreach (var bytes in input.SignedCrls.Concat(input.SignedOcsp))
                    window.SealedEvidence.Add(Convert.ToHexString(SHA256.HashData(bytes.Span)));
            // Rebuild the signer path at the proven instant. In particular,
            // a time from the untrusted M entry cannot advance this clock.
            var prior = CheckPath(current.Signature, input, roots, material, instant, rules, token, window);
            return prior with { SigningTimestampProof = proof, SigningTimestampIndex = index };
        }
        if (!uncertain) return current;
        return current with { PolicyStatus = current.PolicyStatus == "Rejected" ? "Rejected" : "NotChecked",
            Findings = [..current.Findings, "PadesTimestampStatusIncomplete"] };
    }
}
