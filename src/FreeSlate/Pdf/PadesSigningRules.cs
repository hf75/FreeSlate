using FreeSlate.Pdf;

namespace FreeSlate;

public sealed partial class PdfDocument
{
    // A verified, explicit PAdES policy can supersede individual workflow
    // requirements. No policy can weaken a security handler, transform,
    // certificate constraint or another signature's permissions.
    static string? SeedPolicyEntry(string issue) => issue switch
    {
        "form.seedHandlerMismatch" => "Filter",
        "form.seedEncodingMismatch" => "SubFilter",
        "form.seedReasonMismatch" => "Reasons",
        "form.seedDigestMismatch" => "DigestMethod",
        "form.seedTimestampMissing" => "TimeStamp",
        _ => null
    };

    static string SeedRevisionPrefix(int revision) => $"Revision {revision}. ";

    sealed class PadesSigningRules
    {
        readonly PdfSigningIdentity? identity;
        readonly PdfSignaturePolicy rules;
        readonly PdfPadesPolicy? selected;

        internal PadesSigningRules(PdfSignatureRequest request, PdfSigningIdentity? signingIdentity)
        {
            identity = signingIdentity;
            rules = signingIdentity == null ? new() :
                new PdfSignaturePolicy { PadesPolicies = signingIdentity.PadesPolicies,
                    OcspResponses = signingIdentity.OcspResponses,
                    EvaluatePadesAssertion = signingIdentity.EvaluatePadesAssertion }.Snapshot();
            if (request.PadesPolicyId != null && (request.SubFilter != "ETSI.CAdES.detached" ||
                !rules.PadesPolicies.TryGetValue(request.PadesPolicyId, out selected)))
                throw new ArgumentException("Supply an explicit local policy and identity for the requested CAdES profile.");
        }

        internal bool Supersedes(string entry) =>
            selected?.SupersededSeedValues.Contains(entry, StringComparer.Ordinal) == true;

        internal void CheckSelection(PdfFile file, Dict seed, string? id)
        {
            if (file.Dictionary(seed.Get("Cert")) is not { } constraints ||
                file.Resolve(constraints.Get("SignaturePolicyOID")) is not byte[] required) return;
            if (selected == null || id != file.Text(required) ||
                file.Resolve(constraints.Get("SignaturePolicyHashAlgorithm")) is string algorithm &&
                    algorithm != selected.DigestAlgorithm ||
                file.Resolve(constraints.Get("SignaturePolicyHashValue")) is byte[] hash &&
                    Convert.ToHexString(hash) != selected.DigestHex)
                throw new InvalidOperationException("The selected signature policy does not match the field.");
        }

        // Re-evaluate the exact signed policy on each save using the supplied
        // roots, revocation data and independent verification clock. An unsigned
        // policy name or a seed value alone never supplies a decision.
        internal Dictionary<int,PdfPadesPolicy> Accepted(PdfDocument doc, CancellationToken token, out int assertions)
        {
            assertions = 0;
            Dictionary<int,PdfPadesPolicy> approved = [];
            if (identity == null || !doc.Signatures.Any(s => s.Pades?.Policy != null ||
                s.Pades?.ExternalAssertions.Count > 0)) return approved;
            var results = doc.VerifySignatureChains(identity.TrustAnchors, identity.VerificationTime,
                identity.Intermediates, identity.Crls, rules, token);
            static bool Verified(PdfSignatureChain check) => check is
                { Chain: "Valid", PolicyStatus: "Satisfied", Revocation: "Good" or "NotListed" };
            foreach (var result in results)
            {
                if (result.Signature.Pades is not { } profile ||
                    profile.Policy == null && profile.ExternalAssertions.Count == 0) continue;
                if (!Verified(result) || result.ContentTimestamp is { } content && !Verified(content) ||
                    result.SignatureTimestamps.Where((_, i) => i != result.SigningTimestampIndex).Any(s => !Verified(s)) ||
                    result.Signature.CoveredRevision is not int revision ||
                    profile.Policy is { } reference &&
                        (!rules.PadesPolicies.TryGetValue(reference.Id, out var policy) || !approved.TryAdd(revision, policy)))
                    throw new InvalidDataException("The signed policy, certificate path or timestamp was not accepted.");
                if (result.ExternalAssertionStatus == "AcceptedByCaller") assertions++;
            }
            return approved;
        }

        internal static PdfValidationReport Resolve(PdfValidationReport report, Dictionary<int,PdfPadesPolicy> approved,
            int assertions)
        {
            if (approved.Count + assertions == 0 ||
                assertions != report.Issues.Count(i => i.Code == "PadesExternalAssertion") ||
                approved.Count != report.Issues.Count(i => i.Code == "PadesPolicyRequired"))
                return report;
            bool Resolved(PdfValidationIssue issue)
            {
                if (issue.Severity != "Limitation") return false;
                if (issue.Code is "PadesPolicyRequired" or "PadesExternalAssertion") return true;
                if (SeedPolicyEntry(issue.Code) is not { } entry) return false;
                // The prefix is emitted by AppliedSeed for the signed save.
                // Repeated reports from other saves retain their own rules.
                return approved.Any(pair => issue.Message.StartsWith(SeedRevisionPrefix(pair.Key), StringComparison.Ordinal)
                    && pair.Value.SupersededSeedValues.Contains(entry, StringComparer.Ordinal));
            }
            return report with { Issues = report.Issues.Where(i => !Resolved(i)).ToArray() };
        }
    }
}
