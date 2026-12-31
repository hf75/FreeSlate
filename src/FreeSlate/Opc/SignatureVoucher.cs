using System.Globalization;

namespace FreeSlate.Opc;

/// <summary>
/// Says of the one who signed what there is to be said: the certificate has to be good at the time and meant for what was done with it, and
/// one the host trusts has to have given it, itself or through others that it gave theirs.
/// </summary>
sealed class SignatureVoucher(SignatureTrust trust, SignatureTries tries)
{
    /// <param name="others">Certificates that came along with the signature.</param>
    /// <param name="stamp">An authority's word that the signature was there at a time.</param>
    /// <param name="findings">Gets what speaks against the signer.</param>
    /// <param name="purpose">What a certificate that names purposes has to be given for; null for no matter what.</param>
    public SignatureState Of(SignerCertificate signer, IReadOnlyList<SignerCertificate> others, TimeStampToken? stamp, List<string> findings, string? purpose = null)
    {
        var time = trust.Time ?? DateTimeOffset.UtcNow;
        // Where a trusted authority saw the signature earlier, it is enough that the certificate was good then.
        if (stamp != null && stamp.Time < time && stamp.IsMeant && stamp.Service.Covers(time) && Chained(stamp.Service, stamp.Others, time))
            time = stamp.Time;
        if (!signer.Covers(time))
        {
            var end = time < signer.NotBefore ? signer.NotBefore : signer.NotAfter;
            findings.Add($"The certificate {(time < signer.NotBefore ? "is not good before" : "was good until")} {end.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)}.");
            return SignatureState.Expired;
        }
        // A key for something else says nothing about who agreed (RFC 5280, 4.2.1.3: digitalSignature or nonRepudiation). What
        // Excel makes of one that a trusted authority gave could not be measured.
        if (signer.Usage is { } usage && (usage & 0xC0) == 0 || purpose != null && signer.Purposes is { Count: > 0 } purposes && !purposes.Contains(purpose))
        {
            findings.Add("The certificate is not meant for signing.");
            return SignatureState.Untrusted;
        }
        if (Chained(signer, others, time))
            return SignatureState.Valid;
        findings.Add("Nobody who is trusted gave the certificate.");
        return SignatureState.Untrusted;
    }

    /// <summary>Whether one the host trusts gave a certificate, itself or through others that it gave theirs.</summary>
    bool Chained(SignerCertificate signer, IReadOnlyList<SignerCertificate> others, DateTimeOffset time)
    {
        var issuers = trust.Roots.Concat(trust.Others).Concat(others).ToList();
        var waiting = new Stack<(SignerCertificate Certificate, int Between)>();
        var seen = new HashSet<SignerCertificate>();
        waiting.Push((signer, 0));
        while (!signer.Unknown && waiting.TryPop(out var at))
        {
            if (trust.Roots.Any(r => r.Same(at.Certificate)))
                return true;
            foreach (var issuer in issuers)
            {
                // A file could bring certificates enough to keep a machine busy.
                if (at.Between > 8 || seen.Contains(issuer) || !issuer.Names(at.Certificate) || issuer.Unknown || !issuer.Covers(time) || !tries.Take() || !issuer.Gave(at.Certificate, at.Between))
                    continue;
                seen.Add(issuer);
                waiting.Push((issuer, at.Between + 1));
            }
        }
        return false;
    }
}
