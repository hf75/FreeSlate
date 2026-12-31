using System.Globalization;
using System.Text;

namespace FreeSlate.Opc;

/// <summary>
/// Reads one signature made of XML (W3C XML Signature; ETSI XAdES), whatever kind of file it stands in: whose it is,
/// whether it signs what it names, who vouches for the signer, and what the signer said. What it names beside its own
/// objects, and what has to be signed, the kind of file knows.
/// </summary>
/// <param name="tries">How often keys may still be tried for the signatures of the file.</param>
abstract class SignatureReader(SignatureTrust trust, SignatureTries tries)
{
    /// <summary>Whom to trust, and how often keys may still be tried.</summary>
    protected readonly SignatureTrust Trust = trust;
    protected readonly SignatureTries Tries = tries;

    public const string Dsig = "http://www.w3.org/2000/09/xmldsig#";

    /// <summary>The largest signature read, how many of them and how many references: more no program writes, and reading them would take a file's reader hostage.</summary>
    public const int Largest = 32 << 20, Most = 100, References = 100_000;

    /// <summary>What speaks against the signature: what is not as it was signed, and what of the signature is not known.</summary>
    protected readonly List<string> changed = [], unknown = [];

    /// <summary>The parts of the file that are signed.</summary>
    protected readonly List<string> signed = [];

    /// <summary>The objects of the signature it signs itself: only what they say was said by the signer.</summary>
    protected readonly List<SignedElement> objects = [];

    readonly Dictionary<string, SignedElement?> named = new(StringComparer.Ordinal);
    int references;

    /// <summary>The part of the file that is the signature.</summary>
    protected abstract string Part { get; }

    /// <summary>What is to be said of a signature that cannot be read.</summary>
    protected virtual PackageSignature Unread(string finding) => new() { State = SignatureState.Unreadable, Part = Part, Findings = [finding] };

    /// <summary>Judges the signature.</summary>
    protected PackageSignature Judge(SignedElement root)
    {
        foreach (var element in root.All())
        {
            // An object two elements claim to be could be one for the judge and the other for the reader.
            if (element["Id"] is { } id && !named.TryAdd(id, element))
                named[id] = null;
        }
        var key = Key(root);
        var others = new List<SignerCertificate>();
        var certificate = key == null ? Signer(root, out others) : null;
        Info(root, certificate, key);
        var state = unknown.Count > 0 ? SignatureState.Unreadable : changed.Count > 0 ? SignatureState.Changed : SignatureState.Valid;
        var findings = new List<string>([.. unknown, .. changed]);
        var stamp = Stamp(root);
        if (state == SignatureState.Valid)
            state = key != null ? key.Vouched(findings) : Vouched(certificate!, others, stamp, findings);
        return Told(certificate, key, state, findings, stamp);
    }

    /// <summary>The stamp of an authority for the time the signature was there at, which stands beside what was signed (XAdES-T); null where there is none that holds.</summary>
    static TimeStampToken? Stamp(SignedElement root)
    {
        if (root.Child("SignatureValue") is not { } value)
            return null;
        foreach (var stamp in root.All().Where(e => e.Name == "SignatureTimeStamp" && e.Space.StartsWith("http://uri.etsi.org/", StringComparison.Ordinal)).Take(5))
        {
            var form = stamp.Child("CanonicalizationMethod", Dsig);
            if (form != null && !CanonicalXml.Knows(form["Algorithm"]) || Bytes(stamp.Elements.FirstOrDefault(e => e.Name == "EncapsulatedTimeStamp")?.Text) is not { } token)
                continue;
            if (TimeStampToken.Read(token, CanonicalXml.Of(value, form?["Algorithm"] ?? CanonicalXml.Inclusive, Listed(form))) is { } held)
                return held;
        }
        return null;
    }

    /// <summary>What a signature says of the OpenPGP key it was made with; null for one made with a certificate, as those in files of Office are.</summary>
    protected virtual KeySignature? Key(SignedElement root) => null;

    /// <summary>The certificates the file keeps for the signature elsewhere than in it.</summary>
    protected virtual IEnumerable<byte[]> Kept() => [];

    /// <summary>The certificate whose key made the signature, and the others that came with it.</summary>
    SignerCertificate? Signer(SignedElement root, out List<SignerCertificate> others)
    {
        var all = new List<SignerCertificate>();
        foreach (var data in root.Children("KeyInfo").SelectMany(k => k.Children("X509Data")).SelectMany(d => d.Children("X509Certificate")).Take(50))
            Take(data.Text);
        var own = all.Count;
        // A package may keep the certificate in a part of its own.
        foreach (var bytes in Kept())
            Add(bytes);
        own = own == 0 ? all.Count : own;
        foreach (var value in root.All().Where(e => e.Name == "EncapsulatedX509Certificate").Take(50))
            Take(value.Text);
        others = all;
        // The signer's is the one the signature names by its digest where there are several.
        return own == 0 ? null : Digested(root.All()) is { } said && all.Take(own).FirstOrDefault(c => Is(c, said)) is { } meant ? meant : Usual(root, all[..own]);

        void Take(string text)
        {
            if (Bytes(text) is { } bytes)
                Add(bytes);
        }

        void Add(byte[] bytes)
        {
            try { all.Add(new SignerCertificate(bytes)); }
            catch (InvalidDataException) { }
        }
    }

    /// <summary>The signer's certificate among several where the signature does not name it by its digest: the first.</summary>
    protected virtual SignerCertificate Usual(SignedElement root, List<SignerCertificate> own) => own[0];

    /// <summary>The digest by which some of a signature's elements name its certificate (XAdES, SigningCertificate); null where they name none, or in a way that is not known.</summary>
    protected static (string Hash, byte[] Digest)? Digested(IEnumerable<SignedElement> elements)
    {
        var named = elements.FirstOrDefault(e => e.Name is "SigningCertificate" or "SigningCertificateV2")?.Elements.FirstOrDefault()?.Elements.FirstOrDefault(e => e.Name == "CertDigest");
        return named?.Child("DigestMethod", Dsig)?["Algorithm"] is { } method && Hash(method) is { } hash && Bytes(named.Child("DigestValue", Dsig)?.Text) is { } digest ? (hash, digest) : null;
    }

    protected static bool Is(SignerCertificate certificate, (string Hash, byte[] Digest) said) => SignerCertificate.Hash(said.Hash, certificate.Bytes.ToArray()).AsSpan().SequenceEqual(said.Digest);

    /// <summary>The signed information: that the signer's key signed it, and that all it names is as it says.</summary>
    void Info(SignedElement root, SignerCertificate? certificate, KeySignature? key)
    {
        if (root.Child("SignedInfo") is not { } info || Bytes(root.Child("SignatureValue")?.Text) is not { } value)
        {
            unknown.Add("The signature signs nothing.");
            return;
        }
        var form = info.Child("CanonicalizationMethod");
        var method = info.Child("SignatureMethod")?["Algorithm"];
        if (key != null)
        {
            // What the method says does not count here: LibreOffice writes the one of RSA whatever the key is, and the signature says it itself.
            if (!CanonicalXml.Knows(form?["Algorithm"]))
                unknown.Add("The signature is made in a way that is not known.");
            else
                key.Check(CanonicalXml.Of(info, form!["Algorithm"]!, Listed(form)), value, unknown, changed);
        }
        else if (certificate == null)
            unknown.Add("The signature has no certificate.");
        else if (!CanonicalXml.Knows(form?["Algorithm"]) || Method(method) is not var (family, hash))
            unknown.Add("The signature is made in a way that is not known.");
        else if ((family == "rsa" ? !certificate.IsRsa : !certificate.IsCurve) || !certificate.Verifies(hash, CanonicalXml.Of(info, form!["Algorithm"]!, Listed(form)), value))
            changed.Add("The signature was not made with the certificate it has, or it was changed.");
        foreach (var reference in info.Children("Reference"))
        {
            if (Check(reference) is { } element)
                objects.Add(element);
        }
        Rest(certificate, key);
    }

    /// <summary>What is to be checked beyond what the signed information names: what its objects name, and that all is signed that has to be.</summary>
    protected abstract void Rest(SignerCertificate? certificate, KeySignature? key);

    /// <summary>Holds what a reference names against its digest; the element, where it names one of the signature.</summary>
    protected SignedElement? Check(SignedElement reference)
    {
        if (++references > References)
        {
            if (references == References + 1)
                unknown.Add("The signature names more parts than files have.");
            return null;
        }
        var uri = reference["URI"];
        if (uri == null || Hash(reference.Child("DigestMethod")?["Algorithm"]) is not { } hash || Bytes(reference.Child("DigestValue")?.Text) is not { } digest)
        {
            unknown.Add($"What the signature says of {uri ?? "a part"} is not known.");
            return null;
        }
        var transforms = reference.Child("Transforms")?.Children("Transform").ToList() ?? [];
        if (!uri.StartsWith('#'))
        {
            Check(uri, hash, digest, transforms);
            return null;
        }
        if (named.GetValueOrDefault(uri[1..]) is not { } element)
        {
            changed.Add($"The signature has no object {uri[1..]}, or more than one.");
            return null;
        }
        if (transforms.Count > 1 || transforms.Exists(t => !CanonicalXml.Knows(t["Algorithm"])))
        {
            unknown.Add($"The object {uri[1..]} is signed in a way that is not known.");
            return null;
        }
        var bytes = transforms.Count == 0 ? CanonicalXml.Of(element) : CanonicalXml.Of(element, transforms[0]["Algorithm"]!, Listed(transforms[0]));
        if (!Is(bytes) && !Is(OneSign(bytes)))
            changed.Add($"The object {uri[1..]} of the signature was changed.");
        return element;

        bool Is(byte[] form) => SignerCertificate.Hash(hash, form).AsSpan().SequenceEqual(digest);

        // Office takes every end of a line for one sign, a carriage return too that is written as such, which the canonical form keeps (measured).
        static byte[] OneSign(byte[] form) => Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(form).Replace("&#xD;\n", "\n", StringComparison.Ordinal).Replace("&#xD;", "\n", StringComparison.Ordinal));
    }

    /// <summary>Holds a part of the file against its digest.</summary>
    protected abstract void Check(string uri, string hash, byte[] digest, List<SignedElement> transforms);

    /// <summary>
    /// What is to be said of the signer: the certificate has to be good at the time, and one the host trusts has to have given
    /// it, itself or through others that it gave theirs.
    /// </summary>
    SignatureState Vouched(SignerCertificate signer, List<SignerCertificate> others, TimeStampToken? stamp, List<string> findings)
    {
        var time = Trust.Time ?? DateTimeOffset.UtcNow;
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
        if (signer.Usage is { } usage && (usage & 0xC0) == 0)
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
        var issuers = Trust.Roots.Concat(Trust.Others).Concat(others).ToList();
        var waiting = new Stack<(SignerCertificate Certificate, int Between)>();
        var seen = new HashSet<SignerCertificate>();
        waiting.Push((signer, 0));
        while (!signer.Unknown && waiting.TryPop(out var at))
        {
            if (Trust.Roots.Any(r => r.Same(at.Certificate)))
                return true;
            foreach (var issuer in issuers)
            {
                // A file could bring certificates enough to keep a machine busy.
                if (at.Between > 8 || seen.Contains(issuer) || !issuer.Names(at.Certificate) || issuer.Unknown || !issuer.Covers(time) || !Tries.Take() || !issuer.Gave(at.Certificate, at.Between))
                    continue;
                seen.Add(issuer);
                waiting.Push((issuer, at.Between + 1));
            }
        }
        return false;
    }

    /// <summary>What the signer said in the words of the kind of file, beside those of XAdES.</summary>
    protected readonly record struct Words(string? Time = null, string? Comment = null, string? Text = null, byte[]? Picture = null, string? Line = null, IEnumerable<string?>? Address = null);

    /// <param name="said">The elements of the signed objects.</param>
    protected abstract Words Own(List<SignedElement> said);

    /// <summary>Whether the signature is one of the file's macros alone.</summary>
    protected virtual SignatureScope Scope => SignatureScope.Document;

    /// <summary>What the signed objects tell of the signing.</summary>
    PackageSignature Told(SignerCertificate? certificate, KeySignature? key, SignatureState state, List<string> findings, TimeStampToken? stamp)
    {
        var said = objects.SelectMany(o => o.All()).ToList();
        var own = Own(said);
        var commitment = Said("CommitmentTypeId") is null ? null : said.First(e => e.Name == "CommitmentTypeId");
        var identifier = commitment?.Child("Identifier")?.Text.Trim();
        var place = said.FirstOrDefault(e => e.Name is "SignatureProductionPlace" or "SignatureProductionPlaceV2");
        return new PackageSignature
        {
            State = state, Part = Part, Findings = findings, Certificate = certificate, Key = key?.Key, SignedParts = signed, Scope = Scope,
            Time = key?.Time ?? When(Said("SigningTime") ?? own.Time), Comment = Filled(own.Comment), Text = Filled(own.Text), Picture = own.Picture ?? [],
            Line = Guid.TryParse(own.Line, out var line) ? line : null,
            Commitment = identifier == null ? SignatureCommitment.None : identifier[(identifier.LastIndexOf('#') + 1)..] switch
            {
                "ProofOfOrigin" => SignatureCommitment.CreatedAndApproved, "ProofOfApproval" => SignatureCommitment.Approved, "ProofOfCreation" => SignatureCommitment.Created,
                _ => SignatureCommitment.Other,
            },
            CommitmentText = Filled(commitment?.Child("Description")?.Text) ?? identifier,
            Role = Filled(Said("ClaimedRole")),
            Place = Filled(string.Join(", ", (own.Address ?? []).Concat(place?.Elements.Select(e => e.Text) ?? []).Select(t => t?.Trim()).Where(t => !string.IsNullOrEmpty(t)))),
            Stamped = stamp?.Time, StampedBy = stamp?.Service,
        };

        // The elements of XAdES have the namespace of its version, those of the kind of file its own.
        string? Said(string name) => said.FirstOrDefault(e => e.Name == name && e.Space.StartsWith("http://uri.etsi.org/", StringComparison.Ordinal))?.Text;

        static string? Filled(string? text) => string.IsNullOrWhiteSpace(text) ? null : text;
    }

    /// <summary>A time as signatures write it: OpenDocument's have parts of seconds to the ninth digit, the older ones behind a comma.</summary>
    static DateTimeOffset? When(string? text)
    {
        if (text?.Trim() is { Length: > 19 } precise && precise[19] is '.' or ',')
        {
            var end = 20;
            while (end < precise.Length && char.IsAsciiDigit(precise[end]))
                end++;
            text = precise[..19] + "." + precise[20..Math.Min(end, 27)] + precise[end..];
        }
        return DateTimeOffset.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out var when) ? when : null;
    }

    protected static IReadOnlyList<string>? Listed(SignedElement? form) =>
        form?.Elements.FirstOrDefault(e => e.Name == "InclusiveNamespaces")?["PrefixList"] is { } list ? [.. list.Split(' ', 65, StringSplitOptions.RemoveEmptyEntries).Take(64).Select(p => p == "#default" ? "" : p)] : null;

    /// <summary>The name of a digest its address stands for; null for one that is not known.</summary>
    protected static string? Hash(string? method) => method switch
    {
        Dsig + "sha1" => "SHA1",
        "http://www.w3.org/2001/04/xmlenc#sha256" => "SHA256",
        "http://www.w3.org/2001/04/xmldsig-more#sha384" => "SHA384",
        "http://www.w3.org/2001/04/xmlenc#sha512" => "SHA512",
        _ => null,
    };

    /// <summary>The kind of key and the digest a signature's method stands for.</summary>
    static (string Family, string Hash)? Method(string? method) => method switch
    {
        Dsig + "rsa-sha1" => ("rsa", "SHA1"),
        "http://www.w3.org/2001/04/xmldsig-more#rsa-sha256" => ("rsa", "SHA256"),
        "http://www.w3.org/2001/04/xmldsig-more#rsa-sha384" => ("rsa", "SHA384"),
        "http://www.w3.org/2001/04/xmldsig-more#rsa-sha512" => ("rsa", "SHA512"),
        "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha1" => ("ecdsa", "SHA1"),
        "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha256" => ("ecdsa", "SHA256"),
        "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha384" => ("ecdsa", "SHA384"),
        "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha512" => ("ecdsa", "SHA512"),
        _ => null,
    };

    protected internal static byte[]? Bytes(string? text)
    {
        if (text == null)
            return null;
        try { return Convert.FromBase64String(text); }
        catch (FormatException) { return null; }
    }
}

/// <summary>
/// How often keys may still be tried to find out who vouches for the signers of a file: its signatures together could otherwise ask for it
/// a million times. Three or four times are enough for one.
/// </summary>
sealed class SignatureTries
{
    int left = 300;

    /// <summary>Counts one more; false where there were enough.</summary>
    public bool Take() => left > 0 && left-- > 0;
}
