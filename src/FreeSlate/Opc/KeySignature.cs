using System.Globalization;
using System.Text;

namespace FreeSlate.Opc;

/// <summary>
/// What an XML signature says of itself where it was made with an OpenPGP key (W3C XML Signature, 4.5.5): the key by its fingerprint,
/// mostly with its public part, and as its value a signature of OpenPGP. Files of LibreOffice were what this was written after: the
/// standard of OpenDocument says nothing of such ones.
/// </summary>
sealed class KeySignature
{
    readonly SignatureTrust trust;
    readonly OpenPgpKey? carried;
    OpenPgpSignature? signature;
    OpenPgpPart? part;

    /// <param name="data">The element PGPData.</param>
    /// <param name="tries">How often keys may still be tried for the signatures of the file.</param>
    public KeySignature(SignedElement data, SignatureTrust trust, SignatureTries tries)
    {
        this.trust = trust;
        try
        {
            if (SignatureReader.Bytes(data.Child("PGPKeyPacket")?.Text) is { Length: > 0 } bytes)
                carried = OpenPgpKey.Carried(bytes, tries);
        }
        catch (Exception e) when (e is InvalidDataException or NotSupportedException)
        {
            // The host may know the key.
        }
    }

    /// <summary>The key the signature was made with; null while that is not known.</summary>
    public OpenPgpKey? Key { get; private set; }

    /// <summary>When it was made, as the key's holder signed it.</summary>
    public DateTimeOffset? Time => signature?.Made;

    /// <summary>Finds the key and holds the signature against what it signs.</summary>
    /// <param name="signed">What was signed.</param>
    /// <param name="value">The signature, as OpenPGP has it.</param>
    public void Check(byte[] signed, byte[] value, List<string> unknown, List<string> changed)
    {
        const string Broken = "The signature was not made with the OpenPGP key it names, or it was changed.";
        // Of a broken signature it is only known whose it is said to be.
        Key = carried;
        try
        {
            if (OpenPgpArmor.Read(value).SelectMany(OpenPgpPacket.Read).FirstOrDefault(p => p.Kind == OpenPgpPacket.Signature) is not { Body: { } body })
            {
                changed.Add(Broken);
                return;
            }
            signature = new OpenPgpSignature(body);
        }
        catch (InvalidDataException)
        {
            changed.Add(Broken);
            return;
        }
        catch (NotSupportedException)
        {
            unknown.Add("The signature is made in a way that is not known.");
            return;
        }
        var maker = signature.Fingerprint ?? signature.Id;
        // The host's own copy of a key says more than the one that came with the file: that it was taken back, for one.
        Key = trust.Keys.FirstOrDefault(k => k.Find(maker) != null) ?? (carried?.Find(maker) != null ? carried : null);
        part = Key?.Find(maker);
        if (part == null)
            unknown.Add($"The OpenPGP key the signature was made with is not known{(maker == null ? "" : ": " + Convert.ToHexString(maker))}.");
        else if (signature.Kind != OpenPgpSignature.OfBytes || !signature.IsKnown || part.Material is not { Signs: true })
            unknown.Add("The signature is made in a way that is not known.");
        else if (!signature.Holds(part, signed))
            changed.Add(Broken);
    }

    /// <summary>Whether the digest a signature names its certificate by means the key: LibreOffice writes the fingerprint in its place, as text.</summary>
    public bool Is(byte[] said) => Encoding.ASCII.GetString(said).TrimEnd('\0') is var text && text.Length % 2 == 0 && text.All(char.IsAsciiHexDigit) && Key?.Find(Convert.FromHexString(text)) != null;

    /// <summary>
    /// What is to be said of the signer: the key has to be good at the time, made for signing and its holder's, and to be one the host
    /// knows.
    /// </summary>
    public SignatureState Vouched(List<string> findings)
    {
        var (key, used, time) = (Key!, part!, trust.Time ?? DateTimeOffset.UtcNow);
        var known = trust.Keys.FirstOrDefault(k => k.Fingerprint == key.Fingerprint);
        if ((key.Against(used) ?? known?.Against(null)) is { } against)
        {
            findings.Add(against);
            return SignatureState.Untrusted;
        }
        if (!key.IsToSign(used))
        {
            findings.Add("The OpenPGP key is not meant for signing.");
            return SignatureState.Untrusted;
        }
        DateTimeOffset?[] ends = [key.Ends(used), known?.Expires, signature!.Life is { } life ? signature.Made?.AddSeconds(life) : null];
        if (ends.Min() is { } end && (end < time || end < signature.Made))
        {
            findings.Add($"The OpenPGP key or the signature was good until {end.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)}.");
            return SignatureState.Expired;
        }
        // Nor can it have signed before there was one.
        if (used.Created > time || used.Created > signature.Made)
        {
            findings.Add($"The OpenPGP key is not good before {used.Created.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)}.");
            return SignatureState.Expired;
        }
        if (known != null)
            return SignatureState.Valid;
        findings.Add("Nobody who is trusted knows the OpenPGP key: it came with the file.");
        return SignatureState.Untrusted;
    }
}
