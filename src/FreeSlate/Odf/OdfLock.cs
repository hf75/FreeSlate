using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Odf;

/// <summary>A key a file is enciphered with, and what its manifest says of it.</summary>
/// <param name="Bytes">The key.</param>
/// <param name="Derived">What is said at each entry: how whoever opens it comes by the key.</param>
/// <param name="Sent">What is said once, before the entries: the key itself, encrypted for those who are to have it.</param>
readonly record struct OdfKey(byte[] Bytes, XElement[] Derived, XElement[] Sent);

/// <summary>
/// What a file of OpenDocument is encrypted with when it is saved: a password, or a key made for this file alone, which stands in it
/// encrypted for each of those who are to open it (ODF 1.3 part 2, 3.4 and 4.8).
/// </summary>
sealed class OdfLock
{
    readonly string? password;
    readonly IReadOnlyList<OpenPgpKey> recipients = [];

    OdfLock(string password) => this.password = password;

    OdfLock(IReadOnlyList<OpenPgpKey> recipients) => this.recipients = recipients;

    /// <summary>A password; null for none.</summary>
    public static OdfLock? Of(string? password) => string.IsNullOrEmpty(password) ? null : new OdfLock(password);

    /// <summary>The keys of those who are to open the file.</summary>
    public static OdfLock For(IEnumerable<OpenPgpKey> recipients) => new([.. recipients.DistinctBy(r => r.Fingerprint, StringComparer.Ordinal)]);

    /// <summary>Makes a new key.</summary>
    /// <param name="whole">Whether the package is enciphered as a whole, which LibreOffice does since 2024.</param>
    /// <param name="version">The version the manifest names.</param>
    /// <exception cref="InvalidOperationException">A recipient's key encrypts nothing, or is no longer good.</exception>
    public OdfKey New(bool whole, string version)
    {
        var (m, own) = (OdfNs.Manifest, OdfNs.Loext);
        if (password == null)
        {
            var key = RandomNumberGenerator.GetBytes(32);
            // The standard has words for it since version 1.3; for the files of the one before LibreOffice has its own.
            var standard = string.CompareOrdinal(version, "1.3") >= 0;
            var sent = recipients.Select(r => Sent(r, key, standard ? m : own, standard ? "keyinfo" : "KeyInfo")).ToArray();
            return new OdfKey(key, [new XElement(m + "key-derivation", new XAttribute(m + "key-derivation-name", OdfCrypto.Sent))], standard ? sent : [new XElement(own + "keyinfo", sent)]);
        }
        var (start, salt) = (SHA256.HashData(Encoding.UTF8.GetBytes(password)), RandomNumberGenerator.GetBytes(16));
        XElement Start(string name) => new(m + "start-key-generation", new XAttribute(m + "start-key-generation-name", name), new XAttribute(m + "key-size", 32));
        if (!whole)
        {
            const int Rounds = 100_000;
            return new OdfKey(Rfc2898DeriveBytes.Pbkdf2(start, salt, Rounds, HashAlgorithmName.SHA1, 32),
                [
                    new XElement(m + "key-derivation", new XAttribute(m + "key-derivation-name", "PBKDF2"), new XAttribute(m + "key-size", 32), new XAttribute(m + "iteration-count", Rounds), new XAttribute(m + "salt", Convert.ToBase64String(salt))),
                    Start("http://www.w3.org/2000/09/xmldsig#sha256"),
                ], []);
        }
        const int Passes = 3, Memory = 1 << 16, Lanes = 4;
        return new OdfKey(Argon2.Id(start, salt, Passes, Memory, Lanes, 32),
            [
                Start("http://www.w3.org/2001/04/xmlenc#sha256"),
                new XElement(m + "key-derivation", new XAttribute(m + "key-derivation-name", "urn:org:documentfoundation:names:experimental:office:manifest:argon2id"),
                    new XAttribute(own + "argon2-iterations", Passes), new XAttribute(own + "argon2-memory", Memory), new XAttribute(own + "argon2-lanes", Lanes),
                    new XAttribute(m + "salt", Convert.ToBase64String(salt)), new XAttribute(m + "key-size", 32)),
            ], []);
    }

    /// <summary>
    /// The key of a file encrypted for the holder of another, as LibreOffice writes it: it names RSA whatever kind of key that is, since the
    /// message itself says how it is encrypted, and the fingerprint where the standard has the key's packet, too.
    /// </summary>
    static XElement Sent(OpenPgpKey recipient, byte[] key, XNamespace space, string info)
    {
        var name = Convert.ToBase64String([.. Encoding.ASCII.GetBytes(recipient.Fingerprint), 0]);
        return new XElement(space + "encrypted-key", new XElement(space + "encryption-method", new XAttribute(space + "PGPAlgorithm", "http://www.w3.org/2001/04/xmlenc#rsa-oaep-mgf1p")),
            new XElement(space + info, new XElement(space + "PGPData", new XElement(space + "PGPKeyID", name), new XElement(space + "PGPKeyPacket", name))),
            new XElement(space + "CipherData", new XElement(space + "CipherValue", Convert.ToBase64String(OpenPgpMessage.Close(key, recipient)))));
    }
}

/// <summary>
/// The key of a file as its manifest has it, encrypted for each of those who may open the file: in the words of the standard
/// (manifest:encrypted-key, ODF 1.3 part 2, 4.8), or in those LibreOffice had for it before (loext:keyinfo).
/// </summary>
sealed class OdfSentKeys
{
    /// <summary>For how many a file may be encrypted, and how often a key is tried.</summary>
    const int Most = 1000, Tries = 100;

    readonly List<(string? Holder, byte[] Message)> all;

    OdfSentKeys(List<(string?, byte[])> all) => this.all = all;

    /// <summary>Whether an element of a manifest is one with keys.</summary>
    public static bool Is(XElement element) => element.Name.LocalName is "encrypted-key" or "keyinfo" && (element.Name.Namespace == OdfNs.Manifest || element.Name.Namespace == OdfNs.Loext);

    /// <summary>The keys of a manifest; null where it has none.</summary>
    public static OdfSentKeys? Of(XElement manifest)
    {
        var all = new List<(string?, byte[])>();
        foreach (var key in manifest.Elements().Where(Is).SelectMany(e => e.Name.LocalName == "keyinfo" ? e.Elements().Where(Is) : [e]).Take(Most))
        {
            string? Text(string name) => key.Descendants().FirstOrDefault(e => e.Name.LocalName == name)?.Value;
            // LibreOffice writes the fingerprint with a zero behind it.
            var holder = Bytes(Text("PGPKeyID")) is { } known ? Encoding.ASCII.GetString(known).TrimEnd('\0') : "";
            all.Add((holder.Length is 16 or 40 or 64 && holder.All(char.IsAsciiHexDigit) ? holder.ToUpperInvariant() : null, Bytes(Text("CipherValue")) ?? []));
        }
        return all.Count > 0 ? new OdfSentKeys(all) : null;
    }

    static byte[]? Bytes(string? text)
    {
        try
        {
            return Convert.FromBase64String(text ?? "");
        }
        catch (FormatException)
        {
            return null;
        }
    }

    /// <summary>For whom the file is encrypted: by the fingerprint of the main key, as the manifest has it, or else as the messages name the one they were encrypted for.</summary>
    public IReadOnlyList<string> Holders => [.. all.SelectMany(s => s.Holder != null ? [s.Holder] : For(s.Message)).Distinct(StringComparer.Ordinal)];

    static List<string> For(byte[] message)
    {
        try
        {
            return OpenPgpMessage.For(message).FindAll(k => k.Length > 0);
        }
        catch (InvalidDataException)
        {
            return [];
        }
    }

    /// <summary>Opens the file's key.</summary>
    /// <exception cref="PasswordException">It is not encrypted for this key, or that is missing, or its secret part.</exception>
    /// <exception cref="InvalidDataException">What the manifest has is damaged.</exception>
    /// <exception cref="NotSupportedException">It is encrypted in a way that is not known.</exception>
    public byte[] Open(OpenPgpKey? key)
    {
        if (key == null)
            throw new PasswordException("The OpenDocument file is encrypted for the holders of OpenPGP keys: one of these opens it, no password.") { Keys = Holders };
        var tries = Tries;
        Exception? failed = null;
        foreach (var (_, message) in all)
        {
            try
            {
                if (OpenPgpMessage.Open(message, key, ref tries) is { } opened)
                    return opened.Length is 16 or 24 or 32 ? opened : throw new InvalidDataException("The key in the manifest has another length than keys of files have.");
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException or PasswordException)
            {
                // Another one may be for this key, too; that this one wants its passphrase says more than that others are damaged.
                failed = failed as PasswordException ?? e;
            }
        }
        throw failed ?? new PasswordException("The OpenDocument file is not encrypted for this OpenPGP key.", wrongPassword: true) { Keys = Holders };
    }

    /// <summary>Whether it is encrypted for these keys, all of them and no others.</summary>
    public bool AreFor(IReadOnlyCollection<OpenPgpKey> recipients)
    {
        var ids = all.ConvertAll(s => For(s.Message) is [var one] ? Convert.FromHexString(one) : null);
        return ids.TrueForAll(id => id != null && recipients.Any(r => r.Find(id) != null)) && recipients.All(r => ids.Exists(id => r.Find(id) != null));
    }
}
