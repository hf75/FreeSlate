using System.Security.Cryptography;
using System.Text;
using System.Xml;

namespace FreeSlate.Xlsx.Ods;

/// <summary>What an OpenDocument file keeps of the password of a protection (table:protection-key): a hash of its letters, and how it was made.</summary>
sealed record OdsKey(string Value, string? Algorithm, string? Behind)
{
    const string Sha1 = "http://www.w3.org/2000/09/xmldsig#sha1", Sha256 = "http://www.w3.org/2000/09/xmldsig#sha256", Excels = "http://docs.oasis-open.org/office/ns/table/legacy-hash-excel";

    /// <summary>The key of a password as the standard wants it written: SHA-256 of its letters in UTF-8.</summary>
    public static OdsKey Of(string password) => new(Convert.ToBase64String(SHA256.HashData(Encoding.UTF8.GetBytes(password))), Sha256, null);

    /// <summary>The key LibreOffice makes of the hash of sixteen bits Excel wrote before 2013: SHA-1 of its two bytes, the upper one first (measured).</summary>
    public static OdsKey Of(int hash) => new(Convert.ToBase64String(SHA1.HashData([(byte)(hash >> 8), (byte)hash])), Excels, Sha1);

    /// <summary>The key of the element the reader stands on; null for a protection without a password.</summary>
    public static OdsKey? Read(XmlReader reader) => reader.GetAttribute("protection-key", OdsNs.Table) is { Length: > 0 } key
        ? new OdsKey(key, reader.GetAttribute("protection-key-digest-algorithm", OdsNs.Table), reader.GetAttribute("protection-key-digest-algorithm-2", OdsNs.Loext)) : null;

    /// <summary>The hash of sixteen bits the key was made of, by a table of all of them; null for a key of another kind.</summary>
    public int? Hash(Lazy<Dictionary<string, int>> all) => Algorithm == Excels && Behind == Sha1 && all.Value.TryGetValue(Value, out var hash) ? hash : null;

    /// <summary>The hashes of sixteen bits by the keys that are made of them.</summary>
    public static Dictionary<string, int> All() => Enumerable.Range(0, 0x10000).ToDictionary(hash => Of(hash).Value, StringComparer.Ordinal);

    /// <summary>Whether a password is the right one. The standard hashes its letters in UTF-8, LibreOffice in UTF-16 where it writes SHA-1 (measured).</summary>
    public bool Fits(string password)
    {
        byte[][] texts = Algorithm == Excels
            ? [.. new[] { Passwords.Old(password), Passwords.Old(password, whole: true) }.Select(hash => new[] { (byte)(hash >> 8), (byte)hash })]
            : [Encoding.UTF8.GetBytes(password), Encoding.Unicode.GetBytes(password)];
        Func<byte[], byte[]>? hashed = (Algorithm == Excels ? Behind : Algorithm) switch
        {
            null or Sha1 => SHA1.HashData,
            Sha256 or "http://www.w3.org/2001/04/xmlenc#sha256" => SHA256.HashData,
            "http://www.w3.org/2001/04/xmlenc#sha512" => SHA512.HashData,
            _ => null,
        };
        return hashed != null && Array.Exists(texts, text => Convert.ToBase64String(hashed(text)) == Value);
    }

    /// <summary>Refuses a password that is not the protection's.</summary>
    /// <exception cref="Opc.PasswordException">The protection needs a password, or the password is wrong.</exception>
    public void Check(string? password)
    {
        if (string.IsNullOrEmpty(password))
            throw new Opc.PasswordException("The protection needs a password.");
        if (!Fits(password))
            throw new Opc.PasswordException("The password is wrong.", wrongPassword: true);
    }
}
