using System.Buffers.Binary;
using System.Security.Cryptography;

namespace FreeSlate.Pdf;

sealed partial class Security
{
    // ISO/TS 32003:2023, 5.2. The nonce precedes unpadded ciphertext.
    // A 128-bit authentication tag terminates even an empty value. Use
    // the platform AEAD primitive with no additional authenticated data.
    readonly record struct Nonce(UInt128 KeyId, ulong Prefix, uint Tail);
    readonly HashSet<Nonce> nonces = [];
    bool nonceConflict;

    bool Remember(byte[] keyBytes, ReadOnlySpan<byte> iv)
    {
        if (nonces.Count >= 2_000_000) throw new NotSupportedException("PDF AES-GCM nonce tracking limit.");
        Span<byte> digest = stackalloc byte[32];
        SHA256.HashData(keyBytes, digest);
        return nonces.Add(new(BinaryPrimitives.ReadUInt128BigEndian(digest),
            BinaryPrimitives.ReadUInt64BigEndian(iv), BinaryPrimitives.ReadUInt32BigEndian(iv[8..])));
    }

    byte[] Gcm(byte[] data, byte[] keyBytes, bool encrypt, bool original = true)
    {
        if (keyBytes.Length != 32) throw new InvalidDataException("A PDF AES-GCM key must contain 32 bytes.");
        if (!AesGcm.IsSupported) throw new NotSupportedException("AES-GCM is unavailable on this system.");
        const int prefix = 12, tag = 16;
        using var cipher = new AesGcm(keyBytes, tag);
        if (encrypt)
        {
            if (nonceConflict) throw new InvalidDataException("Cannot update a document with reused AES-GCM nonces.");
            byte[] encoded = new byte[checked(data.Length + prefix + tag)];
            var iv = encoded.AsSpan(0, prefix);
            do RandomNumberGenerator.Fill(iv); while (!Remember(keyBytes, iv));
            cipher.Encrypt(iv, data, encoded.AsSpan(prefix, data.Length), encoded.AsSpan(prefix + data.Length));
            return encoded;
        }
        if (data.Length < prefix + tag)
        {
            if (original) file.ExtensionOperation(32003,false);
            throw new InvalidDataException("Missing PDF AES-GCM nonce or authentication tag.");
        }
        var plain = new byte[data.Length - prefix - tag];
        var nonce = data.AsSpan(0, prefix);
        try
        {
            cipher.Decrypt(nonce, data.AsSpan(prefix, plain.Length), data.AsSpan(prefix + plain.Length), plain);
        }
        catch (AuthenticationTagMismatchException ex)
        {
            if (original) file.ExtensionOperation(32003,false);
            throw new InvalidDataException("PDF AES-GCM authentication failed.", ex);
        }
        if (original && !Remember(keyBytes, nonce))
        {
            file.ExtensionOperation(32003,false);
            nonceConflict = true;
            file.Violation("7.6.3.1", "GcmNonceReuse", "Repeated AES-GCM initialization vector with the same key.");
        }
        else if (original) file.ExtensionOperation(32003,true);
        return plain;
    }

    internal bool UsesGcm => file.Num(encryption.Get("V")) == 6 && methods.Values.Any(m => m.Method == "AESV4");

    internal bool FreshStrings => strings.Method == "AESV4";

    // Copying an old standalone string verbatim into a later object would
    // repeat its nonce. Authenticate it, then use a fresh nonce in the suffix.
    internal byte[] RefreshString(byte[] encrypted, Reference r)
    {
        var plain = Gcm(encrypted, strings.Key ?? key, false, original: false);
        try { return EncryptString(plain, r); }
        finally { CryptographicOperations.ZeroMemory(plain); }
    }
}
