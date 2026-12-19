using System.Buffers.Binary;
using System.Security.Cryptography;

namespace FreeSlate.Pdf;

sealed partial class Security
{
    // Algorithms 2.A/2.B and 8 to 12. The R5 transition form only uses
    // the initial SHA-256 step. The R6 owner input includes all 48 bytes of U.
    static byte[] PasswordHash(int revision, ReadOnlySpan<byte> password, ReadOnlySpan<byte> salt, ReadOnlySpan<byte> user)
    {
        Span<byte> seed = stackalloc byte[127+8+48];
        Span<byte> hash = stackalloc byte[64];
        Span<byte> block = stackalloc byte[127+64+48];
        byte[] repeated = new byte[block.Length*64], result = new byte[repeated.Length];
        try
        {
            password.CopyTo(seed);
            salt.CopyTo(seed[password.Length..]);
            user.CopyTo(seed[(password.Length+salt.Length)..]);
            int length = SHA256.HashData(seed[..(password.Length+salt.Length+user.Length)],hash);
            if (revision == 5) return hash[..32].ToArray();
            password.CopyTo(block);
            using var aes = Aes.Create();
            for (int round = 1; round <= 288; round++)
            {
                hash[..length].CopyTo(block[password.Length..]);
                user.CopyTo(block[(password.Length+length)..]);
                var one = block[..(password.Length+length+user.Length)];
                int size = one.Length*64;
                for (int j = 0; j < size; j += one.Length) one.CopyTo(repeated.AsSpan(j));
                aes.SetKey(hash[..16]);
                var e = result.AsSpan(0,size);
                aes.EncryptCbc(repeated.AsSpan(0,size),hash[16..32],e,PaddingMode.None);
                // 256 is congruent to 1 modulo 3.
                int sum = 0;
                for (int j = 0; j < 16; j++) sum += e[j];
                length = (sum % 3) switch
                {
                    0 => SHA256.HashData(e,hash),
                    1 => SHA384.HashData(e,hash),
                    _ => SHA512.HashData(e,hash)
                };
                if (round >= 64 && e[^1] <= round-32) return hash[..32].ToArray();
            }
            throw new InvalidDataException("Invalid password hash.");
        }
        finally
        {
            CryptographicOperations.ZeroMemory(seed);
            CryptographicOperations.ZeroMemory(hash);
            CryptographicOperations.ZeroMemory(block);
            CryptographicOperations.ZeroMemory(repeated);
            CryptographicOperations.ZeroMemory(result);
        }
    }

    // Legacy algorithms are shared by the reader and the PDF 1.7 AESV2
    // writer. No new document is written with an RC4 content filter.
    static byte[] LegacyKey(int revision,int size,byte[] padded,byte[] owner,int permissions,
        byte[] id,bool metadata)
    {
        Span<byte> word = stackalloc byte[4];
        BinaryPrimitives.WriteInt32LittleEndian(word,permissions);
        using var md5 = IncrementalHash.CreateHash(HashAlgorithmName.MD5);
        md5.AppendData(padded);
        md5.AppendData(owner);
        md5.AppendData(word);
        md5.AppendData(id);
        if (revision >= 4 && !metadata) md5.AppendData([255,255,255,255]);
        byte[] digest = md5.GetHashAndReset();
        try
        {
            if (revision >= 3)
                for (int i = 0; i < 50; i++) MD5.HashData(digest.AsSpan(0,size),digest);
            return digest[..size];
        }
        finally { CryptographicOperations.ZeroMemory(digest); }
    }

    static byte[] LegacyOwner(int revision,int size,byte[] password,byte[] value,bool recover)
    {
        byte[] digest = MD5.HashData(password);
        try
        {
            if (revision >= 3)
                for (int i = 0; i < 50; i++) MD5.HashData(digest,digest);
            var secret = digest[..size];
            try
            {
                int rounds = revision==2 ? 1 : 20;
                for (int i = 0; i < rounds; i++)
                {
                    var next = Rc4(secret,value,recover ? rounds-1-i : i);
                    if (i != 0) CryptographicOperations.ZeroMemory(value);
                    value = next;
                }
                return value;
            }
            finally { CryptographicOperations.ZeroMemory(secret); }
        }
        finally { CryptographicOperations.ZeroMemory(digest); }
    }

    static byte[] LegacyUser(int revision,byte[] fileKey, byte[] id)
    {
        byte[] check = revision==2 ? Padding : MD5.HashData([..Padding,..id]);
        for (int i = 0; i < (revision==2 ? 1 : 20); i++) check = Rc4(fileKey,check,i);
        return check;
    }
}
