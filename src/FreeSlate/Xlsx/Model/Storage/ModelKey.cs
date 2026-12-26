using System.Buffers.Binary;
using System.Numerics;
using System.Security.Cryptography;
using System.Text;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// The key by which a database locks passwords and connection strings ([MS-XLDM] 2.1.2.4). It lies beside them as it is and so protects nothing;
/// but Excel's engine takes no database without one.
/// </summary>
static class ModelKey
{
    /// <summary>The name of its file, in the folder of the database.</summary>
    public const string FileName = "0.CryptKey.bin";

    /// <summary>The mark the file begins and ends with.</summary>
    static readonly Guid Mark = new("5d21bc98-8d2d-4ee6-a8e5-d038aac94441");

    const int HeaderSize = 48, KeySize = 24, PaddedSize = 64, BlobSize = 12 + PaddedSize + 4, MarkSize = 16;

    /// <summary>What stands before and behind a text that is locked.</summary>
    const string Locked = "[EncryptedDataStart]", End = "[EncryptedDataEnd]";

    /// <summary>The bytes before what is locked, which say how, and those of the salt in it.</summary>
    const int LockedHeaderSize = 8, SaltSize = 8;

    /// <summary>
    /// Reads a text the database has locked: UTF-16 with a zero behind it, a salt of eight bytes before it, all in triple DES by blocks. (Found with workbooks
    /// Excel made for this.) A text that is not locked is given as it is.
    /// </summary>
    /// <param name="file">The file with the key.</param>
    /// <returns>Null where the text or the key is damaged, or the platform has no triple DES, as a browser.</returns>
    public static string? Open(string text, ReadOnlySpan<byte> file)
    {
        if (!text.StartsWith(Locked, StringComparison.Ordinal) || !text.EndsWith(End, StringComparison.Ordinal))
            return text;
        var size = file.Length < HeaderSize ? 0 : BinaryPrimitives.ReadInt32LittleEndian(file[(MarkSize + 4)..]);
        if (size is < MarkSize or > 255 || file.Length < size + 12 + PaddedSize || BinaryPrimitives.ReadInt32LittleEndian(file[(size + 4)..]) != 0x6603)
            return null;
        var key = file.Slice(size + 12, KeySize).ToArray();
        Array.Reverse(key);
        try
        {
            var bytes = Convert.FromBase64String(text[Locked.Length..^End.Length]);
            using var des = TripleDES.Create();
            des.Key = key;
            var plain = des.DecryptCbc(bytes.AsSpan(LockedHeaderSize), stackalloc byte[8]);
            return Encoding.Unicode.GetString(plain.AsSpan(SaltSize)).TrimEnd('\0');
        }
        catch (Exception e) when (e is CryptographicException or FormatException or ArgumentException or PlatformNotSupportedException)
        {
            return null;
        }
    }

    /// <summary>The file of a new key for triple DES.</summary>
    public static byte[] Create()
    {
        var file = new byte[HeaderSize + BlobSize + MarkSize];
        Mark.TryWriteBytes(file);
        // The version, the sizes of the parts, the provider ("enhanced"), the algorithm (triple DES), flags nobody uses.
        ReadOnlySpan<int> header = [4, HeaderSize, BlobSize, MarkSize, 1, 7, -1, 0];
        for (var i = 0; i < header.Length; i++)
            BinaryPrimitives.WriteInt32LittleEndian(file.AsSpan(MarkSize + i * 4), header[i]);

        // A key for one session, for triple DES, wrapped by RSA with the exponent one: that leaves it as it is, padded to 512 bits and turned round.
        var blob = file.AsSpan(HeaderSize, BlobSize);
        BinaryPrimitives.WriteInt32LittleEndian(blob, 0x0201);
        BinaryPrimitives.WriteInt32LittleEndian(blob[4..], 0x6603);
        BinaryPrimitives.WriteInt32LittleEndian(blob[8..], 0xA400);
        var padded = blob.Slice(12, PaddedSize);
        RandomNumberGenerator.Fill(padded);
        // Each byte of a key has an odd number of ones; behind it a zero, then what is no zero, then 2 and 0.
        foreach (ref var part in padded[..KeySize])
            part ^= (byte)(~BitOperations.PopCount(part) & 1);
        padded[KeySize] = 0;
        foreach (ref var filler in padded[(KeySize + 1)..^2])
            filler = Math.Max(filler, (byte)1);
        padded[^2] = 2;
        padded[^1] = 0;
        Mark.TryWriteBytes(file.AsSpan(HeaderSize + BlobSize));
        return file;
    }
}
