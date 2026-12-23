using System.Buffers.Binary;
using System.Text;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// XOR obfuscation ([MS-OFFCRYPTO] 2.3.7), the only protection of workbooks before Excel 97 and one Excel 2002 and 2003
/// still wrote where a user chose it. The FILEPASS record holds a key of sixteen bits made of the password and the hash
/// of the password. Each byte of a record is combined with one of sixteen bytes that key and password give, by its place
/// in the stream and the record's length, and its bits are turned; the headers of the records stay plain.
/// </summary>
static partial class XlsCrypto
{
    /// <summary>The longest password the method takes; Excel itself refuses a longer one.</summary>
    const int LongestPassword = 15;

    /// <summary>
    /// The bytes that fill the sixteen of a password shorter than that ([MS-OFFCRYPTO] 2.3.7.2, PadArray).
    /// </summary>
    static ReadOnlySpan<byte> Padding => [0xBB, 0xFF, 0xFF, 0xBA, 0xFF, 0xFF, 0xB9, 0x80, 0x00, 0xBE, 0x0F, 0x00, 0xBF, 0x0F, 0x00];

    /// <summary>The code pages a password with letters beyond ASCII may have been written in: the one of the Windows it was typed on, which the file says only in obfuscated records.</summary>
    static readonly int[] PasswordPages = [1252, 1250, 1251, 1253, 1254, 1255, 1256, 1257, 1258, 874, 932, 936, 949, 950, 10000, 437, 850];

    /// <summary>The stream with its obfuscated records in plain, by key and hash of the FILEPASS record.</summary>
    static byte[] Plain(byte[] stream, int key, int hash, string? password)
    {
        foreach (var bytes in Spellings(password ?? DefaultPassword))
        {
            if (XorKey(bytes) == key && XorHash(bytes) == hash)
                return Plain(stream, Mask(bytes, key));
        }
        throw password == null
            ? new PasswordException("The workbook is protected by a password.")
            : new PasswordException("The password does not open the workbook.", wrongPassword: true);
    }

    /// <summary>The bytes a password can have been: those of its characters in the code pages that have them all.</summary>
    static IEnumerable<byte[]> Spellings(string password)
    {
        if (password.Length is 0 or > LongestPassword)
            yield break;
        if (password.All(char.IsAscii))
        {
            yield return Encoding.ASCII.GetBytes(password);
            yield break;
        }
        foreach (var page in PasswordPages)
        {
            byte[] bytes;
            try
            {
                bytes = CodePagesEncodingProvider.Instance.GetEncoding(page, EncoderFallback.ExceptionFallback, DecoderFallback.ReplacementFallback)?.GetBytes(password) ?? [];
            }
            catch (EncoderFallbackException)
            {
                continue;
            }
            if (bytes.Length is > 0 and <= LongestPassword)
                yield return bytes;
        }
    }

    /// <summary>
    /// The key of a password: the remainder of its bytes (without their highest bits) by the polynomial x^16 + x^12 +
    /// x^5 + 1, begun with all bits set. The specification gives the powers of x it needs as a table (InitialCode,
    /// XorMatrix); this computes them, which gave the same keys for 20,000 random passwords.
    /// </summary>
    internal static int XorKey(ReadOnlySpan<byte> password)
    {
        var rest = 0xFFFF;
        foreach (var letter in password)
        {
            rest ^= (letter & 0x7F) << 8;
            for (var bit = 0; bit < 8; bit++)
                rest = (rest & 0x8000) != 0 ? rest << 1 & 0xFFFF ^ 0x1021 : rest << 1;
        }
        return rest;
    }

    /// <summary>The hash of a password that is told beside the key: the one of sheet protection ([MS-OFFCRYPTO] 2.3.7.1).</summary>
    internal static int XorHash(ReadOnlySpan<byte> password)
    {
        var hash = 0;
        for (var i = password.Length - 1; i >= 0; i--)
        {
            hash ^= password[i];
            hash = hash << 1 & 0x7FFF | hash >> 14 & 1;
        }
        return hash ^ password.Length ^ 0xCE4B;
    }

    /// <summary>The sixteen bytes the records are combined with: password and padding, the key's low and high byte in turn on them, each turned by a bit.</summary>
    internal static byte[] Mask(ReadOnlySpan<byte> password, int key)
    {
        var mask = new byte[16];
        for (var i = 0; i < mask.Length; i++)
        {
            var letter = i < password.Length ? password[i] : Padding[i - password.Length];
            mask[i] = byte.RotateRight((byte)(letter ^ (i % 2 == 0 ? key : key >> 8)), 1);
        }
        return mask;
    }

    /// <summary>The records after the FILEPASS record in plain. The first byte of a record takes the mask's byte at the place of its data in the stream plus its length.</summary>
    static byte[] Plain(byte[] stream, byte[] mask)
    {
        var data = (byte[])stream.Clone();
        var after = false;
        for (var at = 0; at + 4 <= data.Length;)
        {
            var type = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at));
            var size = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at + 2));
            var end = Math.Min(data.Length, at + 4 + size);
            if (after && !StaysPlain(type))
            {
                // Of a sheet's entry the place of its records stays plain.
                for (var i = type == Rt.BoundSheet8 ? at + 8 : at + 4; i < end; i++)
                    data[i] = byte.RotateRight((byte)(data[i] ^ mask[(i + size) % 16]), 5);
            }
            after |= type == Rt.FilePass;
            at = end;
        }
        return data;
    }
}
