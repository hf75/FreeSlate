using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;

namespace FreeSlate.Vba.Storage;

/// <summary>
/// The fields of a project that its text hides ([MS-OVBA] 2.4.3 and 2.4.4): who may see it, its password as a hash. They are
/// written with a key anyone can compute, so they tell what was set and protect nothing.
/// </summary>
static class VbaSecret
{
    /// <summary>The identifier of a project with a password: the hidden fields are bound to it, and it has to be this one.</summary>
    public const string Nobody = "{00000000-0000-0000-0000-000000000000}";

    /// <summary>What a hidden field says; null where it is damaged.</summary>
    public static byte[]? Show(string field)
    {
        byte[] bytes;
        try
        {
            bytes = Convert.FromHexString(field);
        }
        catch (FormatException)
        {
            return null;
        }
        if (bytes.Length < 7)
            return null;
        var (seed, plain, last, before) = (bytes[0], (byte)(bytes[0] ^ bytes[2]), bytes[2], bytes[1]);
        var shown = new byte[bytes.Length - 3];
        for (var i = 0; i < shown.Length; i++)
        {
            plain = (byte)(bytes[i + 3] ^ (byte)(before + plain));
            (shown[i], before, last) = (plain, last, bytes[i + 3]);
        }
        var ignored = (seed & 6) / 2;
        if (ignored + 4 > shown.Length)
            return null;
        var length = BinaryPrimitives.ReadUInt32LittleEndian(shown.AsSpan(ignored));
        return length <= shown.Length - ignored - 4 ? shown.AsSpan(ignored + 4, (int)length).ToArray() : null;
    }

    /// <summary>A field hidden for a project of an identifier ("{…}").</summary>
    public static string Hide(string id, ReadOnlySpan<byte> data)
    {
        var seed = RandomNumberGenerator.GetBytes(1)[0];
        var key = (byte)id.Sum(c => c);
        var ignored = (seed & 6) / 2;
        var input = new byte[ignored + 4 + data.Length];
        input.AsSpan(0, ignored).Fill(seed);
        BinaryPrimitives.WriteInt32LittleEndian(input.AsSpan(ignored), data.Length);
        data.CopyTo(input.AsSpan(ignored + 4));
        var output = new byte[3 + input.Length];
        (output[0], output[1], output[2]) = (seed, (byte)(seed ^ 2), (byte)(seed ^ key));
        var plain = key;
        for (var i = 0; i < input.Length; i++)
        {
            output[i + 3] = (byte)(input[i] ^ (byte)(output[i + 1] + plain));
            plain = input[i];
        }
        return Convert.ToHexString(output);
    }

    /// <summary>What the field of a password holds for one: four random bytes and the hash of the password with them (SHA-1), their zeros told apart.</summary>
    public static byte[] Hash(string password, Encoding encoding)
    {
        byte[] secret;
        // Zeros can be written, but bytes without any spare a reader that knows less the trouble.
        do
        {
            var salt = RandomNumberGenerator.GetBytes(4);
            secret = [.. salt, .. SHA1.HashData([.. encoding.GetBytes(password), .. salt])];
        }
        while (secret.AsSpan().Contains((byte)0));
        var data = new byte[29];
        data[0] = 0xFF;
        var there = 0u;
        for (var i = 0; i < secret.Length; i++)
        {
            data[4 + i] = secret[i] == 0 ? (byte)1 : secret[i];
            if (secret[i] != 0)
                there |= 1u << i;
        }
        (data[1], data[2], data[3]) = ((byte)there, (byte)(there >> 8), (byte)(there >> 16));
        return data;
    }

    /// <summary>Whether a password is the one of a field: as its hash, or as projects of Visual Basic 5 keep it, in full.</summary>
    public static bool Fits(ReadOnlySpan<byte> field, string password, Encoding encoding)
    {
        if (field.Length != 29 || field[0] != 0xFF)
        {
            var end = field.IndexOf((byte)0);
            return encoding.GetBytes(password).AsSpan().SequenceEqual(end < 0 ? field : field[..end]);
        }
        var there = field[1] | field[2] << 8 | field[3] << 16;
        var secret = field.Slice(4, 24).ToArray();
        for (var i = 0; i < secret.Length; i++)
        {
            if ((there >> i & 1) == 0)
                secret[i] = 0;
        }
        return SHA1.HashData([.. encoding.GetBytes(password), .. secret.AsSpan(0, 4)]).AsSpan().SequenceEqual(secret.AsSpan(4));
    }
}
