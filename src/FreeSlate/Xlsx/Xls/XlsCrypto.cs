using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// Decryption of an encrypted workbook stream ([MS-XLS] 2.2.10): a FILEPASS record among the first records says how the
/// records after it are encrypted. RC4 ([MS-OFFCRYPTO] 2.3.6) and RC4 CryptoAPI ([MS-OFFCRYPTO] 2.3.5) derive a key from
/// the password for each block of 1024 bytes of the stream; the record headers, a few records and the position field of
/// BOUNDSHEET8 records stay plain while the key stream runs on over them. Workbooks before Excel 97, and some of Excel
/// 2002 and 2003, are obfuscated by XOR instead (see XlsCrypto.Xor.cs). Without a password Excel's default one is
/// tried, with which Excel encrypts workbooks whose structure a password protects.
/// </summary>
static partial class XlsCrypto
{
    const string DefaultPassword = "VelvetSweatshop";

    /// <summary>The stream decrypted; a stream without a FILEPASS record as it is.</summary>
    /// <exception cref="PasswordException">The password does not open it, or it is encrypted in a way the reader does not take.</exception>
    public static byte[] Decrypt(byte[] stream, string? password)
    {
        var filePass = FilePass(stream);
        if (filePass < 0)
            return stream;
        var size = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(filePass + 2));
        var body = stream.AsSpan(filePass + 4, Math.Min(size, stream.Length - filePass - 4)).ToArray();
        // Before Excel 97 the record is key and hash; since then it says first which method there is.
        if (body.Length == 4)
            return Plain(stream, BinaryPrimitives.ReadUInt16LittleEndian(body), BinaryPrimitives.ReadUInt16LittleEndian(body.AsSpan(2)), password);
        if (body.Length < 6)
            throw new InvalidDataException("The workbook's FILEPASS record is cut short.");
        var type = BinaryPrimitives.ReadUInt16LittleEndian(body);
        if (type == 0)
            return Plain(stream, BinaryPrimitives.ReadUInt16LittleEndian(body.AsSpan(2)), BinaryPrimitives.ReadUInt16LittleEndian(body.AsSpan(4)), password);
        var (major, minor) = (BinaryPrimitives.ReadUInt16LittleEndian(body.AsSpan(2)), BinaryPrimitives.ReadUInt16LittleEndian(body.AsSpan(4)));
        Func<string, Func<int, byte[]>?> keys = (major, minor) switch
        {
            (1, 1) => p => Rc4Keys(body, p),
            (2 or 3 or 4, 2) => p => CryptoApiKeys(body, p),
            _ => throw new PasswordException($"The workbook uses an encryption the reader does not take (version {major}.{minor})."),
        };
        var key = password == null
            ? keys(DefaultPassword) ?? throw new PasswordException("The workbook is protected by a password.")
            : keys(password) ?? throw new PasswordException("The password does not open the workbook.", wrongPassword: true);
        return Apply(stream, key);
    }

    /// <summary>Where the FILEPASS record stands among the globals' records before their end, or -1.</summary>
    static int FilePass(byte[] stream)
    {
        for (var at = 0; at + 4 <= stream.Length;)
        {
            var type = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at));
            var size = BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at + 2));
            if (type == Rt.FilePass)
                return at + 4 <= stream.Length ? at : -1;
            if (type == Rt.Eof)
                return -1;
            at += 4 + size;
        }
        return -1;
    }

    /// <summary>The records that are not encrypted: BOF, FILEPASS, USREXCL, FILELOCK, INTERFACEHDR, RRDINFO and RRDHEAD.</summary>
    static bool StaysPlain(int type) => type is Rt.Bof or Rt.FilePass or 0x0194 or 0x0195 or 0x00E1 or 0x0196 or 0x0138;

    /// <summary>The records after the FILEPASS record decrypted, each byte with the key stream at its place in the stream.</summary>
    static byte[] Apply(byte[] stream, Func<int, byte[]> key)
    {
        var data = (byte[])stream.Clone();
        var plain = new bool[data.Length];
        var after = false;
        for (var at = 0; at + 4 <= data.Length;)
        {
            var type = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at));
            var size = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(at + 2));
            var end = Math.Min(data.Length, at + 4 + size);
            plain[at] = plain[at + 1] = plain[at + 2] = plain[at + 3] = true;
            var unencrypted = !after || StaysPlain(type);
            var from = at + 4;
            if (!unencrypted && type == Rt.BoundSheet8)
                from = Math.Min(end, at + 8);
            for (var i = at + 4; i < (unencrypted ? end : from); i++)
                plain[i] = true;
            if (type == Rt.FilePass)
                after = true;
            at = end;
        }
        Rc4? cipher = null;
        for (var i = 0; i < data.Length; i++)
        {
            if (i % 1024 == 0)
                cipher = new Rc4(key(i / 1024));
            var mask = cipher!.Next();
            if (!plain[i] && after)
                data[i] ^= mask;
        }
        return data;
    }

    static byte[] Md5(ReadOnlySpan<byte> data) => OfficeCrypto.Managed ? ManagedCrypto.Md5(data) : MD5.HashData(data);

    /// <summary>
    /// The keys of RC4 encryption ([MS-OFFCRYPTO] 2.3.6.2) where the password is the right one: the MD5 hash of the
    /// password cut to 40 bits, spun with the salt, the block's number added to it. Null where the verifier does not match.
    /// </summary>
    static Func<int, byte[]>? Rc4Keys(byte[] body, string password)
    {
        if (body.Length < 6 + 48)
            throw new InvalidDataException("The workbook's FILEPASS record is cut short.");
        var salt = body.AsSpan(6, 16);
        var first = Md5(Encoding.Unicode.GetBytes(password));
        var buffer = new byte[21 * 16];
        for (var i = 0; i < 16; i++)
        {
            first.AsSpan(0, 5).CopyTo(buffer.AsSpan(i * 21));
            salt.CopyTo(buffer.AsSpan(i * 21 + 5));
        }
        var spun = Md5(buffer)[..5];
        byte[] Key(int block)
        {
            var input = new byte[9];
            spun.CopyTo(input, 0);
            BinaryPrimitives.WriteInt32LittleEndian(input.AsSpan(5), block);
            return Md5(input);
        }
        var cipher = new Rc4(Key(0));
        var verifier = cipher.Transform(body.AsSpan(22, 16));
        var hash = cipher.Transform(body.AsSpan(38, 16));
        return Md5(verifier).AsSpan().SequenceEqual(hash) ? Key : null;
    }

    /// <summary>
    /// The keys of RC4 CryptoAPI encryption ([MS-OFFCRYPTO] 2.3.5.2) where the password is the right one: the SHA-1
    /// hash of salt and password, the block's number added to it, cut to the key's size (40 bits padded to 128).
    /// </summary>
    static Func<int, byte[]>? CryptoApiKeys(byte[] body, string password)
    {
        if (body.Length < 14)
            throw new InvalidDataException("The workbook's FILEPASS record is cut short.");
        var headerSize = BinaryPrimitives.ReadInt32LittleEndian(body.AsSpan(10));
        if (headerSize < 32 || 14L + headerSize + 4 + 16 + 16 + 4 + 20 > body.Length)
            throw new InvalidDataException("The workbook's encryption header is damaged.");
        var keyBits = BinaryPrimitives.ReadInt32LittleEndian(body.AsSpan(14 + 16));
        if (keyBits == 0)
            keyBits = 40;
        if (keyBits is < 40 or > 128 || keyBits % 8 != 0)
            throw new PasswordException($"The workbook uses a key of {keyBits} bits, which the reader does not take.");
        var verifierAt = 14 + headerSize;
        var saltSize = BinaryPrimitives.ReadInt32LittleEndian(body.AsSpan(verifierAt));
        if (saltSize != 16)
            throw new InvalidDataException("The workbook's encryption verifier is damaged.");
        var salt = body.AsSpan(verifierAt + 4, 16).ToArray();
        var hashed = SHA1.HashData([.. salt, .. Encoding.Unicode.GetBytes(password)]);
        byte[] Key(int block)
        {
            var hash = SHA1.HashData([.. hashed, (byte)block, (byte)(block >> 8), (byte)(block >> 16), (byte)(block >> 24)]);
            var key = new byte[keyBits == 40 ? 16 : keyBits / 8];
            hash.AsSpan(0, keyBits / 8).CopyTo(key);
            return key;
        }
        var cipher = new Rc4(Key(0));
        var verifier = cipher.Transform(body.AsSpan(verifierAt + 20, 16));
        var verifierHash = cipher.Transform(body.AsSpan(verifierAt + 40, 20));
        return SHA1.HashData(verifier).AsSpan().SequenceEqual(verifierHash) ? Key : null;
    }

    /// <summary>The RC4 stream cipher.</summary>
    sealed class Rc4
    {
        readonly byte[] state = new byte[256];
        int i, j;

        public Rc4(ReadOnlySpan<byte> key)
        {
            for (var k = 0; k < 256; k++)
                state[k] = (byte)k;
            for (int k = 0, m = 0; k < 256; k++)
            {
                m = (m + state[k] + key[k % key.Length]) & 255;
                (state[k], state[m]) = (state[m], state[k]);
            }
        }

        public byte Next()
        {
            i = (i + 1) & 255;
            j = (j + state[i]) & 255;
            (state[i], state[j]) = (state[j], state[i]);
            return state[(state[i] + state[j]) & 255];
        }

        public byte[] Transform(ReadOnlySpan<byte> data)
        {
            var result = new byte[data.Length];
            for (var k = 0; k < data.Length; k++)
                result[k] = (byte)(data[k] ^ Next());
            return result;
        }
    }
}
