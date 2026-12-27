using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;

namespace FreeSlate.Xlsx.Xls;

// Encryption of a workbook that is written.
static partial class XlsCrypto
{
    /// <summary>
    /// The keys of RC4 encryption for a password ([MS-OFFCRYPTO] 2.3.6.2), by the number of the block: the MD5 hash of the
    /// password cut to 40 bits, spun with the salt, the block's number added to it.
    /// </summary>
    static Func<int, byte[]> Rc4Key(ReadOnlySpan<byte> salt, string password)
    {
        var first = Md5(Encoding.Unicode.GetBytes(password));
        var buffer = new byte[21 * 16];
        for (var i = 0; i < 16; i++)
        {
            first.AsSpan(0, 5).CopyTo(buffer.AsSpan(i * 21));
            salt.CopyTo(buffer.AsSpan(i * 21 + 5));
        }
        var spun = Md5(buffer)[..5];
        return block =>
        {
            var input = new byte[9];
            spun.CopyTo(input, 0);
            BinaryPrimitives.WriteInt32LittleEndian(input.AsSpan(5), block);
            return Md5(input);
        };
    }

    /// <summary>
    /// The keys of RC4 CryptoAPI encryption for a password ([MS-OFFCRYPTO] 2.3.5.2), by the number of the block: the SHA-1
    /// hash of salt and password, the block's number added to it, cut to the key's size (40 bits padded to 128).
    /// </summary>
    static Func<int, byte[]> CryptoApiKey(ReadOnlySpan<byte> salt, string password, int bits)
    {
        var hashed = SHA1.HashData([.. salt, .. Encoding.Unicode.GetBytes(password)]);
        return block =>
        {
            var hash = SHA1.HashData([.. hashed, (byte)block, (byte)(block >> 8), (byte)(block >> 16), (byte)(block >> 24)]);
            var key = new byte[bits == 40 ? 16 : bits / 8];
            hash.AsSpan(0, bits / 8).CopyTo(key);
            return key;
        };
    }

    /// <summary>The encryption a file is written with: what its FILEPASS record says, and the keys that belong to it.</summary>
    internal sealed class Seal
    {
        readonly Func<int, byte[]> key;

        Seal(byte[] record, Func<int, byte[]> key) => (Record, this.key) = (record, key);

        /// <summary>The body of the FILEPASS record.</summary>
        public byte[] Record { get; }

        /// <summary>The oldest kind with Excel's own password, which every version since 97 tries: for a workbook whose structure a password protects.</summary>
        public static Seal Usual()
        {
            var (salt, verifier) = (RandomNumberGenerator.GetBytes(16), RandomNumberGenerator.GetBytes(16));
            var key = Rc4Key(salt, DefaultPassword);
            var cipher = new Rc4(key(0));
            return new Seal([1, 0, 1, 0, 1, 0, .. salt, .. cipher.Transform(verifier), .. cipher.Transform(Md5(verifier))], key);
        }

        /// <summary>The encryption by RC4 a workbook that could be read is encrypted by; null for a workbook without, and for one obfuscated by XOR.</summary>
        /// <param name="stream">The workbook's stream, whose FILEPASS record says how.</param>
        /// <param name="password">The password that opened it; null for Excel's own.</param>
        public static Seal? Of(byte[] stream, string? password)
        {
            if (FilePass(stream) is not (>= 0 and var at))
                return null;
            var body = stream.AsSpan(at + 4, Math.Min(BinaryPrimitives.ReadUInt16LittleEndian(stream.AsSpan(at + 2)), stream.Length - at - 4)).ToArray();
            var key = body switch
            {
                [1, 0, 1, 0, 1, 0, ..] => Rc4Keys(body, password ?? DefaultPassword),
                [1, 0, 2 or 3 or 4, 0, 2, 0, ..] => CryptoApiKeys(body, password ?? DefaultPassword),
                _ => null,
            };
            return key == null ? null : new Seal(body, key);
        }

        /// <summary>RC4 by a CryptoAPI provider with a key of 128 bits, as Excel 16 encrypts with a password ([MS-OFFCRYPTO] 2.3.5.1).</summary>
        public static Seal For(string password)
        {
            const int Bits = 128;
            var (salt, verifier) = (RandomNumberGenerator.GetBytes(16), RandomNumberGenerator.GetBytes(16));
            var key = CryptoApiKey(salt, password, Bits);
            var cipher = new Rc4(key(0));
            // The provider that knows the method; the text ends with a zero.
            var provider = Encoding.Unicode.GetBytes("Microsoft Enhanced Cryptographic Provider v1.0\0");
            // By a provider (4), the document's properties left as they are (8): so programs show them without the password.
            const int Flags = 4 | 8;
            var record = new BiffWriter();
            record.U16(1).U16(4).U16(2).I32(Flags).I32(32 + provider.Length);
            // The flags again, nothing more, RC4, SHA-1, the size of the key, the kind of provider, twice nothing.
            record.I32(Flags).I32(0).I32(0x6801).I32(0x8004).I32(Bits).I32(1).I32(0).I32(0).Bytes(provider);
            record.I32(16).Bytes(salt).Bytes(cipher.Transform(verifier)).I32(20).Bytes(cipher.Transform(SHA1.HashData(verifier)));
            return new Seal(record.ToArray(), key);
        }

        /// <summary>
        /// Encrypts the records of a stream in place, or decrypts them, which is the same: their data with the key stream at
        /// their place in it, block by block of 1024 bytes. Their heads stay plain, and so do the records that say how to read
        /// the others ([MS-XLS] 2.2.10).
        /// </summary>
        /// <param name="stream">The stream.</param>
        /// <param name="whole">Whether all its records are encrypted; else those after the FILEPASS record.</param>
        public void Encrypt(Span<byte> stream, bool whole)
        {
            var (block, passed) = (-1, 0);
            Rc4? cipher = null;
            // Goes on in the key stream to a place, which bytes that stay plain use up as the others do.
            void Pass(int place)
            {
                if (place / 1024 != block)
                {
                    block = place / 1024;
                    cipher = new Rc4(key(block));
                    passed = block * 1024;
                }
                for (; passed < place; passed++)
                    cipher!.Next();
            }
            var after = whole;
            for (var at = 0; at + 4 <= stream.Length;)
            {
                var type = BinaryPrimitives.ReadUInt16LittleEndian(stream[at..]);
                var end = Math.Min(stream.Length, at + 4 + BinaryPrimitives.ReadUInt16LittleEndian(stream[(at + 2)..]));
                if (after && !(type is Rt.Bof or Rt.FilePass or 0x0194 or 0x0195 or 0x00E1 or 0x0196 or 0x0138))
                {
                    // Where a sheet begins, a program finds without the password.
                    for (var i = at + (type == Rt.BoundSheet8 ? 8 : 4); i < end; i++)
                    {
                        Pass(i);
                        stream[i] ^= cipher!.Next();
                        passed++;
                    }
                }
                after |= type == Rt.FilePass;
                at = end;
            }
        }

        /// <summary>Bytes encrypted as one piece, with the key of a block.</summary>
        public byte[] Encrypt(ReadOnlySpan<byte> data, int block) => new Rc4(key(block)).Transform(data);

        /// <summary>The name of the stream that holds what else a file with a password encrypts ([MS-XLS] 2.1.7.6).</summary>
        public const string Hidden = "encryption";

        /// <summary>
        /// The streams and storages in the encrypted stream of a file ([MS-OFFCRYPTO] 2.3.5.4): the place and the size of a list,
        /// the pieces, each encrypted with the key of the block the list says, and the list. Place and size, and the list, are
        /// encrypted each as one with the key of the first block (measured: Excel draws nothing of a file that has the former
        /// plain). A storage is the compound file it would be on its own. What a damaged list says of places outside is passed over.
        /// </summary>
        public List<(string Name, byte[] Data, bool IsStream)> Open(byte[] hidden)
        {
            var found = new List<(string, byte[], bool)>();
            if (hidden.Length < 12)
                return found;
            (uint At, uint Size) Head(ReadOnlySpan<byte> head) => (BinaryPrimitives.ReadUInt32LittleEndian(head), BinaryPrimitives.ReadUInt32LittleEndian(head[4..]));
            bool IsInside((uint At, uint Size) list) => list.At >= 8 && list.At <= hidden.Length - 4 && list.Size <= hidden.Length;
            var (at, size) = Head(Encrypt(hidden.AsSpan(0, 8), 0)) is var own && IsInside(own) ? own : Head(hidden);
            if (!IsInside((at, size)))
                return found;
            var list = Encrypt(hidden.AsSpan((int)at, (int)Math.Min(size, hidden.Length - at)), 0);
            var place = 4;
            for (var left = list.Length < 4 ? 0 : BinaryPrimitives.ReadUInt32LittleEndian(list); left > 0 && place <= list.Length - 16; left--)
            {
                var (from, length) = (BinaryPrimitives.ReadUInt32LittleEndian(list.AsSpan(place)), BinaryPrimitives.ReadUInt32LittleEndian(list.AsSpan(place + 4)));
                var block = BinaryPrimitives.ReadUInt16LittleEndian(list.AsSpan(place + 8));
                var (letters, isStream) = (list[place + 10] * 2, (list[place + 11] & 1) != 0);
                place += 16;
                if (letters > list.Length - place)
                    break;
                var name = Encoding.Unicode.GetString(list, place, letters);
                place += letters + 2;
                if (from >= 8 && from <= hidden.Length && length <= hidden.Length - from)
                    found.Add((name, Encrypt(hidden.AsSpan((int)from, (int)length), block), isStream));
            }
            return found;
        }

        /// <summary>The encrypted stream of a file with such pieces: what <see cref="Open"/> reads.</summary>
        public byte[] Close(IReadOnlyList<(string Name, byte[] Data, bool IsStream)> pieces)
        {
            var (body, list) = (new BiffWriter(), new BiffWriter());
            list.I32(pieces.Count);
            for (var i = 0; i < pieces.Count; i++)
            {
                var (name, data, isStream) = pieces[i];
                list.I32(8 + body.Length).I32(data.Length).U16(i).U8(name.Length).U8(isStream ? 1 : 0).I32(0).Bytes(Encoding.Unicode.GetBytes(name + "\0"));
                body.Bytes(Encrypt(data, i));
            }
            var head = new BiffWriter();
            head.I32(8 + body.Length).I32(list.Length);
            return [.. Encrypt(head.ToArray(), 0), .. body.ToArray(), .. Encrypt(list.ToArray(), 0)];
        }
    }
}
