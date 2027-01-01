using System.Buffers.Binary;
using System.Numerics;
using FreeSlate.Html;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx;

/// <summary>How a picture from the web fills its cell: the sizing of the function IMAGE.</summary>
public enum PictureSizing
{
    /// <summary>As large as the cell lets it be, with its proportions.</summary>
    Fit,
    /// <summary>As large as the cell, whatever its proportions are.</summary>
    Fill,
    /// <summary>In its own size, cut where the cell ends.</summary>
    Original,
    /// <summary>In a height and width given for it, cut where the cell ends.</summary>
    Custom,
}

/// <summary>A picture in a cell: one the workbook keeps, or one from the web.</summary>
public sealed partial class CellPicture
{
    readonly OpcPackage? package;
    byte[]? bytes;

    internal CellPicture(OpcPackage? package, string? part, byte[]? bytes)
    {
        this.package = package;
        Part = part;
        this.bytes = bytes;
    }

    /// <summary>The part the picture is kept in, null for one a program gave or none.</summary>
    internal string? Part { get; }

    internal OpcPackage? Package => package;

    /// <summary>Where the picture is on the web; null for one the workbook keeps.</summary>
    public string? Address { get; internal init; }

    /// <summary>What a screen reader says in the picture's place; empty for nothing.</summary>
    public string Description { get; internal init; } = "";

    /// <summary>How the picture fills its cell; one the workbook keeps is fitted into it.</summary>
    public PictureSizing Sizing { get; internal init; }

    /// <summary>The height of a picture with a size of its own (<see cref="PictureSizing.Custom"/>), in pixels at 100 percent; null for one that follows from its width.</summary>
    public double? Height { get; internal init; }

    /// <summary>The width of a picture with a size of its own, in pixels at 100 percent; null for one that follows from its height.</summary>
    public double? Width { get; internal init; }

    /// <summary>
    /// The picture's file (PNG, JPEG, GIF, BMP, TIFF, WEBP, ICO); null for a picture from the web the workbook does not keep
    /// and nobody fetched (see Workbook.PictureSource).
    /// </summary>
    public byte[]? Data => bytes ??= Part != null && package?.Exists(Part) == true ? package.ReadBytes(Part) : null;

    /// <summary>
    /// The picture's own size in pixels, which is how large a cell shows it, whatever resolution its file states (measured
    /// with 300 by 200 pixels at 192 to the inch); nothing where it is none the engine can read.
    /// </summary>
    internal (double Width, double Height) Size => size ??= Data is { } data ? Measure(data) : default;

    (double, double)? size;

    static (double, double) Measure(byte[] data)
    {
        try
        {
            return ImageInfo.Read(data) is { Width: > 0, Height: > 0 } known ? (known.Width, known.Height) : WebpSize(data);
        }
        catch (Exception error) when (error is ArgumentException or IndexOutOfRangeException or OverflowException or FormatException)
        {
            // A file cut off or damaged in its first bytes is no picture.
            return default;
        }
    }

    /// <summary>Whether a file is a picture cells show, by what it begins with: PNG, JPEG, GIF, BMP, TIFF, WebP, icons.</summary>
    internal static bool IsPicture(byte[] data) => Drawings.DrawingMarkup.PictureType(data) is { } type && type.Extension is not (".emf" or ".wmf")
        || data is [0x52, 0x49, 0x46, 0x46, _, _, _, _, 0x57, 0x45, 0x42, 0x50, ..] || Ico.IsIco(data);

    /// <summary>The same picture with another description.</summary>
    internal CellPicture Described(string description) =>
        new(package, Part, bytes) { Address = Address, Description = description, Sizing = Sizing, Height = Height, Width = Width };

    /// <summary>
    /// Whether two pictures are the same: the same file or address, and described alike, letters in either case (measured: UNIQUE
    /// tells pictures with different alternative texts apart, but not "a" and "A"; the sizing does not count).
    /// </summary>
    internal bool Same(CellPicture? other)
    {
        if (ReferenceEquals(this, other))
            return true;
        return other != null && Address == other.Address && Description.Equals(other.Description, StringComparison.OrdinalIgnoreCase) && (Address != null || SameFile(other));
    }

    bool SameFile(CellPicture other)
    {
        if (Part != null && Part == other.Part && ReferenceEquals(package, other.package))
            return true;
        return (Data, other.Data) switch { (null, null) => true, ({ } a, { } b) => ReferenceEquals(a, b) || a.AsSpan().SequenceEqual(b), _ => false };
    }

    /// <summary>Whether two pictures from the web that are the same look alike, too: in their size, and in the picture that was fetched.</summary>
    internal bool LooksAs(CellPicture? other) =>
        ReferenceEquals(this, other) || other != null && Sizing == other.Sizing && Height == other.Height && Width == other.Width && Description == other.Description && SameFile(other);

    internal int Hash() => HashCode.Combine(Address, Description.GetHashCode(StringComparison.OrdinalIgnoreCase), Address == null ? Data?.Length ?? 0 : 0);

    /// <summary>
    /// Where a picture the workbook keeps comes among those of the same description: Excel sorts them by the first four bytes of the
    /// MD4 digest of their files, read as a number from its low byte on (measured with ten pictures; nothing a user could see).
    /// </summary>
    internal uint Order => order ??= Data is { } data ? Md4(data) : 0;

    uint? order;

    /// <summary>The first four bytes of the MD4 digest of a file (RFC 1320, section 3), read as a number from the low byte on.</summary>
    static uint Md4(byte[] data)
    {
        // The message is filled up with a one, zeros and its length in bits to blocks of 64 bytes.
        var tail = new byte[(data.Length % 64 < 56 ? 64 : 128)];
        var whole = data.Length / 64 * 64;
        data.AsSpan(whole).CopyTo(tail);
        tail[data.Length - whole] = 0x80;
        BinaryPrimitives.WriteUInt64LittleEndian(tail.AsSpan(tail.Length - 8), (ulong)data.Length * 8);
        Span<uint> state = [0x67452301, 0xEFCDAB89, 0x98BADCFE, 0x10325476];
        for (var at = 0; at < whole; at += 64)
            Block(data.AsSpan(at, 64), state);
        for (var at = 0; at < tail.Length; at += 64)
            Block(tail.AsSpan(at, 64), state);
        return state[0];

        static void Block(ReadOnlySpan<byte> block, Span<uint> state)
        {
            Span<uint> now = [state[0], state[1], state[2], state[3]];
            for (var step = 0; step < 48; step++)
            {
                // The word whose turn it is: a, d, c, b, a and so on; the three others are read in the order they follow it.
                var turn = (4 - step % 4) % 4;
                var (b, c, d) = (now[(turn + 1) % 4], now[(turn + 2) % 4], now[(turn + 3) % 4]);
                var (round, k) = (step / 16, step % 16);
                var (mixed, added, word, shift) = round switch
                {
                    0 => (b & c | ~b & d, 0u, k, (k % 4) switch { 0 => 3, 1 => 7, 2 => 11, _ => 19 }),
                    1 => (b & c | b & d | c & d, 0x5A827999u, k % 4 * 4 + k / 4, (k % 4) switch { 0 => 3, 1 => 5, 2 => 9, _ => 13 }),
                    // The third round takes the words in the order of their numbers' bits read backwards.
                    _ => (b ^ c ^ d, 0x6ED9EBA1u, (k & 1) << 3 | (k & 2) << 1 | (k & 4) >> 1 | k >> 3, (k % 4) switch { 0 => 3, 1 => 9, 2 => 11, _ => 15 }),
                };
                now[turn] = BitOperations.RotateLeft(now[turn] + mixed + BinaryPrimitives.ReadUInt32LittleEndian(block[(word * 4)..]) + added, shift);
            }
            for (var i = 0; i < 4; i++)
                state[i] += now[i];
        }
    }
}
