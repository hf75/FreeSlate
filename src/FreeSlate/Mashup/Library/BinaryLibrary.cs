using System.IO.Compression;
using System.Text;

namespace FreeSlate.Mashup;

/// <summary>The functions of bytes, of lines of text and of identifiers.</summary>
static class BinaryLibrary
{
    public static void Add(LibraryBuilder to)
    {
        to.Choices("BinaryEncoding", "Base64", "Hex");
        to.Choices("TextEncoding", ("Utf16", TextCode.Utf16), ("Unicode", TextCode.Utf16), ("BigEndianUnicode", TextCode.BigEndian), ("Windows", TextCode.Windows), ("Ascii", TextCode.Ascii), ("Utf8", TextCode.Utf8));
        to.Choices("Compression", ("None", -1), ("GZip", 0), ("Deflate", 1), ("Snappy", 2), ("Brotli", 3), ("LZ4", 4), ("Zstandard", 5));
        to.Choices("BufferMode", ("Eager", 1), ("Delayed", 2));

        to.Function("Binary.Length", "(binary as nullable binary) as nullable Int32.Type", c => c[0] is MBinary binary ? binary.Length : MNull.Value);
        to.Function("Binary.ApproximateLength", "(binary as nullable binary) as nullable number", c => c.Has(0) ? MNumber.Of(c.Bytes(0).Length) : MNull.Value);
        to.Function("Binary.Buffer", "(binary as nullable binary) as nullable binary", c => c.Has(0) ? new MBinary(c.Bytes(0)) : MNull.Value);
        to.Function("Binary.Combine", "(binaries as list) as binary", c =>
        {
            var all = new List<byte>();
            foreach (var value in c.List(0).Values)
                all.AddRange((value as MBinary ?? throw MException.NotOfType(value, MType.Binary)).Bytes);
            return new MBinary([.. all]);
        });
        to.Function("Binary.From", "(value as any, optional encoding as nullable number) as nullable binary", c => c[0] switch
        {
            MNull or MBinary => c[0],
            MText text => new MBinary(Read(text, c, 1)),
            _ => throw MException.Format("The value cannot be made a binary.", c[0]),
        });
        to.Function("Binary.FromText", "(text as nullable text, optional encoding as nullable number) as nullable binary", c => c[0] is MText text ? new MBinary(Read(text, c, 1)) : MNull.Value);
        to.Function("Binary.ToText", "(binary as nullable binary, optional encoding as nullable number) as nullable text", c =>
            !c.Has(0) ? MNull.Value : MText.Of(IsHex(c, 1) ? Convert.ToHexStringLower(c.Bytes(0)) : Convert.ToBase64String(c.Bytes(0))));
        to.Function("Binary.FromList", "(list as list) as binary", c => new MBinary(OfNumbers(c.List(0), c.Engine.Cancellation)));
        to.Function("Binary.ToList", "(binary as binary) as list", c => MList.Of([.. c.Bytes(0).Select(b => MNumber.Of(b))]));
        to.Function("Binary.Range", "(binary as binary, offset as Int32.Type, optional count as nullable Int32.Type) as binary", c =>
        {
            var offset = Count(c, 1);
            return ((MBinary)c[0]).Range(offset, c.Has(2) ? Count(c, 2) : null);
        });
        to.Function("Binary.Split", "(binary as binary, pageSize as Int64.Type) as list", c =>
        {
            var (bytes, size) = (c.Bytes(0), c.Whole(1));
            return size > 0 ? MList.Of([.. bytes.Chunk(size).Select(p => new MBinary(p))]) : throw MException.Expression("The number must be greater than zero.", c[1]);
        });
        to.Function("Binary.InferContentType", "(source as binary) as record", c => ContentKind.Of(c.Bytes(0), c[0].Metadata.Option("Content.Type") as MText));
        to.Function("Binary.Compress", "(binary as nullable binary, compressionType as number) as nullable binary", c => c.Has(0) ? new MBinary(Packed(c.Bytes(0), c)) : MNull.Value);
        to.Function("Binary.Decompress", "(binary as nullable binary, compressionType as number) as nullable binary", c => c.Has(0) ? new MBinary(Unpacked(c.Bytes(0), c)) : MNull.Value);

        to.Function("Text.ToBinary", "(text as nullable text, optional encoding as nullable number, optional includeByteOrderMark as nullable logical) as nullable binary",
            c => c.Has(0) ? new MBinary(TextCode.Bytes(c.Text(0), TextCode.Of(c, 1), c.Logical(2))) : MNull.Value);
        to.Function("Text.FromBinary", "(binary as nullable binary, optional encoding as nullable number) as nullable text",
            c => c.Has(0) ? MText.Of(TextCode.Text(c, 0, 1)) : MNull.Value);

        Lines(to);
    }

    static int Count(Call call, int parameter) => call.Whole(parameter) is var count && count >= 0 ? count : throw MException.Expression("The number must not be negative.", call[parameter]);

    /// <summary>Bytes by their numbers.</summary>
    internal static byte[] OfNumbers(MList list, CancellationToken cancel)
    {
        var bytes = new List<byte>(list.TryCount(out var count) && count <= Largest ? (int)count : 0);
        foreach (var value in list.Values)
        {
            if ((bytes.Count & 0xFFF) == 0xFFF)
                cancel.ThrowIfCancellationRequested();
            if (bytes.Count == Largest || count > Largest)
                throw MException.Expression("There are more than a gigabyte of bytes.");
            bytes.Add(Byte(value));
        }
        return [.. bytes];
    }

    static byte Byte(MValue value) => (value as MNumber ?? throw MException.NotOfType(value, MType.Number)).TryWhole(out var whole) && whole is >= 0 and <= 255 ? (byte)whole
        : throw MException.Expression("A byte is a whole number from 0 to 255.", value);

    static bool IsHex(Call call, int parameter) => call.Whole(parameter, 0) switch
    {
        0 => false,
        1 => true,
        _ => throw MException.Expression("The number stands for no way to write bytes: BinaryEncoding.Base64 and BinaryEncoding.Hex do.", call[parameter]),
    };

    static byte[] Read(MText text, Call call, int parameter) =>
        IsHex(call, parameter) ? OfHexadecimal(text) : OfBase64(text) ?? throw MException.Expression("The text is not in base 64.", text);

    /// <summary>The bytes a text in base 64 stands for; blanks and ends of lines in it do not count. Null for a text that is none.</summary>
    internal static byte[]? OfBase64(MText text)
    {
        try
        {
            return Convert.FromBase64String(text.Text);
        }
        catch (FormatException)
        {
            return null;
        }
    }

    static byte[] OfHexadecimal(MText text)
    {
        var digits = text.Text;
        if (digits.Length % 2 != 0 || digits.Any(char.IsWhiteSpace))
            throw MException.Format("The text holds no bytes in hexadecimal digits.", text);
        foreach (var c in digits)
        {
            if (!char.IsAsciiHexDigit(c))
                throw MException.Format("The character is no hexadecimal digit.", MText.Of(c.ToString()));
        }
        return Convert.FromHexString(digits);
    }

    // --- Packed bytes ---------------------------------------------------------------------------------------------

    /// <summary>What bytes unpack to at most, and how many a list may give: a few letters can stand for gigabytes.</summary>
    const int Largest = 1 << 30;

    static byte[] Packed(byte[] bytes, Call call)
    {
        using var packed = new MemoryStream();
        using (var stream = call.Whole(1) switch
        {
            0 => new GZipStream(packed, CompressionLevel.Optimal, true),
            1 => (Stream)new DeflateStream(packed, CompressionLevel.Optimal, true),
            -1 => packed,
            _ => throw MException.Expression("Nothing is packed this way here.", call[1]),
        })
            stream.Write(bytes);
        return packed.ToArray();
    }

    static byte[] Unpacked(byte[] bytes, Call call)
    {
        using var packed = new MemoryStream(bytes);
        using Stream stream = call.Whole(1) switch
        {
            0 => new GZipStream(packed, CompressionMode.Decompress),
            1 => new DeflateStream(packed, CompressionMode.Decompress),
            -1 => packed,
            _ => throw MException.Expression("Nothing is unpacked this way here.", call[1]),
        };
        try
        {
            using var all = new MemoryStream();
            var buffer = new byte[81920];
            while (stream.Read(buffer) is var read && read > 0)
            {
                call.Engine.Cancellation.ThrowIfCancellationRequested();
                if (all.Length + read > Largest)
                    throw MException.Expression("The bytes unpack to more than a gigabyte.");
                all.Write(buffer, 0, read);
            }
            return all.ToArray();
        }
        catch (InvalidDataException)
        {
            throw MException.Format("The bytes are not packed this way.");
        }
    }

    // --- Lines ----------------------------------------------------------------------------------------------------

    static void Lines(LibraryBuilder to)
    {
        to.Function("Lines.FromText", "(text as text, optional quoteStyle as any, optional includeLineSeparators as nullable logical) as list",
            c => MList.OfTexts(Cut(c.Text(0), IsQuoting(c[1]), c.Logical(2))).Typed(MType.Text));
        to.Function("Lines.FromBinary", "(binary as binary, optional quoteStyle as any, optional includeLineSeparators as nullable logical, optional encoding as nullable number) as list",
            c => MList.OfTexts(Cut(TextCode.Text(c, 0, 3), IsQuoting(c[1]), c.Logical(2))).Typed(MType.Text));
        to.Function("Lines.ToText", "(lines as list, optional lineSeparator as nullable text) as text", c => MText.Of(Joined(c)));
        to.Function("Lines.ToBinary", "(lines as list, optional lineSeparator as nullable text, optional encoding as nullable number, optional includeByteOrderMark as nullable logical) as binary",
            c => new MBinary(TextCode.Bytes(Joined(c), TextCode.Of(c, 2), c.Logical(3))));
    }

    static string Joined(Call call)
    {
        var text = new StringBuilder();
        foreach (var line in call.List(0).Values)
            text.Append((line as MText ?? throw MException.NotOfType(line, MType.Text)).Text).Append(call.TextOrNull(1) ?? "\r\n");
        return text.ToString();
    }

    /// <summary>Whether quotes count (<c>QuoteStyle.Type</c>).</summary>
    internal static bool IsQuoting(MValue style, bool other = false) => style switch
    {
        MNull => other,
        MNumber number => number.Double switch
        {
            0 => false,
            1 => true,
            _ => throw MException.Expression("The number stands for nothing here: QuoteStyle.None and QuoteStyle.Csv do.", style),
        },
        MRecord options => IsQuoting(options.Find("QuoteStyle") ?? MNull.Value, other),
        _ => throw MException.NotOfType(style, MType.Number),
    };

    /// <summary>A text cut into its lines; a break inside of quotes ends none where quotes count.</summary>
    internal static List<string> Cut(string text, bool quoting, bool keep)
    {
        var lines = new List<string>();
        var (start, quoted) = (0, false);
        for (var i = 0; i < text.Length; i++)
        {
            if (quoting && text[i] == '"')
                quoted = !quoted;
            if (quoted || text[i] is not ('\r' or '\n'))
                continue;
            var end = text[i] == '\r' && i + 1 < text.Length && text[i + 1] == '\n' ? i + 2 : i + 1;
            lines.Add(text[start..(keep ? end : i)]);
            start = end;
            i = end - 1;
        }
        if (start < text.Length)
            lines.Add(text[start..]);
        return lines;
    }
}
