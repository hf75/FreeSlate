using System.Globalization;
using System.Text;

namespace FreeSlate.Pdf;

// ISO 32000-1, 7.2–7.3. Names are strings, PDF strings are bytes until a consumer chooses
// an encoding. Keep references indirect, including the back edges of the page tree.
readonly record struct Reference(int Id, int Generation);
readonly record struct Keyword(string Value);
sealed class Dict : Dictionary<string, object?>
{
    public int? Number;
    public byte[]? Stream;
    public bool CryptProcessed, ClearMetadata;
    public string? ExplicitCryptFilter;
    public int? RawRecipientGrant;
    public Func<byte[]>? OpenPrivateEmbedded;
    internal PdfFieldEdit? WidgetEdit;
    // Per-item FDF default appearances are transient formatting programs.
    internal byte[]?[]? ChoiceAppearance;
    internal Dict? WidgetOwner;
    public Func<System.Security.Cryptography.X509Certificates.X509Certificate2, byte[]>? OpenEmbedded;
    public int ContentsStart, ContentsEnd, MacStart, MacEnd;
    public object? Get(string key) => this.GetValueOrDefault(key);
}

sealed class Lexer(byte[] data, int start = 0, PdfDiagnostics? diagnostics = null)
{
    public int Position = start;
    // A compressed object's byte interval is its lexical input. Adjacent
    // PDF 2.0 member values need no intervening delimiter.
    internal int End = data.Length;
    internal PdfFile? Owner;
    internal bool IsFdf;
    // Incremental writers promote compressed objects to standalone objects.
    // These are the only tokens whose bytes change when applying StrF.
    internal Action<int, int, byte[]>? StringRead;
    // 9.4.3. Only the legacy text-showing operand distinguishes an
    // unquoted pair from its escaped spelling. Retain one bit per operand,
    // including the entire array of a TJ operator.
    internal bool HasLiteralPair { get; private set; }
    internal Action<int, int>? InlineRead;
    internal Action<object>? IntegralRealRead;
    internal Action<object,long>? WideIntegerRead;
    internal Action<string>? OuterDictionaryKey;
    public int Peek => Position < End ? data[Position] : -1;
    public static bool Space(int c) => c is 0 or 9 or 10 or 12 or 13 or 32;
    internal static bool Delimiter(int c) => c < 0 || Space(c) || c is '(' or ')' or '<' or '>' or '[' or ']' or '/' or '%';
    public static int Hex(int c) => c switch
    {
        >= '0' and <= '9' => c - '0',
        >= 'a' and <= 'f' => c - 'a' + 10,
        >= 'A' and <= 'F' => c - 'A' + 10,
        _ => -1
    };

    public void Skip()
    {
        while (true)
        {
            while (Space(Peek)) Position++;
            if (Peek != '%') return;
            while (Peek is not (-1 or 10 or 13)) Position++;
        }
    }

    public bool Take(ReadOnlySpan<byte> token)
    {
        Skip();
        if (token.Length > End - Position || !data.AsSpan(Position, token.Length).SequenceEqual(token) ||
            // 7.2.3. A delimiter ends itself, as in ">>stream".
            !Delimiter(token[^1]) && Position + token.Length < End && !Delimiter(data[Position + token.Length])) return false;
        Position += token.Length;
        return true;
    }

    public int Integer()
    {
        Skip();
        if (!TryUnsigned(out var n)) throw Error("Integer expected");
        return n;
    }

    // Do not widen the separate grammar for offsets or xref rows.
    // In a generation number, signed zero still represents zero.
    bool TryIdentifier(out int n,out bool noncanonical)
    {
        int begin = Position;
        bool negative = Peek=='-';
        if (Peek is '+' or '-') Position++;
        if (!TryUnsigned(out n) || negative && n!=0)
        {
            noncanonical = false;
            return false;
        }
        noncanonical = data[begin] is (byte)'+' or (byte)'-' ||
            Position-begin>1 && data[begin]=='0';
        return true;
    }

    public int Identifier()
    {
        Skip();
        if (!TryIdentifier(out int n,out bool noncanonical)) throw Error("Object identifier expected");
        if (noncanonical) diagnostics?.IdentifierSpelling(true);
        return n;
    }

    bool TryUnsigned(out int n)
    {
        int begin = Position;
        n = 0;
        while (Peek is >= '0' and <= '9')
        {
            if (n > (int.MaxValue - (Peek - '0')) / 10) return false;
            n = n * 10 + Peek - '0';
            Position++;
        }
        return begin < Position && Delimiter(Peek);
    }

    public InvalidDataException Error(string reason) => new($"{reason} at byte {Position}.");

    public object? Read(bool references = true, int depth = 0)
    {
        if (depth > 64) throw Error("PDF nesting limit");
        Skip();
        var c = Peek;
        if (depth == 0 && c is '(' or '<' or '[') HasLiteralPair = false;
        if (c == -1) throw Error("Unexpected end of PDF data");
        Position++;
        switch (c)
        {
            case '/':
                var name = new StringBuilder();
                while (!Delimiter(Peek))
                {
                    if (Peek == '#' && Position + 2 < End && Hex(data[Position + 1]) >= 0 && Hex(data[Position + 2]) >= 0)
                    {
                        int code = Hex(data[Position + 1]) * 16 + Hex(data[Position + 2]);
                        if (code == 0) diagnostics?.Add("7.3.5", "NameNull", "A PDF name cannot contain the null byte.");
                        name.Append((char)code);
                        Position += 3;
                    }
                    else
                    {
                        if (Peek == '#' && diagnostics?.Header is not ("1.0" or "1.1"))
                            diagnostics?.Add("7.3.5", "InvalidNameEscape", "Expected two hex digits after # in a name.");
                        if (Peek is '{' or '}') diagnostics?.NameBrace();
                        if (Peek is < 33 or > 126)
                            diagnostics?.Advise("RawNameByte",
                                "Use a two-digit hexadecimal escape for name bytes outside printable ASCII.",
                                clause:"7.3.5");
                        name.Append((char)data[Position++]);
                    }
                    if (name.Length > 16384) throw Error("PDF name length limit");
                }
                if (name.Length > 127)
                    diagnostics?.Advise("LongName", "A decoded name exceeds the historical limit of 127 bytes.");
                return name.ToString();
            case '(':
                return StringValue(Position - 1, Literal(), references);
            case '<' when Peek == '<':
                Position++;
                var dict = new Dict();
                int entries = 0;
                var keys = diagnostics == null ? null : new HashSet<string>();
                while (true)
                {
                    Skip();
                    if (Peek == '>' && Position + 1 < End && data[Position + 1] == '>')
                    {
                        Position += 2;
                        return dict;
                    }
                    if (++entries > 65536) throw Error("PDF dictionary entry limit");
                    if (Peek != '/' || Read(references, depth + 1) is not string key)
                    {
                        diagnostics?.Add("7.3.7","DictionaryKey","A dictionary key must be a direct name.");
                        throw Error("Dictionary key expected");
                    }
                    if (depth == 0) OuterDictionaryKey?.Invoke(key);
                    if (keys != null && !keys.Add(key))
                        diagnostics!.Add("7.3.7", "DuplicateKey", "A dictionary key occurs more than once.");
                    if (key == "Contents") { Skip(); dict.ContentsStart = Position; }
                    if (key == "MAC") { Skip(); dict.MacStart = dict.MacStart == 0 ? Position : -1; }
                    var item = Read(references, depth + 1);
                    if (item is Keyword) diagnostics?.Add("7.3.7", "DictionaryValue", "Unexpected keyword as dictionary value.");
                    if (item == null) dict.Remove(key);
                    else dict[key] = item;
                    if (key == "Contents") dict.ContentsEnd = Position;
                    if (key == "MAC") dict.MacEnd = Position;
                }
            case '<':
                int first = Position;
                while (Peek is not (-1 or '>')) Position++;
                if (Peek < 0) throw Error("Open hex string");
                try { return StringValue(first - 1, Unhex(data.AsSpan(first, Position++ - first)), references); }
                catch (InvalidDataException)
                {
                    diagnostics?.Add("7.3.4.3", "HexStringDigit", "Expected a hex digit or PDF white space in a hex string.");
                    throw;
                }
            case '[':
                var array = new List<object?>();
                while (true)
                {
                    Skip();
                    if (Peek == ']')
                    {
                        Position++;
                        return array.ToArray();
                    }
                    if (array.Count >= 1_000_000) throw Error("Array limit");
                    var entry = Read(references, depth + 1);
                    if (entry is Keyword) diagnostics?.Add("7.3.6", "ArrayValue", "Unexpected keyword in array.");
                    array.Add(entry);
                }
        }
        int begin = Position - 1;
        while (!Delimiter(Peek)) Position++;
        if (Position - begin > 1024) throw Error("PDF token length limit");
        var token = data.AsSpan(begin, Position - begin);
        bool numeric = c is '+' or '-' or '.' or >= '0' and <= '9';
        if (numeric && double.TryParse(token, NumberStyles.Float, CultureInfo.InvariantCulture, out double number))
        {
            // NumberStyles.Float also accepts exponent notation and some
            // non-PDF whitespace. Keep tolerant reading separate from auditing.
            if (diagnostics != null && !DecimalSyntax(token))
                diagnostics.Add("7.3.3", "NumericSyntax", "Expected signed or unsigned decimal digits with at most one decimal point.");
            if (!double.IsFinite(number)) throw Error("PDF numeric range limit");
            if ((references || diagnostics!=null && depth>0) &&
                number is > 0 and <= int.MaxValue && number == (int)number)
            {
                int saved = Position;
                Skip();
                if (TryIdentifier(out var generation,out bool alternate))
                {
                    if (Take("R"u8))
                    {
                        if (IsFdf && (generation != 0 || token.Contains((byte)'.') || !DecimalSyntax(token)))
                            throw Error("FDF references require integer identifiers and generation zero");
                        if (!references)
                        {
                            // Content operands cannot contain indirect references,
                            // even inside a nested property list. Never follow one.
                            diagnostics!.Add("7.8.2","content.indirect",
                                "Use a named resource for indirect objects in a content stream.");
                            return null;
                        }
                        if (diagnostics != null)
                        {
                            if (token.Contains((byte)'.') || generation>65535 || !DecimalSyntax(token))
                                diagnostics.Add("7.3.10","ReferenceSyntax","Invalid object or generation number in a reference.");
                            else if (alternate || token[0] is (byte)'+' or (byte)'0')
                                diagnostics.IdentifierSpelling(false);
                        }
                        return new Reference((int)number, generation);
                    }
                }
                Position = saved;
            }
            object value = number;
            if (references && Math.Abs(number)>=9007199254740992d && !token.Contains((byte)'.'))
            {
                Owner?.RememberWideInteger(value,token);
                if (WideIntegerRead!=null && long.TryParse(token,NumberStyles.AllowLeadingSign,
                    CultureInfo.InvariantCulture,out long exact)) WideIntegerRead(value,exact);
            }
            if ((references || diagnostics!=null) && token.Contains((byte)'.'))
            {
                bool whole = number == Math.Truncate(number);
                if (whole || references && token.Length >= 16) Owner?.RememberReal(value,token,whole);
                if (whole) IntegralRealRead?.Invoke(value);
            }
            if (diagnostics != null)
            {
                if (token.Contains((byte)'.'))
                {
                    if (Math.Abs(number) is > 3.403e38 or (> 0 and < 1.175e-38) ||
                        number == 0 && token.IndexOfAnyInRange((byte)'1', (byte)'9') >= 0)
                        diagnostics.Advise("RealPrecision", "A real can overflow or underflow on single-precision readers.");
                }
                else if (number is < int.MinValue or > int.MaxValue)
                    diagnostics.Advise("WideInteger", "An integer exceeds the range of a signed 32-bit value.");
            }
            return value;
        }
        if (numeric && references)
            diagnostics?.Add("7.3.3", "NumericSyntax", "Invalid numeric object. Adjacent numbers require a separator.");
        if (token.SequenceEqual("true"u8)) return true;
        if (token.SequenceEqual("false"u8)) return false;
        if (token.SequenceEqual("null"u8)) return null;
        return new Keyword(Encoding.Latin1.GetString(token));
    }

    internal static bool DecimalSyntax(ReadOnlySpan<byte> token)
    {
        int i = token[0] is (byte)'+' or (byte)'-' ? 1 : 0;
        bool point = false, digit = false;
        for (; i < token.Length; i++)
        {
            if (token[i] is >= (byte)'0' and <= (byte)'9') digit = true;
            else if (!point && token[i] == '.') point = true;
            else return false;
        }
        return digit;
    }

    // The limit concerns individual decoded strings in content programs,
    // including array and property-list operands, never ordinary file strings.
    byte[] StringValue(int begin, byte[] bytes, bool references)
    {
        StringRead?.Invoke(begin, Position, bytes);
        if (!references && bytes.Length > 32767)
            diagnostics?.Advise("LongContentString", "A content string exceeds 32,767 decoded bytes.");
        return bytes;
    }

    byte[] Literal()
    {
        using var bytes = new MemoryStream();
        int nesting = 1;
        while (Peek >= 0)
        {
            int c = data[Position++];
            if (c == '(') { HasLiteralPair = true; nesting++; }
            if (c == ')' && --nesting == 0) return bytes.ToArray();
            if (c == '\\' && Peek >= 0)
            {
                c = data[Position++];
                if (c is 10 or 13)
                {
                    if (c == 13 && Peek == 10) Position++;
                    continue;
                }
                if (c is >= '0' and <= '7')
                {
                    c -= '0';
                    for (int i = 0; i < 2 && Peek is >= '0' and <= '7'; i++) c = 8 * c + data[Position++] - '0';
                }
                else c = c switch { 'n' => 10, 'r' => 13, 't' => 9, 'b' => 8, 'f' => 12, _ => c };
            }
            else if (c == 13)
            {
                if (Peek == 10) Position++;
                c = 10;
            }
            bytes.WriteByte((byte)c);
        }
        throw Error("Open literal string");
    }

    public static byte[] Unhex(ReadOnlySpan<byte> input)
    {
        using var output = new MemoryStream();
        int high = -1;
        foreach (byte c in input)
        {
            if (Space(c)) continue;
            if (c == '>') break;
            int digit = Hex(c);
            if (digit < 0) throw new InvalidDataException("Invalid hex digit.");
            if (high < 0) high = digit;
            else { output.WriteByte((byte)(high * 16 + digit)); high = -1; }
        }
        if (high >= 0) output.WriteByte((byte)(high * 16));
        return output.ToArray();
    }

    public byte[] Bytes(int length, bool inline = false, string? filter = null, bool skip = false,
        Func<byte[], int, int>? measure = null, bool? asciiSeparator = null)
    {
        if (inline && (asciiSeparator ?? filter is "AHx" or "ASCIIHexDecode" or "A85" or "ASCII85Decode"))
        {
            while (Space(Peek)) Position++;
        }
        // For binary ID, consume one separator. A following LF may be the
        // first sample. Tolerate CRLF for codecs whose headers cannot start
        // with LF (zlib, JPEG SOI and LZW's initial clear code).
        else if (Peek == 13 && (!inline || filter is "FlateDecode" or "Fl" or "DCTDecode" or "DCT" or "LZWDecode" or "LZW"))
        {
            Position++;
            if (Peek == 10) Position++;
        }
        else if (Space(Peek)) Position++;
        int first = Position;
        byte[] Payload(int size)
        {
            if (inline) InlineRead?.Invoke(first,first+size);
            return skip ? [] : data.AsSpan(first,size).ToArray();
        }
        bool declared = inline && length >= 0;
        if (inline && length < 0) length = measure?.Invoke(data, first) ?? InlineLength(filter, first);
        ReadOnlySpan<byte> end = inline ? "EI"u8 : "endstream"u8;
        if (length >= 0 && length <= data.Length - first)
        {
            Position += length;
            if (Take(end) && (inline || AtObjectEnd(declaredLength: true))) return Payload(length);
        }
        if (declared && filter is { Length: > 0 })
        {
            // A stale L may point inside a filter. Try its real boundary before
            // falling back to recovery by searching for delimited EI tokens.
            Position = first;
            length = measure?.Invoke(data, first) ?? InlineLength(filter, first);
            if (length >= 0 && length <= data.Length - first)
            {
                Position += length;
                if (Take(end)) return Payload(length);
            }
        }
        // Damaged lengths and filtered inline images without a length.
        Position = first;
        while (Position < data.Length)
        {
            int next = data.AsSpan(Position).IndexOf(end);
            if (next < 0) break;
            Position += next;
            int at = Position;
            if ((!inline || at > first && Space(data[at - 1])) && Take(end) && (inline || AtObjectEnd()))
            {
                if (at > first && (inline || data[at - 1] == 10)) at--;
                if (at > first && data[at - 1] == 13 && (!inline || data[at] == 10)) at--;
                return Payload(at-first);
            }
            Position = at + 1;
        }
        Position = data.Length;
        throw Error("Unterminated stream");
    }

    // A damaged Length can point right at a delimited endstream inside binary
    // data. Require the companion endobj, leaving it for the object parser.
    bool AtObjectEnd(bool declaredLength = false)
    {
        int after = Position;
        bool complete = Take("endobj"u8);
        // Keep a declared boundary next to an index or another object so the
        // validator can still diagnose a missing endobj without swallowing it.
        if (!complete && declaredLength)
        {
            complete = Peek < 0 || Take("xref"u8) || Take("trailer"u8) || Take("startxref"u8) ||
                TryUnsigned(out _) && NextObject();
        }
        Position = after;
        return complete;

        bool NextObject()
        {
            Skip();
            return TryUnsigned(out _) && Take("obj"u8);
        }
    }

    // Whitespace-delimited EI can occur inside compressed data. Prefer the outer
    // filter's end marker. Bytes() still confirms EI after the computed boundary.
    int InlineLength(string? filter, int start)
    {
        var src = data.AsSpan(start);
        int p = 0;
        switch (filter)
        {
            case "ASCIIHexDecode" or "AHx":
                return src.IndexOf((byte)'>') is >= 0 and var hex ? hex + 1 : -1;
            case "ASCII85Decode" or "A85":
                return src.IndexOf("~>"u8) is >= 0 and var asc ? asc + 2 : -1;
            case "RunLengthDecode" or "RL":
                while (p < src.Length)
                {
                    int count = src[p++];
                    if (count == 128) return p;
                    p += count < 128 ? count + 1 : 1;
                }
                break;
            case "DCTDecode" or "DCT":
                while (p < src.Length)
                {
                    if (src[p++] != 0xff) continue;
                    while (p < src.Length && src[p] == 0xff) p++;
                    if (p == src.Length) break;
                    int marker = src[p++];
                    if (marker == 0xd9) return p;
                    if (marker is 0 or 1 or >= 0xd0 and <= 0xd8) continue;
                    if (p + 2 > src.Length) break;
                    int size = 256 * src[p] + src[p+1];
                    if (size < 2) break;
                    p += size;
                }
                break;
            case "FlateDecode" or "Fl":
                using (var input = new MemoryStream(data, start, src.Length, false))
                using (var z = new System.IO.Compression.ZLibStream(input, System.IO.Compression.CompressionMode.Decompress))
                {
                    Span<byte> block = stackalloc byte[8192];
                    int n, total = 0;
                    uint a = 1, b = 0;
                    while ((n = z.Read(block)) != 0)
                    {
                        if ((total += n) > PdfFile.Limit) throw Error("Inline Flate size limit");
                        foreach (var sample in block[..n])
                        {
                            a = (a + sample) % 65521;
                            b = (b + a) % 65521;
                        }
                    }
                    // Some runtimes buffer bytes beyond the Adler-32 trailer.
                    p = (int)input.Position;
                    for (int end = p; end >= Math.Max(6, p - 16384); end--)
                        if (System.Buffers.Binary.BinaryPrimitives.ReadUInt32BigEndian(src[(end - 4)..]) == (b << 16 | a))
                            return end;
                }
                break;
        }
        return -1;
    }
}
