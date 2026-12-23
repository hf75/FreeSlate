using System.Text;

namespace FreeSlate.Vba.Library;

/// <summary>Of "Microsoft ActiveX Data Objects" the one class programs use without a database: Stream, which turns texts into bytes of any character set and back.</summary>
static class StreamLibrary
{
    public static readonly VbaLibrary Library = new("ADODB", l =>
    {
        l.Add(StreamObject.Described);
        l.Enum("StreamTypeEnum", "adTypeBinary = 1, adTypeText = 2");
        l.Enum("StreamReadEnum", "adReadAll = -1, adReadLine = -2");
        l.Enum("StreamWriteEnum", "adWriteChar = 0, adWriteLine = 1");
        l.Enum("LineSeparatorsEnum", "adCRLF = -1, adLF = 10, adCR = 13");
        l.Enum("SaveOptionsEnum", "adSaveCreateNotExist = 1, adSaveCreateOverWrite = 2");
        l.Enum("ObjectStateEnum", "adStateClosed = 0, adStateOpen = 1, adStateConnecting = 2, adStateExecuting = 4, adStateFetching = 8");
        l.Enum("ConnectModeEnum", "adModeUnknown = 0, adModeRead = 1, adModeWrite = 2, adModeReadWrite = 3, adModeShareDenyRead = 4, adModeShareDenyWrite = 8, adModeShareExclusive = 12, adModeShareDenyNone = 16, adModeRecursive = 4194304");
        l.Enum("StreamOpenOptionsEnum", "adOpenStreamUnspecified = -1, adOpenStreamAsync = 1, adOpenStreamFromRecord = 4");
    }, "Microsoft ActiveX Data Objects 6.1 Library");
}

/// <summary>
/// ADODB.Stream: bytes in memory with a place in them, read and written as bytes (Type 1) or as text in a character set (Type 2, "Unicode" where none is named). A text begins with the
/// mark of its character set, which reading passes over: in UTF-8 it is written too.
/// </summary>
sealed class StreamObject : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<StreamObject>("Stream", t =>
    {
        t.Property("Charset As String", o => o.isText ? o.charset : throw Refused(NotNow), (o, value) => o.ChangeCharset(value.Characters.ToString()), "The character set of the text: \"utf-8\", \"Unicode\", \"windows-1252\" …");
        t.Get("EOS As Boolean", o => o.Opened.Position >= o.Opened.Length, "Whether nothing is left behind the place.");
        t.Property("LineSeparator As LineSeparatorsEnum", o => o.separator, (o, value) => o.separator = value.bits is -1 or 10 or 13 ? (int)value.bits : throw Refused(BadArgument), "What ends a line: -1 for both signs, 10, 13.");
        t.Property("Mode As ConnectModeEnum", o => o.mode, (o, value) => o.mode = o.bytes == null ? (int)value.bits : throw Refused(IsOpen), "What it is opened for.");
        t.Property("Position As Long", o => (int)o.Opened.Position, (o, value) => o.Move(value.bits), "The place in bytes, from 0.");
        t.Get("Size As Long", o => (int)o.Opened.Length, "How many bytes there are.");
        t.Get("State As ObjectStateEnum", o => o.bytes == null ? 0 : 1, "1 where it is open.");
        t.Property("Type As StreamTypeEnum", o => o.isText ? 2 : 1, (o, value) => o.ChangeType((int)value.bits), "Whether it is text (2) or bytes (1).");
        t.Method("Cancel", _ => { }, "Ends what is still being done: nothing here.");
        t.Method("Close", o => o.Close(), "Forgets the bytes.");
        t.Method("CopyTo(DestStream As Stream, [CharNumber As Long = -1])", (o, a) => o.CopyTo(a.Object<StreamObject>(0), a[1].bits), "Writes what stands behind the place into another stream.");
        t.Method("Flush", o => _ = o.Opened, "Writes what was not yet written: nothing here.");
        t.Method("LoadFromFile(FileName As String)", (o, a) => o.Load(a), "Takes the bytes of a file.");
        t.Method("Open([Source], [Mode As ConnectModeEnum = 0], [Options As StreamOpenOptionsEnum = -1], [UserName As String], [Password As String])", (o, a) => o.Open(a), "Makes it ready for use.");
        t.Method("Read([NumBytes As Long = -1])", (o, a) => o.Read(a[0].bits), "So many bytes, or all that are left (-1); Null where there are none.");
        t.Method("ReadText([NumChars As Long = -1]) As String", (o, a) => o.ReadText(a[0].bits), "So many characters, all that are left (-1) or a line (-2).");
        t.Method("SaveToFile(FileName As String, [Options As SaveOptionsEnum = adSaveCreateNotExist])", (o, a) => o.Save(a), "Writes all bytes into a file; over one that is there with 2.");
        t.Method("SetEOS", o => o.Opened.SetLength(o.Opened.Position), "Cuts off what is behind the place.");
        t.Method("SkipLine", o => o.ReadText(-2), "Passes over a line.");
        t.Method("Write(Buffer)", (o, a) => o.Write(a[0]), "Writes an array of bytes.");
        t.Method("WriteText(Data, [Options As StreamWriteEnum = 0])", (o, a) => o.WriteText(a[0].kind == VbaKind.Null ? throw Refused(NoText) : a[0].ToText(), a[1].bits), "Writes a text, with the end of a line behind it where 1 is asked for.");
        t.Create(() => new StreamObject());
    });

    const int BadArgument = 3001, CannotRead = 3002, CannotWrite = 3004, NotNow = 3219, IsClosed = 3704, IsOpen = 3705;

    /// <summary>What is said to a place behind the end and to bytes that are no text, and to Null as a text.</summary>
    internal const int BehindEnd = -2147024809, NoText = -2147352571;

    /// <summary>No text and no array is longer.</summary>
    const int Most = 0x3FFFFFFF;

    internal static VbaException Refused(int number) => new(number, number switch
    {
        BadArgument => "An argument has the wrong type or a value that is not allowed.",
        CannotRead => "The file could not be read.",
        CannotWrite => "The file could not be written.",
        NotNow => "This is not allowed for the stream as it stands.",
        IsClosed => "This is not allowed as long as the object is closed.",
        IsOpen => "This is not allowed as long as the object is open.",
        NoText => "The value is no text.",
        _ => "The place is behind the end, or the bytes are no text of this character set.",
    }, "ADODB.Stream", "", 0);

    MemoryStream? bytes;
    string charset = "Unicode";
    StreamCharset set = StreamCharset.Utf16;
    bool isText = true;
    int separator = -1, mode;

    public override VbaType Type => Described;

    MemoryStream Opened => bytes ?? throw Refused(IsClosed);

    // ---- How it stands

    void ChangeCharset(string name)
    {
        if (!isText || bytes is { Position: > 0 })
            throw Refused(NotNow);
        (set, charset) = (StreamCharset.Of(name) ?? throw Refused(BadArgument), name);
    }

    void ChangeType(int type)
    {
        if (type is not (1 or 2))
            throw Refused(BadArgument);
        if (bytes is { Position: > 0 })
            throw Refused(NotNow);
        isText = type == 2;
    }

    void Move(long to)
    {
        if (to < 0)
            throw Refused(BadArgument);
        Opened.Position = to <= Opened.Length ? to : throw Refused(BehindEnd);
    }

    void Open(in VbaArguments a)
    {
        if (bytes != null)
            throw Refused(IsOpen);
        // What a source names belongs to a server.
        if (a.Has(0) && a[0] is not { kind: VbaKind.String, Characters.Length: 0 })
            throw Refused(CannotRead);
        if (a[1].bits != 0)
            mode = (int)a[1].bits;
        bytes = new();
    }

    void Close()
    {
        _ = Opened;
        bytes = null;
    }

    // ---- Bytes

    MemoryStream Bytes => Opened is var there && !isText ? there : throw Refused(NotNow);

    VbaValue Read(long count)
    {
        var from = Bytes;
        if (count < -1)
            throw Refused(BadArgument);
        var most = (int)(from.Length - from.Position);
        if (most == 0 || count == 0)
            return VbaValue.Null;
        var taken = new byte[count < 0 || count > most ? most : (int)count];
        from.ReadExactly(taken);
        return VbaArray.Of(taken);
    }

    void Write(VbaValue value)
    {
        var to = Bytes;
        if (value.AsArray is not { Rank: 1 } array || array.type.Kind != VbaKind.Byte)
            throw Refused(BadArgument);
        Put(to, array.AsBytes);
    }

    static void Put(MemoryStream to, ReadOnlySpan<byte> bytes)
    {
        if (to.Position + bytes.Length > Most)
            throw VbaErrors.Raise(VbaErrors.OutOfMemory);
        to.Write(bytes);
    }

    // ---- Texts

    MemoryStream Text => Opened is var there && isText ? there : throw Refused(NotNow);

    string Separator => separator switch { 10 => "\n", 13 => "\r", _ => "\r\n" };

    string ReadText(long count)
    {
        var from = Text;
        if (count < -2)
            throw Refused(BadArgument);
        var there = from.GetBuffer().AsSpan(0, (int)from.Length);
        var at = (int)from.Position;
        var (encoding, mark) = set.Of(there);
        if (at == 0)
            at = mark;
        if (count == -1)
        {
            from.Position = there.Length;
            return StreamCharset.Text(encoding, there[at..]);
        }
        // Character by character, for the place behind the last one.
        var decoder = encoding.GetDecoder();
        var text = new StringBuilder();
        Span<char> made = stackalloc char[8];
        var end = Separator;
        var next = at;
        var isWhole = true;
        while (next < there.Length && (count < 0 || text.Length < count))
        {
            text.Append(made[..decoder.GetChars(there.Slice(next++, 1), made, flush: false)]);
            if (count < 0 && text.Length >= end.Length && text[^1] == end[^1] && (end.Length == 1 || text[^2] == end[0]))
            {
                text.Length -= end.Length;
                isWhole = false;
                break;
            }
        }
        // What was no character moves the place on by as much as the one that stands for it takes.
        var read = text.ToString();
        from.Position = count < 0 || !isWhole || !read.Contains('\uFFFD') ? next : Math.Min(there.Length, at + encoding.GetByteCount(read));
        return read;
    }

    void WriteText(string text, long options)
    {
        var to = Text;
        if (options is not (0 or 1))
            throw Refused(BadArgument);
        if (to.Position == 0)
            Put(to, set.Mark);
        Put(to, set.Bytes(text));
        if (options == 1)
            Put(to, set.Bytes(Separator));
    }

    void CopyTo(StreamObject? target, long count)
    {
        var from = Opened;
        if (target?.bytes is not { } to || count < -1)
            throw Refused(BadArgument);
        if (isText && target.isText)
        {
            target.WriteText(ReadText(count), 0);
            return;
        }
        // Bytes do not become a text; a text becomes its bytes.
        if (target.isText)
            throw Refused(NotNow);
        var most = from.Length - from.Position;
        var taken = new byte[count < 0 || count > most ? most : count];
        from.ReadExactly(taken);
        Put(to, taken);
    }

    // ---- Files

    void Load(in VbaArguments a)
    {
        var to = Opened;
        var files = a.Machine.Files;
        byte[] read;
        try
        {
            using var file = files.System.Open(files.Whole(a[0].Characters), FileMode.Open, FileAccess.Read);
            if (file.Length > Most)
                throw VbaErrors.Raise(VbaErrors.OutOfMemory);
            read = new byte[file.Length];
            file.ReadExactly(read);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or VbaException { Number: VbaErrors.BadFileName })
        {
            throw Refused(CannotRead);
        }
        to.SetLength(0);
        to.Write(read);
        to.Position = 0;
    }

    void Save(in VbaArguments a)
    {
        var from = Opened;
        if (a[1].bits is not (1 or 2 or 3))
            throw Refused(BadArgument);
        var files = a.Machine.Files;
        try
        {
            var path = files.Whole(a[0].Characters);
            if ((a[1].bits & 2) == 0 && files.System.Find(path) != null)
                throw Refused(CannotWrite);
            using var file = files.System.Open(path, FileMode.Create, FileAccess.Write);
            from.Position = 0;
            from.CopyTo(file);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or VbaException { Number: VbaErrors.BadFileName })
        {
            throw Refused(CannotWrite);
        }
        from.Position = 0;
    }
}

/// <summary>A character set: its bytes for a text, which mark a text in it begins with.</summary>
sealed class StreamCharset(Encoding encoding, byte[] mark, bool isWide = false)
{
    public static readonly StreamCharset Utf16 = new(new WideEncoding(false), [0xFF, 0xFE], true);
    static readonly StreamCharset BigEndian = new(new WideEncoding(true), []);

    public ReadOnlySpan<byte> Mark => mark;

    public byte[] Bytes(string text) => encoding.GetBytes(text);

    /// <summary>How bytes are read, and how many of them are a mark: that of UTF-16 with the upper byte first is heeded too.</summary>
    public (Encoding Encoding, int Mark) Of(ReadOnlySpan<byte> bytes)
    {
        if (isWide && bytes.StartsWith((ReadOnlySpan<byte>)[0xFE, 0xFF]))
            return (BigEndian.encoding, 2);
        return (encoding, mark.Length > 0 && bytes.StartsWith(mark) ? mark.Length : 0);
    }

    readonly Encoding encoding = encoding;

    /// <summary>
    /// All of a text. What is damaged in the middle of UTF-8 ends it there; damaged at the beginning it is an error where that is not even the first byte of a character (measured). A
    /// character that is not whole at the end is left out.
    /// </summary>
    public static string Text(Encoding encoding, ReadOnlySpan<byte> bytes)
    {
        if (encoding is UTF8Encoding && System.Text.Unicode.Utf8.IsValid(bytes) is false)
        {
            var valid = 0;
            while (System.Text.Rune.DecodeFromUtf8(bytes[valid..], out _, out var length) == System.Buffers.OperationStatus.Done)
                valid += length;
            if (valid > 0)
                return encoding.GetString(bytes[..valid]);
            if (bytes[0] is >= 0x80 and < 0xC0)
                throw StreamObject.Refused(StreamObject.BehindEnd);
        }
        if (encoding.CodePage == 65000 && bytes.IndexOfAnyInRange((byte)0x80, (byte)0xFF) >= 0)
            throw StreamObject.Refused(StreamObject.BehindEnd);
        var decoder = encoding.GetDecoder();
        var made = new char[encoding.GetMaxCharCount(bytes.Length)];
        return new string(made, 0, decoder.GetChars(bytes, made, flush: false));
    }

    /// <summary>The character set of a name; null where there is none of it. "unicodeFFFE" writes as "unicode" does, "_autodetect" is Japanese (measured).</summary>
    public static StreamCharset? Of(string name)
    {
        switch (name.ToUpperInvariant())
        {
            case "UNICODE" or "UTF-16" or "UTF-16LE" or "UNICODEFFFE":
                return Utf16;
            case "UTF-16BE":
                return BigEndian;
            case "UTF-8":
                return new(new UTF8Encoding(false, false), [0xEF, 0xBB, 0xBF]);
            // Names .NET knows and Windows does not.
            case "UTF-32" or "UTF-32BE" or "CP1252" or "UCS-2" or "ISO-10646-UCS-2" or "":
                return null;
            case "US-ASCII" or "ASCII" or "US":
                return new(new PlainEncoding(true), []);
            case "WINDOWS-1252" or "X-ANSI" or "X-USER-DEFINED" or "_AUTODETECT_ALL" or "ISO-8859-1" or "LATIN1":
                return new(new PlainEncoding(false, name.StartsWith("iso", StringComparison.OrdinalIgnoreCase) || name.StartsWith("latin", StringComparison.OrdinalIgnoreCase)), []);
            case "UTF-7":
#pragma warning disable SYSLIB0001 // ADODB writes it, and programs read what others wrote.
                return new(new UTF7Encoding(true), []);
#pragma warning restore SYSLIB0001
            case "_AUTODETECT":
                name = "shift_jis";
                break;
            case "_AUTODETECT_KR":
                name = "ks_c_5601-1987";
                break;
        }
        try
        {
            return CodePagesEncodingProvider.Instance.GetEncoding(name) is { } found ? new(found, []) : Encoding.GetEncoding(name) is var other ? new(other, []) : null;
        }
        catch (Exception e) when (e is ArgumentException or NotSupportedException)
        {
            return null;
        }
    }

    /// <summary>One byte a character: the code page of Western Europe with the characters that stand in for others, or seven bits of it.</summary>
    sealed class PlainEncoding(bool isAscii, bool isStrict = false) : Encoding
    {
        public override int GetByteCount(char[] chars, int index, int count) => count;

        public override int GetBytes(char[] chars, int charIndex, int charCount, byte[] bytes, int byteIndex)
        {
            for (var i = 0; i < charCount; i++)
            {
                var c = chars[charIndex + i];
                var code = FreeSlate.Vba.Library.CodePage.Code(c);
                // ISO 8859-1 has no signs from 0x80 to 0x9F.
                if (isStrict && code is >= 0x80 and < 0xA0)
                    code = (byte)'?';
                if (isAscii && code >= 0x80)
                    code = Seven(c);
                bytes[byteIndex + i] = code;
            }
            return charCount;
        }

        /// <summary>A letter without its accent, else "?".</summary>
        static byte Seven(char c)
        {
            var plain = c.ToString().Normalize(NormalizationForm.FormD)[0];
            return plain < 0x80 ? (byte)plain : (byte)'?';
        }

        public override int GetCharCount(byte[] bytes, int index, int count) => count;

        public override int GetChars(byte[] bytes, int byteIndex, int byteCount, char[] chars, int charIndex)
        {
            for (var i = 0; i < byteCount; i++)
                chars[charIndex + i] = isAscii ? (char)(bytes[byteIndex + i] & 0x7F) : FreeSlate.Vba.Library.CodePage.Character(bytes[byteIndex + i]);
            return byteCount;
        }

        public override int GetMaxByteCount(int charCount) => charCount;

        public override int GetMaxCharCount(int byteCount) => byteCount;
    }

    /// <summary>UTF-16 as it stands: halves of characters that have lost the other one stay.</summary>
    sealed class WideEncoding(bool isBigEndian) : Encoding
    {
        public override int GetByteCount(char[] chars, int index, int count) => count * 2;

        public override int GetBytes(char[] chars, int charIndex, int charCount, byte[] bytes, int byteIndex)
        {
            for (var i = 0; i < charCount; i++)
            {
                var c = chars[charIndex + i];
                (bytes[byteIndex + 2 * i], bytes[byteIndex + 2 * i + 1]) = isBigEndian ? ((byte)(c >> 8), (byte)c) : ((byte)c, (byte)(c >> 8));
            }
            return charCount * 2;
        }

        public override int GetCharCount(byte[] bytes, int index, int count) => count / 2;

        public override int GetChars(byte[] bytes, int byteIndex, int byteCount, char[] chars, int charIndex)
        {
            for (var i = 0; i < byteCount / 2; i++)
            {
                var (first, second) = (bytes[byteIndex + 2 * i], bytes[byteIndex + 2 * i + 1]);
                chars[charIndex + i] = (char)(isBigEndian ? first << 8 | second : second << 8 | first);
            }
            return byteCount / 2;
        }

        public override int GetMaxByteCount(int charCount) => charCount * 2;

        public override int GetMaxCharCount(int byteCount) => byteCount / 2 + 1;

        public override Decoder GetDecoder() => new Pairs(this);

        /// <summary>Remembers a byte whose other half is to come.</summary>
        sealed class Pairs(WideEncoding encoding) : Decoder
        {
            byte first;
            bool hasFirst;

            public override int GetCharCount(byte[] bytes, int index, int count) => (count + (hasFirst ? 1 : 0)) / 2;

            public override int GetChars(byte[] bytes, int byteIndex, int byteCount, char[] chars, int charIndex)
            {
                var made = 0;
                var pair = new byte[2];
                for (var i = 0; i < byteCount; i++)
                {
                    if (!hasFirst)
                    {
                        (first, hasFirst) = (bytes[byteIndex + i], true);
                        continue;
                    }
                    (pair[0], pair[1], hasFirst) = (first, bytes[byteIndex + i], false);
                    made += encoding.GetChars(pair, 0, 2, chars, charIndex + made);
                }
                return made;
            }
        }
    }
}
