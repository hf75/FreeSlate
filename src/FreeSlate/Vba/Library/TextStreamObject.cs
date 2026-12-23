using System.Text;

namespace FreeSlate.Vba.Library;

/// <summary>
/// Scripting.TextStream: a file read or written as text, in the code page of Windows or in UTF-16. Lines end in a line feed, with a carriage return before it or not; a carriage return
/// alone ends none.
/// </summary>
sealed class TextStreamObject : VbaObject
{
    /// <summary>Error 62: nothing is left to read. Error 54: it is open for something else.</summary>
    const int PastEnd = 62, BadMode = 54;

    public static readonly VbaType Described = VbaType.Of<TextStreamObject>("TextStream", t =>
    {
        t.Get("Line As Long", o => o.Opened.line, "The number of the line where it stands, from 1.");
        t.Get("Column As Long", o => o.Opened.column, "The number of the character in the line, from 1.");
        t.Get("AtEndOfStream As Boolean", o => o.Reading.at == o.text!.Length, "Whether nothing is left to read.");
        t.Get("AtEndOfLine As Boolean", o => o.Reading.at == o.text!.Length || o.text[o.at] is '\r' or '\n', "Whether nothing is left of the line.");
        t.Method("Read(Characters As Long) As String", (o, a) => o.Reading.Take((int)a[0].bits), "So many characters.");
        t.Method("ReadLine As String", o => o.Reading.TakeLine(), "What is left of the line, without its end.");
        t.Method("ReadAll As String", o => o.Reading.Take(int.MaxValue), "All that is left.");
        t.Method("Write(Text As String)", (o, a) => o.Writing.Put(a[0]), "Writes a text.");
        t.Method("WriteLine([Text As String])", (o, a) => o.Writing.Put((a.Has(0) ? a[0].ToText() : "") + "\r\n"), "Writes a text and the end of a line.");
        t.Method("WriteBlankLines(Lines As Long)", (o, a) => o.Writing.Put((int)a[0].bits is >= 0 and <= 10_000_000 and var lines ? new StringBuilder(2 * lines).Insert(0, "\r\n", lines).ToString() : throw VbaErrors.Invalid()), "Writes the ends of so many lines.");
        t.Method("Skip(Characters As Long)", (o, a) => o.Reading.Take((int)a[0].bits, isSkipped: true), "Leaves out so many characters.");
        t.Method("SkipLine", (o, _) => o.Reading.TakeLine(), "Leaves out the rest of the line.");
        t.Method("Close", o => o.Close(), "Closes the file.");
    });

    readonly bool wide;
    Stream? stream;

    /// <summary>What is read, null where it is written.</summary>
    readonly string? text;
    int at, line = 1, column = 1;

    TextStreamObject(Stream stream, bool wide, string? text) => (this.stream, this.wide, this.text) = (stream, wide, text);

    public override VbaType Type => Described;

    TextStreamObject Opened => stream != null ? this : throw VbaErrors.Raise(VbaErrors.ObjectNotSet);

    TextStreamObject Reading => Opened.text != null ? this : throw VbaErrors.Raise(BadMode);

    TextStreamObject Writing => Opened.text == null ? this : throw VbaErrors.Raise(BadMode);

    // ---- Opening

    public static TextStreamObject Create(Stream stream, bool wide)
    {
        if (wide)
        {
            stream.Write([0xFF, 0xFE]);
            stream.Flush();
        }
        return new(stream, wide, null);
    }

    public static TextStreamObject Read(Stream stream, int format)
    {
        var bytes = All(stream);
        var wide = IsWide(bytes, format);
        return new(stream, wide, Decoded(bytes, wide));
    }

    /// <summary>Writes behind what is there; the numbers of line and column count that too.</summary>
    public static TextStreamObject Append(Stream stream, int format)
    {
        var bytes = All(stream);
        var wide = bytes.Length == 0 ? format == -1 : IsWide(bytes, format);
        if (wide && bytes.Length == 0)
            stream.Write([0xFF, 0xFE]);
        var made = new TextStreamObject(stream, wide, null);
        made.Pass(Decoded(bytes, wide));
        stream.Position = stream.Length;
        return made;
    }

    static byte[] All(Stream stream)
    {
        if (stream.Length > 0x3FFFFFFF)
            throw VbaErrors.Raise(VbaErrors.OutOfMemory);
        var bytes = new byte[stream.Length];
        stream.Position = 0;
        stream.ReadExactly(bytes);
        return bytes;
    }

    static bool IsWide(ReadOnlySpan<byte> bytes, int format) => format == -1 || format == -2 && bytes is [0xFF, 0xFE, ..];

    static string Decoded(byte[] bytes, bool wide)
    {
        if (!wide)
            return VbaStandard.AnsiText(bytes);
        var start = bytes is [0xFF, 0xFE, ..] ? 2 : 0;
        var made = new char[(bytes.Length - start) / 2];
        for (var i = 0; i < made.Length; i++)
            made[i] = (char)(bytes[start + 2 * i] | bytes[start + 2 * i + 1] << 8);
        return new string(made);
    }

    // ---- Reading

    void Pass(ReadOnlySpan<char> passed)
    {
        foreach (var c in passed)
        {
            if (c == '\n')
                (line, column) = (line + 1, 1);
            else
                column++;
        }
    }

    string Take(int count, bool isSkipped = false)
    {
        if (count < 0)
            throw VbaErrors.Invalid();
        if (at == text!.Length && count > 0 && !isSkipped)
            throw VbaErrors.Raise(PastEnd);
        count = Math.Min(count, text.Length - at);
        Pass(text.AsSpan(at, count));
        at += count;
        return isSkipped ? "" : text.Substring(at - count, count);
    }

    string TakeLine()
    {
        if (at == text!.Length)
            throw VbaErrors.Raise(PastEnd);
        var end = text.IndexOf('\n', at);
        var taken = Take((end < 0 ? text.Length : end + 1) - at);
        return end < 0 ? taken : taken.EndsWith("\r\n", StringComparison.Ordinal) ? taken[..^2] : taken[..^1];
    }

    // ---- Writing

    void Put(string written)
    {
        byte[] bytes;
        if (wide)
        {
            bytes = new byte[2 * written.Length];
            for (var i = 0; i < written.Length; i++)
                (bytes[2 * i], bytes[2 * i + 1]) = ((byte)written[i], (byte)(written[i] >> 8));
        }
        else
        {
            bytes = VbaStandard.AnsiBytes(written);
            // What the code page has no letter for is refused; the best it has for it is not taken either.
            for (var i = 0; i < written.Length; i++)
            {
                if (VbaStandard.AnsiText([bytes[i]])[0] != written[i])
                    throw VbaErrors.Invalid();
            }
        }
        stream!.Write(bytes);
        stream.Flush();
        Pass(written);
    }

    void Close()
    {
        stream?.Dispose();
        stream = null;
    }

    internal override void Released(VbaMachine machine) => Close();
}
