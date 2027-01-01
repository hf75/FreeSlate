using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using FreeSlate.Xlsx;
using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Library;

/// <summary>What the statements for files do, and Debug.Print: the compiler calls these functions, programs cannot.</summary>
static class FileStatements
{
    public static readonly VbaType Module = VbaType.Module("FileStatements", m =>
    {
        m.Sub("OpenFile(Path As Any, File As Any, Mode As Any, Access As Any, Lock As Any, Length As Any)", a =>
            a.Machine.Files.Open(a[0].Characters, Whole(a, 1), (VbaWord)Whole(a, 2), (VbaFileAccess)Whole(a, 3), (VbaFileAccess)Whole(a, 4), !a.Has(5) ? -1 : Whole(a, 5) is not 0 and var length ? length : throw VbaErrors.Invalid()));
        m.Sub("CloseFiles([File As Any])", a =>
        {
            if (a.Has(0))
                a.Machine.Files.Close(Whole(a, 0));
            else
                a.Machine.Files.CloseAll();
        });
        m.Sub("NeedFile(File As Any)", a => File(a));
        m.Sub("NeedObject(Object As Any)", a => _ = a[0] is { kind: VbaKind.Object, o: not null } ? 0 : throw VbaErrors.Raise(VbaErrors.ObjectRequired));
        m.Sub("PrintItems(File As Any, EndsLine As Any, Items As Any)", a => PrintAll(a, Print));
        m.Sub("WriteItems(File As Any, EndsLine As Any, Items As Any)", a => PrintAll(a, Write));
        m.Sub("RenameFile(From As Any, To As Any)", Rename);
        m.Sub("SeekFile(File As Any, Position As Any)", a => File(a).Next = a.Region.ToLong(a[1]));
        m.Sub("SetWidth(File As Any, Width As Any)", a => VbaStandard.SetWidth(a, Whole(a, 1)));
        m.Sub("LockFile(File As Any, First As Any, Last As Any, IsUnlock As Any)", a =>
        {
            var first = a.Has(1) ? Whole(a, 1) : 1;
            a.Machine.Files.Lock(File(a), a.Has(1) ? first : 0, a.Has(2) ? Whole(a, 2) : a.Has(1) ? first : long.MaxValue, a[3].bits != 0);
        });
        m.Function("ReadLine(File As Any) As String", ReadLine);
        m.Function("ReadItem(File As Any, Kind As Any)", ReadItem);
        m.Sub("GetItem(File As Any, Position As Any, Variable As Any, Form As Any)", a => Get(a));
        m.Sub("PutItem(File As Any, Position As Any, Variable As Any, Form As Any)", a => PutData(a));
        m.Sub("CopyBytes(Target As Any, Source As Any)", a => RecordBytes.Copy(a[1].RecordValue, a[0].RecordValue));
    });

    static int Whole(in VbaArguments a, int index) => (int)a[index].bits;

    static OpenFile File(in VbaArguments a) => a.Machine.Files[Whole(a, 0)];

    // ---- Print and Write

    delegate void PrintItem(PrintLine line, PrintItemKind kind, char sign, in VbaValue value, VbaRegion region);

    /// <summary>The items of a statement: the kind of each with the sign behind it, and its value. Where one cannot be printed, those before it are.</summary>
    static void PrintAll(VbaArguments a, PrintItem print)
    {
        var line = a.Machine.Files.Immediate;
        if (a.Has(0))
        {
            var file = File(a);
            file.NeedPrinting();
            line = file.Line;
        }
        var isThrough = false;
        try
        {
            for (var i = 2; i + 1 < a.Count; i += 2)
            {
                var code = Whole(a, i);
                print(line, (PrintItemKind)(code & 255), (char)(code >> 8), a[i + 1], a.Region);
            }
            isThrough = true;
        }
        finally
        {
            Put(a, line.End(isThrough && a[1].bits != 0));
        }
    }

    /// <summary>Text for a file, or for the immediate window.</summary>
    static void Put(in VbaArguments a, string text)
    {
        if (text.Length == 0)
            return;
        if (a.Has(0))
        {
            File(a).Write(text);
            return;
        }
        // The host gets what a line ends with as its end.
        while (text.IndexOf("\r\n", StringComparison.Ordinal) is var end and >= 0)
        {
            a.Host.Print(text[..end], endsLine: true);
            text = text[(end + 2)..];
        }
        if (text.Length > 0)
            a.Host.Print(text, endsLine: false);
    }

    /// <summary>Print: numbers with a blank before (or a minus) and one behind, dates with one behind, the rest as it is; a comma moves on to the next zone.</summary>
    static void Print(PrintLine line, PrintItemKind kind, char sign, in VbaValue value, VbaRegion region)
    {
        switch (kind)
        {
            case PrintItemKind.Spc:
                line.Spaces((int)value.bits);
                break;
            case PrintItemKind.Tab when !value.IsMissing:
                line.Tab((int)value.bits);
                break;
            case PrintItemKind.Tab:
                line.NextZone();
                break;
            case PrintItemKind.Value:
                line.Add(Shown(value, region));
                break;
        }
        if (sign == ',')
            line.NextZone();
    }

    static string Shown(in VbaValue value, VbaRegion region) => value.kind switch
    {
        VbaKind.Null => "Null",
        VbaKind.Error => region.ErrorText(value.ErrorNumber),
        VbaKind.Array or VbaKind.Record or VbaKind.Object => throw VbaErrors.Mismatch(),
        VbaKind.Date => region.ToText(value) + " ",
        _ when value.IsNumber => region.ToText(value) is var text && text[0] == '-' ? text + " " : " " + text + " ",
        _ => region.ToText(value),
    };

    /// <summary>
    /// Write: values Input # reads again in every region: texts in quotation marks, dates as #2003-02-01#, a point in numbers. Commas stand between them, whatever sign the program wrote;
    /// behind Spc and Tab(n) only where it wrote a comma, and a Tab without a number is one itself.
    /// </summary>
    static void Write(PrintLine line, PrintItemKind kind, char sign, in VbaValue value, VbaRegion region)
    {
        switch (kind)
        {
            case PrintItemKind.Spc:
                line.Spaces((int)value.bits);
                break;
            case PrintItemKind.Tab when !value.IsMissing:
                line.Tab((int)value.bits);
                break;
            case PrintItemKind.Tab:
                line.Put(",");
                break;
            case PrintItemKind.Value:
                line.Put(Written(value));
                if (sign == ';')
                    sign = ',';
                break;
        }
        if (sign == ',')
            line.Put(",");
    }

    static string Written(in VbaValue value)
    {
        switch (value.kind)
        {
            case VbaKind.Empty:
                return "";
            case VbaKind.Null:
                return "#NULL#";
            case VbaKind.Boolean:
                return value.bits != 0 ? "#TRUE#" : "#FALSE#";
            case VbaKind.Error:
                return "#ERROR " + value.ErrorNumber.ToString(CultureInfo.InvariantCulture) + "#";
            case VbaKind.String:
                return "\"" + value.Characters.ToString().Replace("\"", "\"\"", StringComparison.Ordinal) + "\"";
            case VbaKind.Date:
                var (day, second) = VbaDates.Split(value.Number);
                var (year, month, number) = VbaDates.Parts(day);
                var date = string.Create(CultureInfo.InvariantCulture, $"{year:0000}-{month:00}-{number:00}");
                var time = string.Create(CultureInfo.InvariantCulture, $"{second / 3600:00}:{second / 60 % 60:00}:{second % 60:00}");
                return "#" + (second == 0 ? date : date + " " + time) + "#";
            case VbaKind.Array or VbaKind.Record or VbaKind.Object:
                throw VbaErrors.Mismatch();
            default:
                // Without the zero before the point: .5, -.5.
                var shown = VbaRegion.English.ToText(value);
                return shown.StartsWith("0.", StringComparison.Ordinal) ? shown[1..] : shown.StartsWith("-0.", StringComparison.Ordinal) ? "-" + shown[2..] : shown;
        }
    }

    // ---- Reading texts

    /// <summary>A file with something left to read, else error 62.</summary>
    static OpenFile Reading(in VbaArguments a)
    {
        var file = File(a);
        file.NeedReading();
        return file;
    }

    static VbaException PastEnd(OpenFile file)
    {
        file.IsPastEnd = true;
        return VbaErrors.Raise(VbaErrors.PastEnd);
    }

    static VbaValue ReadLine(VbaArguments a)
    {
        var file = Reading(a);
        if (file.Peek() < 0)
            throw PastEnd(file);
        var bytes = new List<byte>();
        while (file.PeekInLine() >= 0)
            bytes.Add((byte)file.Take());
        file.EndLine();
        return VbaStandard.AnsiText([.. bytes]);
    }

    /// <summary>
    /// Input #: the next item of a line, blanks before it left out. In quotation marks it ends with the second of them; else at a comma or at the end of the line (a line feed is none),
    /// and what looks like a number ends at a blank too: "1 2" are two items. For a variable that takes any value a word is as much of a number as it begins with ("12abc" is 12), and
    /// what stands between two "#" is the value Write # writes so.
    /// </summary>
    static VbaValue ReadItem(VbaArguments a)
    {
        var file = Reading(a);
        var kind = (VbaKind)Whole(a, 1);
        Blanks();
        var first = file.Peek();
        if (first < 0)
            throw PastEnd(file);
        var bytes = new List<byte>();
        if (first == '"')
        {
            file.Take();
            while (file.Take() is var next and >= 0 && next != '"')
                bytes.Add((byte)next);
            Pass();
            return kind is VbaKind.String or VbaKind.Variant ? VbaStandard.AnsiText([.. bytes]) : 0;
        }
        var isWord = kind != VbaKind.String && (first != '#' || kind is not (VbaKind.Variant or VbaKind.Boolean or VbaKind.Date));
        Collect(isWord);
        var text = VbaStandard.AnsiText([.. bytes]);
        if (!isWord)
        {
            Pass();
            text = text.TrimEnd(' ');
            if (kind == VbaKind.String)
                return text;
            var named = Named(text, a.Region);
            return kind switch
            {
                VbaKind.Variant => named ?? text,
                VbaKind.Boolean => named is { kind: VbaKind.Boolean } ? named.Value : throw VbaErrors.Mismatch(),
                VbaKind.Date => named is { kind: VbaKind.Date } ? named.Value : throw VbaErrors.Mismatch(),
                _ => 0,
            };
        }
        var number = NumberWord.Read(text, kind, out var isPlain, out var error);
        if (kind == VbaKind.Variant && number is null)
        {
            // No number: a text, which goes on.
            Collect(isWord: false);
            Pass();
            text = VbaStandard.AnsiText([.. bytes]).TrimEnd(' ');
            return text.Length == 0 ? default(VbaValue) : text;
        }
        Pass();
        if (kind == VbaKind.Variant)
            return number!.Value;
        // Numbers without a mark of their type are none for Boolean and Date (measured: error 6).
        if (error == 0 && (isPlain && kind is VbaKind.Boolean or VbaKind.Date || kind == VbaKind.Date && number is { } date && a.Region.ToDouble(date) is <= VbaRegion.FirstDay - 1 or >= VbaRegion.LastDay + 1))
            error = VbaErrors.Overflow;
        return error != 0 ? throw VbaErrors.Raise(error) : number ?? 0;

        void Blanks()
        {
            while (file.Peek() is ' ' or '\t')
                file.Take();
        }

        void Collect(bool isWord)
        {
            while (file.PeekInLine() is var c and >= 0 && c != ',' && !(isWord && c is ' ' or '\t'))
                bytes.Add((byte)file.Take());
        }

        // What stands between two items: blanks, and one comma or the end of a line.
        void Pass()
        {
            Blanks();
            if (file.Peek() == ',')
                file.Take();
            else if (file.PeekInLine() < 0)
                file.EndLine();
        }
    }

    static VbaValue? Named(string text, VbaRegion region)
    {
        if (text.Length < 2 || text[^1] != '#')
            return null;
        var name = text[1..^1];
        // In capitals, as Write # writes them.
        if (name is "TRUE" or "FALSE")
            return name == "TRUE";
        if (name == "NULL")
            return VbaValue.Null;
        if (name.StartsWith("ERROR ", StringComparison.Ordinal) && int.TryParse(name.AsSpan(6), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var number))
            return number >= 0 ? VbaValue.OfKind(VbaKind.Error, unchecked((int)0x800A0000) + number) : VbaValue.OfKind(VbaKind.Error, number);
        return VbaDates.TryRead(name, VbaRegion.Of(Culture.EnUS, region.Now), out var date) ? VbaValue.Date(date) : (VbaValue?)null;
    }

    // ---- Names

    static void Rename(VbaArguments a)
    {
        var files = a.Machine.Files;
        if (a[0].Characters.Length == 0)
            throw VbaErrors.Raise(VbaErrors.PathAccess);
        if (a[1].Characters.Length == 0)
            throw VbaErrors.Raise(VbaErrors.FileExists);
        var (from, to) = (Path(a[0].Characters), Path(a[1].Characters));
        var there = files.System.Find(from) ?? throw VbaErrors.Raise(VbaErrors.FileNotFound);
        if (files.IsOpen(from))
            throw VbaErrors.Raise(VbaErrors.FileOpen);
        if (files.System.Find(to) != null && !from.Equals(to, StringComparison.OrdinalIgnoreCase))
            throw VbaErrors.Raise(VbaErrors.FileExists);
        if (there.IsFolder && char.ToUpperInvariant(from[0]) != char.ToUpperInvariant(to[0]))
            throw VbaErrors.Raise(VbaErrors.RenameAcross);
        if (!files.HasFolder(to))
            throw VbaErrors.Raise(VbaErrors.FileNotFound);
        files.System.Move(from, to);

        // Signs for others are error 52, blanks alone 53, any other sign no name may have 5.
        string Path(string path)
        {
            VbaStandard.NoSigns(path);
            return files.Known(path) ?? throw VbaErrors.Invalid();
        }
    }

    // ---- Get and Put

    /// <summary>The place a statement names: a record for Random, else a byte, both from 1.</summary>
    static OpenFile At(in VbaArguments a)
    {
        var file = File(a);
        file.NeedRecords();
        if (a.Has(1))
            file.Next = a.Region.ToLong(a[1]);
        return file;
    }

    /// <summary>Error 70 where another number of the same file keeps these bytes, or this record.</summary>
    static void Check(in VbaArguments a, OpenFile file, long count)
    {
        var first = file.Next;
        if (a.Machine.Files.IsLocked(file, file, first, file.Mode == VbaWord.Random ? first : first + Math.Max(0, count - 1)))
            throw VbaErrors.Raise(VbaErrors.PermissionDenied);
    }

    /// <summary>
    /// Put: of a variable declared as Variant, and of an expression that may be anything, the number of the type stands before the value; an array of a declared type is its elements alone.
    /// </summary>
    static void PutData(in VbaArguments a)
    {
        var file = At(a);
        var isRandom = file.Mode == VbaWord.Random;
        var output = new MemoryStream();
        var form = (RecordForm)Whole(a, 3);
        // The variable itself has no head where its type says how long it is; in a file of records a text of any length has one.
        VbaException? failed = null;
        try
        {
            if (form == RecordForm.Variant)
                RecordBytes.Variant(output, a[2]);
            else
                RecordBytes.Write(output, a[2], isRandom, form == RecordForm.Fixed);
        }
        catch (VbaException e)
        {
            // What was written up to there stays.
            failed = e;
        }
        if (isRandom && output.Length > file.RecordLength)
            throw VbaErrors.Raise(VbaErrors.BadRecordLength);
        if (output.Length > 0)
        {
            file.Need(writes: true);
            Check(a, file, output.Length);
        }
        var start = file.Stream.Position;
        file.Stream.Write(output.GetBuffer(), 0, (int)output.Length);
        file.Changed();
        if (isRandom)
            file.Stream.Position = start + file.RecordLength;
        if (failed != null)
            throw failed;
    }

    static void Get(in VbaArguments a)
    {
        var file = At(a);
        var isRandom = file.Mode == VbaWord.Random;
        var start = file.Stream.Position;
        Check(a, file, 1);
        var reader = new RecordBytes.Reader(file, isRandom ? file.RecordLength : long.MaxValue);
        ref var place = ref a.Raw(2);
        var kind = place.kind == VbaKind.Reference ? (VbaKind)place.high : place.kind;
        var value = a[2];
        if (kind == VbaKind.Variant)
            a.Set(2, default);
        if (kind == VbaKind.Variant)
            a.Set(2, RecordBytes.Read(reader, DataType.Variant, default, isRandom, false));
        else if (value.kind is VbaKind.Array or VbaKind.Record)
            RecordBytes.Read(reader, value, isRandom);
        else
            a.Set(2, RecordBytes.Read(reader, DataType.Of(kind), value, isRandom, (RecordForm)Whole(a, 3) == RecordForm.Fixed));
        file.IsPastEnd = reader.IsPastEnd;
        if (isRandom)
            file.Stream.Position = start + file.RecordLength;
    }
}

/// <summary>How Put and Get see a variable: any value, one whose declaration says how long it is, or one declared as Variant.</summary>
enum RecordForm { Plain, Fixed, Variant }

/// <summary>Numbers as Input # reads them from the beginning of a word.</summary>
static class NumberWord
{
    /// <summary>
    /// The number a word begins with, in the smallest type that holds it exactly (measured): Integer, Long; with up to four decimals Currency; Double for whole numbers of up to 15 digits
    /// and for all with an exponent; else Decimal. A sign of a type behind it decides instead: "1%", "1&amp;", "1^", "1!", "1#", "1@".
    /// </summary>
    /// <param name="word">The word, without blanks.</param>
    /// <param name="wanted">What the variable holds, Variant for anything.</param>
    /// <param name="isPlain">Whether neither a sign of a type nor "&amp;H" says what it is.</param>
    /// <param name="error">What is wrong with a number: 6 where it is too large, for any type or for that of its sign, 13 where the type of its sign cannot hold its decimals ("1.5%").</param>
    /// <returns>Null where the word begins with no number, or with one that is wrong.</returns>
    public static VbaValue? Read(ReadOnlySpan<char> word, VbaKind wanted, out bool isPlain, out int error)
    {
        (isPlain, error) = (false, 0);
        if (word.Length == 0)
            return null;
        if (word[0] == '&')
            return Bits(word[1..], wanted == VbaKind.Variant, ref error);
        var at = word[0] is '-' or '+' ? 1 : 0;
        var whole = Digits(word, ref at);
        var decimals = 0;
        if (at < word.Length && word[at] == '.')
        {
            at++;
            decimals = Digits(word, ref at);
        }
        if (whole + decimals == 0)
            return null;
        var mantissa = word[..at];
        var hasExponent = false;
        if (at < word.Length && word[at] is 'e' or 'E' or 'd' or 'D')
        {
            var next = at + 1;
            if (next < word.Length && word[next] is '-' or '+')
                next++;
            if (Digits(word, ref next) > 0)
                (at, hasExponent) = (next, true);
        }
        var text = word[..at].ToString().Replace('d', 'e').Replace('D', 'e');
        var number = double.Parse(text, NumberStyles.Float, CultureInfo.InvariantCulture);
        if (!double.IsFinite(number))
        {
            error = VbaErrors.Overflow;
            return null;
        }
        var isExact = decimal.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var exact);
        if (at < word.Length && "%&^!#@".Contains(word[at]))
        {
            // What is too large for Single is still a number for a Double.
            var mark = word[at] == '!' && wanted == VbaKind.Double ? '#' : word[at];
            if (mark == '#' || mark == '!' && Math.Abs(number) <= float.MaxValue)
                return mark == '#' ? number : VbaValue.Single((float)number);
            var most = mark switch { '%' => short.MaxValue, '&' => int.MaxValue, _ => long.MaxValue };
            var scaled = mark == '@' && Math.Abs(number) < 1e15 ? exact * 10000 : exact;
            if (mark == '!' || !isExact && Math.Abs(number) > 1 || scaled > most || scaled < -most - 1m || mark == '@' && Math.Abs(number) >= 1e15)
                error = VbaErrors.Overflow;
            else if (!isExact || scaled != Math.Truncate(scaled))
                error = VbaErrors.TypeMismatch;
            else
                return mark switch { '%' => VbaValue.Integer((short)scaled), '&' => VbaValue.Long((int)scaled), '^' => VbaValue.LongLong((long)scaled), _ => VbaValue.Currency((long)scaled) };
            return null;
        }
        isPlain = true;
        if (hasExponent)
            return number;
        // Zeros at the end of the decimals do not count.
        if (mantissa.Contains('.'))
        {
            var shorter = mantissa.TrimEnd('0');
            decimals = Math.Max(0, shorter.Length - shorter.IndexOf('.') - 1);
        }
        if (decimals == 0 && number is >= int.MinValue and <= int.MaxValue)
            return number is >= short.MinValue and <= short.MaxValue ? VbaValue.Integer((short)number) : VbaValue.Long((int)number);
        if (decimals == 0 && Math.Abs(number) < 1e15 || !isExact)
            return number;
        if (decimals is > 0 and <= 4 && Math.Abs(exact) < 1e15m && exact * 10000 is >= long.MinValue and <= long.MaxValue)
            return VbaValue.Currency((long)(exact * 10000));
        return VbaValue.Decimal(exact);
    }

    static int Digits(ReadOnlySpan<char> word, ref int at)
    {
        var start = at;
        while (at < word.Length && char.IsAsciiDigit(word[at]))
            at++;
        return at - start;
    }

    /// <summary>"&amp;HFF", "&amp;O17", "&amp;17": up to 16 bits are an Integer, which FFFF makes -1; of more than 32 the lower ones count, for a variable that takes anything the lowest 16.</summary>
    static VbaValue? Bits(ReadOnlySpan<char> word, bool isAny, ref int error)
    {
        var isHex = word.Length > 0 && word[0] is 'H' or 'h';
        if (isHex || word.Length > 0 && word[0] is 'O' or 'o')
            word = word[1..];
        var (at, bits) = (0, 0UL);
        for (; at < word.Length && (isHex ? char.IsAsciiHexDigit(word[at]) : word[at] is >= '0' and <= '7'); at++)
        {
            if (bits >> (isHex ? 60 : 61) != 0)
            {
                error = VbaErrors.Overflow;
                return null;
            }
            bits = isHex ? bits << 4 | (uint)Convert.ToInt32(word[at].ToString(), 16) : bits << 3 | (uint)(word[at] - '0');
        }
        if (at == 0)
            return null;
        if (at < word.Length && word[at] == '^')
            return VbaValue.LongLong((long)bits);
        if (at < word.Length && word[at] == '&')
            return VbaValue.Long((int)bits);
        var value = bits <= ushort.MaxValue || isAny && bits > uint.MaxValue ? (short)bits : (int)bits;
        return value is >= short.MinValue and <= short.MaxValue ? VbaValue.Integer((short)value) : VbaValue.Long(value);
    }
}

/// <summary>Values as bytes: as Put writes them into a file, and as they stand in memory, which LSet copies.</summary>
static class RecordBytes
{
    /// <summary>Reads from a file, zeros behind its end.</summary>
    public sealed class Reader(OpenFile file, long most)
    {
        long left = most;

        public bool IsPastEnd { get; private set; }

        public byte[] Take(int count)
        {
            if (count > left)
                throw VbaErrors.Raise(VbaErrors.BadRecordLength);
            if (count is < 0 or > 1 << 30)
                throw VbaErrors.Raise(VbaErrors.OutOfMemory);
            if (count > 0)
                file.Need(writes: false);
            left -= count;
            var stream = file.Stream;
            var (at, there) = (stream.Position, (int)Math.Clamp(stream.Length - stream.Position, 0, count));
            if (count > there)
                IsPastEnd = true;
            var bytes = new byte[count];
            stream.ReadAtLeast(bytes.AsSpan(0, there), there, throwOnEndOfStream: false);
            // The place moves on by what was wanted, behind the end too.
            stream.Position = at + count;
            return bytes;
        }
    }

    /// <summary>Error 458: a type Visual Basic does not know.</summary>
    const int UnknownType = 458;

    // ---- Files

    /// <summary>Writes a value: numbers with the lowest byte first, texts as bytes of the code page, Variants with the number of their type before.</summary>
    /// <param name="output">Takes the bytes.</param>
    /// <param name="value">The value of a variable.</param>
    /// <param name="heads">Whether a text and an array of any length have their length before them.</param>
    /// <param name="isFixed">Whether the declaration says how long it is.</param>
    public static void Write(Stream output, in VbaValue value, bool heads, bool isFixed)
    {
        Span<byte> bytes = stackalloc byte[16];
        switch (value.kind)
        {
            case VbaKind.String:
                var text = VbaStandard.AnsiBytes(value.Characters);
                if (heads && !isFixed)
                {
                    // From 65535 on that number stands first, then the length in four bytes.
                    BinaryPrimitives.WriteUInt16LittleEndian(bytes, (ushort)Math.Min(text.Length, ushort.MaxValue));
                    BinaryPrimitives.WriteInt32LittleEndian(bytes[2..], text.Length);
                    output.Write(bytes[..(text.Length < ushort.MaxValue ? 2 : 6)]);
                }
                output.Write(text);
                break;
            case VbaKind.Array:
                var array = value.AsArray!;
                if (heads && !array.isFixed)
                {
                    BinaryPrimitives.WriteUInt16LittleEndian(bytes, (ushort)array.Rank);
                    output.Write(bytes[..2]);
                    for (var i = array.Rank - 1; i >= 0; i--)
                    {
                        BinaryPrimitives.WriteInt32LittleEndian(bytes, array.count[i]);
                        BinaryPrimitives.WriteInt32LittleEndian(bytes[4..], array.lower[i]);
                        output.Write(bytes[..8]);
                    }
                }
                for (var i = 0; i < array.Length; i++)
                    Element(array.Get(i), array.type);
                break;
            case VbaKind.Record:
                var record = value.RecordValue;
                for (var i = 0; i < record.fields.Length; i++)
                    Field(record.fields[i], record.Type.Fields[i].Type);
                break;
            case VbaKind.Object:
                throw VbaErrors.Mismatch();
            default:
                output.Write(bytes[..Number(value, bytes)]);
                break;
        }

        void Element(in VbaValue element, DataType type)
        {
            if (type.IsVariant)
                Variant(output, element);
            else
                Write(output, element, true, type.FixedLength > 0);
        }

        // In a user-defined type texts and arrays of any length always have their heads.
        void Field(in VbaValue field, DataType type) => Element(field, type);
    }

    /// <summary>A Variant: the number of its type, then the value; Empty and Null are the number alone.</summary>
    public static void Variant(Stream output, in VbaValue value)
    {
        Span<byte> head = stackalloc byte[2];
        BinaryPrimitives.WriteUInt16LittleEndian(head, (ushort)VbaInformation.VarType(value));
        output.Write(head);
        if (value.kind is VbaKind.Object or VbaKind.Record)
            throw VbaErrors.Mismatch();
        if (value.kind is not (VbaKind.Empty or VbaKind.Null))
            Write(output, value, true, false);
    }

    /// <summary>The bytes of a number; how many there are.</summary>
    static int Number(in VbaValue value, Span<byte> bytes)
    {
        switch (value.kind)
        {
            case VbaKind.Byte:
                bytes[0] = (byte)value.bits;
                return 1;
            case VbaKind.Integer or VbaKind.Boolean:
                BinaryPrimitives.WriteInt16LittleEndian(bytes, (short)value.bits);
                return 2;
            case VbaKind.Long:
                BinaryPrimitives.WriteInt32LittleEndian(bytes, (int)value.bits);
                return 4;
            case VbaKind.Single:
                BinaryPrimitives.WriteSingleLittleEndian(bytes, (float)value.Number);
                return 4;
            case VbaKind.Double or VbaKind.Date or VbaKind.Currency or VbaKind.LongLong:
                BinaryPrimitives.WriteInt64LittleEndian(bytes, value.bits);
                return 8;
            case VbaKind.Error:
                BinaryPrimitives.WriteInt32LittleEndian(bytes, (int)value.bits);
                return 4;
            case VbaKind.Decimal:
                // As in memory: the number of the type, the scale, the sign, the upper bits, the lower ones.
                bytes[..16].Clear();
                bytes[0] = 14;
                bytes[2] = (byte)(value.scale & 0x7F);
                bytes[3] = (byte)(value.scale & 0x80);
                BinaryPrimitives.WriteInt32LittleEndian(bytes[4..], value.high);
                BinaryPrimitives.WriteInt64LittleEndian(bytes[8..], value.bits);
                return 16;
            default:
                return 0;
        }
    }

    static VbaValue Number(VbaKind kind, ReadOnlySpan<byte> bytes) => kind switch
    {
        VbaKind.Byte => VbaValue.Byte(bytes[0]),
        VbaKind.Integer => VbaValue.Integer(BinaryPrimitives.ReadInt16LittleEndian(bytes)),
        // All 16 bits stay, as in a variable of Excel's: CInt shows them, any but 0 are True.
        VbaKind.Boolean => VbaValue.OfKind(VbaKind.Boolean, BinaryPrimitives.ReadInt16LittleEndian(bytes)),
        VbaKind.Long => VbaValue.Long(BinaryPrimitives.ReadInt32LittleEndian(bytes)),
        VbaKind.Single => VbaValue.Single(BinaryPrimitives.ReadSingleLittleEndian(bytes)),
        VbaKind.Error => VbaValue.OfKind(VbaKind.Error, BinaryPrimitives.ReadInt32LittleEndian(bytes)),
        VbaKind.Decimal => new VbaValue { kind = kind, scale = (byte)((bytes[2] <= 28 ? bytes[2] : 0) | bytes[3] & 0x80), high = BinaryPrimitives.ReadInt32LittleEndian(bytes[4..]), bits = BinaryPrimitives.ReadInt64LittleEndian(bytes[8..]) },
        _ => VbaValue.OfKind(kind, BinaryPrimitives.ReadInt64LittleEndian(bytes)),
    };

    static int SizeOf(VbaKind kind) => kind switch { VbaKind.Byte => 1, VbaKind.Integer or VbaKind.Boolean => 2, VbaKind.Long or VbaKind.Single or VbaKind.Error => 4, VbaKind.Decimal => 16, _ => 8 };

    /// <summary>Reads a value of a type: a text without a head as long as the one the variable holds.</summary>
    public static VbaValue Read(Reader reader, DataType type, in VbaValue there, bool heads, bool isFixed)
    {
        switch (type.Kind)
        {
            case VbaKind.Variant:
                return Variant(reader);
            case VbaKind.String:
                var length = heads && !isFixed ? BinaryPrimitives.ReadUInt16LittleEndian(reader.Take(2)) : type.FixedLength > 0 ? type.FixedLength : there.Characters.Length;
                if (heads && !isFixed && length == ushort.MaxValue)
                    length = BinaryPrimitives.ReadInt32LittleEndian(reader.Take(4));
                return VbaStandard.AnsiText(reader.Take(length));
            case VbaKind.Object:
                throw VbaErrors.Mismatch();
            default:
                return Number(type.Kind, reader.Take(SizeOf(type.Kind)));
        }
    }

    /// <summary>Reads into an array or a user-defined type.</summary>
    public static void Read(Reader reader, in VbaValue there, bool heads)
    {
        if (there.kind == VbaKind.Array)
        {
            var array = there.AsArray!;
            if (heads && !array.isFixed)
            {
                var rank = BinaryPrimitives.ReadUInt16LittleEndian(reader.Take(2));
                if (rank > 60)
                    throw VbaErrors.Raise(VbaErrors.BadRecordLength);
                var (lower, count) = (new int[rank], new int[rank]);
                for (var i = rank - 1; i >= 0; i--)
                {
                    var bounds = reader.Take(8);
                    (count[i], lower[i]) = (BinaryPrimitives.ReadInt32LittleEndian(bounds), BinaryPrimitives.ReadInt32LittleEndian(bounds.AsSpan(4)));
                }
                if (rank == 0)
                    array.Erase();
                else
                    array.Dimension(lower, count);
            }
            for (var i = 0; i < array.Length; i++)
            {
                var element = array.Get(i);
                if (element.kind is VbaKind.Record)
                    Read(reader, element, true);
                else
                    array.SetRaw(i, Read(reader, array.type, element, true, array.type.FixedLength > 0));
            }
            return;
        }
        var record = there.RecordValue;
        for (var i = 0; i < record.fields.Length; i++)
        {
            ref var field = ref record.fields[i];
            var type = record.Type.Fields[i].Type;
            if (field.kind is VbaKind.Record || type.IsArray)
                Read(reader, field, true);
            else
                field = Read(reader, type, field, true, type.FixedLength > 0);
        }
    }

    static VbaValue Variant(Reader reader)
    {
        var number = BinaryPrimitives.ReadUInt16LittleEndian(reader.Take(2));
        var kind = (VbaKind)(number & 0xFF);
        if ((number & 0x2000) != 0)
        {
            var array = new VbaArray(DataType.Of(kind is VbaKind.Object or VbaKind.Record ? throw VbaErrors.Raise(VbaErrors.TypeMismatch) : Known(kind)));
            Read(reader, VbaValue.Array(array), true);
            return VbaValue.Array(array);
        }
        return kind is VbaKind.Empty or VbaKind.Null ? VbaValue.OfKind(kind, 0) : Read(reader, DataType.Of(Known(kind)), default, true, false);

        static VbaKind Known(VbaKind kind) => kind is VbaKind.Integer or VbaKind.Long or VbaKind.Single or VbaKind.Double or VbaKind.Currency or VbaKind.Date or VbaKind.String or VbaKind.Error or VbaKind.Boolean or VbaKind.Variant or VbaKind.Decimal
            or VbaKind.Byte or VbaKind.LongLong ? kind : throw VbaErrors.Raise(kind is VbaKind.Object or VbaKind.Record ? VbaErrors.TypeMismatch : UnknownType);
    }

    // ---- Memory

    /// <summary>
    /// LSet between user-defined types: the bytes of the one, as they stand in memory, become those of the other, as many as both have. Fields stand at
    /// multiples of their size, up to eight.
    /// </summary>
    public static void Copy(VbaRecord from, VbaRecord to)
    {
        var bytes = new byte[Math.Max(Layout(from.Type).Size, Layout(to.Type).Size)];
        var size = Math.Min(Layout(from.Type).Size, Layout(to.Type).Size);
        Pack(from, bytes, 0);
        var there = new byte[bytes.Length];
        Pack(to, there, 0);
        bytes.AsSpan(size).Clear();
        there.AsSpan(size).CopyTo(bytes.AsSpan(size));
        Unpack(to, bytes, 0);
    }

    /// <summary>How many bytes LenB says a user-defined type has in memory: texts of any length, arrays and objects are addresses.</summary>
    public static int SizeOf(RecordType type) => Layout(type, true).Size;

    /// <summary>How many bytes a type takes in memory, and at multiples of what it stands.</summary>
    static (int Size, int Step) Layout(RecordType type, bool withAddresses = false)
    {
        var (at, step) = (0, 1);
        foreach (var (_, field) in type.Fields)
        {
            var (size, own) = Layout(field, withAddresses);
            at = Next(at, own) + size;
            step = Math.Max(step, own);
        }
        return (Next(at, step), step);
    }

    static int Next(int at, int step) => (at + step - 1) / step * step;

    static (int Size, int Step) Layout(DataType type, bool withAddresses = false)
    {
        switch (type.Kind)
        {
            case VbaKind.Record:
                return Layout(type.Record!, withAddresses);
            case VbaKind.String when type.FixedLength > 0:
                return (type.FixedLength * 2, 2);
            case VbaKind.Array when type.Bounds != null:
                var (size, step) = Layout(type.Element!, withAddresses);
                return (type.Bounds.Aggregate(size, (all, b) => checked(all * b.Count)), step);
            case VbaKind.String or VbaKind.Object or VbaKind.Variant or VbaKind.Array when withAddresses:
                return type.IsVariant ? (24, 8) : (8, 8);
            case VbaKind.String or VbaKind.Object or VbaKind.Variant or VbaKind.Array:
                // Addresses mean nothing elsewhere.
                throw VbaErrors.Mismatch();
            default:
                return (SizeOf(type.Kind), SizeOf(type.Kind));
        }
    }

    static void Pack(VbaRecord record, byte[] bytes, int at)
    {
        for (var i = 0; i < record.fields.Length; i++)
        {
            var type = record.Type.Fields[i].Type;
            var (size, step) = Layout(type);
            at = Next(at, step);
            Pack(record.fields[i], type, bytes, at);
            at += size;
        }
    }

    static void Pack(in VbaValue value, DataType type, byte[] bytes, int at)
    {
        switch (type.Kind)
        {
            case VbaKind.Record:
                Pack(value.RecordValue, bytes, at);
                break;
            case VbaKind.String:
                Encoding.Unicode.GetBytes(value.Characters, bytes.AsSpan(at));
                break;
            case VbaKind.Array:
                var array = value.AsArray!;
                var size = Layout(array.type).Size;
                for (var i = 0; i < array.Length; i++)
                    Pack(array.Get(i), array.type, bytes, at + i * size);
                break;
            default:
                Span<byte> number = stackalloc byte[16];
                number[..Number(value, number)].CopyTo(bytes.AsSpan(at));
                break;
        }
    }

    static void Unpack(VbaRecord record, byte[] bytes, int at)
    {
        for (var i = 0; i < record.fields.Length; i++)
        {
            var type = record.Type.Fields[i].Type;
            var (size, step) = Layout(type);
            at = Next(at, step);
            Unpack(ref record.fields[i], type, bytes, at);
            at += size;
        }
    }

    static void Unpack(ref VbaValue value, DataType type, byte[] bytes, int at)
    {
        switch (type.Kind)
        {
            case VbaKind.Record:
                Unpack(value.RecordValue, bytes, at);
                break;
            case VbaKind.String:
                value = Encoding.Unicode.GetString(bytes, at, type.FixedLength * 2);
                break;
            case VbaKind.Array:
                var array = value.AsArray!;
                var size = Layout(array.type).Size;
                for (var i = 0; i < array.Length; i++)
                {
                    var element = array.Get(i);
                    Unpack(ref element, array.type, bytes, at + i * size);
                    if (element.kind != VbaKind.Record)
                        array.SetRaw(i, element);
                }
                break;
            default:
                value = Number(type.Kind, bytes.AsSpan(at));
                break;
        }
    }
}
