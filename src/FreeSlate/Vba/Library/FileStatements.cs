using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using FreeSlate.Vba.Syntax;

namespace FreeSlate.Vba.Library;

/// <summary>What the statements for files do, and Debug.Print: the compiler calls these functions, programs cannot.</summary>
static class FileStatements
{
    public static readonly VbaType Module = VbaType.Module("FileStatements", m =>
    {
        m.Sub("OpenFile(Path As Any, File As Any, Mode As Any, Access As Any, Lock As Any, Length As Any)", a =>
            a.Machine.Files.Open(a[0].Characters, Whole(a, 1), (VbaWord)Whole(a, 2), (VbaFileAccess)Whole(a, 3), a.Has(5) ? Whole(a, 5) : 0));
        m.Sub("CloseFiles([File As Any])", a =>
        {
            if (a.Has(0))
                a.Machine.Files.Close(Whole(a, 0));
            else
                a.Machine.Files.CloseAll();
        });
        m.Sub("PrintItem(File As Any, Value As Any, Code As Any)", Print);
        m.Sub("WriteItem(File As Any, Value As Any, Code As Any)", Write);
        m.Sub("EndLine(File As Any, IsWrite As Any)", a => Put(a, Line(a).End()));
        m.Sub("RenameFile(From As Any, To As Any)", Rename);
        m.Sub("SeekFile(File As Any, Position As Any)", a => File(a).Next = a.Region.ToLong(a[1]));
        m.Sub("SetWidth(File As Any, Width As Any)", a => VbaStandard.SetWidth(a, Whole(a, 1)));
        m.Sub("LockFile(File As Any, First As Any, Last As Any, IsUnlock As Any)", a => File(a), "Nobody else has the file: there is nothing to do.");
        m.Function("ReadLine(File As Any) As String", ReadLine);
        m.Function("ReadItem(File As Any, Kind As Any)", ReadItem);
        m.Sub("GetItem(File As Any, Position As Any, Variable As Any, IsFixed As Any)", a => Get(a));
        m.Sub("PutItem(File As Any, Position As Any, Variable As Any, IsFixed As Any)", a => PutData(a));
        m.Sub("CopyBytes(Target As Any, Source As Any)", a => RecordBytes.Copy(a[1].RecordValue, a[0].RecordValue));
    });

    static int Whole(in VbaArguments a, int index) => (int)a[index].bits;

    static OpenFile File(in VbaArguments a) => a.Machine.Files[Whole(a, 0)];

    // ---- Print and Write

    static PrintLine Line(in VbaArguments a)
    {
        if (!a.Has(0))
            return a.Machine.Files.Immediate;
        var file = File(a);
        file.NeedPrinting();
        return file.Line;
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

    /// <summary>Print: numbers with a blank before (or a minus) and one behind, the rest as it is; a comma moves on to the next zone.</summary>
    static void Print(VbaArguments a)
    {
        var line = Line(a);
        var code = Whole(a, 2);
        var made = (PrintItemKind)(code & 255) switch
        {
            PrintItemKind.Spc => line.Blanks(a.Region.ToLong(a[1])),
            PrintItemKind.Tab => a.Has(1) ? line.Tab(a.Region.ToLong(a[1])) : line.NextZone(),
            PrintItemKind.Nothing => "",
            _ => line.Add(Shown(a[1], a.Region)),
        };
        if ((char)(code >> 8) == ',')
            made += line.NextZone();
        Put(a, made);
    }

    static string Shown(in VbaValue value, VbaRegion region) => value.kind switch
    {
        VbaKind.Null => "Null",
        VbaKind.Error => region.ErrorText(value.ErrorNumber),
        VbaKind.Array or VbaKind.Record or VbaKind.Object => throw VbaErrors.Mismatch(),
        _ when value.IsNumber => region.ToText(value) is var text && text[0] == '-' ? text + " " : " " + text + " ",
        _ => region.ToText(value),
    };

    /// <summary>Write: values Input # reads again in every region: texts in quotation marks, dates as #2003-02-01#, a point in numbers.</summary>
    static void Write(VbaArguments a)
    {
        var line = Line(a);
        var code = Whole(a, 2);
        var made = (PrintItemKind)(code & 255) switch
        {
            PrintItemKind.Spc => line.Blanks(a.Region.ToLong(a[1])),
            PrintItemKind.Tab => a.Has(1) ? line.Tab(a.Region.ToLong(a[1])) : line.NextZone(),
            PrintItemKind.Nothing => "",
            _ => Written(a[1]),
        };
        Put(a, (char)(code >> 8) == '\0' ? made : made + ",");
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
                return "\"" + value.Characters + "\"";
            case VbaKind.Date:
                var (day, second) = VbaDates.Split(value.Number);
                var (year, month, number) = VbaDates.Parts(day);
                var date = string.Create(CultureInfo.InvariantCulture, $"{year:0000}-{month:00}-{number:00}");
                var time = string.Create(CultureInfo.InvariantCulture, $"{second / 3600:00}:{second / 60 % 60:00}:{second % 60:00}");
                return "#" + (day == 0 ? time : second == 0 ? date : date + " " + time) + "#";
            case VbaKind.Array or VbaKind.Record or VbaKind.Object:
                throw VbaErrors.Mismatch();
            default:
                return VbaRegion.English.ToText(value);
        }
    }

    // ---- Reading texts

    static VbaValue ReadLine(VbaArguments a)
    {
        var file = File(a);
        file.NeedReading();
        if (file.Peek() < 0)
            throw VbaErrors.Raise(VbaErrors.PastEnd);
        var bytes = new List<byte>();
        while (file.Take() is var next and >= 0)
        {
            if (next == '\r')
            {
                if (file.Peek() == '\n')
                    file.Take();
                break;
            }
            bytes.Add((byte)next);
        }
        return VbaStandard.AnsiText([.. bytes]);
    }

    /// <summary>
    /// Input #: the next item up to a comma or the end of the line, blanks before it left out; one in quotation marks as it stands, one
    /// between "#" as the value it names.
    /// </summary>
    static VbaValue ReadItem(VbaArguments a)
    {
        var file = File(a);
        file.NeedReading();
        var kind = (VbaKind)Whole(a, 1);
        while (file.Peek() is ' ' or '\t')
            file.Take();
        if (file.Peek() < 0)
            throw VbaErrors.Raise(VbaErrors.PastEnd);
        var bytes = new List<byte>();
        if (file.Peek() == '"')
        {
            file.Take();
            while (file.Take() is var next and >= 0 && next != '"')
                bytes.Add((byte)next);
            // What stands between the mark and the comma is lost.
            Skip();
            return VbaStandard.AnsiText([.. bytes]);
        }
        var marked = file.Peek() == '#';
        // A number ends at a blank too.
        var isNumber = kind is not (VbaKind.String or VbaKind.Variant) && !marked;
        while (file.Peek() is var c and >= 0 && c != ',' && c != '\r' && c != '\n' && !(isNumber && c == ' '))
            bytes.Add((byte)file.Take());
        Skip();
        var text = VbaStandard.AnsiText([.. bytes]);
        if (marked && kind != VbaKind.String && Named(text.TrimEnd(' ')) is { } named)
            return named;
        if (kind == VbaKind.String)
            return text;
        if (text.Length == 0)
            return default;
        if (VbaRegion.English.TryParseDouble(text, out var number))
            return kind == VbaKind.Variant ? Smallest(number) : number;
        return kind == VbaKind.Variant ? text : 0;

        void Skip()
        {
            while (file.Peek() is ' ' or '\t')
                file.Take();
            if (file.Peek() == ',')
                file.Take();
            else if (file.Peek() == '\r')
            {
                file.Take();
                if (file.Peek() == '\n')
                    file.Take();
            }
            else if (file.Peek() == '\n')
                file.Take();
        }
    }

    static VbaValue Smallest(double number) => number == Math.Truncate(number) && Math.Abs(number) <= int.MaxValue ? Math.Abs(number) <= short.MaxValue ? VbaValue.Integer((short)number) : VbaValue.Long((int)number) : number;

    static VbaValue? Named(string text)
    {
        if (text.Length < 2 || text[^1] != '#')
            return null;
        var name = text[1..^1];
        if (name.Equals("TRUE", StringComparison.OrdinalIgnoreCase))
            return true;
        if (name.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
            return false;
        if (name.Equals("NULL", StringComparison.OrdinalIgnoreCase))
            return VbaValue.Null;
        if (name.StartsWith("ERROR ", StringComparison.OrdinalIgnoreCase) && int.TryParse(name.AsSpan(6), NumberStyles.None, CultureInfo.InvariantCulture, out var number))
            return VbaValue.Error(number);
        return VbaDates.TryRead(name, VbaRegion.English, out var date) ? VbaValue.Date(date) : (VbaValue?)null;
    }

    // ---- Names

    static void Rename(VbaArguments a)
    {
        var files = a.Machine.Files;
        var (from, to) = (files.Whole(a[0].Characters), files.Whole(a[1].Characters));
        var there = files.System.Find(from) ?? throw VbaErrors.Raise(VbaErrors.FileNotFound);
        if (files.IsOpen(from))
            throw VbaErrors.Raise(VbaErrors.FileOpen);
        if (files.System.Find(to) != null && !from.Equals(to, StringComparison.OrdinalIgnoreCase))
            throw VbaErrors.Raise(VbaErrors.FileExists);
        if (there.IsFolder && char.ToUpperInvariant(from[0]) != char.ToUpperInvariant(to[0]))
            throw VbaErrors.Raise(VbaErrors.RenameAcross);
        files.System.Move(from, to);
    }

    // ---- Get and Put

    /// <summary>The place a statement names: a record for Random, else a byte, both from 1.</summary>
    static OpenFile At(in VbaArguments a, bool writes)
    {
        var file = File(a);
        file.NeedRecords(writes);
        if (a.Has(1))
            file.Next = a.Region.ToLong(a[1]);
        else if (file.Mode == VbaWord.Random && file.Stream.Position % file.RecordLength is var over and not 0)
            file.Stream.Position += file.RecordLength - over;
        return file;
    }

    static void PutData(in VbaArguments a)
    {
        var file = At(a, writes: true);
        var isRandom = file.Mode == VbaWord.Random;
        var output = new MemoryStream();
        // The variable itself has no head where its type says how long it is; in a file of records a text of any length has one.
        RecordBytes.Write(output, a[2], isRandom, a[3].bits != 0);
        if (isRandom && output.Length > file.RecordLength)
            throw VbaErrors.Raise(VbaErrors.BadRecordLength);
        file.Stream.Write(output.GetBuffer(), 0, (int)output.Length);
        file.Changed();
    }

    static void Get(in VbaArguments a)
    {
        var file = At(a, writes: false);
        var isRandom = file.Mode == VbaWord.Random;
        var start = file.Stream.Position;
        var reader = new RecordBytes.Reader(file.Stream, isRandom ? file.RecordLength : long.MaxValue);
        ref var place = ref a.Raw(2);
        var kind = place.kind == VbaKind.Reference ? (VbaKind)place.high : place.kind;
        var value = a[2];
        if (value.kind is VbaKind.Array or VbaKind.Record)
            RecordBytes.Read(reader, value, isRandom);
        else
            a.Set(2, RecordBytes.Read(reader, kind == VbaKind.Variant ? DataType.Variant : DataType.Of(kind), value, isRandom, a[3].bits != 0));
        file.IsPastEnd = reader.IsPastEnd;
        if (isRandom)
            file.Stream.Position = start + file.RecordLength;
    }
}

/// <summary>Values as bytes: as Put writes them into a file, and as they stand in memory, which LSet copies.</summary>
static class RecordBytes
{
    /// <summary>Reads from a file, zeros behind its end.</summary>
    public sealed class Reader(Stream stream, long most)
    {
        long left = most;

        public bool IsPastEnd { get; private set; }

        public byte[] Take(int count)
        {
            if (count > left)
                throw VbaErrors.Raise(VbaErrors.BadRecordLength);
            left -= count;
            var there = Math.Max(0, stream.Length - stream.Position);
            if (count > there)
                IsPastEnd = true;
            var bytes = new byte[count];
            stream.ReadAtLeast(bytes.AsSpan(0, (int)Math.Min(there, count)), (int)Math.Min(there, count), throwOnEndOfStream: false);
            return bytes;
        }
    }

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
                    if (text.Length > ushort.MaxValue)
                        throw VbaErrors.Raise(VbaErrors.BadRecordLength);
                    BinaryPrimitives.WriteUInt16LittleEndian(bytes, (ushort)text.Length);
                    output.Write(bytes[..2]);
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
    static void Variant(Stream output, in VbaValue value)
    {
        if (value.kind is VbaKind.Object or VbaKind.Record)
            throw VbaErrors.Mismatch();
        Span<byte> head = stackalloc byte[2];
        BinaryPrimitives.WriteUInt16LittleEndian(head, (ushort)VbaInformation.VarType(value));
        output.Write(head);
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
                // As in memory: two bytes free, the scale, the sign, the upper bits, the lower ones.
                bytes[..16].Clear();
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
        VbaKind.Boolean => VbaValue.Boolean(BinaryPrimitives.ReadInt16LittleEndian(bytes) != 0),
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
            or VbaKind.Byte or VbaKind.LongLong ? kind : throw VbaErrors.Mismatch();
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
