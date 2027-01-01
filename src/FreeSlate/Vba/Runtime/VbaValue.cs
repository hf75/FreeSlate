using System.Diagnostics.CodeAnalysis;
using System.Runtime.CompilerServices;

namespace FreeSlate.Vba;

/// <summary>The kinds of values programs work with, numbered as VarType numbers them.</summary>
public enum VbaKind : byte
{
    /// <summary>What a Variant holds before anything is given to it.</summary>
    Empty = 0,

    Null = 1,

    /// <summary>16 bits.</summary>
    Integer = 2,

    /// <summary>32 bits.</summary>
    Long = 3,

    Single = 4,
    Double = 5,

    /// <summary>64 bits with four decimals.</summary>
    Currency = 6,

    /// <summary>Days since December 30, 1899, and the time as their fraction.</summary>
    Date = 7,

    String = 8,

    /// <summary>An object, or Nothing.</summary>
    Object = 9,

    /// <summary>A value of CVErr, or an argument left out.</summary>
    Error = 10,

    Boolean = 11,

    /// <summary>A declaration's Variant: no value is of this kind.</summary>
    Variant = 12,

    Decimal = 14,
    Byte = 17,

    /// <summary>64 bits; LongPtr is the same.</summary>
    LongLong = 20,

    /// <summary>A user-defined type.</summary>
    Record = 36,

    /// <summary>An array: VarType adds the kind of its elements to 8192.</summary>
    Array = 64,

    /// <summary>A place given ByRef, inside the machine only.</summary>
    Reference = 65,
}

/// <summary>
/// A value of a program in VBA: a number of one of its types, a text, a date, an object, an array, or one of the values that are
/// none (Empty, Null, Missing, an error). What a program's Variant holds, and what an object of the host is given and gives.
/// The conversions to numbers and texts are those of VBA ("12" is 12, True is -1, 2.5 is 2), by the region of the machine that runs.
/// </summary>
[SuppressMessage("Usage", "CA2225", Justification = "The conversions have named counterparts.")]
public struct VbaValue
{
    /// <summary>A text (string, <see cref="OddText"/> for an odd number of bytes, <see cref="GrownText"/> or <see cref="PiecedText"/> for a long one that a loop changes; null is vbNullString), an object, an array, a record; for a reference what holds the place.</summary>
    internal object? o;

    /// <summary>Whole numbers of all sizes and Boolean (-1), Double, Single and Date as the bits of a double, Currency in ten thousandths, the lower 64 bits of a Decimal.</summary>
    internal long bits;

    /// <summary>The upper 32 bits of a Decimal; for a reference the kind of the variable it names.</summary>
    internal int high;

    internal VbaKind kind;

    /// <summary>A Decimal's scale, with 128 for a negative one.</summary>
    internal byte scale;

    /// <summary>What it is.</summary>
    public readonly VbaKind Kind => kind;

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    VbaValue(VbaKind kind, long bits, object? o = null) => (this.kind, this.bits, this.o) = (kind, bits, o);

    // ---- Making

    public static VbaValue Empty => default;

    public static VbaValue Null => new(VbaKind.Null, 0);

    public static VbaValue Nothing => new(VbaKind.Object, 0);

    /// <summary>An argument left out.</summary>
    public static VbaValue Missing => new(VbaKind.Error, MissingCode);

    internal const int MissingCode = unchecked((int)0x80020004);

    /// <summary>An argument left out between others in a call that names none of them ("f 1, , 2"): the same to a program, but a member can tell it from one a call by names leaves out.</summary>
    internal static VbaValue Skipped => new(VbaKind.Error, MissingCode) { high = 1 };

    internal readonly bool IsSkipped => IsMissing && high == 1;

    public static VbaValue Boolean(bool value) => new(VbaKind.Boolean, value ? -1 : 0);
    public static VbaValue Byte(byte value) => new(VbaKind.Byte, value);
    public static VbaValue Integer(short value) => new(VbaKind.Integer, value);
    public static VbaValue Long(int value) => new(VbaKind.Long, value);
    public static VbaValue LongLong(long value) => new(VbaKind.LongLong, value);
    public static VbaValue Single(float value) => new(VbaKind.Single, BitConverter.DoubleToInt64Bits(value));
    public static VbaValue Double(double value) => new(VbaKind.Double, BitConverter.DoubleToInt64Bits(value));

    /// <summary>A date as the days since December 30, 1899.</summary>
    public static VbaValue Date(double days) => new(VbaKind.Date, BitConverter.DoubleToInt64Bits(days));

    public static VbaValue Date(DateTime date) => Date(VbaDates.FromDateTime(date));

    /// <summary>An amount in ten thousandths.</summary>
    public static VbaValue Currency(long tenThousandths) => new(VbaKind.Currency, tenThousandths);

    public static VbaValue Decimal(decimal value)
    {
        Span<int> parts = stackalloc int[4];
        decimal.GetBits(value, parts);
        return new VbaValue(VbaKind.Decimal, (uint)parts[0] | (long)parts[1] << 32) { high = parts[2], scale = (byte)(parts[3] >> 16 | parts[3] >> 24 & 0x80) };
    }

    /// <summary>A text; null is vbNullString, which reads as "".</summary>
    public static VbaValue Text(string? value) => new(VbaKind.String, 0, value);

    /// <summary>A text as the machine holds it.</summary>
    internal static VbaValue RawText(object? value) => new(VbaKind.String, 0, value);

    /// <summary>A value of CVErr: 2042 for #N/A in Excel.</summary>
    public static VbaValue Error(int number) => new(VbaKind.Error, unchecked((int)0x800A0000 | number & 0xFFFF));

    public static VbaValue Object(VbaObject? value) => new(VbaKind.Object, 0, value);

    public static VbaValue Array(VbaArray value)
    {
        ArgumentNullException.ThrowIfNull(value);
        return new VbaValue(VbaKind.Array, 0, value);
    }

    internal static VbaValue Record(VbaRecord value) => new(VbaKind.Record, 0, value);

    internal static VbaValue OfKind(VbaKind kind, long bits) => new(kind, bits);

    public static implicit operator VbaValue(bool value) => Boolean(value);
    public static implicit operator VbaValue(byte value) => Byte(value);
    public static implicit operator VbaValue(short value) => Integer(value);
    public static implicit operator VbaValue(int value) => Long(value);
    public static implicit operator VbaValue(long value) => LongLong(value);
    public static implicit operator VbaValue(float value) => Single(value);
    public static implicit operator VbaValue(double value) => Double(value);
    public static implicit operator VbaValue(decimal value) => Decimal(value);
    public static implicit operator VbaValue(DateTime value) => Date(value);

    /// <summary>Null for null, as a property tells of cells that do not agree.</summary>
    public static implicit operator VbaValue(bool? value) => value is { } known ? Boolean(known) : Null;
    public static implicit operator VbaValue(int? value) => value is { } known ? Long(known) : Null;
    public static implicit operator VbaValue(double? value) => value is { } known ? Double(known) : Null;

    public static implicit operator VbaValue(string? value) => Text(value);
    public static implicit operator VbaValue(VbaObject? value) => Object(value);
    public static implicit operator VbaValue(VbaArray value) => Array(value);

    // ---- Asking

    public readonly bool IsEmpty => kind == VbaKind.Empty;
    public readonly bool IsNull => kind == VbaKind.Null;

    /// <summary>Whether it is an argument left out.</summary>
    public readonly bool IsMissing => kind == VbaKind.Error && bits == MissingCode;

    public readonly bool IsError => kind == VbaKind.Error;
    public readonly bool IsObject => kind == VbaKind.Object;
    public readonly bool IsNothing => kind == VbaKind.Object && o == null;
    public readonly bool IsArray => kind == VbaKind.Array;

    /// <summary>Whether it is a number of any type (a Boolean, a Date and a text are none).</summary>
    public readonly bool IsNumber => kind is VbaKind.Integer or VbaKind.Long or VbaKind.Single or VbaKind.Double or VbaKind.Currency or VbaKind.Decimal or VbaKind.Byte or VbaKind.LongLong;

    public readonly bool IsText => kind == VbaKind.String;

    /// <summary>The object it is; null for Nothing and for what is no object.</summary>
    public readonly VbaObject? AsObject => kind == VbaKind.Object ? (VbaObject?)o : null;

    /// <summary>The object it is as one of a class of the host's; null for any other.</summary>
    public readonly T? As<T>() where T : class => kind == VbaKind.Object ? o as T ?? (o as VbaInstance)?.Base as T : null;

    /// <summary>The array it is; null for what is none.</summary>
    public readonly VbaArray? AsArray => kind == VbaKind.Array ? (VbaArray)o! : null;

    /// <summary>The number of an error value (2042 for CVErr(2042)); 0 for what is none.</summary>
    public readonly int ErrorNumber => kind != VbaKind.Error ? 0 : (uint)bits >> 16 == 0x800A ? (int)(bits & 0xFFFF) : (int)bits;

    /// <summary>The number in it as a double, without looking whether there is one.</summary>
    internal readonly double Number
    {
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        get => BitConverter.Int64BitsToDouble(bits);
    }

    internal readonly decimal DecimalValue => new((int)bits, (int)(bits >> 32), high, (scale & 0x80) != 0, (byte)(scale & 0x7F));

    /// <summary>The characters of a text; "" for vbNullString.</summary>
    internal readonly string Characters
    {
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
        get => o is string text ? text : OddText.Of(o);
    }

    internal readonly VbaRecord RecordValue => (VbaRecord)o!;

    // ---- Converting

    /// <summary>As CBool makes it.</summary>
    public readonly bool ToBoolean() => VbaRegion.Current.ToBoolean(this);

    /// <summary>As CLng makes it: rounded to the even neighbor.</summary>
    public readonly int ToInt32() => VbaRegion.Current.ToLong(this);

    /// <summary>As CLngLng makes it.</summary>
    public readonly long ToInt64() => VbaRegion.Current.ToLongLong(this);

    /// <summary>As CDbl makes it.</summary>
    public readonly double ToDouble() => VbaRegion.Current.ToDouble(this);

    /// <summary>As CDec makes it.</summary>
    public readonly decimal ToDecimal() => VbaRegion.Current.ToDecimal(this);

    /// <summary>As CDate makes it.</summary>
    public readonly DateTime ToDateTime() => VbaDates.ToDateTime(VbaRegion.Current.ToDate(this));

    /// <summary>As CStr makes it.</summary>
    public readonly string ToText() => VbaRegion.Current.ToText(this);

    public static implicit operator bool(VbaValue value) => value.ToBoolean();
    public static implicit operator int(VbaValue value) => value.ToInt32();
    public static implicit operator double(VbaValue value) => value.ToDouble();
    public static implicit operator string(VbaValue value) => value.ToText();

    /// <summary>The value for a debugger or a test, in English: 1.5, "text", #1/2/2000#, {Range}.</summary>
    public override readonly string ToString() => kind switch
    {
        VbaKind.Empty => "Empty",
        VbaKind.Null => "Null",
        VbaKind.String => "\"" + Characters.Replace("\"", "\"\"") + "\"",
        VbaKind.Object => o == null ? "Nothing" : "{" + ((VbaObject)o).TypeName + "}",
        VbaKind.Array => VbaInformation.TypeName(this),
        VbaKind.Record => ((VbaRecord)o!).Type.Name,
        VbaKind.Error => IsMissing ? "Missing" : "Error " + ErrorNumber,
        VbaKind.Date => "#" + VbaDates.ToDateTime(Number).ToString("M/d/yyyy h:mm:ss tt", System.Globalization.CultureInfo.InvariantCulture) + "#",
        VbaKind.Boolean => bits != 0 ? "True" : "False",
        VbaKind.Reference => "ByRef",
        _ => VbaRegion.English.ToText(this),
    };
}

/// <summary>
/// A text with an odd number of bytes, as LeftB, MidB, ChrB and StrConv(…, vbFromUnicode) make it: whole characters and one byte
/// more. Most functions see the characters alone, those that count bytes see it all.
/// </summary>
sealed class OddText(string characters, byte last)
{
    public string Characters { get; } = characters;
    public byte Last { get; } = last;

    /// <summary>The characters of whatever a value holds as its text.</summary>
    public static string Of(object? text) => text switch { null => "", OddText odd => odd.Characters, GrownText grown => grown.Characters, PiecedText pieced => pieced.Characters, _ => (string)text };

    /// <summary>How many they are.</summary>
    public static int Length(object? text) => text switch { GrownText grown => grown.Length, PiecedText pieced => pieced.Length, _ => Of(text).Length };

    /// <summary>Some of them.</summary>
    public static string Part(object? text, int from, int count) => text switch { GrownText grown => grown.Part(from, count), PiecedText pieced => pieced.Part(from, count), _ => Of(text).Substring(from, count) };

    public static int ByteCount(object? text) => Length(text) * 2 + (text is OddText ? 1 : 0);

    /// <summary>The bytes of a text, the lower one of each character first.</summary>
    public static byte[] Bytes(object? text)
    {
        var characters = Of(text);
        var bytes = new byte[ByteCount(text)];
        for (var i = 0; i < characters.Length; i++)
            (bytes[2 * i], bytes[2 * i + 1]) = ((byte)characters[i], (byte)(characters[i] >> 8));
        if (text is OddText odd)
            bytes[^1] = odd.Last;
        return bytes;
    }

    /// <summary>The text of bytes: a string where their number is even.</summary>
    public static object From(ReadOnlySpan<byte> bytes)
    {
        var characters = string.Create(bytes.Length / 2, bytes, (span, from) =>
        {
            for (var i = 0; i < span.Length; i++)
                span[i] = (char)(from[2 * i] | from[2 * i + 1] << 8);
        });
        return bytes.Length % 2 == 0 ? characters : new OddText(characters, bytes[^1]);
    }
}
