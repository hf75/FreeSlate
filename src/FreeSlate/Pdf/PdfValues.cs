using System.Globalization;
using System.IO.Compression;
using System.Numerics;
using System.Runtime.CompilerServices;
using System.Text;

namespace FreeSlate.Pdf;

sealed partial class PdfFile
{
    // A copy can move parsed values into a different file's object graph.
    // Key the exceptional cases by boxed identity, never by numerical value.
    // Weak keys retain neither document nor abandoned stream operands.
    sealed record NumberKind(BigInteger? Integer,string? Digits = null);
    static readonly NumberKind IntegralReal = new(null);
    static readonly ConditionalWeakTable<object,NumberKind> numbers = new();
    internal void RememberReal(object value,ReadOnlySpan<byte> token,bool integral) => PreserveReal(value,token,integral);
    internal void RememberWideInteger(object value,ReadOnlySpan<byte> token) => RegisterWideInteger(value,token);
    static void RegisterWideInteger(object value,ReadOnlySpan<byte> token)
    {
        if (BigInteger.TryParse(Encoding.ASCII.GetString(token),NumberStyles.AllowLeadingSign,
            CultureInfo.InvariantCulture,out var exact))
            numbers.Add(value,new(exact));
    }

    static bool IsIntegralReal(object value) =>
        numbers.TryGetValue(value,out var kind) && kind.Integer == null;

    internal static object BoxInteger(BigInteger integer)
    {
        object value = (double)integer;
        if (!double.IsFinite((double)value)) throw new InvalidDataException("PDF integer range limit.");
        if (BigInteger.Abs(integer) >= 9007199254740992L) numbers.Add(value,new(integer));
        return value;
    }

    internal static BigInteger ExactValue(object value) =>
        numbers.TryGetValue(value,out var kind) && kind.Integer is { } exact ? exact : new BigInteger((double)value);

    static string StoredNumber(object value,double number)
    {
        if (!numbers.TryGetValue(value,out var kind)) return NumberText(number);
        if (kind.Integer is { } exact) return exact.ToString(CultureInfo.InvariantCulture);
        string text = kind.Digits ?? NumberText(number);
        return text.Contains('.') ? text : text+".0";
    }

    internal static byte[] TextBytes(string value) => PdfTextString.Encode(value);

    internal static string NumberText(double value)
    {
        if (!double.IsFinite(value)) throw new InvalidDataException("Invalid PDF number.");
        if (value == 0) return "0";
        string text = value.ToString("R",CultureInfo.InvariantCulture);
        int e = text.IndexOf('E');
        if (e < 0) return text;
        int exponent = int.Parse(text.AsSpan(e+1),CultureInfo.InvariantCulture);
        string sign = value < 0 ? "-" : "";
        var digits = text[sign.Length..e].Replace(".","");
        int point = 1+exponent;
        if (point <= 0) return sign+"0."+new string('0',-point)+digits;
        return sign+(point >= digits.Length ? digits.PadRight(point,'0') : digits.Insert(point,"."));
    }

    internal static byte[] Deflated(byte[] raw)
    {
        using var buffer = new MemoryStream();
        using (var stream = new ZLibStream(buffer,CompressionLevel.Optimal,true))
            stream.Write(raw);
        return buffer.ToArray();
    }

    // Only serialise typed values created by the writer or retained by the
    // PDF parser. A .NET string is a PDF name, a byte array a PDF string.
    // A stream needs its own indirect object and must be written separately.
    // A complete file can be as large as the largest source, and is written
    // without the line breaks that make an update easy to read.
    internal sealed class ValueWriter(MemoryStream output,Func<byte[],byte[]>? protect = null,bool whole = false)
    {
        internal const long WholeLimit = 2L*Limit;
        readonly long limit = whole ? WholeLimit : Limit;
        int visits = 4_000_000;
        public void Ascii(string text)
        {
            if (output.Length + text.Length > limit) throw new InvalidDataException("PDF serialisation limit.");
            output.Write(Encoding.ASCII.GetBytes(text));
        }

        public void Entries(Dict dict,int depth = 1,bool patch = false)
        {
            foreach (var (key,value) in dict)
            {
                if (patch && value == null) continue;
                // A name, string, array or dictionary starts with a delimiter.
                if (whole) Ascii(value is string or byte[] or object?[] or Dict ? PdfName(key) : PdfName(key)+" ");
                else Ascii("\n"+PdfName(key)+" ");
                Write(value,depth);
            }
        }

        // 7.3.4. Take the shorter one of the two notations.
        void WriteBytes(byte[] value)
        {
            int extra = 0;
            foreach (byte b in value) if (b is (byte)'(' or (byte)')' or (byte)'\\' or 10 or 13) extra++;
            if (extra >= value.Length && value.Length > 0) { WriteString(output,value); return; }
            if (output.Length + value.Length + extra + 2 > limit) throw new InvalidDataException("PDF serialisation limit.");
            output.WriteByte((byte)'(');
            if (extra == 0) output.Write(value);
            else foreach (byte b in value)
            {
                if (b is (byte)'(' or (byte)')' or (byte)'\\' or 10 or 13) output.WriteByte((byte)'\\');
                output.WriteByte(b switch { 10 => (byte)'n', 13 => (byte)'r', _ => b });
            }
            output.WriteByte((byte)')');
        }

        public void Write(object? value,int depth = 0)
        {
            if (--visits < 0 || depth > 64 || output.Length > limit)
                throw new InvalidDataException("PDF object serialisation limit.");
            switch (value)
            {
                case null: Ascii("null"); break;
                case byte[] s when whole: WriteBytes(protect == null ? s : protect(s)); break;
                case byte[] s: WriteString(output,protect == null ? s : protect(s)); break;
                case string name: Ascii(PdfName(name)); break;
                case bool flag: Ascii(flag ? "true" : "false"); break;
                case double number: Ascii(StoredNumber(value,number)); break;
                case int number: Ascii(number.ToString(CultureInfo.InvariantCulture)); break;
                case Reference r when r.Id > 0 && r.Generation is >= 0 and <= 65535:
                    Ascii(FormattableString.Invariant($"{r.Id} {r.Generation} R"));
                    break;
                case Dict { Stream:null } dict:
                    Ascii("<<");
                    Entries(dict,depth+1);
                    Ascii(whole ? ">>" : "\n>>");
                    break;
                case object?[] items:
                    Ascii("[");
                    for (int i = 0; i < items.Length; i++)
                    {
                        if (i > 0) output.WriteByte(32);
                        Write(items[i],depth+1);
                    }
                    Ascii("]");
                    break;
                default: throw new InvalidDataException("Unsupported PDF object value.");
            }
        }
    }

    internal object?[] FileId() => Array(trailer.Get("ID")).Select(Resolve).ToArray();
}
