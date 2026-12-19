using System.Globalization;
using System.Numerics;
using System.Text;
using FreeSlate.Pdf;

namespace FreeSlate;

/// <summary>A page label in compact form, including unusually long repetitions.
/// All lengths and offsets in the text are in UTF-16 code units.</summary>
public sealed class PdfPageLabel
{
    internal PdfPageLabel(string prefix, string style, BigInteger value)
    {
        Prefix = prefix;
        Style = style;
        Number = value;
        if (style is "A" or "a")
        {
            // EC3, issue 593. For example, the third block is AAA, BBB, ..., ZZZ.
            Repeat = (value-1)/26+1;
            Letter = (char)(style[0]+(int)((value-1)%26));
        }
        else if (style is "R" or "r")
        {
            Repeat = value/1000;
            Letter = style == "R" ? 'M' : 'm';
            int part = (int)(value%1000);
            var roman = new StringBuilder();
            foreach (var (amount, symbol) in new (int, string)[] { (900,"CM"),(500,"D"),(400,"CD"),
                (100,"C"),(90,"XC"),(50,"L"),(40,"XL"),(10,"X"),(9,"IX"),(5,"V"),(4,"IV"),(1,"I") })
                while (part >= amount) { roman.Append(symbol); part -= amount; }
            End = style == "R" ? roman.ToString() : roman.ToString().ToLowerInvariant();
        }
        else if (style.Length != 0) End = value.ToString(CultureInfo.InvariantCulture);
    }

    public string Prefix { get; }
    public string Style { get; }
    public BigInteger Number { get; }
    public BigInteger Length => Prefix.Length+Repeat+End.Length;
    BigInteger Repeat { get; }
    char Letter { get; }
    string End { get; } = "";

    /// <summary>Read up to count characters from the given zero-based offset.</summary>
    public string Slice(BigInteger offset,int count)
    {
        if (offset < 0 || offset > Length) throw new ArgumentOutOfRangeException(nameof(offset));
        if (count < 0 || count > 1_048_576) throw new ArgumentOutOfRangeException(nameof(count));
        if (offset == Length || count == 0) return "";
        count = (int)BigInteger.Min(count,Length-offset);
        var text = new StringBuilder(count);
        if (offset < Prefix.Length)
        {
            int take = Math.Min(count,Prefix.Length-(int)offset);
            text.Append(Prefix,(int)offset,take);
            offset += take;
            if (text.Length == count) return text.ToString();
        }
        offset -= Prefix.Length;
        if (offset < Repeat)
        {
            int take = (int)BigInteger.Min(count-text.Length,Repeat-offset);
            text.Append(Letter,take);
            offset += take;
            if (text.Length == count) return text.ToString();
        }
        return text.Append(End,(int)(offset-Repeat),count-text.Length).ToString();
    }

    internal bool Matches(string other)
    {
        if (Length != other.Length || !other.StartsWith(Prefix,StringComparison.Ordinal) ||
            !other.EndsWith(End,StringComparison.Ordinal)) return false;
        return !other.AsSpan(Prefix.Length,(int)Repeat).ContainsAnyExcept(Letter);
    }

    internal bool Elided => Length > 16384;
    internal string Display()
    {
        if (!Elided) return Slice(0,(int)Length);
        string first = Slice(0,16320), last = Slice(Length-63,63);
        if (char.IsHighSurrogate(first[^1])) first = first[..^1];
        if (char.IsLowSurrogate(last[0])) last = last[1..];
        return first+"…"+last;
    }
}

public sealed partial class PdfDocument
{
    /// <summary>Display label. For labels over 16,384 code units, use ReadPageLabel to access the full text.</summary>
    public string PageLabel(int number) => ReadPageLabel(number).Display();

    /// <summary>Return the exact label including the range's numbering style and start offset.</summary>
    public PdfPageLabel ReadPageLabel(int number)
    {
        int index = LabelIndex(number);
        if (index < 0) return new("","D",number);
        var label = labels.Values[index];
        return new(file.Text(label.Get("P")),file.Name(label.Get("S")),LabelNumber(label,number,index));
    }

    BigInteger LabelNumber(Dict label,int number,int index)
    {
        var raw = file.Resolve(label.Get("St"));
        var start = raw is double positive && positive >= 1 && file.IsInteger(raw)
            ? PdfFile.ExactValue(raw) : BigInteger.One;
        return start + number - 1 - labels.Keys[index];
    }
}
