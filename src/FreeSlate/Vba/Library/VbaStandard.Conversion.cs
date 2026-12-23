using System.Globalization;

namespace FreeSlate.Vba.Library;

/// <summary>The functions that make a value of another type of a value (measured: tests/corpus/xlsx/questions/vba/03-conversions, 04-rounding).</summary>
static partial class VbaStandard
{
    static void DescribeConversion(VbaModuleBuilder m)
    {
        m.Function("CBool(Expression) As Boolean", a => VbaValue.Boolean(a.Region.ToBoolean(Numbered(a[0]))), "A value as True or False.");
        m.Function("CByte(Expression) As Byte", a => VbaValue.Byte(a.Region.ToByte(Numbered(a[0]))), "A value as a whole number from 0 to 255.");
        m.Function("CInt(Expression) As Integer", a => VbaValue.Integer(a.Region.ToInteger(Numbered(a[0]))), "A value as a whole number of 16 bits, rounded to the even neighbor.");
        m.Function("CLng(Expression) As Long", a => VbaValue.Long(a.Region.ToLong(Numbered(a[0]))), "A value as a whole number of 32 bits, rounded to the even neighbor.");
        m.Function("CLngLng(Expression) As LongLong", a => VbaValue.LongLong(a.Region.ToLongLong(Numbered(a[0]))), "A value as a whole number of 64 bits, rounded to the even neighbor.");
        m.Function("CLngPtr(Expression) As LongPtr", a => VbaValue.LongLong(a.Region.ToLongLong(Numbered(a[0]))), "A value as a whole number of as many bits as an address has.");
        m.Function("CSng(Expression) As Single", a => VbaValue.Single(a.Region.ToSingle(Numbered(a[0]))), "A value as a number of 32 bits.");
        m.Function("CDbl(Expression) As Double", a => VbaValue.Double(a.Region.ToDouble(Numbered(a[0]))), "A value as a number of 64 bits.");
        m.Function("CCur(Expression) As Currency", a => VbaValue.Currency(a.Region.ToCurrency(Numbered(a[0]))), "A value as an amount with four decimals.");
        m.Function("CDec(Expression)", a => VbaValue.Decimal(a.Region.ToDecimal(a[0])), "A value as a number of 28 digits.");
        m.Function("CDate(Expression) As Date", a => VbaValue.Date(a.Region.ToDate(a[0])), "A value as a date.");
        m.Function("CVDate(Expression)", a => a[0].IsNull ? VbaValue.Null : VbaValue.Date(a.Region.ToDate(a[0])), "A value as a date in a Variant.");
        m.Function("CStr(Expression) As String", a => a[0].kind == VbaKind.Error ? a.Region.ErrorText(a[0].ErrorNumber) : a.Region.ToText(a[0]), "A value as a text.");
        m.Function("CVar(Expression As Any)", a => VbaRecord.CopyOf(a[0]), "A value as it is.");
        m.Function("CVErr(Expression)", a => a.Region.ToLong(Numbered(a[0])) is var number and >= 0 and <= 65535 ? VbaValue.Error(number) : throw VbaErrors.Invalid(), "An error as a value.");
        m.Function("Val(String As String) As Double", a => Value(Text(a, 0)), "The number a text begins with, always with a point.");
        Same2(m, "Hex", "Number", a => InDigits(a, 4), "A whole number in hexadecimal digits.");
        Same2(m, "Oct", "Number", a => InDigits(a, 3), "A whole number in octal digits.");
        Same2(m, "Str", "Number", a => Written(a[0], a.Region), "A number as a text, always with a point, with a blank before it where it is not negative.");
        m.Function("Error([ErrorNumber])", ErrorText, "What an error's number means.");
        m.Function("Error$([ErrorNumber]) As String", ErrorText, "What an error's number means.");
        m.Function("Fix(Number)", a => Whole(a[0], a.Region, up: true), "A number without its decimals.");
        m.Function("Int(Number)", a => Whole(a[0], a.Region, up: false), "The next whole number that is not larger.");
        m.Function("MacID(Constant As String) As Long", _ => throw VbaErrors.Raise(VbaErrors.CannotContinue), "For Macintosh.");
        m.Hide("MacID");
    }

    /// <summary>Two functions of one name, the first of which gives Null where it is given Null.</summary>
    static void Same2(VbaModuleBuilder m, string name, string parameters, Func<VbaArguments, VbaValue> call, string description)
    {
        m.Function(name + "(" + parameters + ")", a => a[0].IsNull ? VbaValue.Null : call(a), description);
        m.Function(name + "$(" + parameters + ") As String", call, description);
    }

    /// <summary>The number of an error value, for the functions that take one as a number.</summary>
    static VbaValue Numbered(in VbaValue value) => value.kind == VbaKind.Error && !value.IsMissing ? VbaValue.Long(value.ErrorNumber) : value;

    /// <summary>
    /// The digits of a whole number: of a negative one those of its bits, of as many as its type has: -1 is FFFF, -1&amp; is FFFFFFFF, and a number of any
    /// type with decimals has 64.
    /// </summary>
    static string InDigits(in VbaArguments a, int bitsEach)
    {
        var value = a[0];
        if (value.kind == VbaKind.Null)
            throw VbaErrors.Raise(VbaErrors.InvalidNull);
        var number = value.kind switch
        {
            VbaKind.Integer or VbaKind.Boolean => (ushort)value.bits,
            VbaKind.Long => (uint)value.bits,
            VbaKind.Error => throw VbaErrors.Mismatch(),
            _ => unchecked((ulong)a.Region.ToLongLong(value)),
        };
        if (number == 0)
            return "0";
        Span<char> digits = stackalloc char[22];
        var at = digits.Length;
        for (; number != 0; number >>= bitsEach)
            digits[--at] = "0123456789ABCDEF"[(int)(number & ((1u << bitsEach) - 1))];
        return new string(digits[at..]);
    }

    /// <summary>Str: " 1.5", "-.5"; a date and a truth value as the region writes them.</summary>
    static string Written(in VbaValue value, VbaRegion region)
    {
        switch (value.kind)
        {
            case VbaKind.Null:
                throw VbaErrors.Raise(VbaErrors.InvalidNull);
            case VbaKind.Boolean or VbaKind.Date:
                return region.ToText(value);
            case VbaKind.Error or VbaKind.Array:
                throw VbaErrors.Mismatch();
        }
        var text = VbaRegion.English.ToText(value.kind == VbaKind.String ? VbaValue.Double(region.ParseDouble(value.Characters)) : value.kind == VbaKind.Empty ? VbaValue.Integer(0) : value);
        var negative = text[0] == '-';
        if (negative)
            text = text[1..];
        if (text.Length > 1 && text[0] == '0' && text[1] == '.')
            text = text[1..];
        return (negative ? "-" : " ") + text;
    }

    /// <summary>
    /// Val: reads from the beginning as far as a number goes, blanks between its digits left out: " 12 34abc" is 1234, "1.5E3x" 1500, "&amp;HFF" 255.
    /// </summary>
    static VbaValue Value(string text)
    {
        var plain = new System.Text.StringBuilder(Math.Min(text.Length, 400));
        foreach (var c in text)
        {
            if (c is not (' ' or '\t' or '\n' or '\r'))
                plain.Append(c);
            if (plain.Length >= 400)
                break;
        }
        var signs = plain.ToString();
        if (signs.Length > 1 && signs[0] == '&')
            return Radix(signs);
        var at = signs.Length > 0 && signs[0] is '+' or '-' ? 1 : 0;
        var (digits, pointed) = (0, false);
        for (; at < signs.Length; at++)
        {
            if (char.IsAsciiDigit(signs[at]))
                digits++;
            else if (signs[at] == '.' && !pointed)
                pointed = true;
            else
                break;
        }
        if (digits == 0)
            return 0.0;
        var number = signs[..at];
        if (at < signs.Length && signs[at] is 'e' or 'E' or 'd' or 'D')
        {
            var from = ++at;
            if (at < signs.Length && signs[at] is '+' or '-')
                at++;
            var first = at;
            while (at < signs.Length && char.IsAsciiDigit(signs[at]))
                at++;
            if (at > first)
                number += "E" + signs[from..at];
        }
        var value = double.Parse(number, NumberStyles.Float, CultureInfo.InvariantCulture);
        return double.IsFinite(value) ? value : throw VbaErrors.Overflowed();
    }

    static VbaValue Radix(string text)
    {
        var hex = text[1] is 'H' or 'h';
        var at = text[1] is 'H' or 'h' or 'O' or 'o' ? 2 : 1;
        ulong number = 0;
        var digits = 0;
        for (; at < text.Length; at++, digits++)
        {
            var c = text[at];
            var digit = char.IsAsciiDigit(c) ? c - '0' : char.IsAsciiHexDigit(c) ? (c | 0x20) - 'a' + 10 : 16;
            if (digit >= (hex ? 16 : 8))
                break;
            if (number >> (hex ? 60 : 61) != 0)
                throw VbaErrors.Overflowed();
            number = number * (hex ? 16u : 8u) + (uint)digit;
        }
        // Up to four hexadecimal digits are an Integer with its sign, more a Long, of which the last 32 bits count, unless "&" says that it is one.
        var isLong = at < text.Length && text[at] == '&';
        return (double)(number <= ushort.MaxValue && !isLong ? (short)number : unchecked((int)(uint)number));
    }

    static VbaValue ErrorText(VbaArguments a)
    {
        if (!a.Has(0))
            return a.Caller?.Error is { Number: not 0 } error ? error.Description : "";
        var number = a.Region.ToLong(a[0]);
        if (number > 65535)
            throw VbaErrors.Overflowed();
        // Of the error that happened last it says what Err says.
        if (number != 0 && a.Caller?.Error is { } last && last.Number == number)
            return last.Description;
        return number == 0 ? "" : number < 0 ? VbaErrors.Undefined : VbaErrors.Text(number);
    }

    /// <summary>Int and Fix: the type stays; a truth value becomes an Integer, a text a Double.</summary>
    static VbaValue Whole(in VbaValue value, VbaRegion region, bool up)
    {
        switch (value.kind)
        {
            case VbaKind.Null or VbaKind.Integer or VbaKind.Long or VbaKind.Byte or VbaKind.LongLong:
                return value;
            case VbaKind.Empty:
                return VbaValue.Integer(0);
            case VbaKind.Boolean:
                return VbaValue.Integer((short)value.bits);
            case VbaKind.Double:
                return VbaValue.Double(Cut(value.Number));
            case VbaKind.Single:
                return VbaValue.Single((float)Cut(value.Number));
            case VbaKind.Date:
                return VbaValue.Date(Cut(value.Number));
            case VbaKind.String:
                return VbaValue.Double(Cut(region.ParseDouble(value.Characters)));
            case VbaKind.Currency:
                var amount = VbaConvert.FromCurrency(value.bits);
                return VbaValue.Currency(VbaConvert.Currency(up ? decimal.Truncate(amount) : decimal.Floor(amount)));
            case VbaKind.Decimal:
                return VbaValue.Decimal(up ? decimal.Truncate(value.DecimalValue) : decimal.Floor(value.DecimalValue));
            default:
                throw VbaErrors.Mismatch();
        }

        double Cut(double number) => up ? Math.Truncate(number) : Math.Floor(number);
    }
}
