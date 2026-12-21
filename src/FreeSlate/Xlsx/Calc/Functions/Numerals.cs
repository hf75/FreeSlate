namespace FreeSlate.Xlsx.Calc;

// Numbers written otherwise: Roman numerals and the digits of other bases.
static partial class Functions
{
    static void RegisterNumerals()
    {
        Set("ROMAN", Roman);
        Set("ARABIC", Arabic);
        Set("BASE", Base);
        Set("DECIMAL", Decimal);
    }

    /// <summary>
    /// The parts a Roman numeral is made of, largest first, with the form from which on ROMAN takes each: form 0 the
    /// classic numerals, each further form more of the shorter ones (measured with every number from 0 to 3999 in all
    /// five forms: the numeral is the largest part that fits, then the largest that fits into the rest, and so on).
    /// </summary>
    static readonly (int Value, string Text, int Form)[] romanParts =
    [
        (1000, "M", 0), (999, "IM", 4), (995, "VM", 3), (990, "XM", 2), (950, "LM", 1), (900, "CM", 0),
        (500, "D", 0), (499, "ID", 4), (495, "VD", 3), (490, "XD", 2), (450, "LD", 1), (400, "CD", 0),
        (100, "C", 0), (99, "IC", 2), (95, "VC", 1), (90, "XC", 0),
        (50, "L", 0), (49, "IL", 2), (45, "VL", 1), (40, "XL", 0),
        (10, "X", 0), (9, "IX", 0), (5, "V", 0), (4, "IV", 0), (1, "I", 0),
    ];

    static Value Roman(ref Args a)
    {
        // Both numbers are cut toward zero (measured: 3999.9999999999 is MMMCMXCIX, -0.5 is ""). The form may be a
        // logical value: TRUE is the classic form 0, FALSE the shortest, 4 (measured, also from a cell).
        var number = Math.Truncate(a.Number(0));
        var form = a.Count > 1 && a[1].Kind == Kind.Logical ? a[1].Logical ? 0 : 4 : Math.Truncate(a.Number(1));
        if (number is < 0 or > 3999 || form is < 0 or > 4)
            return Value.BadValue;
        var rest = (int)number;
        var text = new System.Text.StringBuilder();
        foreach (var (value, part, from) in romanParts)
        {
            if (from > form)
                continue;
            while (rest >= value)
            {
                text.Append(part);
                rest -= value;
            }
        }
        return text.ToString();
    }

    static Value Arabic(ref Args a)
    {
        // A number or a logical value is no numeral (measured: ARABIC(1) and ARABIC(TRUE) are #VALUE!, an empty cell is 0).
        if (a[0].Kind is Kind.Number or Kind.Logical)
            return Value.BadValue;
        var text = a.Text(0);
        if (text.Length > 255)
            return Value.BadValue;
        // Tabs, line breaks and spaces around the numeral are passed over, other blanks not (measured with CHAR(1) to
        // CHAR(32), CHAR(127), CHAR(160)); a minus sign may stand first, but not alone and not before blanks.
        var numeral = text.AsSpan().Trim(" \t\n\r");
        var negative = numeral.Length > 0 && numeral[0] == '-';
        if (negative)
        {
            numeral = numeral[1..];
            if (numeral.Length == 0)
                return Value.BadNumber;
        }
        // From the right: a letter worth less than the largest one behind it is taken away, any other added. That is
        // how Excel reads numerals Rome never wrote too (measured with every string of one to four of the seven
        // letters: IIV is 3, VIX is 4, MIM is 1999, MMMMM is 5000).
        double total = 0;
        var largest = 0;
        for (var i = numeral.Length - 1; i >= 0; i--)
        {
            var worth = numeral[i] switch
            {
                'I' or 'i' => 1,
                'V' or 'v' => 5,
                'X' or 'x' => 10,
                'L' or 'l' => 50,
                'C' or 'c' => 100,
                'D' or 'd' => 500,
                'M' or 'm' => 1000,
                _ => 0,
            };
            if (worth == 0)
                return Value.BadValue;
            if (worth < largest)
                total -= worth;
            else
            {
                total += worth;
                largest = worth;
            }
        }
        return negative ? -total : total;
    }

    static Value Base(ref Args a)
    {
        // The number, the base and the length are cut toward zero, but a number or length below zero is wrong however
        // little it is (measured: BASE(-0.5,2) is #NUM!, BASE(0.5,2) is "0"); the number has to be below 2^53.
        // Zero has no digits: it is "0" because the length is 1 where it is left out, and "" for a length of 0, also
        // from an empty cell (measured: BASE(0,2) and BASE(0,2,) are "0", BASE(0,2,0) and BASE(0,2,Z99) are "").
        var (number, radix, length) = (a.Number(0), Math.Truncate(a.Number(1)), a.Has(2) ? a.Number(2) : 1);
        if (number is < 0 or >= 9007199254740992.0 || radix is < 2 or > 36 || length < 0 || Math.Truncate(length) > 255)
            return Value.BadNumber;
        var rest = (ulong)number;
        var digits = new System.Text.StringBuilder();
        for (; rest > 0; rest /= (ulong)radix)
        {
            var digit = (int)(rest % (ulong)radix);
            digits.Insert(0, (char)(digit < 10 ? '0' + digit : 'A' + digit - 10));
        }
        if (digits.Length < (int)length)
            digits.Insert(0, "0", (int)length - digits.Length);
        return digits.ToString();
    }

    static Value Decimal(ref Args a)
    {
        var text = a.Text(0);
        var radix = Math.Truncate(a.Number(1));
        // The text's length is looked at before the base (measured: DECIMAL(REPT("0",256),1) is #VALUE!).
        if (text.Length > 255)
            return Value.BadValue;
        if (radix is < 2 or > 36)
            return Value.BadNumber;
        var r = (int)radix;
        // Spaces and tabs before the digits are passed over, none behind them (measured with CHAR(1) to CHAR(32)), and so
        // are the leading zeros.
        var digits = text.AsSpan().TrimStart(" \t").TrimStart('0');
        // The ways programmers write such numbers: an X before the digits of a hexadecimal one, an H behind them, a B
        // behind those of a binary one. The mark behind needs a digit other than a leading zero, or the X, before it
        // (measured: "0x1F", "x1F", "00x1F", "1Fh" and "x1Fh" are 31 in base 16, "xh" is 0, "101b" is 5 in base 2;
        // "0x0x1F", "1x1F", "1Fhh", "h", "0h" and "0b" are #NUM!).
        var marked = r == 16 && digits.Length > 0 && digits[0] is 'x' or 'X';
        if (marked)
            digits = digits[1..];
        if ((digits.Length > 1 || marked && digits.Length == 1) && (r == 16 && digits[^1] is 'h' or 'H' || r == 2 && digits[^1] is 'b' or 'B'))
            digits = digits[..^1];
        // The digits are summed from the last on, each times its power of the base, the power growing digit by digit
        // (measured with numbers of 20 to 75 digits, whose last binary digits come out of no other order). The power
        // after the first digit must be a number too: "1" and 198 zeros is #NUM! in base 36, though 36^198 is one.
        double value = 0, power = 1;
        for (var i = digits.Length - 1; i >= 0; i--)
        {
            var c = digits[i];
            var digit = c switch
            {
                >= '0' and <= '9' => c - '0',
                >= 'A' and <= 'Z' => c - 'A' + 10,
                >= 'a' and <= 'z' => c - 'a' + 10,
                _ => 99,
            };
            if (digit >= r)
                return Value.BadNumber;
            value += digit * power;
            power *= r;
        }
        return double.IsFinite(power) ? value : Value.BadNumber;
    }
}
