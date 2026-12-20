namespace FreeSlate.Xlsx;

/// <summary>
/// The letters in their other case as Excel has them, which is neither what Unicode says today nor what .NET does on
/// every system: 633 letters have an upper case and 665 a lower case (Unicode knows more than twice as many; the
/// Greek letters with an accent lose it in upper case, the sharp s has no other case, letters beyond the first 65536
/// characters none either). Measured with UPPER and LOWER over every character, on Excel 16 under Windows 11; the table
/// is written by a script from those answers.
/// </summary>
static class Casing
{
    /// <summary>Runs of letters: the first, the last, the step from one to the next, and what is added to get the other case.</summary>
    static readonly (ushort First, ushort Last, byte Step, short Delta)[] toLower =
    [
        (0x0041, 0x005A, 1, 32), (0x00C0, 0x00D6, 1, 32), (0x00D8, 0x00DE, 1, 32), (0x0100, 0x012E, 2, 1),
        (0x0130, 0x0130, 1, -199), (0x0132, 0x0136, 2, 1), (0x0139, 0x0147, 2, 1), (0x014A, 0x0176, 2, 1),
        (0x0178, 0x0178, 1, -121), (0x0179, 0x017D, 2, 1), (0x0181, 0x0181, 1, 210), (0x0182, 0x0184, 2, 1),
        (0x0186, 0x0186, 1, 206), (0x0187, 0x0187, 1, 1), (0x0189, 0x018A, 1, 205), (0x018B, 0x018B, 1, 1),
        (0x018E, 0x018E, 1, 79), (0x018F, 0x018F, 1, 202), (0x0190, 0x0190, 1, 203), (0x0191, 0x0191, 1, 1),
        (0x0193, 0x0193, 1, 205), (0x0194, 0x0194, 1, 207), (0x0196, 0x0196, 1, 211), (0x0197, 0x0197, 1, 209),
        (0x0198, 0x0198, 1, 1), (0x019C, 0x019C, 1, 211), (0x019D, 0x019D, 1, 213), (0x019F, 0x019F, 1, 214),
        (0x01A0, 0x01A4, 2, 1), (0x01A6, 0x01A6, 1, 218), (0x01A7, 0x01A7, 1, 1), (0x01A9, 0x01A9, 1, 218),
        (0x01AC, 0x01AC, 1, 1), (0x01AE, 0x01AE, 1, 218), (0x01AF, 0x01AF, 1, 1), (0x01B1, 0x01B2, 1, 217),
        (0x01B3, 0x01B5, 2, 1), (0x01B7, 0x01B7, 1, 219), (0x01B8, 0x01B8, 1, 1), (0x01BC, 0x01BC, 1, 1),
        (0x01C4, 0x01C4, 1, 2), (0x01C5, 0x01C5, 1, 1), (0x01C7, 0x01C7, 1, 2), (0x01C8, 0x01C8, 1, 1),
        (0x01CA, 0x01CA, 1, 2), (0x01CB, 0x01DB, 2, 1), (0x01DE, 0x01EE, 2, 1), (0x01F1, 0x01F1, 1, 2),
        (0x01F2, 0x01F4, 2, 1), (0x01F6, 0x01F6, 1, -97), (0x01F7, 0x01F7, 1, -56), (0x01F8, 0x021E, 2, 1),
        (0x0220, 0x0220, 1, -130), (0x0222, 0x0232, 2, 1), (0x023A, 0x023A, 1, 10795), (0x023B, 0x023B, 1, 1),
        (0x023D, 0x023D, 1, -163), (0x023E, 0x023E, 1, 10792), (0x0241, 0x0241, 1, 1), (0x0243, 0x0243, 1, -195),
        (0x0244, 0x0244, 1, 69), (0x0245, 0x0245, 1, 71), (0x0246, 0x024E, 2, 1), (0x0386, 0x0386, 1, 38),
        (0x0388, 0x038A, 1, 37), (0x038C, 0x038C, 1, 64), (0x038E, 0x038F, 1, 63), (0x0391, 0x03A1, 1, 32),
        (0x03A3, 0x03A3, 1, 31), (0x03A4, 0x03AB, 1, 32), (0x03D2, 0x03D2, 1, -13), (0x03D3, 0x03D3, 1, -6),
        (0x03D4, 0x03D4, 1, -9), (0x03DA, 0x03EE, 2, 1), (0x0400, 0x040F, 1, 80), (0x0410, 0x042F, 1, 32),
        (0x0460, 0x0480, 2, 1), (0x048A, 0x04BE, 2, 1), (0x04C0, 0x04C0, 1, 15), (0x04C1, 0x04CD, 2, 1),
        (0x04D0, 0x0512, 2, 1), (0x0531, 0x0556, 1, 48), (0x10A0, 0x10C5, 1, 48), (0x1E00, 0x1E94, 2, 1),
        (0x1EA0, 0x1EF8, 2, 1), (0x2132, 0x2132, 1, 28), (0x2183, 0x2183, 1, 1), (0x24B6, 0x24CF, 1, 26),
        (0x2C60, 0x2C60, 1, 1), (0x2C62, 0x2C62, 1, -10743), (0x2C63, 0x2C63, 1, -3814), (0x2C64, 0x2C64, 1, -10727),
        (0x2C67, 0x2C6B, 2, 1), (0x2C75, 0x2C75, 1, 1), (0xFF21, 0xFF3A, 1, 32),
    ];

    static readonly (ushort First, ushort Last, byte Step, short Delta)[] toUpper =
    [
        (0x0061, 0x007A, 1, -32), (0x00E0, 0x00F6, 1, -32), (0x00F8, 0x00FE, 1, -32), (0x00FF, 0x00FF, 1, 121),
        (0x0101, 0x012F, 2, -1), (0x0131, 0x0131, 1, -232), (0x0133, 0x0137, 2, -1), (0x013A, 0x0148, 2, -1),
        (0x014B, 0x0177, 2, -1), (0x017A, 0x017E, 2, -1), (0x0180, 0x0180, 1, 195), (0x0183, 0x0185, 2, -1),
        (0x0188, 0x0188, 1, -1), (0x018C, 0x018C, 1, -1), (0x0192, 0x0192, 1, -1), (0x0195, 0x0195, 1, 97),
        (0x0199, 0x0199, 1, -1), (0x019A, 0x019A, 1, 163), (0x019E, 0x019E, 1, 130), (0x01A1, 0x01A5, 2, -1),
        (0x01A8, 0x01A8, 1, -1), (0x01AD, 0x01AD, 1, -1), (0x01B0, 0x01B0, 1, -1), (0x01B4, 0x01B6, 2, -1),
        (0x01B9, 0x01B9, 1, -1), (0x01BD, 0x01BD, 1, -1), (0x01BF, 0x01BF, 1, 56), (0x01C5, 0x01C5, 1, -1),
        (0x01C6, 0x01C6, 1, -2), (0x01C8, 0x01C8, 1, -1), (0x01C9, 0x01C9, 1, -2), (0x01CB, 0x01CB, 1, -1),
        (0x01CC, 0x01CC, 1, -2), (0x01CE, 0x01DC, 2, -1), (0x01DD, 0x01DD, 1, -79), (0x01DF, 0x01EF, 2, -1),
        (0x01F2, 0x01F2, 1, -1), (0x01F3, 0x01F3, 1, -2), (0x01F5, 0x01F5, 1, -1), (0x01F9, 0x021F, 2, -1),
        (0x0223, 0x0233, 2, -1), (0x023C, 0x023C, 1, -1), (0x0242, 0x0242, 1, -1), (0x0247, 0x024F, 2, -1),
        (0x0253, 0x0253, 1, -210), (0x0254, 0x0254, 1, -206), (0x0256, 0x0257, 1, -205), (0x0259, 0x0259, 1, -202),
        (0x025B, 0x025B, 1, -203), (0x0260, 0x0260, 1, -205), (0x0263, 0x0263, 1, -207), (0x0268, 0x0268, 1, -209),
        (0x0269, 0x0269, 1, -211), (0x026B, 0x026B, 1, 10743), (0x026F, 0x026F, 1, -211), (0x0272, 0x0272, 1, -213),
        (0x0275, 0x0275, 1, -214), (0x027D, 0x027D, 1, 10727), (0x0280, 0x0280, 1, -218), (0x0283, 0x0283, 1, -218),
        (0x0288, 0x0288, 1, -218), (0x0289, 0x0289, 1, -69), (0x028A, 0x028B, 1, -217), (0x028C, 0x028C, 1, -71),
        (0x0292, 0x0292, 1, -219), (0x0390, 0x0390, 1, 26), (0x03AC, 0x03AC, 1, -27), (0x03AD, 0x03AD, 1, -24),
        (0x03AE, 0x03AE, 1, -23), (0x03AF, 0x03AF, 1, -22), (0x03B0, 0x03B0, 1, -5), (0x03B1, 0x03C1, 1, -32),
        (0x03C2, 0x03C2, 1, -31), (0x03C3, 0x03CB, 1, -32), (0x03CC, 0x03CC, 1, -45), (0x03CD, 0x03CD, 1, -40),
        (0x03CE, 0x03CE, 1, -37), (0x03D0, 0x03D0, 1, -62), (0x03D1, 0x03D1, 1, -57), (0x03D5, 0x03D5, 1, -47),
        (0x03D6, 0x03D6, 1, -54), (0x03DB, 0x03EF, 2, -1), (0x03F0, 0x03F0, 1, -86), (0x03F1, 0x03F1, 1, -80),
        (0x0430, 0x044F, 1, -32), (0x0450, 0x045F, 1, -80), (0x0461, 0x0481, 2, -1), (0x048B, 0x04BF, 2, -1),
        (0x04C2, 0x04CE, 2, -1), (0x04CF, 0x04CF, 1, -15), (0x04D1, 0x0513, 2, -1), (0x0561, 0x0586, 1, -48),
        (0x1D7D, 0x1D7D, 1, 3814), (0x1E01, 0x1E95, 2, -1), (0x1EA1, 0x1EF9, 2, -1), (0x214E, 0x214E, 1, -28),
        (0x2184, 0x2184, 1, -1), (0x24D0, 0x24E9, 1, -26), (0x2C61, 0x2C61, 1, -1), (0x2C65, 0x2C65, 1, -10795),
        (0x2C66, 0x2C66, 1, -10792), (0x2C68, 0x2C6C, 2, -1), (0x2C76, 0x2C76, 1, -1), (0xFF41, 0xFF5A, 1, -32),
    ];

    public static char Lower(char c) => c < 0x80 ? char.IsAsciiLetterUpper(c) ? (char)(c + 32) : c : Mapped(toLower, c);

    public static char Upper(char c) => c < 0x80 ? char.IsAsciiLetterLower(c) ? (char)(c - 32) : c : Mapped(toUpper, c);

    static char Mapped((ushort First, ushort Last, byte Step, short Delta)[] runs, char c)
    {
        var (low, high) = (0, runs.Length - 1);
        while (low <= high)
        {
            var middle = (low + high) >> 1;
            ref readonly var run = ref runs[middle];
            if (c < run.First)
                high = middle - 1;
            else if (c > run.Last)
                low = middle + 1;
            else
                return (c - run.First) % run.Step == 0 ? (char)(c + run.Delta) : c;
        }
        return c;
    }

    public static string Upper(string text)
    {
        for (var i = 0; i < text.Length; i++)
        {
            if (Upper(text[i]) != text[i])
                return string.Create(text.Length, (text, i), static (span, state) =>
                {
                    state.text.AsSpan(0, state.i).CopyTo(span);
                    for (var k = state.i; k < span.Length; k++)
                        span[k] = Upper(state.text[k]);
                });
        }
        return text;
    }

    /// <summary>
    /// A text in lower case. The Greek capital sigma has two small forms: the one for the end of a word wherever no
    /// letter or digit follows it, and the other one before those (measured: LOWER("ΑΣ ΣΑ") is "ας σα").
    /// </summary>
    public static string Lower(string text)
    {
        for (var i = 0; i < text.Length; i++)
        {
            if (Lower(text[i]) != text[i])
                return string.Create(text.Length, (text, i), static (span, state) =>
                {
                    state.text.AsSpan(0, state.i).CopyTo(span);
                    for (var k = state.i; k < span.Length; k++)
                        span[k] = LowerAt(state.text, k);
                });
        }
        return text;
    }

    /// <summary>
    /// A text with every letter in one case, to tell whether two texts differ by more than the case of their letters:
    /// the small letters, and one sigma for both small ones. (Not the capitals: Excel's capital of a Greek letter with
    /// an accent has none.)
    /// </summary>
    public static string Folded(string text)
    {
        for (var i = 0; i < text.Length; i++)
        {
            if (Fold(text[i]) != text[i])
                return string.Create(text.Length, (text, i), static (span, state) =>
                {
                    state.text.AsSpan(0, state.i).CopyTo(span);
                    for (var k = state.i; k < span.Length; k++)
                        span[k] = Fold(state.text[k]);
                });
        }
        return text;

        static char Fold(char c) => c is 'Σ' or 'ς' ? 'σ' : Lower(c);
    }

    /// <summary>The lower case of the letter at a place in a text, the sigma by what follows it.</summary>
    public static char LowerAt(ReadOnlySpan<char> text, int index)
    {
        var c = text[index];
        if (c == 'Σ')
            return index + 1 < text.Length && char.IsLetterOrDigit(text[index + 1]) ? 'σ' : 'ς';
        return Lower(c);
    }
}
