using System.Buffers;
using System.Text;

namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>
/// How a model compares its texts, by its language. Two comparisons are at work, both measured (tests/corpus/xlsx/questions/dax/04). Between two
/// values of a formula, letters in either case are the same, and so are a character and its wide, small or raised form ("１", "²" and "2"), the
/// two Japanese alphabets, and a letter that stands for two and the two ("ß" and "ss"); letters with an accent are others. Among the values of a
/// column only the case does not count: there "Straße" and "strasse", "１" and "1" stay two.
/// </summary>
sealed class Collation(Culture culture) : IEqualityComparer<string>, IEqualityComparer<ModelValue>, IComparer<ModelValue>
{
    public Culture Culture { get; } = culture;

    /// <summary>Whether two texts are the same to the operators of a formula.</summary>
    public bool Alike(string a, string b)
    {
        if (string.Equals(a, b, StringComparison.OrdinalIgnoreCase))
            return true;
        return !(Ascii.IsValid(a) && Ascii.IsValid(b)) && Culture.Same(Narrow(a), Narrow(b));
    }

    /// <summary>Whether two texts are the same although some letters may be written in two ways; here the case counts (measured: FIND("ss","Straße") is 5).</summary>
    public bool Same(string a, string b) =>
        string.Equals(a, b, StringComparison.Ordinal) || !(Ascii.IsValid(a) && Ascii.IsValid(b)) && string.Equals(Culture.Spelled(a), Culture.Spelled(b), StringComparison.Ordinal);

    /// <summary>The order of two texts: the alphabet's, signs before digits before letters, as formulas of a worksheet have it.</summary>
    public int Compare(string a, string b) => Ascii.IsValid(a) && Ascii.IsValid(b) ? Culture.Compare(a, b) : Culture.Compare(Narrow(a), Narrow(b));

    /// <summary>Whether two texts are one value of a column.</summary>
    public bool Equals(string? a, string? b)
    {
        // The sign for a millionth is no Greek letter here (measured).
        return ReferenceEquals(a, b) || a != null && b != null && string.Equals(a, b, StringComparison.OrdinalIgnoreCase) && a.IndexOf('µ', StringComparison.Ordinal) == b.IndexOf('µ', StringComparison.Ordinal);
    }

    public int GetHashCode(string text) => string.GetHashCode(text, StringComparison.OrdinalIgnoreCase);

    /// <summary>A value to look up where texts are the same as they are to operators (see <see cref="Alike"/>).</summary>
    public ModelValue Key(in ModelValue value) => value.Kind == ModelValue.TextKind && !Ascii.IsValid(value.Text) ? ModelValue.Of(Culture.Alike(Narrow(value.Text))) : value;

    /// <summary>Whether two values of a column are one: the same type and the same value; a blank is nothing but a blank.</summary>
    public bool Equals(ModelValue a, ModelValue b)
    {
        if (a.Kind != b.Kind)
            return false;
        return a.Kind switch
        {
            ModelValue.TextKind => Equals(a.Text, b.Text),
            ModelValue.DecimalKind or ModelValue.DateKind => a.Number == b.Number || a.Number.Equals(b.Number),
            _ => a.Equals(b),
        };
    }

    public int GetHashCode(ModelValue value) => value.Kind switch
    {
        ModelValue.TextKind => GetHashCode(value.Text),
        // Zero has two signs and is one value.
        ModelValue.DecimalKind or ModelValue.DateKind => value.Number == 0 ? 0 : value.Number.GetHashCode(),
        _ => value.GetHashCode(),
    };

    /// <summary>
    /// The order in which rows are sorted by a value. Numbers go by their size and a blank among them stands before zero, after the negative ones;
    /// before all texts, before FALSE (measured). Where values are of several types, numbers come before texts and these before logical values.
    /// </summary>
    public int Compare(ModelValue a, ModelValue b)
    {
        if (a.IsBlank || b.IsBlank)
        {
            if (a.IsBlank && b.IsBlank)
                return 0;
            var other = a.IsBlank ? b : a;
            var before = Rank(other) != 0 || other.Number >= 0 || double.IsNaN(other.Number) ? -1 : 1;
            return a.IsBlank ? before : -before;
        }
        var (rankA, rankB) = (Rank(a), Rank(b));
        if (rankA != rankB)
            return rankA.CompareTo(rankB);
        return a.Kind switch
        {
            ModelValue.TextKind => Compare(a.Text, b.Text) is var order && order != 0 ? order : Equals(a.Text, b.Text) ? 0 : Beside(a.Text, b.Text),
            ModelValue.WholeKind or ModelValue.LogicalKind or ModelValue.MoneyKind when a.Kind == b.Kind => a.Whole.CompareTo(b.Whole),
            ModelValue.BinaryKind => a.Bytes.AsSpan().SequenceCompareTo(b.Bytes),
            _ => a.Number.CompareTo(b.Number),
        };
    }

    /// <summary>
    /// The order of two texts that say the same with other letters: the two letters stand before the one that means them ("strasse" before "Straße",
    /// "fi" before "ﬁ"), only the thorn before "th" (measured).
    /// </summary>
    static int Beside(string a, string b)
    {
        for (var i = 0; i < Math.Min(a.Length, b.Length); i++)
        {
            var (x, y) = (Casing.Lower(a[i]), Casing.Lower(b[i]));
            if (x != y)
                return x == 'þ' ? -1 : y == 'þ' ? 1 : x.CompareTo(y);
        }
        return a.Length.CompareTo(b.Length);
    }

    static int Rank(in ModelValue value) => value.Kind switch { ModelValue.TextKind => 1, ModelValue.LogicalKind => 2, ModelValue.BinaryKind => 3, _ => 0 };

    static readonly SearchValues<char> formed = SearchValues.Create(Forms());

    static string Forms()
    {
        var forms = new StringBuilder("²³¹⁰ⁱ⁴⁵⁶⁷⁸⁹ⁿ₀₁₂₃₄₅₆₇₈₉\u3000");
        for (var c = '\uFF01'; c <= '\uFF9D'; c++)
            forms.Append(c);
        for (var c = '\u30A1'; c <= '\u30F6'; c++)
            forms.Append(c);
        return forms.ToString();
    }

    // The narrow katakana from U+FF66 on, as the hiragana they are.
    const string Kana = "をぁぃぅぇぉゃゅょっーあいうえおかきくけこさしすせそたちつてとなにぬねのはひふへほまみむめもやゆよらりるれろわん";

    /// <summary>A text whose wide, narrow and raised characters are written as the plain ones, and katakana as hiragana.</summary>
    static string Narrow(string text)
    {
        if (text.AsSpan().IndexOfAny(formed) < 0)
            return text;
        return string.Create(text.Length, text, static (span, text) =>
        {
            for (var i = 0; i < span.Length; i++)
            {
                var c = text[i];
                span[i] = c switch
                {
                    '²' => '2',
                    '³' => '3',
                    '¹' => '1',
                    '⁰' => '0',
                    'ⁱ' => 'i',
                    'ⁿ' => 'n',
                    '\u3000' => ' ',
                    >= '⁴' and <= '⁹' => (char)(c - '⁴' + '4'),
                    >= '₀' and <= '₉' => (char)(c - '₀' + '0'),
                    >= '\uFF01' and <= '\uFF5E' => (char)(c - '\uFF01' + '!'),
                    >= '\uFF66' and <= '\uFF9D' => Kana[c - '\uFF66'],
                    >= '\u30A1' and <= '\u30F6' => (char)(c - 0x60),
                    _ => c,
                };
            }
        });
    }
}
