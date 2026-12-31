using System.Collections.Concurrent;

namespace FreeSlate.Ocr;

/// <summary>What a network can say: its letters, and how probable each of them is in a language. Where a network hesitates between
/// "ä" and "ã", the language decides.</summary>
sealed class Alphabet(IReadOnlyList<string> letters)
{
    // Letters that some languages have in addition to a to z.
    static readonly Dictionary<string,string> Own = new(StringComparer.OrdinalIgnoreCase)
    {
        ["af"] = "áäéèêëíîïóôöúûüý", ["az"] = "əçğıöşü", ["bs"] = "čćđšž", ["ca"] = "àçéèíïóòúü·", ["cs"] = "áčďéěíňóřšťúůýž", ["cy"] = "âêîôûŵŷäëïöüàèìòù",
        ["da"] = "æøåé", ["de"] = "äöüß", ["en"] = "", ["es"] = "áéíñóúü", ["et"] = "äöõüšž", ["eu"] = "ñç", ["fi"] = "åäöšž", ["fr"] = "àâæçéèêëîïôœùûüÿ",
        ["ga"] = "áéíóú", ["gl"] = "áéíñóúüï", ["hr"] = "čćđšž", ["hu"] = "áéíóöőúüű", ["is"] = "áðéíóúýþæö", ["it"] = "àèéìíîòóùú", ["lb"] = "äéëöü",
        ["lt"] = "ąčęėįšųūž", ["lv"] = "āčēģīķļņšūž", ["mt"] = "ċġħżàèìòù", ["nb"] = "æøåéèêòóôà", ["nl"] = "áéëïóöüèêíúĳ", ["nn"] = "æøåéèêòóôà", ["no"] = "æøåéèêòóôà",
        ["pl"] = "ąćęłńóśźż", ["pt"] = "ãáàâçéêíõóôúü", ["ro"] = "ăâîșțşţ", ["sk"] = "áäčďéíĺľňóôŕšťúýž", ["sl"] = "čšž", ["sq"] = "çë", ["sv"] = "åäöé", ["tr"] = "çğıöşüâîû"
    };
    // How much less probable the letters of other languages are, and those of any if nobody knows the language: a speck of dust above a
    // letter is not an accent. One that is easy to see still wins.
    const float Foreign = .1f, Seldom = .5f;

    readonly ConcurrentDictionary<string,float[]> weights = new(StringComparer.OrdinalIgnoreCase);

    internal int Count => letters.Count;

    /// <summary>The space is the one behind the last letter.</summary>
    internal string this[int number] => number > letters.Count ? " " : letters[number-1];

    readonly int one = Number(letters,"1"), zero = Number(letters,"0");

    static int Number(IReadOnlyList<string> letters,string letter) => Enumerable.Range(1,letters.Count).FirstOrDefault(i => letters[i-1] == letter);

    /// <summary>The digit that looks like a letter, or 0.</summary>
    internal int Digit(int number) => this[number] switch { "l" or "I" => one, "O" or "o" => zero, _ => 0 };

    /// <summary>What the probability of each letter is multiplied by, where 0 stands for no letter.</summary>
    internal float[] Weights(IReadOnlyList<string> languages) => weights.GetOrAdd(string.Join(',',languages.Select(l => l.Split('-','_')[0])),key =>
    {
        var result = new float[letters.Count+2];
        Array.Fill(result,1);
        var names = key.Split(',',StringSplitOptions.RemoveEmptyEntries);
        bool known = names.Length != 0 && names.All(Own.ContainsKey);
        string own = known ? string.Concat(names.Select(n => Own[n])) : "";
        own += own.ToUpperInvariant()+(names.Any(n => n is "tr" or "az") ? "İ" : "");
        // Greek letters are there for formulas.
        for (int i = 0; i < letters.Count; i++)
            if (letters[i] is [var c] && c > 127 && char.IsLetter(c) && c is not ('ª' or 'º' or 'µ'))
                result[i+1] = c is >= '\u0370' and < '\u0400' && letters.Contains("a") || known && c < '\u0370' && !own.Contains(c) ? Foreign : !known && c < '\u0250' ? Seldom : 1;
        return result;
    });

    /// <summary>Some letters look the same as those of another alphabet.</summary>
    internal static string Plain(string word)
    {
        if (!word.Contains('β')) return word;
        bool latin(int i) => i >= 0 && i < word.Length && word[i] < '\u0250' && char.IsLetter(word[i]);
        return string.Concat(word.Select((c,i) => c == 'β' && (latin(i-1) || latin(i+1)) ? 'ß' : c));
    }
}
