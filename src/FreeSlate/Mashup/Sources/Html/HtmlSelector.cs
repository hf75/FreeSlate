using System.Globalization;
using System.Text;

namespace FreeSlate.Mashup.Html;

/// <summary>
/// A selector of CSS as Html.Table takes it (measured with some 200 of them): the elements of a page it means. All of the
/// page is looked at once for each part of the selector, so that none takes long, however it is nested.
/// </summary>
sealed class HtmlSelector
{
    /// <summary>A part of a chain: what the element has to be, and how it stands to the part before.</summary>
    readonly record struct Link(char Stands, List<Func<HtmlPage, bool[]>> Tests);

    readonly List<List<Link>> chains = [];

    /// <summary>Which elements of a page it means.</summary>
    public bool[] Of(HtmlPage page)
    {
        var all = new bool[page.Elements.Length];
        foreach (var chain in chains)
        {
            bool[]? before = null;
            foreach (var link in chain)
            {
                var fits = Fits(page, link);
                // A sign at the beginning asks only for an element there.
                if (before != null || link.Stands != ' ')
                    fits = Beside(page, link.Stands, before, fits);
                before = fits;
            }
            for (var i = 0; i < all.Length; i++)
                all[i] |= before![i];
        }
        return all;
    }

    static bool[] Fits(HtmlPage page, Link link)
    {
        var fits = new bool[page.Elements.Length];
        Array.Fill(fits, true);
        foreach (var test in link.Tests)
        {
            var some = test(page);
            for (var i = 0; i < fits.Length; i++)
                fits[i] &= some[i];
        }
        return fits;
    }

    /// <summary>Those that stand so to one of the elements of the part before.</summary>
    static bool[] Beside(HtmlPage page, char stands, bool[]? before, bool[] fits)
    {
        var (found, reached) = (new bool[fits.Length], new bool[fits.Length]);
        for (var i = 0; i < fits.Length; i++)
        {
            var from = stands is ' ' or '>' ? page.Parents[i] : page.Before[i];
            if (from < 0)
                continue;
            reached[i] = (before == null || before[from]) || stands is ' ' or '~' && reached[from];
            found[i] = reached[i] && fits[i];
        }
        return found;
    }

    /// <summary>Which elements have one within them that it means, seen from these: its first part stands to them as it says.</summary>
    bool[] Within(HtmlPage page)
    {
        var all = new bool[page.Elements.Length];
        foreach (var chain in chains)
        {
            // From the last part to the first: which elements can stand at each.
            bool[]? next = null;
            for (var n = chain.Count - 1; n >= 0; n--)
            {
                var fits = Fits(page, chain[n]);
                if (next != null)
                {
                    for (var i = 0; i < fits.Length; i++)
                        fits[i] &= next[i];
                }
                next = From(page, chain[n].Stands, fits, n == 0);
            }
            for (var i = 0; i < all.Length; i++)
                all[i] |= next![i];
        }
        return all;
    }

    /// <summary>Those to which one of some elements stands so.</summary>
    static bool[] From(HtmlPage page, char stands, bool[] fits, bool isFirst)
    {
        var found = new bool[fits.Length];
        // What stands beside an element is not in it (measured: p:has(+ p) means none).
        if (isFirst && stands is '+' or '~')
            return found;
        for (var i = fits.Length - 1; i > 0; i--)
        {
            var to = stands is ' ' or '>' ? page.Parents[i] : page.Before[i];
            if (to >= 0)
                found[to] |= fits[i] || stands is ' ' or '~' && found[i];
        }
        return found;
    }

    // --- Reading ------------------------------------------------------------------------------------------------------

    /// <summary>Reads a selector.</summary>
    /// <exception cref="FormatException">The text is none.</exception>
    public static HtmlSelector Read(string text)
    {
        if (text.Length == 0)
            throw new FormatException("The selector is empty.");
        var reader = new Reader(text);
        var selector = reader.List(false, 0);
        return reader.IsDone ? selector : throw reader.Wrong();
    }

    ref struct Reader(string text)
    {
        int at;

        public readonly bool IsDone => at >= text.Length;

        public readonly FormatException Wrong() => new($"\"{text}\" is no selector: it stops making sense at character {Math.Min(at, text.Length - 1) + 1}.");

        readonly char Here => at < text.Length ? text[at] : '\0';

        /// <summary>Selectors with commas between them, up to the end or a bracket that closes. White space alone means every element.</summary>
        public HtmlSelector List(bool isNegated, int depth)
        {
            if (depth > 32)
                throw Wrong();
            var selector = new HtmlSelector();
            while (true)
            {
                var chain = Chain(isNegated, depth);
                var ends = Here != ',';
                if (chain.Count > 0)
                    selector.chains.Add(chain);
                else if (ends)
                {
                    // Nothing before a comma is passed over, nothing behind the last one is wrong (measured).
                    if (selector.chains.Count > 0)
                        throw Wrong();
                    selector.chains.Add([new Link(' ', [])]);
                }
                if (ends)
                    return selector;
                at++;
            }
        }

        List<Link> Chain(bool isNegated, int depth)
        {
            var chain = new List<Link>();
            var stands = ' ';
            while (true)
            {
                var isApart = White();
                if (Here is '>' or '+' or '~')
                {
                    if (stands != ' ')
                        throw Wrong();
                    stands = text[at++];
                    // Two of them mean that it stands anywhere within.
                    if (stands == '>' && Here == '>')
                    {
                        at++;
                        stands = ' ';
                    }
                    White();
                    if (Here is '\0' or ',' or ')')
                        throw Wrong();
                }
                if (Here is '\0' or ',' or ')')
                    return chain;
                if (chain.Count > 0 && stands == ' ' && !isApart && text[at - 1] != '>')
                    throw Wrong();
                chain.Add(new Link(stands, Tests(isNegated, depth)));
                stands = ' ';
            }
        }

        /// <summary>What one element has to be. A name may stand anywhere in it (measured: [id=p1]p, p*).</summary>
        List<Func<HtmlPage, bool[]>> Tests(bool isNegated, int depth)
        {
            var tests = new List<Func<HtmlPage, bool[]>>();
            var from = at;
            while (true)
            {
                if (Comment())
                    continue;
                switch (Here)
                {
                    case '*' or '|':
                        // Of the spaces names may have only that of the page is known.
                        if (Here == '*')
                            at++;
                        if (Here != '|')
                            continue;
                        at++;
                        if (Here == '*')
                            at++;
                        else
                            tests.Add(ByName(Name()));
                        continue;
                    case '#':
                        at++;
                        if (Here == '-')
                            throw Wrong();
                        var id = Name();
                        tests.Add(Each(e => e.Attribute("id") == id));
                        continue;
                    case '.':
                        at++;
                        var kind = Name();
                        tests.Add(Each(e => HasWord(e.Attribute("class"), kind)));
                        continue;
                    case '[':
                        at++;
                        tests.Add(Attribute());
                        continue;
                    case ':':
                        at++;
                        tests.Add(Condition(isNegated, depth));
                        continue;
                }
                if (!IsName(at))
                    break;
                var name = Name();
                if (Here == '|' && at + 1 < text.Length && text[at + 1] != '|')
                {
                    at++;
                    if (Here == '*')
                        at++;
                    else
                        Name();
                    tests.Add(None);
                }
                else
                    tests.Add(ByName(name));
            }
            return at > from ? tests : throw Wrong();
        }

        Func<HtmlPage, bool[]> Attribute()
        {
            White();
            if (Here == '*')
                at++;
            if (Here == '|')
                at++;
            var name = Name();
            White();
            if (Here == ']')
            {
                at++;
                return Each(e => Value(e, name) != null);
            }
            var sign = Here;
            at++;
            if (sign != '=' && (sign is not ('~' or '|' or '^' or '$' or '*' or '!') || text[Math.Min(at++, text.Length - 1)] != '=' || at > text.Length))
                throw Wrong();
            White();
            var wanted = Here is '"' or '\'' ? Quoted() : char.IsAsciiDigit(Here) ? Digits() : Name();
            var compare = StringComparison.Ordinal;
            if (White() && Here is 'i' or 'I' or 's' or 'S')
            {
                compare = Here is 'i' or 'I' ? StringComparison.OrdinalIgnoreCase : compare;
                at++;
                White();
            }
            if (Here != ']')
                throw Wrong();
            at++;
            return Each(e =>
            {
                var value = Value(e, name);
                return sign switch
                {
                    '!' => value == null || !value.Equals(wanted, compare),
                    _ when value == null => false,
                    '=' => value.Equals(wanted, compare),
                    '|' => value.StartsWith(wanted, compare) && (value.Length == wanted.Length || value[wanted.Length] == '-'),
                    // Nothing is no part of anything.
                    _ when wanted.Length == 0 => false,
                    '~' => HasWord(value, wanted, compare),
                    '^' => value.StartsWith(wanted, compare),
                    '$' => value.EndsWith(wanted, compare),
                    _ => value.Contains(wanted, compare),
                };
            });
        }

        // --- Conditions with a colon ------------------------------------------------------------------------------------

        Func<HtmlPage, bool[]> Condition(bool isNegated, int depth)
        {
            var isPart = Here == ':';
            if (isPart)
                at++;
            var name = Name().ToLowerInvariant();
            if (name is "before" or "after" || isPart && name == "selection")
                return None;
            // A line or a letter of an element stands for this, where a text is the first in it (measured).
            if (name is "first-line")
                return Each(e => e.Children is [HtmlText, ..]);
            if (name is "first-letter")
                return Each(e => e.Children is [HtmlText { Text.Length: > 0 }, ..]);
            if (isPart)
                throw Wrong();
            if (Here == '(')
            {
                at++;
                var test = Called(name, isNegated, depth);
                White();
                if (Here != ')')
                    throw Wrong();
                at++;
                return test;
            }
            return name switch
            {
                "root" or "scope" => Each(e => e.Parent is not { Name: not "#page" }),
                "empty" => Each(e => !e.Elements.Any() && e.Text.Length == 0),
                "first-child" => ByNumber(0, 1, null, false, false),
                "last-child" => ByNumber(0, 1, null, false, true),
                "only-child" => Both(ByNumber(0, 1, null, false, false), ByNumber(0, 1, null, false, true)),
                "first-of-type" => ByNumber(0, 1, null, true, false),
                "last-of-type" => ByNumber(0, 1, null, true, true),
                "only-of-type" => Both(ByNumber(0, 1, null, true, false), ByNumber(0, 1, null, true, true)),
                "link" or "any-link" => Each(e => e.Name is "a" or "area" or "link" && e.Attribute("href") != null),
                "enabled" => Each(e => IsControl(e) && e.Attribute("disabled") == null),
                "disabled" => Each(e => IsControl(e) && e.Attribute("disabled") != null),
                "checked" => Each(e => e.Name == "option" ? e.Attribute("selected") != null : IsBox(e) && e.Attribute("checked") != null),
                "required" => Each(e => IsField(e) && e.Attribute("required") != null),
                "optional" => Each(e => IsField(e) && e.Attribute("required") == null),
                "read-write" => Each(IsWritten),
                "read-only" => Each(e => !IsWritten(e)),
                "in-range" => Each(e => e.Name == "input"),
                // A field that has to be filled in and is not, or that nobody can fill in, is not valid.
                "valid" => Each(e => IsField(e) && IsFilled(e)),
                "invalid" => Each(e => IsField(e) && !IsFilled(e)),
                // What only somebody who looks at the page brings about is never so.
                "visited" or "active" or "focus" or "hover" or "target" or "default" or "indeterminate" or "unchecked" or "out-of-range" or "placeholder-shown" => None,
                _ => throw Wrong(),
            };
        }

        Func<HtmlPage, bool[]> Called(string name, bool isNegated, int depth)
        {
            switch (name)
            {
                case "not":
                    // None in another (measured: p:not(:not(.c)) is wrong).
                    if (isNegated)
                        throw Wrong();
                    var not = List(true, depth + 1);
                    return page => Array.ConvertAll(not.Of(page), b => !b);
                case "matches":
                    return List(isNegated, depth + 1).Of;
                case "has":
                    return List(isNegated, depth + 1).Within;
                case "contains":
                    White();
                    var part = Here is '"' or '\'' ? Quoted() : Name();
                    return Each(e => e.Text.Contains(part, StringComparison.Ordinal));
                case "lang":
                    White();
                    var language = Name();
                    return page => InLanguage(page, language);
                case "dir":
                    White();
                    var direction = Name();
                    return Each(e => string.Equals(e.Attribute("dir"), direction, StringComparison.OrdinalIgnoreCase));
                case "nth-child" or "nth-last-child" or "nth-of-type" or "nth-last-of-type" or "nth-column" or "nth-last-column":
                    var (step, start) = Steps();
                    HtmlSelector? among = null;
                    if (White() && name is "nth-child" or "nth-last-child" && string.Compare(text, at, "of", 0, 2, StringComparison.OrdinalIgnoreCase) == 0)
                    {
                        at += 2;
                        among = List(isNegated, depth + 1);
                    }
                    return name.Contains("column") ? None : ByNumber(step, start, among, name.Contains("type"), name.Contains("last"));
                default:
                    throw Wrong();
            }
        }

        /// <summary>Which numbers are meant: "odd", "3", "2n+1". The sign stands at the number behind it, not between two spaces (measured).</summary>
        (int Step, int Start) Steps()
        {
            White();
            foreach (var (word, step) in new[] { ("odd", 1), ("even", 0) })
            {
                if (string.Compare(text, at, word, 0, word.Length, StringComparison.OrdinalIgnoreCase) == 0)
                {
                    at += word.Length;
                    return (2, step);
                }
            }
            var hasNumber = Number(out var first);
            if (!hasNumber && Here is '+' or '-')
                first = text[at++] == '-' ? -1 : 1;
            else if (!hasNumber)
                first = 1;
            if (Here is not ('n' or 'N'))
                return hasNumber ? (0, first) : throw Wrong();
            at++;
            var place = at;
            White();
            if (Number(out var second))
                return (first, second);
            at = place;
            return (first, 0);
        }

        bool Number(out int number)
        {
            var from = at;
            if (Here is '+' or '-')
                at++;
            var digits = at;
            while (char.IsAsciiDigit(Here))
                at++;
            number = 0;
            if (at > digits && Here != '.')
            {
                number = int.TryParse(text.AsSpan(from, at - from), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var some) ? some : text[from] == '-' ? -int.MaxValue : int.MaxValue;
                return true;
            }
            at = from;
            return false;
        }

        // --- Signs ----------------------------------------------------------------------------------------------------------

        bool Comment()
        {
            if (Here != '/' || at + 1 >= text.Length || text[at + 1] != '*')
                return false;
            var end = text.IndexOf("*/", at + 2, StringComparison.Ordinal);
            at = end < 0 ? text.Length : end + 2;
            return true;
        }

        /// <summary>Goes over white space and comments; whether there was some.</summary>
        bool White()
        {
            var from = at;
            var was = false;
            while (true)
            {
                if (HtmlTokens.IsWhite(Here))
                    (at, was) = (at + 1, true);
                else if (!Comment())
                    return was || at > from;
            }
        }

        readonly bool IsName(int place)
        {
            if (place < text.Length && text[place] == '-')
                place++;
            return place < text.Length && (char.IsAsciiLetter(text[place]) || text[place] is '_' or '-' or >= '\u0080' || text[place] == '\\' && place + 1 < text.Length && text[place + 1] != '\n');
        }

        string Name()
        {
            if (!IsName(at))
                throw Wrong();
            var name = new StringBuilder();
            while (at < text.Length)
            {
                var c = text[at];
                if (char.IsAsciiLetterOrDigit(c) || c is '_' or '-' or >= '\u0080')
                    name.Append(text[at++]);
                else if (c == '\\' && at + 1 < text.Length && text[at + 1] != '\n')
                    Escaped(name);
                else
                    break;
            }
            return name.ToString();
        }

        /// <summary>A character by its number, which up to six digits tell and a space ends, or any that is to mean nothing else.</summary>
        void Escaped(StringBuilder into)
        {
            var from = ++at;
            while (at < text.Length && at - from < 6 && char.IsAsciiHexDigit(text[at]))
                at++;
            if (at == from)
            {
                into.Append(text[at++]);
                return;
            }
            var number = int.Parse(text.AsSpan(from, at - from), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture);
            into.Append(number is 0 or > 0x10FFFF or >= 0xD800 and < 0xE000 ? "\uFFFD" : char.ConvertFromUtf32(number));
            if (HtmlTokens.IsWhite(Here))
                at++;
        }

        string Quoted()
        {
            var quote = text[at++];
            var value = new StringBuilder();
            while (Here != quote)
            {
                if (at >= text.Length || text[at] == '\n')
                    throw Wrong();
                if (text[at] != '\\')
                    value.Append(text[at++]);
                else if (at + 1 < text.Length && text[at + 1] == '\n')
                    at += 2;
                else if (at + 1 < text.Length)
                    Escaped(value);
                else
                    throw Wrong();
            }
            at++;
            return value.ToString();
        }

        string Digits()
        {
            var from = at;
            while (char.IsAsciiDigit(Here) || Here == '.')
                at++;
            return text[from..at];
        }
    }

    // --- Tests ----------------------------------------------------------------------------------------------------------------

    static bool[] None(HtmlPage page) => new bool[page.Elements.Length];

    static Func<HtmlPage, bool[]> Each(Predicate<HtmlElement> test) => page => Array.ConvertAll(page.Elements, e => test(e));

    static Func<HtmlPage, bool[]> ByName(string name) => Each(e => e.Name.Equals(name, StringComparison.OrdinalIgnoreCase));

    static Func<HtmlPage, bool[]> Both(Func<HtmlPage, bool[]> one, Func<HtmlPage, bool[]> other) => page =>
    {
        var (some, others) = (one(page), other(page));
        for (var i = 0; i < some.Length; i++)
            some[i] &= others[i];
        return some;
    };

    /// <summary>Elements by their number among those beside them: each step-th from a start on.</summary>
    static Func<HtmlPage, bool[]> ByNumber(int step, int start, HtmlSelector? among, bool byName, bool fromLast) => page =>
        Array.ConvertAll(page.Numbers(among?.Of(page), byName, fromLast), number =>
            number > 0 && (step == 0 ? number == start : ((long)number - start) % step == 0 && ((long)number - start) / step >= 0));

    static string? Value(HtmlElement element, string name)
    {
        foreach (var (known, value) in element.Attributes)
        {
            if (known.Equals(name, StringComparison.OrdinalIgnoreCase) || element.Space != HtmlSpace.Html && LocalName(known).Equals(name, StringComparison.OrdinalIgnoreCase))
                return value;
        }
        return null;
    }

    /// <summary>The name of an attribute without the space it is of, which those of drawings may have.</summary>
    internal static string LocalName(string name) => name.StartsWith("xlink:", StringComparison.OrdinalIgnoreCase) ? name[6..] : name.StartsWith("xml:", StringComparison.OrdinalIgnoreCase) ? name[4..] : name;

    static bool HasWord(string? text, string word, StringComparison compare = StringComparison.Ordinal)
    {
        if (text == null || word.Length == 0)
            return false;
        for (var from = 0; from < text.Length;)
        {
            while (from < text.Length && HtmlTokens.IsWhite(text[from]))
                from++;
            var end = from;
            while (end < text.Length && !HtmlTokens.IsWhite(text[end]))
                end++;
            if (text.AsSpan(from, end - from).Equals(word, compare))
                return true;
            from = end;
        }
        return false;
    }

    /// <summary>An element is of the language it or one around it says; the page of that of the program, where nobody does (measured with a German Excel).</summary>
    static bool[] InLanguage(HtmlPage page, string wanted)
    {
        var languages = new string[page.Elements.Length];
        for (var i = 0; i < languages.Length; i++)
            languages[i] = page.Elements[i].Attribute("lang") ?? (page.Parents[i] is var parent && parent >= 0 ? languages[parent] : page.Language);
        return Array.ConvertAll(languages, l => l.StartsWith(wanted, StringComparison.OrdinalIgnoreCase) && (l.Length == wanted.Length || l[wanted.Length] == '-'));
    }

    static bool IsField(HtmlElement e) => e.Name is "input" or "select" or "textarea";
    static bool IsControl(HtmlElement e) => IsField(e) || e.Name is "button" or "option" or "optgroup" or "fieldset";
    static bool IsBox(HtmlElement e) => e.Name == "input" && e.Attribute("type")?.ToLowerInvariant() is "checkbox" or "radio";
    static bool IsWritten(HtmlElement e) => e.Name is "input" or "textarea" && e.Attribute("disabled") == null && e.Attribute("readonly") == null;
    static bool IsFilled(HtmlElement e) => e.Attribute("disabled") == null && (e.Attribute("required") == null || !string.IsNullOrEmpty(e.Name == "textarea" ? e.Text : e.Attribute("value")));
}
