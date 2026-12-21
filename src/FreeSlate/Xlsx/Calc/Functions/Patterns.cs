using System.Text;

namespace FreeSlate.Xlsx.Calc;

// Regular expressions: REGEXTEST, REGEXEXTRACT and REGEXREPLACE. Excel matches with PCRE2; the patterns are read by
// PcreParser (PatternSyntax.cs) and matched by PcreMachine (PatternEngine.cs). Measured from Excel 16 in German
// (tests/corpus/xlsx/questions/text/10-regextest.txt to 14-regex-more.txt, 20 and 21).
static partial class Functions
{
    static void RegisterPatterns()
    {
        // REGEXTEST(text, pattern, [case_sensitivity]): whether the pattern matches anywhere in the text.
        Set("REGEXTEST", static (ref Args a) =>
        {
            var text = a.Text(0);
            var pattern = a.Text(1);
            var caseless = a.Int(2, 0);
            if (a.Failed)
                return a.Failure;
            if (caseless is not (0 or 1))
                return Value.BadValue;
            var program = PatternProgram(ref a, pattern, caseless == 1, out var refused);
            if (program == null)
                return refused;
            if (!IsWellFormed(text))
                return Value.BadValue;
            try
            {
                return new PcreMachine(program, text).Search(0, false, false) != null;
            }
            catch (PcreRunaway)
            {
                return Value.BadValue;
            }
        });
        // REGEXEXTRACT(text, pattern, [return_mode], [case_sensitivity]): the first match (mode 0, #N/A without one);
        // all matches in a row (mode 1; one alone as a value); the groups of the first match in a row (mode 2; a group
        // that took no part #N/A, a pattern without groups #VALUE!). Other modes are #VALUE!, even where nothing matches.
        Set("REGEXEXTRACT", static (ref Args a) =>
        {
            var text = a.Text(0);
            var pattern = a.Text(1);
            var mode = a.Int(2, 0);
            var caseless = a.Int(3, 0);
            if (a.Failed)
                return a.Failure;
            if (mode is < 0 or > 2 || caseless is not (0 or 1))
                return Value.BadValue;
            var program = PatternProgram(ref a, pattern, caseless == 1, out var refused);
            if (program == null)
                return refused;
            if (!IsWellFormed(text))
                return Value.BadValue;
            try
            {
                var machine = new PcreMachine(program, text);
                if (mode == 1)
                {
                    var all = new List<Value>();
                    foreach (var match in PatternMatches(machine, text, program, int.MaxValue))
                        all.Add(text[match.Start..match.End]);
                    if (all.Count == 0)
                        return Value.NA;
                    return all.Count == 1 ? all[0] : ArrayValue.Row(all.ToArray());
                }
                var first = machine.Search(0, false, false);
                if (first == null)
                    return Value.NA;
                if (mode == 0)
                    return text[first.Start..first.End];
                if (program.Groups == 0)
                    return Value.BadValue;
                var groups = new Value[program.Groups];
                for (var g = 1; g <= program.Groups; g++)
                    groups[g - 1] = first.IsSet(g) ? first.Group(text, g) : Value.NA;
                return groups.Length == 1 ? groups[0] : ArrayValue.Row(groups);
            }
            catch (PcreRunaway)
            {
                return Value.BadValue;
            }
        });
        // REGEXREPLACE(text, pattern, replacement, [occurrence], [case_sensitivity]): the text with every match (0),
        // the n-th (n > 0) or the n-th from the end (n < 0) replaced; an occurrence beyond the matches leaves the text
        // as it is. The replacement is read as PCRE2's extended substitution reads it ($1, ${name}, ${1:-default},
        // ${1:+set:unset}, $&, $`, $', $_, $*MARK, \U, \L, \u, \l, \E, \Q...\E and the escapes of characters), only
        // where it is used: a replacement that is no good is #VALUE! once a match is replaced, not before (measured:
        // REGEXREPLACE("abc","x","$") is "abc"). The result may be longer than a cell's text.
        Set("REGEXREPLACE", static (ref Args a) =>
        {
            var text = a.Text(0);
            var pattern = a.Text(1);
            var replacement = a.Text(2);
            var occurrence = a.Int(3, 0);
            var caseless = a.Int(4, 0);
            if (a.Failed)
                return a.Failure;
            if (caseless is not (0 or 1))
                return Value.BadValue;
            var program = PatternProgram(ref a, pattern, caseless == 1, out var refused);
            if (program == null)
                return refused;
            if (!IsWellFormed(text))
                return Value.BadValue;
            try
            {
                var machine = new PcreMachine(program, text);
                var chosen = new List<PcreMatch>();
                if (occurrence > 0)
                {
                    var count = 0;
                    foreach (var match in PatternMatches(machine, text, program, occurrence))
                        if (++count == occurrence)
                            chosen.Add(match);
                }
                else
                {
                    foreach (var match in PatternMatches(machine, text, program, int.MaxValue))
                        chosen.Add(match);
                    if (occurrence < 0)
                    {
                        var index = chosen.Count + (long)occurrence;
                        chosen = index >= 0 ? [chosen[(int)index]] : [];
                    }
                }
                var result = new StringBuilder(text.Length);
                var done = 0;
                foreach (var match in chosen)
                {
                    result.Append(text, done, match.Start - done);
                    if (!PatternInsert(replacement, text, match, program, result))
                        return Value.BadValue;
                    done = match.End;
                }
                result.Append(text, done, text.Length - done);
                return result.ToString();
            }
            catch (PcreRunaway)
            {
                return Value.BadValue;
            }
        });
    }

    /// <summary>The longest pattern Excel takes (measured: 32,765 characters are taken, 32,766 are #VALUE!).</summary>
    const int LongestPattern = 32765;

    static readonly Dictionary<(string, bool), object> PatternCache = [];

    /// <summary>
    /// A pattern compiled, from a cache of those used lately; null where Excel refuses it (the result is then
    /// #VALUE!) or where it needs what the engine lacks (the formula then counts as not calculated).
    /// </summary>
    static PcreProgram? PatternProgram(ref Args a, string pattern, bool caseless, out Value refused)
    {
        refused = Value.BadValue;
        if (pattern.Length > LongestPattern)
            return null;
        object compiled;
        lock (PatternCache)
            PatternCache.TryGetValue((pattern, caseless), out compiled!);
        if (compiled == null)
        {
            try
            {
                compiled = PcreCompiler.Compile(PcreParser.Parse(pattern, caseless));
            }
            catch (PcreRefused)
            {
                compiled = Value.BadValue;
            }
            catch (PcreUnsupported missing)
            {
                compiled = missing.Message;
            }
            lock (PatternCache)
            {
                if (PatternCache.Count >= 256)
                    PatternCache.Clear();
                PatternCache[(pattern, caseless)] = compiled;
            }
        }
        if (compiled is PcreProgram program)
            return program;
        if (compiled is string what)
            refused = a.E.NotAvailable(what);
        return null;
    }

    /// <summary>Whether a text has no half of a surrogate pair alone (PCRE2 refuses such a text in UTF mode).</summary>
    static bool IsWellFormed(string text)
    {
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (!char.IsSurrogate(c))
                continue;
            if (!char.IsHighSurrogate(c) || i + 1 >= text.Length || !char.IsLowSurrogate(text[i + 1]))
                return false;
            i++;
        }
        return true;
    }

    /// <summary>
    /// The matches one after another the way Excel looks for them: each from where the last ended; after an empty
    /// match first once more at that place, anchored and not empty, then from one code unit on, one more past the
    /// LF where the two code units before that place are CR LF and CR LF ends a line (measured: "" matches
    /// "a"&amp;CHAR(13)&amp;CHAR(10)&amp;"b" at 0, 1, 2 and 4). A place inside a surrogate pair is #VALUE!, as PCRE2
    /// refuses to start there.
    /// </summary>
    static IEnumerable<PcreMatch> PatternMatches(PcreMachine machine, string text, PcreProgram program, int most)
    {
        var at = 0;
        var count = 0;
        var crLf = program.Pattern.Newline is PcreNewline.AnyCrLf or PcreNewline.Any or PcreNewline.CrLf;
        while (true)
        {
            var match = machine.Search(at, false, false);
            if (match == null)
                yield break;
            yield return match;
            if (++count >= most)
                yield break;
            at = match.End;
            while (match.Start == match.End)
            {
                var again = machine.Search(at, true, true);
                if (again != null)
                {
                    yield return again;
                    if (++count >= most)
                        yield break;
                    at = again.End;
                    match = again;
                    continue;
                }
                var next = at + 1;
                if (crLf && next < text.Length && next >= 2 && text[next - 2] == '\r' && text[next - 1] == '\n')
                    next++;
                if (next > text.Length)
                    yield break;
                if (next < text.Length && char.IsLowSurrogate(text[next]) && char.IsHighSurrogate(text[next - 1]))
                    throw new PcreRunaway("a start inside a surrogate pair");
                at = next;
                break;
            }
        }
    }

    /// <summary>Appends the replacement for one match; false where the replacement is no good.</summary>
    static bool PatternInsert(string replacement, string text, PcreMatch match, PcreProgram program, StringBuilder result)
    {
        var writer = new PatternWriter(result);
        var i = 0;
        return PatternExpand(replacement, ref i, text, match, program, ref writer, '\0') && i == replacement.Length;
    }

    /// <summary>Where a replacement's text goes, with the case \U, \L, \u and \l force on it.</summary>
    struct PatternWriter(StringBuilder result)
    {
        public readonly StringBuilder Result = result;
        public char Single, All;

        public void Append(string text)
        {
            foreach (var c in text)
                Append(c);
        }

        public void Append(char c)
        {
            if (Single != '\0' && !char.IsLowSurrogate(c))
            {
                Result.Append(Single == 'u' ? Casing.Upper(c) : Casing.Lower(c));
                Single = '\0';
                return;
            }
            Result.Append(All switch { 'U' => Casing.Upper(c), 'L' => Casing.Lower(c), _ => c });
        }

        public void Append(int point)
        {
            if (point < 0x10000)
                Append((char)point);
            else
                Append(char.ConvertFromUtf32(point));
        }
    }

    /// <summary>
    /// Expands a replacement from a place up to a closing character at its own level (none at the top), for the
    /// nested parts of ${n:-default} and ${n:+set:unset}.
    /// </summary>
    static bool PatternExpand(string r, ref int i, string text, PcreMatch match, PcreProgram program, ref PatternWriter writer, char until)
    {
        while (i < r.Length)
        {
            var c = r[i];
            if (until != '\0' && (c == until || until == ':' && c == '}'))
                return true;
            if (c == '$')
            {
                if (!PatternDollar(r, ref i, text, match, program, ref writer))
                    return false;
                continue;
            }
            if (c == '\\')
            {
                if (!PatternEscape(r, ref i, text, match, program, ref writer))
                    return false;
                continue;
            }
            writer.Append(c);
            i++;
        }
        return until == '\0';
    }

    static bool PatternDollar(string r, ref int i, string text, PcreMatch match, PcreProgram program, ref PatternWriter writer)
    {
        i++;
        if (i >= r.Length)
            return false;
        var c = r[i];
        switch (c)
        {
            case '$':
                writer.Append('$');
                i++;
                return true;
            case '&':
                writer.Append(text[match.Start..match.End]);
                i++;
                return true;
            case '`':
                writer.Append(text[..match.Start]);
                i++;
                return true;
            case '\'':
                writer.Append(text[match.End..]);
                i++;
                return true;
            case '_':
                if (i + 1 < r.Length && PatternNameChar(r[i + 1]))
                    break;
                writer.Append(text);
                i++;
                return true;
            case '*':
                if (string.CompareOrdinal(r, i, "*MARK", 0, 5) != 0)
                    return false;
                writer.Append(match.Mark ?? "");
                i += 5;
                return true;
            case '{':
                return PatternBraced(r, ref i, text, match, program, ref writer);
        }
        if (char.IsAsciiDigit(c))
        {
            var number = 0L;
            while (i < r.Length && char.IsAsciiDigit(r[i]))
                number = Math.Min(number * 10 + (r[i++] - '0'), int.MaxValue);
            return PatternGroup((int)number, text, match, program, ref writer);
        }
        if (PatternNameChar(c))
        {
            var start = i;
            while (i < r.Length && PatternNameChar(r[i]))
                i++;
            return PatternNamed(r[start..i], text, match, program, ref writer);
        }
        return false;
    }

    static bool PatternNameChar(char c) => c == '_' || char.IsLetterOrDigit(c);

    /// <summary>${n}, ${name}, ${*MARK}, ${n:-default} and ${n:+set:unset}; at the brace.</summary>
    static bool PatternBraced(string r, ref int i, string text, PcreMatch match, PcreProgram program, ref PatternWriter writer)
    {
        i++;
        var start = i;
        int number;
        if (i < r.Length && r[i] == '*')
        {
            if (string.CompareOrdinal(r, i, "*MARK}", 0, 6) != 0)
                return false;
            writer.Append(match.Mark ?? "");
            i += 6;
            return true;
        }
        if (i < r.Length && char.IsAsciiDigit(r[i]))
        {
            var value = 0L;
            while (i < r.Length && char.IsAsciiDigit(r[i]))
                value = Math.Min(value * 10 + (r[i++] - '0'), int.MaxValue);
            number = (int)value;
            if (number > program.Groups)
                return false;
        }
        else
        {
            while (i < r.Length && PatternNameChar(r[i]))
                i++;
            if (i == start)
                return false;
            var numbers = program.Pattern.GroupsNamed(r[start..i]);
            if (numbers.Length == 0)
                return false;
            number = numbers[0];
            foreach (var n in numbers)
                if (match.IsSet(n))
                {
                    number = n;
                    break;
                }
        }
        if (i >= r.Length)
            return false;
        if (r[i] == '}')
        {
            i++;
            return PatternGroup(number, text, match, program, ref writer);
        }
        if (r[i] != ':' || i + 1 >= r.Length || r[i + 1] is not ('-' or '+'))
            return false;
        var set = number == 0 || match.IsSet(number);
        var kind = r[i + 1];
        i += 2;
        if (kind == '-')
        {
            // ${n:-default}: the group where it took part, else the default.
            if (set)
            {
                if (!PatternGroup(number, text, match, program, ref writer))
                    return false;
                var discard = new PatternWriter(new StringBuilder());
                if (!PatternExpand(r, ref i, text, match, program, ref discard, '}'))
                    return false;
            }
            else if (!PatternExpand(r, ref i, text, match, program, ref writer, '}'))
                return false;
            if (i >= r.Length || r[i] != '}')
                return false;
            i++;
            return true;
        }
        // ${n:+set:unset}.
        var skip = new PatternWriter(new StringBuilder());
        if (set)
        {
            if (!PatternExpand(r, ref i, text, match, program, ref writer, ':'))
                return false;
        }
        else if (!PatternExpand(r, ref i, text, match, program, ref skip, ':'))
            return false;
        if (i < r.Length && r[i] == ':')
        {
            i++;
            if (set)
            {
                if (!PatternExpand(r, ref i, text, match, program, ref skip, '}'))
                    return false;
            }
            else if (!PatternExpand(r, ref i, text, match, program, ref writer, '}'))
                return false;
        }
        if (i >= r.Length || r[i] != '}')
            return false;
        i++;
        return true;
    }

    static bool PatternGroup(int number, string text, PcreMatch match, PcreProgram program, ref PatternWriter writer)
    {
        if (number > program.Groups)
            return false;
        if (number == 0)
            writer.Append(text[match.Start..match.End]);
        else if (match.IsSet(number))
            writer.Append(match.Group(text, number));
        return true;
    }

    static bool PatternNamed(string name, string text, PcreMatch match, PcreProgram program, ref PatternWriter writer)
    {
        var numbers = program.Pattern.GroupsNamed(name);
        if (numbers.Length == 0)
            return false;
        foreach (var n in numbers)
            if (match.IsSet(n))
                return PatternGroup(n, text, match, program, ref writer);
        return true;
    }

    /// <summary>A backslash in a replacement: a case to force, a quoted part, a character, a group (\1).</summary>
    static bool PatternEscape(string r, ref int i, string text, PcreMatch match, PcreProgram program, ref PatternWriter writer)
    {
        i++;
        if (i >= r.Length)
            return false;
        var c = r[i++];
        switch (c)
        {
            case 'u':
            case 'l':
                writer.Single = c;
                return true;
            case 'U':
            case 'L':
                writer.All = c;
                return true;
            case 'E':
                writer.All = '\0';
                return true;
            case 'Q':
            {
                var end = r.IndexOf("\\E", i, StringComparison.Ordinal);
                var quoted = end < 0 ? r[i..] : r[i..end];
                writer.Append(quoted);
                i = end < 0 ? r.Length : end + 2;
                return true;
            }
            case 'a':
                writer.Append('\a');
                return true;
            case 'e':
                writer.Append('\u001B');
                return true;
            case 'f':
                writer.Append('\f');
                return true;
            case 'n':
                writer.Append('\n');
                return true;
            case 'r':
                writer.Append('\r');
                return true;
            case 't':
                writer.Append('\t');
                return true;
            case 'v':
                writer.Append('\v');
                return true;
            case 'c':
            {
                if (i >= r.Length || r[i] is < ' ' or > '~')
                    return false;
                writer.Append((char)(char.ToUpperInvariant(r[i++]) ^ 0x40));
                return true;
            }
            case 'x':
            {
                if (i < r.Length && r[i] == '{')
                    return PatternBracedNumber(r, ref i, 16, ref writer);
                var (value, digits) = (0, 0);
                while (digits < 2 && i < r.Length && char.IsAsciiHexDigit(r[i]))
                {
                    var h = r[i++];
                    value = value * 16 + (h <= '9' ? h - '0' : (h | 0x20) - 'a' + 10);
                    digits++;
                }
                if (digits == 0)
                    return false;
                writer.Append((char)value);
                return true;
            }
            case 'o':
                return i < r.Length && r[i] == '{' && PatternBracedNumber(r, ref i, 8, ref writer);
            case 'N':
            {
                if (i + 2 >= r.Length || r[i] != '{' || r[i + 1] != 'U' || r[i + 2] != '+')
                    return false;
                i += 2;
                return PatternBracedNumber(r, ref i, 16, ref writer);
            }
        }
        if (c is >= '1' and <= '9')
        {
            // Three octal digits are a character; one or two digits a group.
            if (c <= '7' && i + 1 < r.Length && r[i] is >= '0' and <= '7' && r[i + 1] is >= '0' and <= '7')
            {
                var value = (c - '0') * 64 + (r[i] - '0') * 8 + (r[i + 1] - '0');
                i += 2;
                if (value > 0xFF)
                    return false;
                writer.Append((char)value);
                return true;
            }
            var number = c - '0';
            if (i < r.Length && char.IsAsciiDigit(r[i]))
                number = number * 10 + (r[i++] - '0');
            return PatternGroup(number, text, match, program, ref writer);
        }
        if (char.IsAsciiLetterOrDigit(c))
            return false;
        if (char.IsHighSurrogate(c) && i < r.Length && char.IsLowSurrogate(r[i]))
        {
            writer.Append(c);
            writer.Append(r[i++]);
            return true;
        }
        writer.Append(c);
        return true;
    }

    /// <summary>{digits}: a code point in hex (\x, \N{U+}) or octal (\o); at the brace.</summary>
    static bool PatternBracedNumber(string r, ref int i, int radix, ref PatternWriter writer)
    {
        var end = r.IndexOf('}', i);
        if (end < 0 || end == i + 1)
            return false;
        long value = 0;
        for (var k = i + 1; k < end; k++)
        {
            var digit = r[k] switch
            {
                >= '0' and <= '9' => r[k] - '0',
                >= 'a' and <= 'f' => r[k] - 'a' + 10,
                >= 'A' and <= 'F' => r[k] - 'A' + 10,
                _ => 99,
            };
            if (digit >= radix)
                return false;
            value = Math.Min(value * radix + digit, 0x7FFFFFFF);
        }
        if (value > 0x10FFFF || value is >= 0xD800 and <= 0xDFFF)
            return false;
        i = end + 1;
        writer.Append((int)value);
        return true;
    }
}
