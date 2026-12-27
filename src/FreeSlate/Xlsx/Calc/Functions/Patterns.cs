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
                return Behind(CellError.Value, 0);
            var program = PatternProgram(ref a, pattern, caseless == 1, out var refused);
            if (program == null)
                return refused;
            if (!IsWellFormed(text))
                return Torn;
            try
            {
                return new PcreMachine(program, text).Search(0, false, false) != null;
            }
            catch (PcreRunaway)
            {
                return Runaway;
            }
        });
        // REGEXEXTRACT(text, pattern, [return_mode], [case_sensitivity]): the first match (mode 0, #N/A without one);
        // all matches in a row (mode 1; one alone as a value); the groups of the first match in a row (mode 2; a group
        // that took no part #N/A, a pattern without groups #VALUE!). Other modes are #VALUE!, even where nothing matches,
        // and so are groups asked of a pattern without any (measured: REGEXEXTRACT("abc","x",2)).
        Set("REGEXEXTRACT", static (ref Args a) =>
        {
            var text = a.Text(0);
            var pattern = a.Text(1);
            var mode = a.Int(2, 0);
            var caseless = a.Int(3, 0);
            if (a.Failed)
                return a.Failure;
            if (mode is < 0 or > 2 || caseless is not (0 or 1))
                return Behind(CellError.Value, 0);
            var program = PatternProgram(ref a, pattern, caseless == 1, out var refused);
            if (program == null)
                return refused;
            if (mode == 2 && program.Groups == 0)
                return Behind(CellError.Value, 133);
            if (!IsWellFormed(text))
                return Torn;
            try
            {
                var machine = new PcreMachine(program, text);
                if (mode == 1)
                {
                    var all = new List<Value>();
                    foreach (var match in PatternMatches(machine, text, program, int.MaxValue))
                        all.Add(text[match.Start..match.End]);
                    if (all.Count == 0)
                        return Unmatched;
                    return all.Count == 1 ? all[0] : ArrayValue.Row(all.ToArray());
                }
                var first = machine.Search(0, false, false);
                if (first == null)
                    return Unmatched;
                if (mode == 0)
                    return text[first.Start..first.End];
                var groups = new Value[program.Groups];
                for (var g = 1; g <= program.Groups; g++)
                    groups[g - 1] = first.IsSet(g) ? first.Group(text, g) : NoPart;
                return groups.Length == 1 ? groups[0] : ArrayValue.Row(groups);
            }
            catch (PcreRunaway)
            {
                return Runaway;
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
                return Behind(CellError.Value, 0);
            var program = PatternProgram(ref a, pattern, caseless == 1, out var refused);
            if (program == null)
                return refused;
            if (!IsWellFormed(text))
                return Torn;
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
                if (chosen.Count > 0 && !IsWellFormed(replacement))
                    return Torn;
                foreach (var match in chosen)
                {
                    result.Append(text, done, match.Start - done);
                    if (PatternInsert(replacement, text, match, program, result) is > 0 and var fault)
                        return Behind(CellError.Value, fault);
                    done = match.End;
                }
                result.Append(text, done, text.Length - done);
                return result.ToString();
            }
            catch (PcreRunaway)
            {
                return Runaway;
            }
        });
    }

    /// <summary>
    /// #N/A as REGEXEXTRACT gives it where nothing matches and for a group that took no part, and #VALUE! where a match takes
    /// too long and for a text, a pattern or a replacement with half of a surrogate pair, each with Excel's number for the
    /// reason (measured).
    /// </summary>
    static readonly Value Unmatched = Behind(CellError.NotAvailable, 7), NoPart = Behind(CellError.NotAvailable, 9),
        Runaway = Behind(CellError.Value, 125), Torn = Behind(CellError.Value, 139);

    /// <summary>The longest pattern Excel takes (measured: 32,765 characters are taken, 32,766 are #VALUE!).</summary>
    const int LongestPattern = 32765;

    static readonly Dictionary<(string, bool), object> PatternCache = [];

    /// <summary>
    /// A pattern compiled, from a cache of those used lately; null where Excel refuses it (the result is then
    /// #VALUE!) or where it needs what the engine lacks (the formula then counts as not calculated).
    /// </summary>
    static PcreProgram? PatternProgram(ref Args a, string pattern, bool caseless, out Value refused)
    {
        refused = default;
        if (pattern.Length > LongestPattern)
        {
            refused = Behind(CellError.Value, 66);
            return null;
        }
        if (!IsWellFormed(pattern))
        {
            refused = Torn;
            return null;
        }
        var compiled = Compiled(pattern, caseless);
        if (compiled is PcreProgram program)
            return program;
        refused = compiled is string what ? a.E.NotAvailable(what) : Behind(CellError.Value, 63);
        return null;
    }

    /// <summary>Whether a pattern is somewhere in a text; null where it cannot be read, or takes more tries than there are.</summary>
    internal static bool? IsMatch(string pattern, string text)
    {
        if (!IsWellFormed(pattern) || !IsWellFormed(text) || Compiled(pattern, false) is not PcreProgram program)
            return null;
        try
        {
            return new PcreMachine(program, text).Search(0, false, false) != null;
        }
        catch (PcreRunaway)
        {
            return null;
        }
    }

    /// <summary>The program of a pattern, from the cache where it was used lately; what is missing where the engine lacks something it needs; an error where it is none.</summary>
    static object Compiled(string pattern, bool caseless)
    {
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
        return compiled;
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

    /// <summary>
    /// Appends the replacement for one match; 0, or Excel's number for what is wrong with the replacement, which stand for
    /// the faults PCRE2 tells apart (measured: 124 for a dollar sign alone, 126 a group the pattern has not, 128 an escape
    /// there is none of, 129 a brace that is not closed, 130 ${1:?…}).
    /// </summary>
    static int PatternInsert(string replacement, string text, PcreMatch match, PcreProgram program, StringBuilder result)
    {
        var writer = new PatternWriter(result);
        return PatternExpand(replacement, 0, replacement.Length, text, match, program, ref writer, 0) ? 0 : writer.Fault > 0 ? writer.Fault : BadReplacement;
    }

    const int BadReplacement = 124, NoSuchGroup = 126, BadEscape = 128, NoClosingBrace = 129, BadSubstitution = 130;

    /// <summary>Where a replacement's text goes, with the case \U, \L, \u and \l force on it; whether \Q is on.</summary>
    struct PatternWriter(StringBuilder? result)
    {
        public readonly StringBuilder? Result = result;

        /// <summary>The case forced on the next character and on those after it: 1 upper, -1 lower, 0 none.</summary>
        public int Force, After;

        public bool Quoted;

        /// <summary>What was wrong with the replacement (see <see cref="PatternInsert"/>).</summary>
        public int Fault;

        /// <summary>Notes what is wrong; always false.</summary>
        public bool Refuse(int fault)
        {
            if (Fault == 0)
                Fault = fault;
            return false;
        }

        public void Append(string text)
        {
            foreach (var c in text)
                Append(c);
        }

        public void Append(char c)
        {
            if (Result == null)
                return;
            Result.Append(Force switch { 1 => Casing.Upper(c), -1 => Casing.Lower(c), _ => c });
            if (!char.IsHighSurrogate(c))
                Force = After;
        }

        /// <summary>
        /// \u and \l force the case of the next character and end \U and \L; \U and \L force it on all that follow,
        /// after a \u or \l still waiting (measured: \Uab\ucd is "ABCd", \u\Lab "Ab", \l\UAB "aB", \u\Ex "x").
        /// </summary>
        public void Case(char escape)
        {
            switch (escape)
            {
                case 'u':
                    (Force, After) = (1, 0);
                    break;
                case 'l':
                    (Force, After) = (-1, 0);
                    break;
                case 'U':
                case 'L':
                    var all = escape == 'U' ? 1 : -1;
                    if (Force == After)
                        Force = all;
                    After = all;
                    break;
                default:
                    Force = After = 0;
                    break;
            }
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
    /// Expands a replacement from a place to an end: the whole of it, or the part of ${n:-default} or
    /// ${n:+set:unset} that applies, ten deep at most as in PCRE2. \Q and the case forcing go on past the end of a part
    /// (measured: ${1:-\U}x makes the "x" of a match without group 1 an "X").
    /// </summary>
    static bool PatternExpand(string r, int i, int end, string text, PcreMatch match, PcreProgram program, ref PatternWriter writer,
        int depth)
    {
        while (i < end)
        {
            var c = r[i];
            if (writer.Quoted)
            {
                if (c == '\\' && i + 1 < end && r[i + 1] == 'E')
                {
                    writer.Quoted = false;
                    i += 2;
                    continue;
                }
                writer.Append(c);
                i++;
                continue;
            }
            if (c == '$')
            {
                if (!PatternDollar(r, ref i, end, text, match, program, ref writer, depth))
                    return false;
                continue;
            }
            if (c == '\\')
            {
                if (!PatternEscape(r, ref i, end, text, match, program, ref writer))
                    return writer.Refuse(BadEscape);
                continue;
            }
            writer.Append(c);
            i++;
        }
        return true;
    }

    /// <summary>
    /// A dollar sign: $$, $&amp;, $`, $', $_ (the whole text), $n, $name, ${n}, ${name}, $*MARK, ${*MARK},
    /// ${n:-default} and ${n:+set:unset}. Both parts of the last two are found before one of them is expanded.
    /// </summary>
    static bool PatternDollar(string r, ref int i, int end, string text, PcreMatch match, PcreProgram program, ref PatternWriter writer,
        int depth)
    {
        if (++i >= end)
            return false;
        var next = r[i];
        switch (next)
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
                // Measured: $_x is the text and an "x" even where a group is named _x.
                writer.Append(text);
                i++;
                return true;
        }
        var braced = next == '{';
        if (braced)
        {
            if (++i >= end)
                return false;
            next = r[i];
        }
        var star = next == '*';
        if (star)
        {
            if (++i >= end)
                return false;
            next = r[i];
        }
        var group = -1;
        string? name = null;
        if (!star && char.IsAsciiDigit(next))
        {
            long number = 0;
            while (i < end && char.IsAsciiDigit(r[i]))
            {
                number = number * 10 + (r[i++] - '0');
                if (number > program.Groups)
                    return writer.Refuse(NoSuchGroup);
            }
            group = (int)number;
        }
        else
        {
            var start = i;
            while (i < end && PatternNameChar(r[i]))
                i++;
            if (i == start)
                return false;
            name = r[start..i];
        }
        var special = '\0';
        int first = 0, firstEnd = 0, second = 0, secondEnd = 0;
        if (braced)
        {
            if (!star && i < end - 2 && r[i] == ':')
            {
                special = r[++i];
                if (special is not ('-' or '+'))
                    return writer.Refuse(BadSubstitution);
                first = ++i;
                if (!PatternPartEnd(r, ref i, end, special == '-'))
                    return writer.Refuse(i < end ? BadEscape : NoClosingBrace);
                firstEnd = i;
                if (special == '+' && r[i] == ':')
                {
                    second = ++i;
                    if (!PatternPartEnd(r, ref i, end, true))
                        return writer.Refuse(i < end ? BadEscape : NoClosingBrace);
                    secondEnd = i;
                }
            }
            else if (i >= end || r[i] != '}')
                return writer.Refuse(NoClosingBrace);
            i++;
        }
        if (star)
        {
            // $*MARK and ${*MARK}: the name of the last (*MARK) passed; "MARK" exactly ($*MARKx is no good).
            if (name != "MARK")
                return false;
            writer.Append(match.Mark ?? "");
            return true;
        }
        if (name != null)
        {
            // Of groups that share a name, the first that took part.
            var numbers = program.Pattern.GroupsNamed(name);
            if (numbers.Length == 0)
                return writer.Refuse(NoSuchGroup);
            group = numbers[0];
            foreach (var n in numbers)
                if (match.IsSet(n))
                {
                    group = n;
                    break;
                }
        }
        var isSet = group == 0 || match.IsSet(group);
        if (special == '\0' || special == '-' && isSet)
        {
            if (group == 0)
                writer.Append(text[match.Start..match.End]);
            else if (isSet)
                writer.Append(match.Group(text, group));
            return true;
        }
        if (depth >= 10)
            return false;
        return isSet || special == '-'
            ? PatternExpand(r, first, firstEnd, text, match, program, ref writer, depth + 1)
            : PatternExpand(r, second, secondEnd, text, match, program, ref writer, depth + 1);
    }

    static bool PatternNameChar(char c) => c == '_' || char.IsLetterOrDigit(c);

    /// <summary>
    /// Moves to the end of a part of ${n:-…} or ${n:+…:…}: a "}" of its own level, or a ":" where a second part
    /// follows. ${ nests, \Q…\E quotes, escapes are checked (\q is no good even in a part that does not apply) but a
    /// "$" is not looked at (measured: ${1:-$} is group 1 where it took part).
    /// </summary>
    static bool PatternPartEnd(string r, ref int i, int end, bool last)
    {
        var level = 0;
        var quoted = false;
        for (; i < end; i++)
        {
            var c = r[i];
            if (quoted)
            {
                if (c == '\\' && i + 1 < end && r[i + 1] == 'E')
                {
                    quoted = false;
                    i++;
                }
            }
            else if (c == '}')
            {
                if (level == 0)
                    return true;
                level--;
            }
            else if (c == ':' && !last && level == 0)
                return true;
            else if (c == '$')
            {
                if (i + 1 < end && r[i + 1] == '{')
                {
                    level++;
                    i++;
                }
            }
            else if (c == '\\')
            {
                if (i + 1 < end && r[i + 1] is 'L' or 'l' or 'U' or 'u')
                {
                    i++;
                    continue;
                }
                var at = i;
                var check = new PatternWriter(null);
                if (!PatternEscape(r, ref at, end, null, null, null, ref check))
                    return false;
                quoted = check.Quoted;
                i = at - 1;
            }
        }
        return false;
    }

    /// <summary>
    /// A backslash: a case to force, a quoted part, a character, a group (\1). Without a match only checked, as in a
    /// part of ${n:-…} that does not apply.
    /// </summary>
    static bool PatternEscape(string r, ref int i, int end, string? text, PcreMatch? match, PcreProgram? program, ref PatternWriter writer)
    {
        if (++i >= end)
            return false;
        var c = r[i++];
        switch (c)
        {
            case 'u':
            case 'l':
            case 'U':
            case 'L':
            case 'E':
                writer.Case(c);
                return true;
            case 'Q':
                writer.Quoted = true;
                return true;
            case 'a':
                writer.Append('\a');
                return true;
            case 'b':
                // Measured: \b is a backspace, as in a class.
                writer.Append('\b');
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
                if (i >= end || r[i] is < ' ' or > '~')
                    return false;
                writer.Append((char)(char.ToUpperInvariant(r[i++]) ^ 0x40));
                return true;
            }
            case 'x':
            {
                if (i < end && r[i] == '{')
                    return PatternBracedNumber(r, ref i, end, 16, ref writer);
                var (value, digits) = (0, 0);
                while (digits < 2 && i < end && char.IsAsciiHexDigit(r[i]))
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
                return i < end && r[i] == '{' && PatternBracedNumber(r, ref i, end, 8, ref writer);
            case 'N':
            {
                if (i + 2 >= end || r[i] != '{' || r[i + 1] != 'U' || r[i + 2] != '+')
                    return false;
                i += 2;
                return PatternBracedNumber(r, ref i, end, 16, ref writer);
            }
            case '0':
            {
                // Measured: \0 takes one or two octal digits more ("\012" a line feed, "\0123" one and a "3"); alone,
                // or before another character, it is no good.
                var (value, digits) = (0, 0);
                while (digits < 2 && i < end && r[i] is >= '0' and <= '7')
                {
                    value = value * 8 + (r[i++] - '0');
                    digits++;
                }
                if (digits == 0)
                    return false;
                writer.Append((char)value);
                return true;
            }
        }
        if (c is >= '1' and <= '9')
        {
            // Three octal digits are a character; one or two digits a group.
            if (c <= '7' && i + 1 < end && r[i] is >= '0' and <= '7' && r[i + 1] is >= '0' and <= '7')
            {
                var value = (c - '0') * 64 + (r[i] - '0') * 8 + (r[i + 1] - '0');
                i += 2;
                if (value > 0xFF)
                    return false;
                writer.Append((char)value);
                return true;
            }
            var number = c - '0';
            if (i < end && char.IsAsciiDigit(r[i]))
                number = number * 10 + (r[i++] - '0');
            if (match == null)
                return true;
            if (number > program!.Groups)
                return false;
            if (match.IsSet(number))
                writer.Append(match.Group(text!, number));
            return true;
        }
        if (char.IsAsciiLetterOrDigit(c))
            return false;
        writer.Append(c);
        return true;
    }

    /// <summary>{digits}: a code point in hex (\x, \N{U+}) or octal (\o); at the brace.</summary>
    static bool PatternBracedNumber(string r, ref int i, int end, int radix, ref PatternWriter writer)
    {
        var close = r.IndexOf('}', i, end - i);
        if (close < 0 || close == i + 1)
            return false;
        long value = 0;
        for (var k = i + 1; k < close; k++)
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
        i = close + 1;
        writer.Append((int)value);
        return true;
    }
}
