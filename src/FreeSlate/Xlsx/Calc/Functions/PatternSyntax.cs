using System.Globalization;

namespace FreeSlate.Xlsx.Calc;

// The regular expressions of REGEXTEST, REGEXEXTRACT and REGEXREPLACE as written: Excel hands them to PCRE2 (10.45)
// with UTF and UCP, newlines as CR, LF or CRLF, \R for any Unicode line break, a circumflex that matches after a
// final newline too, classes nested UTS#18-style, octal escapes the way Python reads them and \C refused. This file
// reads a pattern into a tree; PatternEngine.cs matches it. Measured from Excel 16 in German
// (tests/corpus/xlsx/questions/text/10-regextest.txt to 14-regex-more.txt, 20 and 21).

/// <summary>A pattern Excel refuses: the function's result is #VALUE!.</summary>
sealed class PcreRefused(string reason) : Exception(reason);

/// <summary>A pattern Excel takes that needs what the engine does not have (the data of Unicode scripts, for one).</summary>
sealed class PcreUnsupported(string what) : Exception(what);

/// <summary>What ends a line: ^ and $ with (?m), ".", \N and comments of (?x) go by it.</summary>
enum PcreNewline { AnyCrLf, Cr, Lf, CrLf, Any, Nul }

abstract class PcreNode;

sealed class PcreSequence(List<PcreNode> items) : PcreNode
{
    public readonly List<PcreNode> Items = items;
}

sealed class PcreAlternation(List<PcreNode> branches) : PcreNode
{
    public readonly List<PcreNode> Branches = branches;
}

/// <summary>One code point exactly.</summary>
sealed class PcreLiteral(int c) : PcreNode
{
    public readonly int Char = c;

    /// <summary>Written where (?i) was on (PCRE2 then knows no first code unit for a character of two code units).</summary>
    public bool Caseless { get; init; }
}

/// <summary>One code point of a set.</summary>
sealed class PcreClass(PcreSet set) : PcreNode
{
    public readonly PcreSet Set = set;

    /// <summary>
    /// The characters written, where they are one or two plain characters in brackets or a letter matched in either
    /// case; else null (pcre2_compile matches such a class as a character).
    /// </summary>
    public int[]? Written { get; init; }

    /// <summary>Written where (?i) was on.</summary>
    public bool Caseless { get; init; }
}

/// <summary>"." (or \N): one code point that does not begin a newline, or any with (?s).</summary>
sealed class PcreDot(bool all) : PcreNode
{
    public readonly bool All = all;
}

enum PcreGroupKind { Plain, Capture, Atomic, Ahead, NotAhead, Behind, NotBehind, LooseAhead, LooseBehind }

sealed class PcreGroup(PcreGroupKind kind, PcreNode body, int number) : PcreNode
{
    public readonly PcreGroupKind Kind = kind;
    public PcreNode Body = body;
    public readonly int Number = number;

    public bool IsLook => Kind is not (PcreGroupKind.Plain or PcreGroupKind.Capture or PcreGroupKind.Atomic);

    public bool IsBehind => Kind is PcreGroupKind.Behind or PcreGroupKind.NotBehind or PcreGroupKind.LooseBehind;

    public bool IsNegative => Kind is PcreGroupKind.NotAhead or PcreGroupKind.NotBehind;
}

enum PcreMode { Greedy, Lazy, Possessive }

/// <summary>A repeated item; <see cref="Max"/> is -1 for no limit.</summary>
sealed class PcreRepeat(PcreNode body, int min, int max, PcreMode mode) : PcreNode
{
    public readonly PcreNode Body = body;
    public readonly int Min = min, Max = max;
    public readonly PcreMode Mode = mode;
}

enum PcreAnchorKind { Start, End, EndOrNewline, LineStart, LineEnd, StartOffset, WordBoundary, NotWordBoundary }

sealed class PcreAnchor(PcreAnchorKind kind, bool ascii) : PcreNode
{
    public readonly PcreAnchorKind Kind = kind;

    /// <summary>For \b and \B: words of ASCII letters and digits only ((?aW)).</summary>
    public readonly bool Ascii = ascii;
}

sealed class PcreBackreference(int number, string? name, bool caseless, bool restrict) : PcreNode
{
    public int Number = number;
    public readonly string? Name = name;
    public readonly bool Caseless = caseless, Restrict = restrict;

    /// <summary>The groups it stands for: several where a name is given to several.</summary>
    public int[] Groups = [];
}

/// <summary>A group called as a subroutine, or the whole pattern (group 0) for (?R).</summary>
sealed class PcreCall(int number, string? name) : PcreNode
{
    public int Number = number;
    public readonly string? Name = name;
}

enum PcreConditionKind { Group, Recursion, Define, Fixed, Assertion }

sealed class PcreConditional : PcreNode
{
    public PcreConditionKind Kind;

    /// <summary>The group whose capture decides; for a recursion the group called (-1 any, 0 the whole pattern).</summary>
    public int Number;

    public string? Name;
    public int[] Groups = [];

    /// <summary>For <see cref="PcreConditionKind.Fixed"/>: whether the condition holds (VERSION).</summary>
    public bool Holds;

    public PcreGroup? Assertion;
    public PcreNode Yes = null!;
    public PcreNode? No;
}

/// <summary>\K: the match is reported from here.</summary>
sealed class PcreKeep : PcreNode;

enum PcreVerbKind { Accept, Fail, Commit, Prune, Skip, Then, Mark }

sealed class PcreVerb(PcreVerbKind kind, string? name) : PcreNode
{
    public readonly PcreVerbKind Kind = kind;
    public readonly string? Name = name;
}

/// <summary>\R: one line break, CR LF as one.</summary>
sealed class PcreLineBreak(bool crLfOnly) : PcreNode
{
    public readonly bool CrLfOnly = crLfOnly;
}

/// <summary>\X: one extended grapheme cluster.</summary>
sealed class PcreCluster : PcreNode;

/// <summary>A pattern read: its tree and what the matching needs to know besides.</summary>
sealed class PcrePattern
{
    public required PcreNode Root;
    public int Groups;
    public required List<(string Name, int Number)> Names;
    public PcreNewline Newline;
    public bool NotEmpty, NotEmptyAtStart;

    /// <summary>(*NO_START_OPT) and (*NO_DOTSTAR_ANCHOR): what PCRE2 would skip, it tries.</summary>
    public bool NoStartOptimize, NoDotStarAnchor;

    /// <summary>The pattern names CR or LF itself: a match may then begin between the two of a CR LF.</summary>
    public bool HasCrOrLf;

    /// <summary>(*LIMIT_MATCH=n): the pattern's own lower limit, or 0.</summary>
    public long MatchLimit;

    /// <summary>Whether any MARK, PRUNE or THEN gives a name the replacement's $*MARK can show.</summary>
    public bool HasMarks;

    public int[] GroupsNamed(string name)
    {
        var list = new List<int>();
        foreach (var (n, number) in Names)
            if (n == name && !list.Contains(number))
                list.Add(number);
        list.Sort();
        return [.. list];
    }
}

/// <summary>Reads a pattern the way PCRE2 does with Excel's options.</summary>
sealed class PcreParser
{
    [Flags]
    enum Flags
    {
        None = 0,
        Caseless = 1,
        Multiline = 2,
        DotAll = 4,
        Extended = 8,
        ExtendedMore = 16,
        NoAutoCapture = 32,
        Ungreedy = 64,
        DupNames = 128,
        Restrict = 256,
        AsciiDigit = 512,
        AsciiSpace = 1024,
        AsciiWord = 2048,
        AsciiPosix = 4096,
        AsciiPosixDigit = 8192,
    }

    /// <summary>PCRE2's limit on nested parentheses (measured: 250 are taken, 251 refused).</summary>
    const int DeepestNesting = 250;

    /// <summary>The longest name of a group.</summary>
    const int LongestName = 128;

    /// <summary>The largest count in a quantifier.</summary>
    const int LargestCount = 65535;

    readonly string text;
    int at;
    Flags flags;
    int groups;
    int depth;
    bool quoting;
    bool bsrCrLf;
    PcreNewline newline = PcreNewline.AnyCrLf;
    bool hasCrOrLf;
    bool hasMarks;
    readonly List<(string Name, int Number)> names = [];
    readonly List<PcreBackreference> references = [];
    readonly List<PcreCall> calls = [];
    readonly List<PcreConditional> conditions = [];

    /// <summary>The numbers of the groups open at this point of the pattern, innermost last.</summary>
    readonly List<int> open = [];

    PcreParser(string text) => this.text = text;

    /// <summary>Reads a pattern; caseless as Excel's case_sensitivity 1 asks (as if it began with (?i)).</summary>
    public static PcrePattern Parse(string pattern, bool caseless)
    {
        var parser = new PcreParser(pattern) { flags = caseless ? Flags.Caseless : Flags.None };
        return parser.Read();
    }

    static PcreRefused Refused(string reason) => new(reason);

    PcrePattern Read()
    {
        for (var i = 0; i < text.Length; i++)
        {
            var c = text[i];
            if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
                i++;
            else if (char.IsSurrogate(c))
                throw Refused("a half of a surrogate pair");
        }
        var pattern = new PcrePattern { Root = null!, Names = names };
        StartOptions(pattern);
        var root = Alternation();
        if (at < text.Length)
            throw Refused("unmatched closing parenthesis");
        foreach (var reference in references)
        {
            reference.Groups = reference.Name != null ? Named(reference.Name) : [Existing(reference.Number)];
            reference.Number = reference.Groups[0];
        }
        foreach (var call in calls)
            call.Number = call.Name != null ? Named(call.Name)[0] : call.Number == 0 ? 0 : Existing(call.Number);
        foreach (var condition in conditions)
        {
            if (condition.Kind == PcreConditionKind.Group)
                condition.Groups = condition.Name != null ? Named(condition.Name) : [Existing(condition.Number)];
            else if (condition.Kind == PcreConditionKind.Recursion && condition.Name != null)
                condition.Number = Named(condition.Name)[0];
            else if (condition.Kind == PcreConditionKind.Recursion && condition.Number > 0)
                Existing(condition.Number);
        }
        pattern.Root = root;
        pattern.Groups = groups;
        pattern.Newline = newline;
        pattern.HasCrOrLf = hasCrOrLf;
        pattern.HasMarks = hasMarks;
        return pattern;
    }

    int Existing(int number) => number >= 1 && number <= groups ? number : throw Refused("reference to a group that does not exist");

    int[] Named(string name)
    {
        var list = new List<int>();
        foreach (var (n, number) in names)
            if (n == name && !list.Contains(number))
                list.Add(number);
        if (list.Count == 0)
            throw Refused("reference to a name that is not given");
        list.Sort();
        return [.. list];
    }

    /// <summary>The settings a pattern may begin with: (*UTF), (*CRLF), (*NOTEMPTY), (*LIMIT_MATCH=n) and the like.</summary>
    void StartOptions(PcrePattern pattern)
    {
        while (at + 2 < text.Length && text[at] == '(' && text[at + 1] == '*')
        {
            var close = text.IndexOf(')', at + 2);
            if (close < 0)
                return;
            var word = text[(at + 2)..close];
            var equals = word.IndexOf('=');
            if (equals > 0 && word[..equals] is "LIMIT_MATCH" or "LIMIT_DEPTH" or "LIMIT_HEAP" or "LIMIT_RECURSION")
            {
                var digits = word[(equals + 1)..];
                if (digits.Length == 0 || !digits.All(char.IsAsciiDigit))
                    throw Refused("a limit that is no number");
                if (!ulong.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out var limit) || limit > uint.MaxValue)
                    throw Refused("a limit that is too large");
                if (word.StartsWith("LIMIT_MATCH", StringComparison.Ordinal))
                    pattern.MatchLimit = pattern.MatchLimit == 0 ? (long)limit : Math.Min(pattern.MatchLimit, (long)limit);
                at = close + 1;
                continue;
            }
            switch (word)
            {
                case "UTF":
                case "UCP":
                case "NO_JIT":
                case "NO_AUTO_POSSESS":
                case "UTF16":
                    break;
                case "NO_DOTSTAR_ANCHOR":
                    pattern.NoDotStarAnchor = true;
                    break;
                case "NO_START_OPT":
                    pattern.NoStartOptimize = true;
                    break;
                case "NOTEMPTY":
                    pattern.NotEmpty = true;
                    break;
                case "NOTEMPTY_ATSTART":
                    pattern.NotEmptyAtStart = true;
                    break;
                case "CR":
                    newline = PcreNewline.Cr;
                    break;
                case "LF":
                    newline = PcreNewline.Lf;
                    break;
                case "CRLF":
                    newline = PcreNewline.CrLf;
                    break;
                case "ANY":
                    newline = PcreNewline.Any;
                    break;
                case "ANYCRLF":
                    newline = PcreNewline.AnyCrLf;
                    break;
                case "NUL":
                    newline = PcreNewline.Nul;
                    break;
                case "BSR_ANYCRLF":
                    bsrCrLf = true;
                    break;
                case "BSR_UNICODE":
                    bsrCrLf = false;
                    break;
                default:
                    return;
            }
            at = close + 1;
        }
    }

    bool More => at < text.Length;

    char Peek(int ahead = 0) => at + ahead < text.Length ? text[at + ahead] : '\0';

    bool Has(int ahead) => at + ahead < text.Length;

    /// <summary>The code point at a place, a pair of surrogates as one.</summary>
    int PointAt(int index, out int length)
    {
        var c = text[index];
        if (char.IsHighSurrogate(c) && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1]))
        {
            length = 2;
            return char.ConvertToUtf32(c, text[index + 1]);
        }
        length = 1;
        return c;
    }

    bool Is(Flags flag) => (flags & flag) != 0;

    /// <summary>Skips blanks and comments where (?x) says to.</summary>
    void SkipExtended()
    {
        if (!Is(Flags.Extended) || quoting)
            return;
        while (More)
        {
            var c = text[at];
            if (c is ' ' or '\t' or '\n' or '\v' or '\f' or '\r' or '\u0085' or '\u200E' or '\u200F' or '\u2028' or '\u2029')
            {
                at++;
                continue;
            }
            if (c == '#')
            {
                while (More && !IsNewlineAt(at, out _))
                    at++;
                if (More)
                {
                    IsNewlineAt(at, out var length);
                    at += length;
                }
                continue;
            }
            // \Q\E and a \E alone stand for nothing and do not separate an item from its quantifier.
            if (c == '\\' && Peek(1) == 'E')
            {
                at += 2;
                continue;
            }
            break;
        }
    }

    bool IsNewlineAt(int index, out int length)
    {
        length = 1;
        var c = text[index];
        switch (newline)
        {
            case PcreNewline.Lf:
                return c == '\n';
            case PcreNewline.Cr:
                return c == '\r';
            case PcreNewline.Nul:
                return c == '\0';
            case PcreNewline.CrLf:
                length = 2;
                return c == '\r' && index + 1 < text.Length && text[index + 1] == '\n';
            case PcreNewline.Any:
                if (c is '\v' or '\f' or '\u0085' or '\u2028' or '\u2029')
                    return true;
                goto default;
            default:
                if (c == '\r' && index + 1 < text.Length && text[index + 1] == '\n')
                    length = 2;
                return c is '\r' or '\n';
        }
    }

    // ----------------------------------------------------------------------------------------------------------
    // Alternatives, sequences, items and quantifiers.

    PcreNode Alternation()
    {
        var branches = new List<PcreNode> { Sequence() };
        while (More && text[at] == '|')
        {
            at++;
            branches.Add(Sequence());
        }
        return branches.Count == 1 ? branches[0] : new PcreAlternation(branches);
    }

    PcreNode Sequence()
    {
        var items = new List<PcreNode>();
        while (true)
        {
            SkipExtended();
            if (!More)
                break;
            var c = text[at];
            if (!quoting && c is '|' or ')')
                break;
            var start = at;
            var item = Item(out var repeatable);
            if (item == null)
            {
                if (!quoting && More && IsQuantifierStart() && !repeatable)
                {
                    // A quantifier after (?i), a comment or \E applies to the item before them.
                    if (items.Count > 0 && Quantifiable(items[^1]) && start > 0)
                    {
                        items[^1] = Quantified(items[^1]);
                        continue;
                    }
                    throw Refused("quantifier does not follow a repeatable item");
                }
                continue;
            }
            if (!quoting)
            {
                SkipExtended();
                if (More && IsQuantifierStart())
                {
                    if (!repeatable)
                        throw Refused("quantifier does not follow a repeatable item");
                    item = Quantified(item);
                }
            }
            items.Add(item);
        }
        return items.Count == 1 ? items[0] : new PcreSequence(items);
    }

    static bool Quantifiable(PcreNode node) => node is not (PcreAnchor or PcreKeep or PcreVerb) || IsAccept(node);

    /// <summary>(*ACCEPT), named or not: the one verb that may be repeated.</summary>
    static bool IsAccept(PcreNode node) =>
        node is PcreVerb { Kind: PcreVerbKind.Accept } or PcreSequence { Items: [PcreVerb { Kind: PcreVerbKind.Mark }, PcreVerb { Kind: PcreVerbKind.Accept }] };

    bool IsQuantifierStart()
    {
        var c = text[at];
        return c is '*' or '+' or '?' || c == '{' && Braces(at, out _, out _, out _);
    }

    /// <summary>Reads {n}, {n,}, {n,m} or {,m}, blanks allowed around the numbers; false where the brace is a plain one.</summary>
    bool Braces(int index, out int min, out int max, out int end)
    {
        (min, max, end) = (0, -1, index);
        var i = index + 1;
        static void Blanks(string text, ref int i)
        {
            while (i < text.Length && text[i] is ' ' or '\t')
                i++;
        }
        bool Number(ref int i, out long value)
        {
            value = 0;
            var start = i;
            while (i < text.Length && char.IsAsciiDigit(text[i]))
            {
                value = Math.Min(value * 10 + (text[i] - '0'), 1L << 40);
                i++;
            }
            return i > start;
        }
        Blanks(text, ref i);
        var hasMin = Number(ref i, out var low);
        Blanks(text, ref i);
        long high;
        if (i < text.Length && text[i] == '}')
        {
            if (!hasMin)
                return false;
            high = low;
        }
        else if (i < text.Length && text[i] == ',')
        {
            i++;
            Blanks(text, ref i);
            var hasMax = Number(ref i, out high);
            Blanks(text, ref i);
            if (i >= text.Length || text[i] != '}' || !hasMin && !hasMax)
                return false;
            if (!hasMax)
                high = -1;
        }
        else
            return false;
        if (low > LargestCount || high > LargestCount)
            throw Refused("number too big in {} quantifier");
        if (high >= 0 && high < low)
            throw Refused("numbers out of order in {} quantifier");
        (min, max, end) = ((int)low, (int)high, i + 1);
        return true;
    }

    PcreNode Quantified(PcreNode item)
    {
        int min, max;
        var c = text[at];
        if (c == '{')
        {
            Braces(at, out min, out max, out var end);
            at = end;
        }
        else
        {
            at++;
            (min, max) = c switch { '*' => (0, -1), '+' => (1, -1), _ => (0, 1) };
        }
        var mode = Is(Flags.Ungreedy) ? PcreMode.Lazy : PcreMode.Greedy;
        if (More && text[at] == '?')
        {
            mode = Is(Flags.Ungreedy) ? PcreMode.Greedy : PcreMode.Lazy;
            at++;
        }
        else if (More && text[at] == '+')
        {
            mode = PcreMode.Possessive;
            at++;
        }
        SkipExtended();
        if (More && !quoting && IsQuantifierStart())
            throw Refused("quantifier does not follow a repeatable item");
        // A repeated (*ACCEPT) is put in a group of its own, as PCRE2 does ((*ACCEPT)?? succeeds when backtracked into).
        if (IsAccept(item))
            item = new PcreGroup(PcreGroupKind.Plain, item, 0);
        if (item is PcreGroup { IsLook: true })
        {
            // An assertion repeated is obeyed once at most: {0} never, {0,n} as {0,1}, anything else as itself.
            if (max == 0)
                return new PcreSequence([]);
            return min == 0 ? new PcreRepeat(item, 0, 1, PcreMode.Greedy) : item;
        }
        return new PcreRepeat(item, min, max, mode);
    }

    /// <summary>One item; null for what stands for nothing (a comment, an option, \E). Moves past it.</summary>
    PcreNode? Item(out bool repeatable)
    {
        repeatable = true;
        var c = text[at];
        if (quoting)
        {
            if (c == '\\' && Peek(1) == 'E')
            {
                quoting = false;
                at += 2;
                repeatable = false;
                return null;
            }
            var point = PointAt(at, out var length);
            at += length;
            return Literal(point);
        }
        switch (c)
        {
            case '(':
                return Parenthesis(out repeatable);
            case '[':
                // "[:alpha:]" outside a class is refused (measured), not read as a class of its characters.
                if (Has(1) && text[at + 1] is ':' or '.' or '=' && PosixEnd(at) > 0)
                    throw Refused("POSIX named classes are supported only within a class");
                at++;
                var bracket = Bracket();
                return new PcreClass(bracket) { Written = bracketWritten, Caseless = Is(Flags.Caseless) };
            case '.':
                at++;
                return new PcreDot(Is(Flags.DotAll));
            case '^':
                at++;
                repeatable = false;
                return new PcreAnchor(Is(Flags.Multiline) ? PcreAnchorKind.LineStart : PcreAnchorKind.Start, false);
            case '$':
                at++;
                repeatable = false;
                return new PcreAnchor(Is(Flags.Multiline) ? PcreAnchorKind.LineEnd : PcreAnchorKind.EndOrNewline, false);
            case '\\':
                return Escape(out repeatable);
            case '*':
            case '+':
            case '?':
                throw Refused("quantifier does not follow a repeatable item");
            case '{':
                if (Braces(at, out _, out _, out _))
                    throw Refused("quantifier does not follow a repeatable item");
                at++;
                return Literal('{');
            default:
            {
                var point = PointAt(at, out var length);
                at += length;
                return Literal(point);
            }
        }
    }

    PcreNode Literal(int c)
    {
        if (c is '\r' or '\n')
            hasCrOrLf = true;
        if (Is(Flags.Caseless))
        {
            var set = PcreUnicode.Caseless(c, Is(Flags.Restrict));
            if (!set.IsSingle(out _))
                return new PcreClass(set) { Written = [c], Caseless = true };
            return new PcreLiteral(c) { Caseless = true };
        }
        return new PcreLiteral(c);
    }

    // ----------------------------------------------------------------------------------------------------------
    // Escapes.

    /// <summary>An escape outside a class; at the backslash.</summary>
    PcreNode? Escape(out bool repeatable)
    {
        repeatable = true;
        if (!Has(1))
            throw Refused("\\ at end of pattern");
        var c = text[at + 1];
        switch (c)
        {
            case 'Q':
                at += 2;
                quoting = true;
                repeatable = false;
                return null;
            case 'E':
                at += 2;
                repeatable = false;
                return null;
            case 'A':
                at += 2;
                repeatable = false;
                return new PcreAnchor(PcreAnchorKind.Start, false);
            case 'z':
                at += 2;
                repeatable = false;
                return new PcreAnchor(PcreAnchorKind.End, false);
            case 'Z':
                at += 2;
                repeatable = false;
                return new PcreAnchor(PcreAnchorKind.EndOrNewline, false);
            case 'G':
                at += 2;
                repeatable = false;
                return new PcreAnchor(PcreAnchorKind.StartOffset, false);
            case 'b':
                at += 2;
                repeatable = false;
                return new PcreAnchor(PcreAnchorKind.WordBoundary, Is(Flags.AsciiWord));
            case 'B':
                at += 2;
                repeatable = false;
                return new PcreAnchor(PcreAnchorKind.NotWordBoundary, Is(Flags.AsciiWord));
            case 'K':
                at += 2;
                repeatable = false;
                return new PcreKeep();
            case 'R':
                at += 2;
                return new PcreLineBreak(bsrCrLf);
            case 'X':
                at += 2;
                return new PcreCluster();
            case 'N' when Peek(2) != '{':
                at += 2;
                return new PcreDot(false);
            case 'g':
                return GEscape();
            case 'k':
                return KEscape();
        }
        if (c is >= '1' and <= '9')
        {
            // Python's rule: three octal digits are a character, else one or two digits a back reference.
            if (Has(3) && IsOctal(text[at + 1]) && IsOctal(text[at + 2]) && IsOctal(text[at + 3]))
            {
                var value = (text[at + 1] - '0') * 64 + (text[at + 2] - '0') * 8 + (text[at + 3] - '0');
                if (value > 0xFF)
                    throw Refused("octal value greater than \\377");
                at += 4;
                return Literal(value);
            }
            var number = c - '0';
            at += 2;
            if (More && char.IsAsciiDigit(text[at]))
            {
                number = number * 10 + (text[at] - '0');
                at++;
            }
            return Reference(number, null);
        }
        var set = EscapeSet(out var single);
        if (set != null)
            return new PcreClass(set);
        return Literal(single);
    }

    static bool IsOctal(char c) => c is >= '0' and <= '7';

    /// <summary>
    /// An escape that stands for characters, in a class or outside: a set (\d, \p{L}) or one code point (\n, \x41);
    /// at the backslash, moves past it. Refuses what PCRE2 does not know.
    /// </summary>
    PcreSet? EscapeSet(out int single, bool inClass = false)
    {
        single = -1;
        var c = text[at + 1];
        at += 2;
        switch (c)
        {
            case 'd':
                return Is(Flags.AsciiDigit) ? PcreUnicode.AsciiDigits : PcreUnicode.Digits;
            case 'D':
                return (Is(Flags.AsciiDigit) ? PcreUnicode.AsciiDigits : PcreUnicode.Digits).Complement();
            case 'w':
                return Is(Flags.AsciiWord) ? PcreUnicode.AsciiWord : PcreUnicode.Word;
            case 'W':
                return (Is(Flags.AsciiWord) ? PcreUnicode.AsciiWord : PcreUnicode.Word).Complement();
            case 's':
                return Is(Flags.AsciiSpace) ? PcreUnicode.AsciiSpace : PcreUnicode.Space;
            case 'S':
                return (Is(Flags.AsciiSpace) ? PcreUnicode.AsciiSpace : PcreUnicode.Space).Complement();
            case 'h':
                return PcreUnicode.Horizontal;
            case 'H':
                return PcreUnicode.Horizontal.Complement();
            case 'v':
                return PcreUnicode.Vertical;
            case 'V':
                return PcreUnicode.Vertical.Complement();
            case 'p':
            case 'P':
                return Property(c == 'P');
            case 'a':
                single = 7;
                break;
            case 'e':
                single = 0x1B;
                break;
            case 'f':
                single = 0x0C;
                break;
            case 'n':
                single = '\n';
                break;
            case 'r':
                single = '\r';
                break;
            case 't':
                single = '\t';
                break;
            case 'b' when inClass:
                single = 8;
                break;
            case '0':
            {
                var value = 0;
                for (var k = 0; k < 2 && More && IsOctal(text[at]); k++)
                    value = value * 8 + (text[at++] - '0');
                single = value;
                break;
            }
            case 'o':
            {
                if (!More || text[at] != '{')
                    throw Refused("missing opening brace after \\o");
                var close = text.IndexOf('}', at);
                if (close < 0 || close == at + 1)
                    throw Refused("digits missing in \\o{}");
                long value = 0;
                for (var k = at + 1; k < close; k++)
                {
                    if (!IsOctal(text[k]))
                        throw Refused("non-octal character in \\o{}");
                    value = Math.Min(value * 8 + (text[k] - '0'), 0x7FFFFFFF);
                }
                at = close + 1;
                single = CodePoint(value);
                break;
            }
            case 'x':
            {
                if (More && text[at] == '{')
                {
                    var close = text.IndexOf('}', at);
                    if (close < 0 || close == at + 1)
                        throw Refused("digits missing in \\x{}");
                    long value = 0;
                    for (var k = at + 1; k < close; k++)
                    {
                        if (!char.IsAsciiHexDigit(text[k]))
                            throw Refused("non-hex character in \\x{}");
                        value = Math.Min(value * 16 + HexValue(text[k]), 0x7FFFFFFF);
                    }
                    at = close + 1;
                    single = CodePoint(value);
                    break;
                }
                var digits = 0;
                var number = 0;
                while (digits < 2 && More && char.IsAsciiHexDigit(text[at]))
                {
                    number = number * 16 + HexValue(text[at++]);
                    digits++;
                }
                if (digits == 0)
                    throw Refused("\\x without digits");
                single = number;
                break;
            }
            case 'c':
            {
                if (!More)
                    throw Refused("\\c at end of pattern");
                var control = text[at++];
                if (control > 0x7E || control < 0x20)
                    throw Refused("\\c must be followed by a printable ASCII character");
                single = char.ToUpperInvariant(control) ^ 0x40;
                break;
            }
            case 'N':
            {
                // \N{U+hhhh}: a code point by its number.
                var close = text.IndexOf('}', at);
                if (close < 0 || at + 2 >= close || text[at + 1] != 'U' || text[at + 2] != '+')
                    throw Refused("\\N{name} is not supported");
                long value = 0;
                if (close == at + 3)
                    throw Refused("digits missing in \\N{U+}");
                for (var k = at + 3; k < close; k++)
                {
                    if (!char.IsAsciiHexDigit(text[k]))
                        throw Refused("non-hex character in \\N{U+}");
                    value = Math.Min(value * 16 + HexValue(text[k]), 0x7FFFFFFF);
                }
                at = close + 1;
                single = CodePoint(value);
                break;
            }
            default:
                if (char.IsAsciiLetterOrDigit(c))
                    throw Refused("unrecognized escape sequence");
                if (char.IsHighSurrogate(c) && More && char.IsLowSurrogate(text[at]))
                    single = char.ConvertToUtf32(c, text[at++]);
                else
                    single = c;
                break;
        }
        if (single is '\r' or '\n')
            hasCrOrLf = true;
        return null;
    }

    static int HexValue(char c) => c <= '9' ? c - '0' : (c | 0x20) - 'a' + 10;

    static int CodePoint(long value) =>
        value > 0x10FFFF ? throw Refused("character code point value is too large")
        : value is >= 0xD800 and <= 0xDFFF ? throw Refused("a surrogate is no character")
        : (int)value;

    /// <summary>\p{...} or \P{...}; after the letter.</summary>
    PcreSet Property(bool negated)
    {
        string name;
        if (More && text[at] == '{')
        {
            var close = text.IndexOf('}', at);
            if (close < 0)
                throw Refused("malformed \\p or \\P");
            name = text[(at + 1)..close];
            at = close + 1;
        }
        else if (More)
        {
            var point = PointAt(at, out var length);
            at += length;
            name = char.ConvertFromUtf32(point);
        }
        else
            throw Refused("malformed \\p or \\P");
        if (name.StartsWith('^'))
        {
            negated = !negated;
            name = name[1..];
        }
        // Loose matching: blanks, hyphens and underscores do not count, nor does case.
        var loose = new System.Text.StringBuilder(name.Length);
        foreach (var ch in name)
            if (ch is not (' ' or '-' or '_' or '\t'))
                loose.Append(char.ToLowerInvariant(ch));
        var key = loose.ToString();
        if (key.Length == 0)
            throw Refused("malformed \\p or \\P");
        var set = PcreUnicode.Property(key);
        if (set == null)
        {
            if (KnownElsewhere(key))
                throw new PcreUnsupported("Unicode scripts and properties in regular expressions");
            throw Refused("unknown property name after \\P or \\p");
        }
        // Without case the letters of one case stand for all with a case (measured: (?i)\p{Lu} takes "a").
        if (Is(Flags.Caseless) && key is "lu" or "ll" or "lt")
            set = PcreUnicode.CasedLetters;
        return negated ? set.Complement() : set;
    }

    /// <summary>
    /// Whether PCRE2 knows a property name the engine has no data for: scripts by name or as sc=, scx=, script=,
    /// the binary properties and the bidirectional classes. The general categories by their long names are not
    /// among them (measured: \p{Letter} and \p{Lowercase_Letter} are refused).
    /// </summary>
    static bool KnownElsewhere(string key)
    {
        if (key.Contains(':') || key.Contains('='))
        {
            var cut = key.IndexOfAny([':', '=']);
            var kind = key[..cut];
            return kind is "sc" or "script" or "scx" or "scriptextensions" or "bc" or "bidiclass" or "gc" or "generalcategory";
        }
        if (key is "inherited" or "inscriptionalpahlavi" or "inscriptionalparthian")
            return true;
        if (key.StartsWith("is", StringComparison.Ordinal) || key.StartsWith("in", StringComparison.Ordinal))
            return false;
        if (key is "letter" or "lowercaseletter" or "uppercaseletter" or "titlecaseletter" or "casedletter" or "modifierletter"
            or "otherletter" or "mark" or "number" or "punctuation" or "symbol" or "separator" or "other" or "foo")
            return false;
        return key.Length >= 2 && key.All(char.IsAsciiLetterOrDigit);
    }

    // ----------------------------------------------------------------------------------------------------------
    // Back references and subroutine calls written with \g and \k.

    PcreNode GEscape()
    {
        at += 2;
        if (!More)
            throw Refused("a numbered reference must not be zero");
        var c = text[at];
        if (c is '<' or '\'')
        {
            // \g<n>, \g<+n>, \g<-n>, \g<name>: a subroutine call.
            var close = c == '<' ? '>' : '\'';
            var end = text.IndexOf(close, at + 1);
            if (end < 0)
                throw Refused("\\g is not followed by a braced, angle-bracketed, or quoted name/number");
            var inner = text[(at + 1)..end];
            at = end + 1;
            return CallTo(inner);
        }
        string reference;
        if (c == '{')
        {
            var end = text.IndexOf('}', at);
            if (end < 0)
                throw Refused("\\g is not followed by a braced, angle-bracketed, or quoted name/number");
            reference = text[(at + 1)..end].Trim(' ', '\t');
            at = end + 1;
        }
        else
        {
            var start = at;
            if (c is '-' or '+')
                at++;
            while (More && char.IsAsciiDigit(text[at]))
                at++;
            reference = text[start..at];
            if (reference.Length == 0 || reference is "-" or "+")
                throw Refused("\\g is not followed by a braced, angle-bracketed, or quoted name/number");
        }
        if (reference.Length > 0 && (char.IsAsciiDigit(reference[0]) || reference[0] is '-' or '+'))
        {
            var number = Relative(reference);
            if (number == 0)
                throw Refused("a numbered reference must not be zero");
            return Reference(number, null);
        }
        CheckName(reference);
        return Reference(0, reference);
    }

    PcreNode KEscape()
    {
        at += 2;
        if (!More || text[at] is not ('<' or '\'' or '{'))
            throw Refused("\\k is not followed by a braced, angle-bracketed, or quoted name");
        var close = text[at] switch { '<' => '>', '\'' => '\'', _ => '}' };
        var end = text.IndexOf(close, at + 1);
        if (end < 0)
            throw Refused("\\k is not followed by a braced, angle-bracketed, or quoted name");
        var name = text[(at + 1)..end];
        if (close == '}')
            name = name.Trim(' ', '\t');
        at = end + 1;
        CheckName(name);
        return Reference(0, name);
    }

    /// <summary>A group's number written absolutely or relative to the groups opened so far (-1 the last, +1 the next).</summary>
    int Relative(string written)
    {
        var sign = written[0] is '-' or '+' ? written[0] : '\0';
        var digits = sign == '\0' ? written : written[1..];
        if (digits.Length == 0 || !digits.All(char.IsAsciiDigit))
            throw Refused("a reference is no number");
        if (digits.Length > 5 || !int.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out var number) || number > LargestCount)
            throw Refused("subpattern number is too big");
        if (sign == '-')
        {
            if (number == 0 || number > groups)
                throw Refused("reference to a group that does not exist");
            return groups - number + 1;
        }
        if (sign == '+')
        {
            if (number == 0)
                throw Refused("a relative reference must not be zero");
            return groups + number;
        }
        return number;
    }

    PcreNode Reference(int number, string? name)
    {
        var reference = new PcreBackreference(number, name, Is(Flags.Caseless), Is(Flags.Restrict));
        references.Add(reference);
        return reference;
    }

    PcreNode CallTo(string written)
    {
        if (written.Length > 0 && (char.IsAsciiDigit(written[0]) || written[0] is '-' or '+'))
        {
            var number = Relative(written);
            var call = new PcreCall(number, null);
            calls.Add(call);
            return call;
        }
        CheckName(written);
        var named = new PcreCall(0, written);
        calls.Add(named);
        return named;
    }

    /// <summary>A group's name: letters, digits and underscores, not beginning with a digit.</summary>
    static void CheckName(string name)
    {
        if (name.Length == 0)
            throw Refused("group name expected");
        if (name.Length > LongestName)
            throw Refused("subpattern name is too long");
        for (var i = 0; i < name.Length; i++)
        {
            var c = name[i];
            if (char.IsSurrogate(c))
            {
                if (char.IsHighSurrogate(c) && i + 1 < name.Length && char.IsLetterOrDigit(name, i))
                {
                    if (i == 0 && char.IsDigit(name, i))
                        throw Refused("subpattern name must start with a non-digit");
                    i++;
                    continue;
                }
                throw Refused("syntax error in subpattern name");
            }
            if (i == 0 && char.IsDigit(c))
                throw Refused("subpattern name must start with a non-digit");
            if (!(c == '_' || char.IsLetterOrDigit(c)))
                throw Refused("syntax error in subpattern name");
        }
    }

    /// <summary>Reads a name up to a closing character; at the name's first character.</summary>
    string NameUpTo(char close)
    {
        var start = at;
        while (More && text[at] != close)
        {
            if (char.IsHighSurrogate(text[at]))
                at++;
            at++;
        }
        if (!More)
            throw Refused("syntax error in subpattern name (missing terminator?)");
        var name = text[start..at];
        at++;
        CheckName(name);
        return name;
    }

    // ----------------------------------------------------------------------------------------------------------
    // Parentheses.

    PcreNode? Parenthesis(out bool repeatable)
    {
        repeatable = true;
        if (Peek(1) == '*')
        {
            var verb = Verb(out repeatable);
            if (verb != null)
                return verb;
        }
        if (Peek(1) != '?')
        {
            at++;
            return Is(Flags.NoAutoCapture) ? Group(PcreGroupKind.Plain) : Capture(null);
        }
        var c = Peek(2);
        switch (c)
        {
            case '#':
            {
                var end = text.IndexOf(')', at + 3);
                if (end < 0)
                    throw Refused("missing ) at end of (?# comment");
                at = end + 1;
                repeatable = false;
                return null;
            }
            case ':':
                at += 3;
                return Group(PcreGroupKind.Plain);
            case '|':
                at += 3;
                return BranchReset();
            case '>':
                at += 3;
                return Group(PcreGroupKind.Atomic);
            case '=':
                at += 3;
                return Group(PcreGroupKind.Ahead);
            case '!':
                at += 3;
                return Group(PcreGroupKind.NotAhead);
            case '*':
                at += 3;
                return Group(PcreGroupKind.LooseAhead);
            case '<':
                switch (Peek(3))
                {
                    case '=':
                        at += 4;
                        return Group(PcreGroupKind.Behind);
                    case '!':
                        at += 4;
                        return Group(PcreGroupKind.NotBehind);
                    case '*':
                        at += 4;
                        return Group(PcreGroupKind.LooseBehind);
                }
                at += 3;
                return Capture(NameUpTo('>'));
            case '\'':
                at += 3;
                return Capture(NameUpTo('\''));
            case 'P':
                switch (Peek(3))
                {
                    case '<':
                        at += 4;
                        return Capture(NameUpTo('>'));
                    case '=':
                    {
                        at += 4;
                        var name = NameUpTo(')');
                        return Reference(0, name);
                    }
                    case '>':
                    {
                        at += 4;
                        var name = NameUpTo(')');
                        var call = new PcreCall(0, name);
                        calls.Add(call);
                        return call;
                    }
                }
                throw Refused("unrecognized character after (?P");
            case '&':
            {
                at += 3;
                var name = NameUpTo(')');
                var call = new PcreCall(0, name);
                calls.Add(call);
                return call;
            }
            case 'R':
                if (Peek(3) == ')')
                {
                    at += 4;
                    var call = new PcreCall(0, null);
                    calls.Add(call);
                    return call;
                }
                throw Refused("(?R (recursive pattern call) must be followed by )");
            case '(':
                at += 2;
                return Conditional();
            case 'C':
                throw Refused("callouts are not allowed");
            case '[':
                at += 3;
                return new PcreClass(PerlClass());
        }
        if (char.IsAsciiDigit(c) || c is '+' or '-' && char.IsAsciiDigit(Peek(3)))
        {
            at += 2;
            var start = at;
            if (text[at] is '+' or '-')
                at++;
            while (More && char.IsAsciiDigit(text[at]))
                at++;
            if (!More || text[at] != ')')
                throw Refused("(?R or (?[+-]digits must be followed by )");
            var written = text[start..at];
            at++;
            if (written == "0")
            {
                var whole = new PcreCall(0, null);
                calls.Add(whole);
                return whole;
            }
            return CallTo(written);
        }
        // Options: (?imnrsxJU-imnrsx), (?^...), (?a...), alone or as (?i:...).
        at += 2;
        var settled = Options();
        if (More && text[at] == ')')
        {
            at++;
            flags = settled;
            repeatable = false;
            return null;
        }
        if (More && text[at] == ':')
        {
            at++;
            var outer = flags;
            flags = settled;
            var group = Group(PcreGroupKind.Plain, outer);
            return group;
        }
        throw Refused("unrecognized character after (? or (?-");
    }

    Flags Options()
    {
        var result = flags;
        var unset = false;
        if (More && text[at] == '^')
        {
            result &= ~(Flags.Caseless | Flags.Multiline | Flags.NoAutoCapture | Flags.Restrict | Flags.DotAll
                | Flags.Extended | Flags.ExtendedMore);
            at++;
        }
        var afterCaret = at > 0 && text[at - 1] == '^';
        while (More)
        {
            var c = text[at];
            Flags flag;
            switch (c)
            {
                case 'i':
                    flag = Flags.Caseless;
                    break;
                case 'm':
                    flag = Flags.Multiline;
                    break;
                case 'n':
                    flag = Flags.NoAutoCapture;
                    break;
                case 'r':
                    flag = Flags.Restrict;
                    break;
                case 's':
                    flag = Flags.DotAll;
                    break;
                case 'J':
                    flag = Flags.DupNames;
                    break;
                case 'U':
                    flag = Flags.Ungreedy;
                    break;
                case 'x':
                    if (Peek(1) == 'x')
                    {
                        at++;
                        flag = Flags.Extended | Flags.ExtendedMore;
                    }
                    else
                        flag = unset ? Flags.Extended | Flags.ExtendedMore : Flags.Extended;
                    break;
                case 'a':
                    flag = Peek(1) switch
                    {
                        'D' => Flags.AsciiDigit,
                        'S' => Flags.AsciiSpace,
                        'W' => Flags.AsciiWord,
                        'P' => Flags.AsciiPosix | Flags.AsciiPosixDigit,
                        'T' => Flags.AsciiPosixDigit,
                        _ => Flags.AsciiDigit | Flags.AsciiSpace | Flags.AsciiWord | Flags.AsciiPosix | Flags.AsciiPosixDigit,
                    };
                    if (Peek(1) is 'D' or 'S' or 'W' or 'P' or 'T')
                        at++;
                    break;
                case '-':
                    if (unset || afterCaret)
                        throw Refused("unrecognized character after (? or (?-");
                    unset = true;
                    at++;
                    continue;
                case ')':
                case ':':
                    return result;
                default:
                    throw Refused("unrecognized character after (? or (?-");
            }
            at++;
            result = unset ? result & ~flag : result | flag;
            if (!unset && c == 'x' && (flag & Flags.ExtendedMore) == 0)
                result &= ~Flags.ExtendedMore;
        }
        throw Refused("missing closing parenthesis");
    }

    PcreNode Capture(string? name)
    {
        var number = ++groups;
        if (number > LargestCount)
            throw Refused("too many capturing groups");
        if (name != null)
            AddName(name, number);
        return Group(PcreGroupKind.Capture, number: number);
    }

    void AddName(string name, int number)
    {
        foreach (var (n, other) in names)
        {
            if (n == name && other != number && !Is(Flags.DupNames))
                throw Refused("two named subpatterns have the same name (PCRE2_DUPNAMES not set)");
            if (n != name && other == number)
                throw Refused("different names for subpatterns of the same number are not allowed");
        }
        names.Add((name, number));
    }

    /// <summary>A group's body up to its closing parenthesis; the options set within end with it.</summary>
    PcreGroup Group(PcreGroupKind kind, Flags? outer = null, int number = 0)
    {
        var saved = outer ?? flags;
        if (++depth > DeepestNesting)
            throw Refused("parentheses are too deeply nested");
        if (number > 0)
            open.Add(number);
        var body = Alternation();
        if (number > 0)
            open.RemoveAt(open.Count - 1);
        depth--;
        if (!More || text[at] != ')')
            throw Refused("missing closing parenthesis");
        at++;
        flags = saved;
        return new PcreGroup(kind, body, number);
    }

    /// <summary>(?|...): each alternative numbers its groups from the same number on.</summary>
    PcreNode BranchReset()
    {
        var saved = flags;
        if (++depth > DeepestNesting)
            throw Refused("parentheses are too deeply nested");
        var start = groups;
        var highest = groups;
        var branches = new List<PcreNode>();
        while (true)
        {
            groups = start;
            branches.Add(Sequence());
            highest = Math.Max(highest, groups);
            if (More && text[at] == '|')
            {
                at++;
                continue;
            }
            break;
        }
        groups = highest;
        depth--;
        if (!More || text[at] != ')')
            throw Refused("missing closing parenthesis");
        at++;
        flags = saved;
        return new PcreGroup(PcreGroupKind.Plain, branches.Count == 1 ? branches[0] : new PcreAlternation(branches), 0);
    }

    /// <summary>(*VERB), (*VERB:NAME) and the assertions written with words; at the parenthesis. Null where it is none.</summary>
    PcreNode? Verb(out bool repeatable)
    {
        repeatable = false;
        var start = at + 2;
        var i = start;
        while (i < text.Length && (char.IsAsciiLetter(text[i]) || text[i] == '_'))
            i++;
        var word = text[start..i];
        if (i < text.Length && text[i] == ':' && word.Length > 0 && AlphaAssertion(word) is { } kind)
        {
            repeatable = true;
            at = i + 1;
            if (kind == PcreGroupKind.Capture)
                throw new PcreUnsupported("script runs in regular expressions");
            return Group(kind);
        }
        string? name = null;
        if (i < text.Length && text[i] == ':')
        {
            var end = text.IndexOf(')', i + 1);
            if (end < 0)
                throw Refused("missing ) after (*VERB:NAME");
            name = text[(i + 1)..end];
            if (name.Length > 255)
                throw Refused("name is too long in (*MARK), (*PRUNE), (*SKIP), or (*THEN)");
            i = end;
        }
        if (i >= text.Length || text[i] != ')')
            throw Refused("(*VERB) not recognized or malformed");
        at = i + 1;
        PcreVerbKind verb;
        switch (word)
        {
            case "ACCEPT":
                verb = PcreVerbKind.Accept;
                break;
            case "FAIL":
            case "F":
                verb = PcreVerbKind.Fail;
                break;
            case "COMMIT":
                verb = PcreVerbKind.Commit;
                break;
            case "PRUNE":
                verb = PcreVerbKind.Prune;
                break;
            case "SKIP":
                verb = PcreVerbKind.Skip;
                break;
            case "THEN":
                verb = PcreVerbKind.Then;
                break;
            case "MARK":
            case "":
                if (string.IsNullOrEmpty(name))
                    throw Refused("(*MARK) must have an argument");
                verb = PcreVerbKind.Mark;
                break;
            default:
                throw Refused("(*VERB) not recognized or malformed");
        }
        if (name != null && verb is not PcreVerbKind.Skip)
            hasMarks = true;
        repeatable = verb == PcreVerbKind.Accept;
        // (*ACCEPT:NAME), (*FAIL:NAME) and (*COMMIT:NAME) set the name as (*MARK:NAME) does, then act.
        if (name != null && verb is PcreVerbKind.Accept or PcreVerbKind.Fail or PcreVerbKind.Commit)
            return new PcreSequence([new PcreVerb(PcreVerbKind.Mark, name), new PcreVerb(verb, null)]);
        return new PcreVerb(verb, name);
    }

    /// <summary>The assertion a word stands for, (*pla: and the like; Capture for a script run.</summary>
    static PcreGroupKind? AlphaAssertion(string word) => word switch
    {
        "pla" or "positive_lookahead" => PcreGroupKind.Ahead,
        "nla" or "negative_lookahead" => PcreGroupKind.NotAhead,
        "plb" or "positive_lookbehind" => PcreGroupKind.Behind,
        "nlb" or "negative_lookbehind" => PcreGroupKind.NotBehind,
        "napla" or "non_atomic_positive_lookahead" => PcreGroupKind.LooseAhead,
        "naplb" or "non_atomic_positive_lookbehind" => PcreGroupKind.LooseBehind,
        "atomic" => PcreGroupKind.Atomic,
        "sr" or "script_run" or "asr" or "atomic_script_run" => PcreGroupKind.Capture,
        _ => null,
    };

    /// <summary>(?(condition)yes|no); at the inner parenthesis.</summary>
    PcreNode Conditional()
    {
        var saved = flags;
        if (++depth > DeepestNesting)
            throw Refused("parentheses are too deeply nested");
        var condition = new PcreConditional();
        at++;
        var c = Peek();
        if (c == '?' && Peek(1) is '=' or '!' or '<' || c == '*')
        {
            // An assertion decides.
            at--;
            var node = Parenthesis(out _);
            if (node is not PcreGroup { IsLook: true } assertion)
                throw Refused("assertion expected after (?( or (?(?C)");
            condition.Kind = PcreConditionKind.Assertion;
            condition.Assertion = assertion;
        }
        else
        {
            var end = text.IndexOf(')', at);
            if (end < 0)
                throw Refused("missing closing parenthesis for condition");
            var written = text[at..end];
            at = end + 1;
            if (written.Length > 0 && (char.IsAsciiDigit(written[0]) || written[0] is '+' or '-'))
            {
                condition.Kind = PcreConditionKind.Group;
                condition.Number = Relative(written);
                if (condition.Number == 0)
                    throw Refused("a numbered reference must not be zero");
                conditions.Add(condition);
            }
            else if (written.Length > 1 && (written[0] == '<' && written[^1] == '>' || written[0] == '\'' && written[^1] == '\''))
            {
                var name = written[1..^1];
                CheckName(name);
                condition.Kind = PcreConditionKind.Group;
                condition.Name = name;
                conditions.Add(condition);
            }
            else if (written == "R")
            {
                condition.Kind = PcreConditionKind.Recursion;
                condition.Number = -1;
            }
            else if (written.Length > 1 && written[0] == 'R' && written[1..].All(char.IsAsciiDigit))
            {
                condition.Kind = PcreConditionKind.Recursion;
                condition.Number = int.Parse(written[1..], CultureInfo.InvariantCulture);
                conditions.Add(condition);
            }
            else if (written.StartsWith("R&", StringComparison.Ordinal))
            {
                var name = written[2..];
                CheckName(name);
                condition.Kind = PcreConditionKind.Recursion;
                condition.Name = name;
                conditions.Add(condition);
            }
            else if (written == "DEFINE")
                condition.Kind = PcreConditionKind.Define;
            else if (written.StartsWith("VERSION", StringComparison.Ordinal))
            {
                condition.Kind = PcreConditionKind.Fixed;
                condition.Holds = Version(written[7..]);
            }
            else
            {
                CheckName(written);
                condition.Kind = PcreConditionKind.Group;
                condition.Name = written;
                conditions.Add(condition);
            }
        }
        var yes = Sequence();
        PcreNode? no = null;
        if (More && text[at] == '|')
        {
            at++;
            no = Sequence();
            if (More && text[at] == '|')
                throw Refused("conditional subpattern contains more than two branches");
        }
        if (condition.Kind == PcreConditionKind.Define && no != null)
            throw Refused("DEFINE subpattern contains more than one branch");
        depth--;
        if (!More || text[at] != ')')
            throw Refused("missing closing parenthesis");
        at++;
        flags = saved;
        condition.Yes = yes;
        condition.No = no;
        return condition;
    }

    /// <summary>VERSION=n.m or VERSION&gt;=n.m against PCRE2 10.45.</summary>
    static bool Version(string test)
    {
        var atLeast = test.StartsWith(">=", StringComparison.Ordinal);
        if (!atLeast && !test.StartsWith('='))
            throw Refused("syntax error or number too big in (?(VERSION condition");
        var number = test[(atLeast ? 2 : 1)..];
        var dot = number.IndexOf('.');
        var major = dot < 0 ? number : number[..dot];
        var minor = dot < 0 ? "0" : number[(dot + 1)..];
        if (major.Length == 0 || !major.All(char.IsAsciiDigit) || minor.Length is 0 or > 2 || !minor.All(char.IsAsciiDigit))
            throw Refused("syntax error or number too big in (?(VERSION condition");
        var (m, n) = (int.Parse(major, CultureInfo.InvariantCulture), int.Parse(minor, CultureInfo.InvariantCulture));
        if (minor.Length == 1)
            n *= 10;
        var (have, want) = (10 * 100 + 45, m * 100 + n);
        return atLeast ? have >= want : have == want;
    }

    // ----------------------------------------------------------------------------------------------------------
    // Classes.

    /// <summary>A class in brackets, after the opening bracket: items and nested classes joined by the operators of UTS#18.</summary>
    PcreSet Bracket()
    {
        var negated = false;
        if (More && text[at] == '^')
        {
            negated = true;
            at++;
        }
        var set = ClassOperand(first: true);
        var written = operandWritten;
        while (true)
        {
            if (!More)
                throw Refused("missing terminating ] for character class");
            if (text[at] == ']')
            {
                at++;
                break;
            }
            written = null;
            var op = text.Substring(at, 2);
            at += 2;
            var right = ClassOperand(first: false);
            set = op switch
            {
                "&&" => set.Intersect(right),
                "||" => set.Union(right),
                "--" => set.Minus(right),
                _ => set.Exclusive(right),
            };
        }
        bracketWritten = negated ? null : written;
        return negated ? set.Complement() : set;
    }

    /// <summary>The characters the class just read consists of, where they are one or two plain ones ("[x]", "[xX]").</summary>
    int[]? bracketWritten;

    /// <summary>The characters the class operand just read consists of, where they are one or two plain ones.</summary>
    int[]? operandWritten;

    bool AtClassOperator() =>
        Has(1) && text[at] == text[at + 1] && text[at] is '&' or '|' or '-' or '~';

    /// <summary>Items side by side, up to an operator or the closing bracket.</summary>
    PcreSet ClassOperand(bool first)
    {
        var literals = new List<(int, int)>();
        var others = PcreSet.None;
        var singles = new List<int>();
        var ranged = false;
        var start = at;
        while (true)
        {
            if (Is(Flags.ExtendedMore))
                while (More && text[at] is ' ' or '\t')
                    at++;
            if (!More)
                throw Refused("missing terminating ] for character class");
            var c = text[at];
            if (c == ']' && !(first && at == start))
                break;
            if (AtClassOperator() && !(first && at == start && c == '-'))
            {
                if (at == start)
                    throw Refused("invalid operand in an extended character class");
                break;
            }
            // One item: a POSIX class, a nested class, an escape or a character, perhaps the start of a range.
            if (c == '[' && Has(1) && text[at + 1] is ':' or '.' or '=' && PosixEnd(at) is var end && end > 0)
            {
                if (text[at + 1] != ':')
                    throw Refused("POSIX collating elements are not supported");
                var name = text[(at + 2)..(end - 1)];
                var negatedPosix = name.StartsWith('^');
                if (negatedPosix)
                    name = name[1..];
                var posix = PcreUnicode.Posix(name, Is(Flags.AsciiPosix), Is(Flags.AsciiPosixDigit))
                    ?? throw Refused("unknown POSIX class name");
                at = end + 1;
                if (More && text[at] == '-' && Has(1) && text[at + 1] != ']' && !AtClassOperator())
                    throw Refused("invalid range in character class");
                others = others.Union(negatedPosix ? posix.Complement() : posix);
                continue;
            }
            if (c == '[')
            {
                at++;
                others = others.Union(Bracket());
                continue;
            }
            int low;
            if (c == '\\')
            {
                if (!Has(1))
                    throw Refused("\\ at end of pattern");
                var e = text[at + 1];
                if (e == 'Q')
                {
                    at += 2;
                    var close = text.IndexOf("\\E", at, StringComparison.Ordinal);
                    var quoted = close < 0 ? text[at..] : text[at..close];
                    at = close < 0 ? text.Length : close + 2;
                    for (var k = 0; k < quoted.Length; k++)
                    {
                        var point = char.ConvertToUtf32(quoted, k);
                        if (point > 0xFFFF)
                            k++;
                        literals.Add((point, point));
                        singles.Add(point);
                        if (point is '\r' or '\n')
                            hasCrOrLf = true;
                    }
                    continue;
                }
                if (e == 'E')
                {
                    at += 2;
                    continue;
                }
                if (e is 'R' or 'X' or 'B' or 'A' or 'z' or 'Z' or 'G' or 'K' or 'g' or 'k' || e == 'N' && Peek(2) != '{')
                    throw Refused("escape sequence is invalid in character class");
                if (e is >= '1' and <= '9')
                {
                    // Octal digits within a class.
                    if (e > '7')
                        throw Refused("escape sequence is invalid in character class");
                    at++;
                    var value = 0;
                    for (var k = 0; k < 3 && More && IsOctal(text[at]); k++)
                        value = value * 8 + (text[at++] - '0');
                    if (value > 0xFF)
                        throw Refused("octal value greater than \\377");
                    low = value;
                }
                else
                {
                    var set = EscapeSet(out low, inClass: true);
                    if (set != null)
                    {
                        if (More && text[at] == '-' && Has(1) && text[at + 1] != ']' && !AtClassOperator())
                            throw Refused("invalid range in character class");
                        others = others.Union(set);
                        continue;
                    }
                }
            }
            else
            {
                low = PointAt(at, out var length);
                at += length;
            }
            // A range?
            if (More && text[at] == '-' && Has(1) && text[at + 1] != ']' && !AtClassOperator() && text[at + 1] != '[')
            {
                var save = at;
                at++;
                int high;
                if (text[at] == '\\')
                {
                    var e = Peek(1);
                    if (e is 'Q' or 'E')
                    {
                        at = save;
                        literals.Add((low, low));
                        singles.Add(low);
                        continue;
                    }
                    if (e is >= '1' and <= '7')
                    {
                        at++;
                        var value = 0;
                        for (var k = 0; k < 3 && More && IsOctal(text[at]); k++)
                            value = value * 8 + (text[at++] - '0');
                        high = value;
                    }
                    else
                    {
                        var set = EscapeSet(out high, inClass: true);
                        if (set != null)
                            throw Refused("invalid range in character class");
                    }
                }
                else if (text[at] == '[' && Has(1) && text[at + 1] == ':')
                    throw Refused("invalid range in character class");
                else
                {
                    high = PointAt(at, out var length);
                    at += length;
                }
                if (high < low)
                    throw Refused("range out of order in character class");
                literals.Add((low, high));
                ranged = true;
                if (low <= '\r' && high >= '\n')
                    hasCrOrLf = true;
                continue;
            }
            literals.Add((low, low));
            singles.Add(low);
            if (low is '\r' or '\n')
                hasCrOrLf = true;
        }
        var result = PcreSet.Of(literals);
        operandWritten = !ranged && others.IsEmpty && singles.Count is 1 or 2 ? [.. singles] : null;
        if (Is(Flags.Caseless))
            result = PcreUnicode.Caseless(result, Is(Flags.Restrict));
        return result.Union(others);
    }

    /// <summary>Where a POSIX class "[:name:]" starting at a place ends (at its closing bracket), or -1.</summary>
    int PosixEnd(int index)
    {
        var terminator = text[index + 1];
        for (var i = index + 2; i + 1 < text.Length; i++)
        {
            var c = text[i];
            if (c == '\\' && i + 1 < text.Length && text[i + 1] is ']' or '\\')
                i++;
            else if (c == '[' && i + 1 < text.Length && text[i + 1] == terminator || c == ']')
                return -1;
            else if (c == terminator && text[i + 1] == ']')
                return i + 1;
        }
        return -1;
    }

    /// <summary>
    /// (?[ ... ]): Perl's class with operators: + and | for union, &amp; for intersection, - for difference, ^ for
    /// the symmetric difference, ! for the complement, parentheses; blanks do not count. After "(?[".
    /// </summary>
    PcreSet PerlClass()
    {
        var set = PerlUnion();
        SkipBlanks();
        if (!(More && text[at] == ']' && Peek(1) == ')'))
            throw Refused("syntax error in extended character class");
        at += 2;
        return set;
    }

    void SkipBlanks()
    {
        while (More && text[at] is ' ' or '\t' or '\n' or '\r' or '\f' or '\v')
            at++;
    }

    PcreSet PerlUnion()
    {
        var set = PerlIntersection();
        while (true)
        {
            SkipBlanks();
            if (!More)
                throw Refused("syntax error in extended character class");
            var c = text[at];
            if (c is not ('+' or '|' or '-' or '^'))
                return set;
            at++;
            var right = PerlIntersection();
            set = c switch
            {
                '-' => set.Minus(right),
                '^' => set.Exclusive(right),
                _ => set.Union(right),
            };
        }
    }

    PcreSet PerlIntersection()
    {
        var set = PerlOperand();
        while (true)
        {
            SkipBlanks();
            if (!More || text[at] != '&')
                return set;
            at++;
            set = set.Intersect(PerlOperand());
        }
    }

    PcreSet PerlOperand()
    {
        SkipBlanks();
        if (!More)
            throw Refused("syntax error in extended character class");
        var c = text[at];
        if (c == '!')
        {
            at++;
            return PerlOperand().Complement();
        }
        if (c == '(')
        {
            at++;
            var inner = PerlUnion();
            SkipBlanks();
            if (!More || text[at] != ')')
                throw Refused("syntax error in extended character class");
            at++;
            return inner;
        }
        if (c == '[')
        {
            at++;
            return Bracket();
        }
        if (c == '\\')
        {
            if (!Has(1))
                throw Refused("\\ at end of pattern");
            var set = EscapeSet(out var single, inClass: true);
            return set ?? (Is(Flags.Caseless) ? PcreUnicode.Caseless(single, Is(Flags.Restrict)) : PcreSet.Of(single));
        }
        throw Refused("syntax error in extended character class");
    }
}
