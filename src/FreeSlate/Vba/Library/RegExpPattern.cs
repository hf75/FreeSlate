namespace FreeSlate.Vba.Library;

/// <summary>What a step of a pattern does. The letters A and B are the step's numbers.</summary>
enum RegExpDo : byte
{
    // One character: A; A or B; any but a line feed; one of the set A.
    Sign,
    Either,
    Any,
    Of,

    // Places: the beginning, the end, those of lines, the edge of a word and all others.
    Start,
    End,
    LineStart,
    LineEnd,
    Edge,
    NoEdge,

    // Group A begins, ends, stands here again.
    Open,
    Close,
    Again,

    // Goes on here or, where that leads nowhere, at A; the other way round; goes on at A. For the first two B is 1 where they begin a round of a loop with groups in it.
    Try,
    Leave,
    Jump,

    // The one character of the next step as often as it can be, as seldom as it can be: at least A times, at most B times.
    Most,
    Least,

    // Loop A: is entered; decides about another round; begins it; has ended it.
    Loop,
    Round,
    Begin,
    Next,

    // What follows up to the step A must stand here (B is 0) or must not (1), and is not passed; its end.
    Look,
    Looked,

    Done,
}

readonly record struct RegExpStep(RegExpDo Do, int A = 0, int B = 0);

/// <summary>A loop over more than one character: how many rounds, whether as few as can be, whether there are groups in it, and the step behind it.</summary>
readonly record struct RegExpLoop(int Least, int Most, bool IsLazy, bool HasGroups, int Behind);

/// <summary>
/// A pattern as VBScript's regular expressions are written, as steps for <see cref="RegExpSearch"/>. What it understands was measured on Excel 16 (tests/corpus/xlsx/questions/vba/17-regexp);
/// where it differs from patterns elsewhere: "]" stands for itself as the first in a class; "\c" before anything but a letter is that sign, which is read again; "\10" behind one group is "\1" and
/// "0", but "\100" is always the character with that octal code; "x{1}" is "x", so that another number may follow it, as nowhere else; there is no looking behind, and groups have no names.
/// </summary>
sealed class RegExpPattern
{
    /// <summary>The errors of patterns that cannot be read.</summary>
    const int SyntaxError = 5017, UnexpectedQuantifier = 5018, ClassNotClosed = 5019, GroupNotClosed = 5020, InvalidRange = 5021;

    /// <summary>How deep groups may stand in each other.</summary>
    const int Deepest = 1000;

    const int Endless = int.MaxValue;

    readonly string text;
    readonly bool isMultiline;
    int at;

    readonly List<RegExpStep> steps = [];
    readonly List<RegExpSigns> sets = [];
    readonly List<RegExpLoop> loops = [];

    public RegExpStep[] Steps { get; }

    public RegExpSigns[] Sets { get; }

    public RegExpLoop[] Loops { get; }

    /// <summary>Whether letters in both cases are one.</summary>
    public bool IgnoresCase { get; }

    /// <summary>How many groups there are.</summary>
    public int Groups { get; private set; }

    /// <summary>The characters a match can begin with; null where it can be empty.</summary>
    public RegExpSigns? First { get; }

    /// <summary>Whether it can match at the beginning of the text only.</summary>
    public bool IsAtStart { get; }

    /// <exception cref="VbaException">Errors 5017 to 5021: the pattern is not written as it should be.</exception>
    public RegExpPattern(string text, bool ignoresCase, bool isMultiline)
    {
        (this.text, IgnoresCase, this.isMultiline) = (text, ignoresCase, isMultiline);
        var whole = ReadChoice(0);
        if (at < text.Length)
            throw Wrong(SyntaxError);
        Emit(whole);
        steps.Add(new(RegExpDo.Done));
        (Steps, Sets, Loops) = (steps.ToArray(), sets.ToArray(), loops.ToArray());
        IsAtStart = steps[0].Do == RegExpDo.Start;
        var first = new RegExpSigns();
        First = Begins(whole, first) ? null : first;
    }

    static VbaException Wrong(int number) => new(number, number switch
    {
        UnexpectedQuantifier => "Unexpected quantifier",
        ClassNotClosed => "Expected ']' in regular expression",
        GroupNotClosed => "Expected ')' in regular expression",
        InvalidRange => "Invalid range in character set",
        _ => "Syntax error in regular expression",
    }, null, VbaErrors.HelpFile, VbaErrors.NoTopic);

    // ---- Reading

    abstract class Part;

    /// <summary>One character: this one, or one of a set.</summary>
    sealed class One(char c, RegExpSigns? set = null, bool isAny = false) : Part
    {
        public readonly char C = c;
        public readonly RegExpSigns? Set = set;
        public readonly bool IsAny = isAny;
    }

    sealed class Place(RegExpDo what) : Part
    {
        public readonly RegExpDo What = what;
    }

    sealed class Several(List<Part> parts) : Part
    {
        public readonly List<Part> Parts = parts;
    }

    sealed class Choice(List<Part> ways) : Part
    {
        public readonly List<Part> Ways = ways;
    }

    sealed class Group(Part inner, int number) : Part
    {
        public readonly Part Inner = inner;
        public readonly int Number = number;
    }

    sealed class Look(Part inner, bool isNegative) : Part
    {
        public readonly Part Inner = inner;
        public readonly bool IsNegative = isNegative;
    }

    sealed class Again(int number) : Part
    {
        public readonly int Number = number;
    }

    sealed class Repeated(Part inner, int least, int most, bool isLazy) : Part
    {
        public readonly Part Inner = inner;
        public readonly int Least = least, Most = most;
        public readonly bool IsLazy = isLazy;
    }

    Part ReadChoice(int depth)
    {
        if (depth > Deepest)
            throw VbaErrors.Raise(VbaErrors.StackSpace);
        var ways = new List<Part>();
        while (true)
        {
            var parts = new List<Part>();
            while (at < text.Length && text[at] is not ('|' or ')'))
                parts.Add(ReadPart(depth));
            ways.Add(parts.Count == 1 ? parts[0] : new Several(parts));
            if (at == text.Length || text[at] == ')')
                return ways.Count == 1 ? ways[0] : new Choice(ways);
            at++;
        }
    }

    Part ReadPart(int depth)
    {
        if (ReadTimes(out _, out _))
            throw Wrong(UnexpectedQuantifier);
        var part = ReadOne(depth);
        while (ReadTimes(out var least, out var most))
        {
            if (part is Place)
                throw Wrong(UnexpectedQuantifier);
            var isLazy = at < text.Length && text[at] == '?';
            if (isLazy)
                at++;
            // "x{1}" counts for nothing, and another number may follow; behind any other none may.
            if (least == 1 && most == 1)
                continue;
            if (ReadTimes(out _, out _))
                throw Wrong(UnexpectedQuantifier);
            return new Repeated(part, least, most, isLazy);
        }
        return part;
    }

    /// <summary>Reads "*", "+", "?" or "{2,3}"; braces with anything else in them are characters.</summary>
    bool ReadTimes(out int least, out int most)
    {
        (least, most) = (0, Endless);
        if (at == text.Length)
            return false;
        switch (text[at])
        {
            case '*':
                break;
            case '+':
                least = 1;
                break;
            case '?':
                most = 1;
                break;
            case '{':
                var end = at + 1;
                if (!ReadNumber(ref end, out least))
                    return false;
                most = least;
                if (end < text.Length && text[end] == ',')
                {
                    end++;
                    if (!ReadNumber(ref end, out most))
                        most = Endless;
                }
                if (end == text.Length || text[end] != '}')
                    return false;
                if (most < least)
                    throw Wrong(SyntaxError);
                at = end;
                break;
            default:
                return false;
        }
        at++;
        return true;
    }

    /// <summary>A number of digits; one beyond all bounds is as large as one can be.</summary>
    bool ReadNumber(ref int place, out int number)
    {
        var from = place;
        long sum = 0;
        for (; place < text.Length && text[place] is >= '0' and <= '9'; place++)
            sum = Math.Min(sum * 10 + text[place] - '0', Endless);
        number = (int)sum;
        return place > from;
    }

    Part ReadOne(int depth)
    {
        var c = text[at++];
        switch (c)
        {
            case '.':
                return new One(c, null, true);
            case '^':
                return new Place(isMultiline ? RegExpDo.LineStart : RegExpDo.Start);
            case '$':
                return new Place(isMultiline ? RegExpDo.LineEnd : RegExpDo.End);
            case '[':
                return new One(c, ReadClass());
            case '\\':
                return ReadEscape();
            case '(':
                var kind = '(';
                if (at < text.Length && text[at] == '?')
                {
                    kind = at + 1 < text.Length ? text[at + 1] : ')';
                    if (kind is not (':' or '=' or '!'))
                        throw Wrong(SyntaxError);
                    at += 2;
                }
                var number = kind == '(' ? ++Groups : 0;
                var inner = ReadChoice(depth + 1);
                if (at == text.Length)
                    throw Wrong(GroupNotClosed);
                at++;
                return kind switch { '(' => new Group(inner, number), ':' => new Several([inner]), _ => new Look(inner, kind == '!') };
            default:
                return new One(c);
        }
    }

    /// <summary>What stands behind a backslash outside of a class.</summary>
    Part ReadEscape()
    {
        if (at == text.Length)
            throw Wrong(SyntaxError);
        var c = text[at];
        if (c is 'b' or 'B')
        {
            at++;
            return new Place(c == 'b' ? RegExpDo.Edge : RegExpDo.NoEdge);
        }
        if (c is >= '1' and <= '9' && ReadOctal(at, 3) < 0)
        {
            // The number of a group that has begun already, with two digits before one.
            var one = c - '0';
            if (at + 1 < text.Length && text[at + 1] is >= '0' and <= '9' and var next && one * 10 + next - '0' <= Groups)
            {
                at += 2;
                return new Again(one * 10 + next - '0');
            }
            if (one <= Groups)
            {
                at++;
                return new Again(one);
            }
        }
        var sign = ReadSign(out var set);
        return new One(sign, set);
    }

    /// <summary>What a backslash and the characters behind it stand for in a class and outside: one character, or a set of them.</summary>
    char ReadSign(out RegExpSigns? set)
    {
        set = null;
        if (at == text.Length)
            throw Wrong(SyntaxError);
        var c = text[at++];
        switch (c)
        {
            case 'd':
                set = RegExpSigns.Digits;
                break;
            case 'D':
                set = RegExpSigns.Digits.Others();
                break;
            case 's':
                set = RegExpSigns.Spaces;
                break;
            case 'S':
                set = RegExpSigns.Spaces.Others();
                break;
            case 'w':
                set = RegExpSigns.Word;
                break;
            case 'W':
                set = RegExpSigns.Word.Others();
                break;
            case 't':
                return '\t';
            case 'n':
                return '\n';
            case 'v':
                return '\v';
            case 'f':
                return '\f';
            case 'r':
                return '\r';
            case 'c':
                // Only a letter is read with it. "\c1" is "11".
                if (at == text.Length)
                    return '\0';
                return char.IsAsciiLetter(text[at]) ? (char)(text[at++] & 31) : text[at];
            case 'x':
                return ReadHex(2) is >= 0 and var two ? (char)two : c;
            case 'u':
                return ReadHex(4) is >= 0 and var four ? (char)four : c;
            case >= '0' and <= '7':
                at--;
                for (var digits = 3; ; digits--)
                {
                    if (ReadOctal(at, digits) is >= 0 and var code)
                    {
                        at += digits;
                        return (char)code;
                    }
                }
        }
        return c;
    }

    int ReadHex(int digits)
    {
        if (at + digits > text.Length)
            return -1;
        var code = 0;
        for (var i = 0; i < digits; i++)
        {
            if (!char.IsAsciiHexDigit(text[at + i]))
                return -1;
            code = code * 16 + Convert.ToInt32(text.Substring(at + i, 1), 16);
        }
        at += digits;
        return code;
    }

    /// <summary>The character with an octal code of so many digits, -1 where none of so many stands there; the largest is 377.</summary>
    int ReadOctal(int place, int digits)
    {
        if (place + digits > text.Length)
            return -1;
        var code = 0;
        for (var i = 0; i < digits; i++)
        {
            if (text[place + i] is not (>= '0' and <= '7'))
                return -1;
            code = code * 8 + text[place + i] - '0';
        }
        return code <= 255 ? code : -1;
    }

    /// <summary>A class, behind its bracket. The first sign belongs to it even if it is the closing bracket.</summary>
    RegExpSigns ReadClass()
    {
        var all = new RegExpSigns();
        var isNegative = at < text.Length && text[at] == '^';
        if (isNegative)
            at++;
        for (var isFirst = true; ; isFirst = false)
        {
            if (at == text.Length)
                throw Wrong(ClassNotClosed);
            if (text[at] == ']' && !isFirst)
                break;
            var from = ReadMember(out var set);
            if (set != null)
            {
                // A dash behind a set is a dash: "[\d-z]".
                all.Add(set);
                if (at < text.Length && text[at] == '-')
                {
                    at++;
                    all.Add('-');
                }
                continue;
            }
            if (at + 1 >= text.Length || text[at] != '-' || text[at + 1] == ']')
            {
                all.Add(from);
                continue;
            }
            at++;
            var to = ReadMember(out set);
            if (set != null || to < from)
                throw Wrong(InvalidRange);
            all.Add(from, to);
        }
        at++;
        if (IgnoresCase)
            all.AddCases();
        return isNegative ? all.Others() : all;
    }

    char ReadMember(out RegExpSigns? set)
    {
        set = null;
        var c = text[at++];
        if (c != '\\')
            return c;
        if (at < text.Length && text[at] == 'b')
        {
            at++;
            return '\b';
        }
        return ReadSign(out set);
    }

    // ---- Steps

    void Emit(Part part)
    {
        switch (part)
        {
            case One one:
                steps.Add(StepOf(one));
                break;
            case Place place:
                steps.Add(new(place.What));
                break;
            case Several several:
                foreach (var inner in several.Parts)
                    Emit(inner);
                break;
            case Choice choice:
                var ends = new List<int>();
                for (var i = 0; i < choice.Ways.Count; i++)
                {
                    var isLast = i == choice.Ways.Count - 1;
                    var begin = Reserve(!isLast);
                    Emit(choice.Ways[i]);
                    if (isLast)
                        break;
                    ends.Add(Reserve());
                    steps[begin] = new(RegExpDo.Try, steps.Count);
                }
                foreach (var end in ends)
                    steps[end] = new(RegExpDo.Jump, steps.Count);
                break;
            case Group group:
                steps.Add(new(RegExpDo.Open, group.Number - 1));
                Emit(group.Inner);
                steps.Add(new(RegExpDo.Close, group.Number - 1));
                break;
            case Again again:
                steps.Add(new(RegExpDo.Again, again.Number - 1));
                break;
            case Look look:
                var ahead = Reserve();
                Emit(look.Inner);
                steps.Add(new(RegExpDo.Looked));
                steps[ahead] = new(RegExpDo.Look, steps.Count, look.IsNegative ? 1 : 0);
                break;
            case Repeated repeated:
                EmitLoop(repeated);
                break;
        }
    }

    int Reserve(bool isWanted = true)
    {
        if (isWanted)
            steps.Add(default);
        return steps.Count - 1;
    }

    void EmitLoop(Repeated loop)
    {
        if (loop.Most == 0)
            return;
        var hasGroups = HasGroups(loop.Inner);
        var flag = hasGroups ? 1 : 0;
        if (Alone(loop.Inner) is { } one)
        {
            steps.Add(new(loop.IsLazy ? RegExpDo.Least : RegExpDo.Most, loop.Least, loop.Most));
            steps.Add(StepOf(one));
        }
        else if (loop is { Least: 0, Most: 1 })
        {
            var ask = Reserve();
            Emit(loop.Inner);
            steps[ask] = new(loop.IsLazy ? RegExpDo.Leave : RegExpDo.Try, steps.Count, flag);
        }
        else if (loop.Least <= 1 && loop.Most == Endless && !Begins(loop.Inner, null))
        {
            // Every round takes something: nothing has to be counted.
            var begin = steps.Count;
            if (loop.Least == 0)
                Reserve();
            Emit(loop.Inner);
            if (loop.Least == 0)
            {
                steps.Add(new(RegExpDo.Jump, begin));
                steps[begin] = new(loop.IsLazy ? RegExpDo.Leave : RegExpDo.Try, steps.Count, flag);
            }
            else
            {
                steps.Add(new(loop.IsLazy ? RegExpDo.Try : RegExpDo.Leave, begin, flag));
            }
        }
        else
        {
            var number = loops.Count;
            loops.Add(default);
            steps.Add(new(RegExpDo.Loop, number));
            var round = steps.Count;
            steps.Add(new(RegExpDo.Round, number));
            steps.Add(new(RegExpDo.Begin, number));
            Emit(loop.Inner);
            steps.Add(new(RegExpDo.Next, number, round));
            loops[number] = new(loop.Least, loop.Most, loop.IsLazy, hasGroups, steps.Count);
        }
    }

    static bool HasGroups(Part part) => part switch
    {
        Group => true,
        Several several => several.Parts.Exists(HasGroups),
        Choice choice => choice.Ways.Exists(HasGroups),
        Look look => HasGroups(look.Inner),
        Repeated repeated => HasGroups(repeated.Inner),
        _ => false,
    };

    /// <summary>The one character a part is, through groups without a number.</summary>
    static One? Alone(Part part) => part switch
    {
        One one => one,
        Several { Parts: [var only] } => Alone(only),
        _ => null,
    };

    RegExpStep StepOf(One one)
    {
        if (one.IsAny)
            return new(RegExpDo.Any);
        if (one.Set is { } set)
        {
            sets.Add(set);
            return new(RegExpDo.Of, sets.Count - 1);
        }
        if (!IgnoresCase || RegExpSigns.AllLike(one.C) is not { Length: > 1 } alike)
            return new(RegExpDo.Sign, one.C);
        if (alike.Length == 2)
            return new(RegExpDo.Either, alike[0], alike[1]);
        sets.Add(new RegExpSigns().Add(one.C).AddCases());
        return new(RegExpDo.Of, sets.Count - 1);
    }

    /// <summary>Takes in the characters a part can begin with, and tells whether it can be empty.</summary>
    bool Begins(Part part, RegExpSigns? first)
    {
        switch (part)
        {
            case One one:
                if (one.IsAny)
                    first?.Add('\0', '\t').Add('\v', '\uFFFF');
                else if (one.Set != null)
                    first?.Add(one.Set);
                else if (first != null && IgnoresCase)
                    first.Add(new RegExpSigns().Add(one.C).AddCases());
                else
                    first?.Add(one.C);
                return false;
            case Several several:
                foreach (var inner in several.Parts)
                {
                    if (!Begins(inner, first))
                        return false;
                }
                return true;
            case Choice choice:
                var any = false;
                foreach (var way in choice.Ways)
                    any |= Begins(way, first);
                return any;
            case Group group:
                return Begins(group.Inner, first);
            case Repeated repeated:
                return repeated.Most == 0 || Begins(repeated.Inner, first) | repeated.Least == 0;
            default:
                return true;
        }
    }
}
