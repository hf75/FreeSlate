namespace FreeSlate.Vba.Library;

/// <summary>A place that matches a pattern: from where to where, and the same for every group, -1 for one that took no part.</summary>
readonly record struct RegExpMatch(int Start, int End, int[] Groups)
{
    public (int Start, int End) Group(int number) => (Groups[2 * number], Groups[2 * number + 1]);
}

/// <summary>
/// Looks for the places of a text that match a pattern, one after the other. It tries the ways through the pattern in their order and goes back where one leads nowhere, on a stack of its own: neither
/// a long text nor a deep pattern can end the program, and a search that takes forever can be left at any time and gone on with (<see cref="Advance"/>).
/// </summary>
/// <remarks>
/// As measured on Excel 16: a round of a loop that takes nothing counts and ends the loop, even where more rounds are asked for; a group keeps its text through later rounds that do not reach it;
/// a group that took no part matches as nothing where it is asked for again; and what groups in "(?=…)" found stays even if the way it was found on leads nowhere, unless another group
/// begins behind it on that way or a loop began before it.
/// </remarks>
sealed class RegExpSearch(RegExpPattern pattern, string text)
{
    enum Back
    {
        /// <summary>Another way: the step, the place in the text.</summary>
        Way,

        /// <summary>The same where a round of a loop with groups in it began.</summary>
        LoopWay,

        /// <summary>One character less for the step <see cref="RegExpDo.Most"/>: the step behind it, the first place it can go back to, the last.</summary>
        Shorter,

        /// <summary>One character more for the step <see cref="RegExpDo.Least"/>: the step of the character, the place, how many more it may take.</summary>
        Longer,

        /// <summary>A group had another text: its number, from where, to where.</summary>
        Group,

        /// <summary>The same for a group in "(?=…)", which keeps its text all the same.</summary>
        Kept,

        /// <summary>A group had begun elsewhere: its number, the place.</summary>
        Opened,

        /// <summary>A loop had another count: its number, the count, where the round began.</summary>
        Counted,

        /// <summary>"(?=…)" or "(?!…)" begins: the step, the place, the one around it.</summary>
        Look,
    }

    struct Entry
    {
        public Back Kind;
        public int A, B, C;

        /// <summary>Which entry it is, counted through the search.</summary>
        public int Number;
    }

    /// <summary>More ways than this are not kept in mind.</summary>
    const int MostEntries = 1 << 24;

    Entry[] stack = new Entry[64];
    int top, entries, look;
    bool hasKept;
    readonly List<Entry> passed = [];
    readonly int[] groups = new int[2 * pattern.Groups];
    readonly int[] opened = new int[pattern.Groups];
    readonly int[] counts = new int[pattern.Loops.Length];
    readonly int[] rounds = new int[pattern.Loops.Length];

    /// <summary>Where the next match may begin, where it stands, which step comes; a step below 0 means that a match has to be begun.</summary>
    int begin, place, step = -1;

    /// <summary>What was found last.</summary>
    public RegExpMatch Found { get; private set; }

    static bool EndsLine(char c) => c is '\n' or '\r' or '\u2028' or '\u2029';

    /// <summary>Goes on looking: true where the next match is found, false where none is left, null where so many steps did not do and it is to be called again.</summary>
    public bool? Advance(int budget)
    {
        var steps = pattern.Steps;
        while (true)
        {
            if (step < 0)
            {
                if (!Begin())
                    return false;
                budget--;
            }
            if (--budget < 0)
                return null;
            ref readonly var now = ref steps[step];
            var fits = true;
            switch (now.Do)
            {
                case RegExpDo.Sign:
                case RegExpDo.Either:
                case RegExpDo.Any:
                case RegExpDo.Of:
                    fits = place < text.Length && Fits(now, text[place]);
                    if (fits)
                    {
                        place++;
                        step++;
                    }
                    break;
                case RegExpDo.Start:
                    fits = place == 0;
                    step++;
                    break;
                case RegExpDo.End:
                    fits = place == text.Length;
                    step++;
                    break;
                case RegExpDo.LineStart:
                    fits = place == 0 || EndsLine(text[place - 1]);
                    step++;
                    break;
                case RegExpDo.LineEnd:
                    fits = place == text.Length || EndsLine(text[place]);
                    step++;
                    break;
                case RegExpDo.Edge:
                case RegExpDo.NoEdge:
                    var isBehind = place > 0 && RegExpSigns.Word.Has(text[place - 1]);
                    var isAhead = place < text.Length && RegExpSigns.Word.Has(text[place]);
                    fits = isBehind != isAhead == (now.Do == RegExpDo.Edge);
                    step++;
                    break;
                case RegExpDo.Open:
                    Harden();
                    Push(Back.Opened, now.A, opened[now.A]);
                    opened[now.A] = place;
                    step++;
                    break;
                case RegExpDo.Close:
                    Harden();
                    Push(Back.Group, now.A, groups[2 * now.A], groups[2 * now.A + 1]);
                    (groups[2 * now.A], groups[2 * now.A + 1]) = (opened[now.A], place);
                    step++;
                    break;
                case RegExpDo.Again:
                    fits = StandsAgain(now.A);
                    step++;
                    break;
                case RegExpDo.Try:
                    Push(now.B == 0 ? Back.Way : Back.LoopWay, now.A, place);
                    step++;
                    break;
                case RegExpDo.Leave:
                    Push(now.B == 0 ? Back.Way : Back.LoopWay, step + 1, place);
                    step = now.A;
                    break;
                case RegExpDo.Jump:
                    step = now.A;
                    break;
                case RegExpDo.Most:
                    fits = TakeMost(now, steps[step + 1]);
                    step += 2;
                    break;
                case RegExpDo.Least:
                    fits = TakeLeast(now, steps[step + 1]);
                    step += 2;
                    break;
                case RegExpDo.Loop:
                    Push(Back.Counted, now.A, counts[now.A], rounds[now.A]);
                    (counts[now.A], rounds[now.A]) = (0, -1);
                    step++;
                    break;
                case RegExpDo.Round:
                    ref readonly var loop = ref pattern.Loops[now.A];
                    if (counts[now.A] < loop.Least)
                    {
                        step++;
                    }
                    else if (counts[now.A] >= loop.Most)
                    {
                        step = loop.Behind;
                    }
                    else if (loop.IsLazy)
                    {
                        Push(loop.HasGroups ? Back.LoopWay : Back.Way, step + 1, place);
                        step = loop.Behind;
                    }
                    else
                    {
                        Push(loop.HasGroups ? Back.LoopWay : Back.Way, loop.Behind, place);
                        step++;
                    }
                    break;
                case RegExpDo.Begin:
                    Push(Back.Counted, now.A, counts[now.A], rounds[now.A]);
                    counts[now.A]++;
                    rounds[now.A] = place;
                    step++;
                    break;
                case RegExpDo.Next:
                    step = rounds[now.A] == place ? pattern.Loops[now.A].Behind : now.B;
                    break;
                case RegExpDo.Look:
                    Push(Back.Look, step, place, look);
                    look = top - 1;
                    step++;
                    break;
                case RegExpDo.Looked:
                    fits = Looked();
                    break;
                case RegExpDo.Done:
                    Found = new(begin, place, (int[])groups.Clone());
                    begin = place == begin ? place + 1 : place;
                    step = -1;
                    return true;
            }
            if (!fits && !GoBack())
            {
                begin++;
                step = -1;
            }
        }
    }

    /// <summary>Stands where a match can begin next; false where none can.</summary>
    bool Begin()
    {
        if (begin > text.Length || begin > 0 && pattern.IsAtStart)
            return false;
        if (pattern.First is { } first)
        {
            while (begin < text.Length && !first.Has(text[begin]))
                begin++;
            if (begin == text.Length)
                return false;
        }
        (place, step, top, entries, look, hasKept) = (begin, 0, 0, 0, -1, false);
        groups.AsSpan().Fill(-1);
        passed.Clear();
        return true;
    }

    bool Fits(in RegExpStep one, char c) => one.Do switch
    {
        RegExpDo.Sign => c == one.A,
        RegExpDo.Either => c == one.A || c == one.B,
        RegExpDo.Any => c != '\n',
        _ => pattern.Sets[one.A].Has(c),
    };

    bool StandsAgain(int group)
    {
        var (from, to) = (groups[2 * group], groups[2 * group + 1]);
        if (from < 0)
            return true;
        var length = to - from;
        if (place + length > text.Length)
            return false;
        for (var i = 0; i < length; i++)
        {
            var (a, b) = (text[from + i], text[place + i]);
            if (a != b && !(pattern.IgnoresCase && RegExpSigns.Lowest(a) == RegExpSigns.Lowest(b)))
                return false;
        }
        place += length;
        return true;
    }

    // ---- One character several times

    bool TakeMost(in RegExpStep times, in RegExpStep one)
    {
        var end = times.B < text.Length - place ? place + times.B : text.Length;
        var from = place;
        if (one.Do == RegExpDo.Any)
        {
            var line = text.AsSpan(place, end - place).IndexOf('\n');
            place = line < 0 ? end : place + line;
        }
        else
        {
            while (place < end && Fits(one, text[place]))
                place++;
        }
        if (place - from < times.A)
            return false;
        if (place - from > times.A)
            Push(Back.Shorter, step + 2, from + times.A, place - 1);
        return true;
    }

    bool TakeLeast(in RegExpStep times, in RegExpStep one)
    {
        if (times.A > text.Length - place)
            return false;
        for (var i = 0; i < times.A; i++, place++)
        {
            if (!Fits(one, text[place]))
                return false;
        }
        if (times.B > times.A)
            Push(Back.Longer, step + 1, place, times.B - times.A);
        return true;
    }

    // ---- Going back

    void Push(Back kind, int a, int b, int c = 0)
    {
        if (top == stack.Length)
        {
            if (top >= MostEntries)
                throw VbaErrors.Raise(VbaErrors.OutOfMemory);
            System.Array.Resize(ref stack, 2 * top);
        }
        stack[top++] = new() { Kind = kind, A = a, B = b, C = c, Number = entries++ };
    }

    /// <summary>A group begins or ends: what groups in "(?=…)" found since the last way that is left to try will be forgotten with it.</summary>
    void Harden()
    {
        if (!hasKept)
            return;
        for (var i = top - 1; i >= 0 && stack[i].Kind is Back.Group or Back.Opened or Back.Counted or Back.Kept; i--)
        {
            if (stack[i].Kind == Back.Kept)
                stack[i].Kind = Back.Group;
        }
    }

    /// <summary>What was to stand ahead does: nothing in it is tried in another way, and it stands where it began. Where it must not stand, this was the wrong way.</summary>
    bool Looked()
    {
        var from = look;
        var ahead = stack[from];
        look = ahead.C;
        if (pattern.Steps[ahead.A].B != 0)
        {
            while (top > from + 1)
                Undo(stack[--top]);
            top = from;
            return false;
        }
        var kept = from;
        for (var i = from + 1; i < top; i++)
        {
            if (stack[i].Kind is Back.Group or Back.Kept)
                stack[kept++] = stack[i] with { Kind = Back.Kept };
        }
        hasKept |= kept > from;
        top = kept;
        (place, step) = (ahead.B, pattern.Steps[ahead.A].A);
        return true;
    }

    void Undo(in Entry entry)
    {
        switch (entry.Kind)
        {
            case Back.Group or Back.Kept:
                (groups[2 * entry.A], groups[2 * entry.A + 1]) = (entry.B, entry.C);
                break;
            case Back.Opened:
                opened[entry.A] = entry.B;
                break;
            case Back.Counted:
                (counts[entry.A], rounds[entry.A]) = (entry.B, entry.C);
                break;
        }
    }

    /// <summary>Takes the last way that was left to try; false where none is left.</summary>
    bool GoBack()
    {
        while (top > 0)
        {
            ref var entry = ref stack[top - 1];
            switch (entry.Kind)
            {
                case Back.LoopWay:
                    // Whatever was found since the loop had the choice is forgotten.
                    var left = 0;
                    for (var i = 0; i < passed.Count; i++)
                    {
                        if (passed[i].Number > entry.Number)
                            Undo(passed[i]);
                        else
                            passed[left++] = passed[i];
                    }
                    passed.RemoveRange(left, passed.Count - left);
                    goto case Back.Way;
                case Back.Way:
                    (step, place) = (entry.A, entry.B);
                    top--;
                    return true;
                case Back.Shorter:
                    (step, place) = (entry.A, entry.C);
                    if (--entry.C < entry.B)
                        top--;
                    return true;
                case Back.Longer:
                    if (entry.B < text.Length && Fits(pattern.Steps[entry.A], text[entry.B]))
                    {
                        (step, place) = (entry.A + 1, ++entry.B);
                        if (--entry.C == 0)
                            top--;
                        return true;
                    }
                    top--;
                    break;
                case Back.Look:
                    look = entry.C;
                    top--;
                    if (pattern.Steps[entry.A].B != 0)
                    {
                        (step, place) = (pattern.Steps[entry.A].A, entry.B);
                        return true;
                    }
                    break;
                case Back.Kept:
                    passed.Add(entry);
                    top--;
                    break;
                default:
                    Undo(entry);
                    top--;
                    break;
            }
        }
        return false;
    }
}
