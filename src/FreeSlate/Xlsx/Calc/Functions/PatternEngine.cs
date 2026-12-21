namespace FreeSlate.Xlsx.Calc;

// Matching a pattern read by PcreParser the way PCRE2 does: a backtracking machine over the pattern compiled to a
// list of steps, with the choices it may return to on a stack of its own (no recursion, so a long text cannot
// overflow the stack of WebAssembly). Like PCRE2 it gives up after a number of steps and the function's result is
// then #VALUE!, as Excel's is.

/// <summary>A match gave up: too many steps, a recursion that does not move on, a start inside a surrogate pair.</summary>
sealed class PcreRunaway(string reason) : Exception(reason);

enum PcreCode : byte
{
    Char, Set, Dot, DotAll, Repeat, Split, Jump, Open, Close, LoopMark, LoopNext, AtomicStart, AtomicEnd,
    LookStart, LookEnd, Back, AtOrigin, Backref, Call, IfGroup, IfRecursion, Keep, Accept, Fail,
    Commit, Prune, Skip, SkipTo, Then, Mark, Start, End, EndOrNewline, LineStart, LineEnd, StartOffset,
    WordBoundary, NotWordBoundary, LineBreak, Cluster, Match,
}

sealed class PcreOp(PcreCode code)
{
    public readonly PcreCode Code = code;
    public int A, B, C;
    public PcreSet? Set;
    public PcreOp? Item;
    public int[]? Groups;
    public string? Name;
    public bool Flag, Restrict, Negative, Behind, Loose;
    public PcreMode Mode;
}

/// <summary>A pattern compiled: its steps and what the search needs besides.</summary>
sealed class PcreProgram
{
    public required PcreOp[] Ops;
    public required PcrePattern Pattern;
    public int Groups;

    /// <summary>Where each group's steps begin, after its Open; for subroutine calls.</summary>
    public required int[] Bodies;

    /// <summary>The size of the machine's slots: captures, the starts of open groups, registers.</summary>
    public int Slots;

    /// <summary>What a search may skip.</summary>
    public required PcreStart Start;

    public int Pending(int group) => 2 * (Groups + 1) + group;
}

/// <summary>A match: where it is reported to begin (after \K) and end, and the groups' captures.</summary>
sealed class PcreMatch(int start, int end, int[] groups, string? mark)
{
    public readonly int Start = start, End = end;

    /// <summary>Start and end of each group, from group 1 on at 2 and 3; -1 where a group took no part.</summary>
    public readonly int[] Groups = groups;

    public readonly string? Mark = mark;

    public bool IsSet(int group) => Groups[2 * group + 1] >= 0;

    public string Group(string subject, int group) =>
        IsSet(group) ? subject[Groups[2 * group]..Groups[2 * group + 1]] : "";
}

sealed class PcreCompiler
{
    readonly List<PcreOp> ops = [];
    readonly PcrePattern pattern;
    readonly int[] bodies;
    readonly Dictionary<int, PcreGroup> groupNodes = [];
    readonly HashSet<PcreAlternation> thenTargets = [];
    readonly List<PcreAlternation> alternations = [];
    readonly List<int> openCaptures = [];
    readonly List<PcreOp> calls = [];
    int registers;
    int alternationIds;

    /// <summary>The most steps a pattern may compile to; PCRE2 refuses a pattern too large as well.</summary>
    const int LargestProgram = 1 << 22;

    PcreCompiler(PcrePattern pattern)
    {
        this.pattern = pattern;
        bodies = new int[pattern.Groups + 1];
        Array.Fill(bodies, -1);
    }

    public static PcreProgram Compile(PcrePattern pattern)
    {
        var compiler = new PcreCompiler(pattern);
        compiler.Collect(pattern.Root, null);
        compiler.CheckLookbehinds(pattern.Root);
        compiler.Emit(pattern.Root);
        compiler.Add(PcreCode.Match);
        compiler.bodies[0] = 0;
        foreach (var call in compiler.calls)
            call.B = call.A == 0 ? 0 : compiler.bodies[call.A];
        var groups = pattern.Groups;
        var program = new PcreProgram
        {
            Ops = [.. compiler.ops],
            Pattern = pattern,
            Groups = groups,
            Bodies = compiler.bodies,
            Start = PcreStart.Of(pattern),
        };
        program.Slots = 3 * (groups + 1) + compiler.registers;
        return program;
    }

    PcreOp Add(PcreCode code)
    {
        if (ops.Count >= LargestProgram)
            throw new PcreRefused("regular expression is too large");
        var op = new PcreOp(code);
        ops.Add(op);
        return op;
    }

    int Here => ops.Count;

    /// <summary>Notes each group's node and the alternations a (*THEN) goes back to.</summary>
    void Collect(PcreNode node, PcreAlternation? alternation)
    {
        switch (node)
        {
            case PcreSequence sequence:
                foreach (var item in sequence.Items)
                    Collect(item, alternation);
                break;
            case PcreAlternation alt:
                foreach (var branch in alt.Branches)
                    Collect(branch, alt);
                break;
            case PcreGroup group:
                if (group.Kind == PcreGroupKind.Capture)
                    groupNodes.TryAdd(group.Number, group);
                Collect(group.Body, group.IsLook ? null : alternation);
                break;
            case PcreRepeat repeat:
                Collect(repeat.Body, alternation);
                break;
            case PcreConditional conditional:
                if (conditional.Assertion != null)
                    Collect(conditional.Assertion, alternation);
                Collect(conditional.Yes, alternation);
                if (conditional.No != null)
                    Collect(conditional.No, alternation);
                break;
            case PcreVerb { Kind: PcreVerbKind.Then }:
                if (alternation != null)
                    thenTargets.Add(alternation);
                break;
        }
    }

    // ----------------------------------------------------------------------------------------------------------
    // Lengths, for lookbehinds: each branch of one must be of bounded length, 255 characters at most where its
    // length varies (measured: a{1,256} and a+ are refused in a lookbehind, (a)(?&lt;=\1) is taken).

    const int Unbounded = int.MaxValue;

    void CheckLookbehinds(PcreNode node)
    {
        switch (node)
        {
            case PcreSequence sequence:
                foreach (var item in sequence.Items)
                    CheckLookbehinds(item);
                break;
            case PcreAlternation alt:
                foreach (var branch in alt.Branches)
                    CheckLookbehinds(branch);
                break;
            case PcreGroup group:
                if (group.IsLook && Contains<PcreKeep>(group.Body))
                    throw new PcreRefused("\\K is not allowed in lookarounds");
                if (group.IsBehind)
                    foreach (var branch in Branches(group.Body))
                    {
                        var (min, max) = Length(branch, 0);
                        if (max == Unbounded || min != max && max > 255 || max > 65535)
                            throw new PcreRefused("length of lookbehind assertion is not limited");
                    }
                CheckLookbehinds(group.Body);
                break;
            case PcreRepeat repeat:
                CheckLookbehinds(repeat.Body);
                break;
            case PcreConditional conditional:
                if (conditional.Assertion != null)
                    CheckLookbehinds(conditional.Assertion);
                CheckLookbehinds(conditional.Yes);
                if (conditional.No != null)
                    CheckLookbehinds(conditional.No);
                break;
        }
    }

    static List<PcreNode> Branches(PcreNode body) => body is PcreAlternation alt ? alt.Branches : [body];

    static bool Contains<T>(PcreNode node) where T : PcreNode => node switch
    {
        T => true,
        PcreSequence sequence => sequence.Items.Any(Contains<T>),
        PcreAlternation alt => alt.Branches.Any(Contains<T>),
        PcreGroup group => Contains<T>(group.Body),
        PcreRepeat repeat => Contains<T>(repeat.Body),
        PcreConditional conditional => conditional.Assertion != null && Contains<T>(conditional.Assertion)
            || Contains<T>(conditional.Yes) || conditional.No != null && Contains<T>(conditional.No),
        _ => false,
    };

    /// <summary>The fewest and most characters a part matches; depth guards against groups calling themselves.</summary>
    (int Min, int Max) Length(PcreNode node, int depth)
    {
        if (depth > 50)
            return (0, Unbounded);
        switch (node)
        {
            case PcreLiteral or PcreClass or PcreDot:
                return (1, 1);
            case PcreSequence sequence:
            {
                long min = 0, max = 0;
                foreach (var item in sequence.Items)
                {
                    var (a, b) = Length(item, depth);
                    min += a;
                    max = max == Unbounded || b == Unbounded ? Unbounded : max + b;
                }
                return ((int)Math.Min(min, Unbounded), (int)Math.Min(max, Unbounded));
            }
            case PcreAlternation alt:
            {
                var (min, max) = (Unbounded, 0);
                foreach (var branch in alt.Branches)
                {
                    var (a, b) = Length(branch, depth);
                    (min, max) = (Math.Min(min, a), Math.Max(max, b));
                }
                return (min, max);
            }
            case PcreGroup group:
                return group.IsLook ? (0, 0) : Length(group.Body, depth);
            case PcreRepeat repeat:
            {
                var (a, b) = Length(repeat.Body, depth);
                var min = (int)Math.Min((long)a * repeat.Min, Unbounded);
                var max = repeat.Max < 0 ? (b == 0 ? 0 : Unbounded)
                    : b == Unbounded ? Unbounded : (int)Math.Min((long)b * repeat.Max, Unbounded);
                return (min, max);
            }
            case PcreBackreference reference:
            {
                var (min, max) = (Unbounded, 0);
                foreach (var number in reference.Groups)
                {
                    var (a, b) = groupNodes.TryGetValue(number, out var group) ? Length(group.Body, depth + 1) : (0, Unbounded);
                    (min, max) = (Math.Min(min, a), Math.Max(max, b));
                }
                return (min == Unbounded ? 0 : min, max);
            }
            case PcreCall call:
                if (call.Number == 0)
                    return (0, Unbounded);
                return groupNodes.TryGetValue(call.Number, out var called) ? Length(called.Body, depth + 1) : (0, Unbounded);
            case PcreConditional conditional:
            {
                var yes = Length(conditional.Yes, depth);
                (int Min, int Max) no = conditional.No != null ? Length(conditional.No, depth) : (0, 0);
                if (conditional.Kind == PcreConditionKind.Define)
                    return (0, 0);
                return (Math.Min(yes.Min, no.Min), Math.Max(yes.Max, no.Max));
            }
            case PcreLineBreak:
                return (1, 2);
            case PcreCluster:
                return (1, Unbounded);
            default:
                return (0, 0);
        }
    }

    // ----------------------------------------------------------------------------------------------------------
    // Emitting the steps.

    void Emit(PcreNode node)
    {
        switch (node)
        {
            case PcreLiteral literal:
                Add(PcreCode.Char).A = literal.Char;
                break;
            case PcreClass @class:
                Add(PcreCode.Set).Set = @class.Set;
                break;
            case PcreDot dot:
                Add(dot.All ? PcreCode.DotAll : PcreCode.Dot);
                break;
            case PcreSequence sequence:
                foreach (var item in sequence.Items)
                    Emit(item);
                break;
            case PcreAlternation alt:
                EmitAlternation(alt);
                break;
            case PcreGroup group:
                EmitGroup(group);
                break;
            case PcreRepeat repeat:
                EmitRepeat(repeat);
                break;
            case PcreAnchor anchor:
                Add(anchor.Kind switch
                {
                    PcreAnchorKind.Start => PcreCode.Start,
                    PcreAnchorKind.End => PcreCode.End,
                    PcreAnchorKind.EndOrNewline => PcreCode.EndOrNewline,
                    PcreAnchorKind.LineStart => PcreCode.LineStart,
                    PcreAnchorKind.LineEnd => PcreCode.LineEnd,
                    PcreAnchorKind.StartOffset => PcreCode.StartOffset,
                    PcreAnchorKind.WordBoundary => PcreCode.WordBoundary,
                    _ => PcreCode.NotWordBoundary,
                }).Flag = anchor.Ascii;
                break;
            case PcreBackreference reference:
            {
                var op = Add(PcreCode.Backref);
                op.Groups = reference.Groups;
                op.Flag = reference.Caseless;
                op.Restrict = reference.Restrict;
                break;
            }
            case PcreCall call:
            {
                var op = Add(PcreCode.Call);
                op.A = call.Number;
                calls.Add(op);
                break;
            }
            case PcreConditional conditional:
                EmitConditional(conditional);
                break;
            case PcreKeep:
                Add(PcreCode.Keep);
                break;
            case PcreVerb verb:
                EmitVerb(verb);
                break;
            case PcreLineBreak lineBreak:
                Add(PcreCode.LineBreak).Flag = lineBreak.CrLfOnly;
                break;
            case PcreCluster:
                Add(PcreCode.Cluster);
                break;
        }
    }

    void EmitAlternation(PcreAlternation alt)
    {
        var id = -1;
        if (thenTargets.Contains(alt))
        {
            id = alternationIds++;
            Add(PcreCode.Mark).A = -2 - id;
        }
        alternations.Add(alt);
        var jumps = new List<PcreOp>();
        for (var i = 0; i < alt.Branches.Count; i++)
        {
            PcreOp? split = null;
            if (i < alt.Branches.Count - 1)
            {
                split = Add(PcreCode.Split);
                split.A = Here;
                split.C = id;
            }
            EmitBranch(alt.Branches[i], id);
            if (split != null)
            {
                jumps.Add(Add(PcreCode.Jump));
                split.B = Here;
            }
        }
        foreach (var jump in jumps)
            jump.A = Here;
        alternations.RemoveAt(alternations.Count - 1);
    }

    int currentAlternation = -1;

    void EmitBranch(PcreNode branch, int id)
    {
        var saved = currentAlternation;
        currentAlternation = id;
        Emit(branch);
        currentAlternation = saved;
    }

    void EmitGroup(PcreGroup group)
    {
        switch (group.Kind)
        {
            case PcreGroupKind.Plain:
                Emit(group.Body);
                return;
            case PcreGroupKind.Capture:
            {
                Add(PcreCode.Open).A = group.Number;
                if (bodies[group.Number] < 0)
                    bodies[group.Number] = Here;
                openCaptures.Add(group.Number);
                Emit(group.Body);
                openCaptures.RemoveAt(openCaptures.Count - 1);
                Add(PcreCode.Close).A = group.Number;
                return;
            }
            case PcreGroupKind.Atomic:
            {
                var register = Register();
                Add(PcreCode.AtomicStart).A = register;
                Emit(group.Body);
                Add(PcreCode.AtomicEnd).A = register;
                return;
            }
        }
        var start = Add(PcreCode.LookStart);
        start.Negative = group.IsNegative;
        start.Behind = group.IsBehind;
        start.Loose = group.Kind is PcreGroupKind.LooseAhead or PcreGroupKind.LooseBehind;
        start.C = -1;
        EmitLookBody(group);
        start.B = Here;
    }

    /// <summary>An assertion's body and its end; a lookbehind's branches each step back by their length first.</summary>
    void EmitLookBody(PcreGroup group)
    {
        var savedCaptures = openCaptures.ToArray();
        openCaptures.Clear();
        var savedAlternation = currentAlternation;
        currentAlternation = -1;
        if (!group.IsBehind)
            Emit(group.Body);
        else
        {
            var branches = Branches(group.Body);
            var jumps = new List<PcreOp>();
            for (var i = 0; i < branches.Count; i++)
            {
                PcreOp? split = null;
                if (i < branches.Count - 1)
                {
                    split = Add(PcreCode.Split);
                    split.A = Here;
                    split.C = -1;
                }
                var (min, max) = Length(branches[i], 0);
                var back = Add(PcreCode.Back);
                (back.A, back.B) = (min, max);
                Emit(branches[i]);
                Add(PcreCode.AtOrigin);
                if (split != null)
                {
                    jumps.Add(Add(PcreCode.Jump));
                    split.B = Here;
                }
            }
            foreach (var jump in jumps)
                jump.A = Here;
        }
        Add(PcreCode.LookEnd);
        currentAlternation = savedAlternation;
        openCaptures.AddRange(savedCaptures);
    }

    int Register() => registers++;

    void EmitRepeat(PcreRepeat repeat)
    {
        if (repeat.Max == 0)
        {
            // Never matched, but its groups may still be called.
            if (Contains<PcreGroup>(repeat.Body))
            {
                var jump = Add(PcreCode.Jump);
                Emit(repeat.Body);
                jump.A = Here;
            }
            return;
        }
        if (repeat.Body is PcreLiteral or PcreClass or PcreDot)
        {
            if (repeat.Min == 1 && repeat.Max == 1)
            {
                Emit(repeat.Body);
                return;
            }
            var op = Add(PcreCode.Repeat);
            op.Item = Single(repeat.Body);
            (op.A, op.B, op.Mode) = (repeat.Min, repeat.Max, repeat.Mode);
            return;
        }
        if (repeat.Mode == PcreMode.Possessive)
        {
            var register = Register();
            Add(PcreCode.AtomicStart).A = register;
            EmitRepeat(new PcreRepeat(repeat.Body, repeat.Min, repeat.Max, PcreMode.Greedy));
            Add(PcreCode.AtomicEnd).A = register;
            return;
        }
        var lazy = repeat.Mode == PcreMode.Lazy;
        for (var i = 0; i < repeat.Min; i++)
            Emit(repeat.Body);
        if (repeat.Max < 0)
        {
            // An unlimited loop; an iteration that matched nothing ends it, as in PCRE2.
            var register = Register();
            var loop = Here;
            var split = Add(PcreCode.Split);
            split.C = -1;
            var body = Here;
            Add(PcreCode.LoopMark).A = register;
            Emit(repeat.Body);
            var next = Add(PcreCode.LoopNext);
            (next.A, next.B) = (register, loop);
            next.C = Here;
            (split.A, split.B) = lazy ? (Here, body) : (body, Here);
            return;
        }
        var splits = new List<PcreOp>();
        for (var i = repeat.Min; i < repeat.Max; i++)
        {
            var split = Add(PcreCode.Split);
            split.C = -1;
            splits.Add(split);
            var body = Here;
            Emit(repeat.Body);
            split.A = body;
        }
        foreach (var split in splits)
        {
            if (lazy)
                (split.A, split.B) = (Here, split.A);
            else
                split.B = Here;
        }
    }

    static PcreOp Single(PcreNode node) => node switch
    {
        PcreLiteral literal => new PcreOp(PcreCode.Char) { A = literal.Char },
        PcreClass @class => new PcreOp(PcreCode.Set) { Set = @class.Set },
        PcreDot dot => new PcreOp(dot.All ? PcreCode.DotAll : PcreCode.Dot),
        _ => throw new InvalidOperationException(),
    };

    void EmitConditional(PcreConditional conditional)
    {
        switch (conditional.Kind)
        {
            case PcreConditionKind.Define:
            {
                var jump = Add(PcreCode.Jump);
                Emit(conditional.Yes);
                jump.A = Here;
                return;
            }
            case PcreConditionKind.Fixed:
            {
                if (conditional.Holds)
                {
                    Emit(conditional.Yes);
                    if (conditional.No != null)
                    {
                        var jump = Add(PcreCode.Jump);
                        Emit(conditional.No);
                        jump.A = Here;
                    }
                }
                else
                {
                    var jump = Add(PcreCode.Jump);
                    Emit(conditional.Yes);
                    jump.A = Here;
                    if (conditional.No != null)
                        Emit(conditional.No);
                }
                return;
            }
        }
        PcreOp test;
        if (conditional.Kind == PcreConditionKind.Assertion)
        {
            var assertion = conditional.Assertion!;
            test = Add(PcreCode.LookStart);
            test.Negative = assertion.IsNegative;
            test.Behind = assertion.IsBehind;
            test.Loose = false;
            EmitLookBody(assertion);
            test.B = Here;
        }
        else if (conditional.Kind == PcreConditionKind.Group)
        {
            test = Add(PcreCode.IfGroup);
            test.Groups = conditional.Groups;
        }
        else
        {
            test = Add(PcreCode.IfRecursion);
            test.A = conditional.Number;
        }
        Emit(conditional.Yes);
        var end = Add(PcreCode.Jump);
        test.C = Here;
        if (conditional.No != null)
            Emit(conditional.No);
        end.A = Here;
        if (test.Code != PcreCode.LookStart)
            test.B = test.C;
    }

    void EmitVerb(PcreVerb verb)
    {
        switch (verb.Kind)
        {
            case PcreVerbKind.Accept:
                Add(PcreCode.Accept).Groups = [.. openCaptures];
                break;
            case PcreVerbKind.Fail:
                Add(PcreCode.Fail);
                break;
            case PcreVerbKind.Commit:
                Add(PcreCode.Commit);
                break;
            case PcreVerbKind.Prune:
                if (verb.Name != null)
                    Add(PcreCode.Mark).Name = verb.Name;
                Add(PcreCode.Prune);
                break;
            case PcreVerbKind.Skip:
                if (verb.Name != null)
                    Add(PcreCode.SkipTo).Name = verb.Name;
                else
                    Add(PcreCode.Skip);
                break;
            case PcreVerbKind.Then:
                if (verb.Name != null)
                    Add(PcreCode.Mark).Name = verb.Name;
                Add(PcreCode.Then).A = currentAlternation;
                break;
            case PcreVerbKind.Mark:
                Add(PcreCode.Mark).Name = verb.Name;
                break;
        }
    }
}

/// <summary>A call or an assertion being matched, innermost first; kept in the choices so returning to one restores it.</summary>
sealed class PcreFrame(PcreFrame? parent)
{
    public readonly PcreFrame? Parent = parent;
    public PcreOp? Look;
    public int Group = -1;
    public int Return;

    /// <summary>For a call where it began; for an assertion the place it looks from.</summary>
    public int Entry;

    public int[]? Saved;
    public int Barrier;

    public bool IsCall => Look == null;
}

enum PcreEntryKind : byte { Choice, Greedy, Lazy, Back, Undo, UndoAll, UndoKeep, UndoMark, Barrier, CallBarrier, AltStart, Verb }

struct PcreEntry
{
    public PcreEntryKind Kind;
    public int Pc, Pos, A, B;
    public object? O;
    public string? S;
}

/// <summary>Matches a compiled pattern against one text.</summary>
sealed class PcreMachine
{
    /// <summary>
    /// The choices a match tried at one place may go back to before it gives up, as it does at PCRE2's match limit
    /// (10,000,000 of PCRE2's own steps, counted otherwise). Set between the cases measured where Excel gives up and
    /// where it does not (choices counted here): ^(a|aa)+$ on 25 a's and a b is FALSE (635,619), on 26 #VALUE!
    /// (1,028,455); (a|a)+$ on 17 a's and a c FALSE (524,285), on 18 #VALUE! (1,048,573); ^(a+)+$ on 18 a's and a "!"
    /// FALSE (458,750), on 19 #VALUE! (917,502); ^(a*)*$ on 18 a's and a "!" FALSE (655,359).
    /// </summary>
    public const long Limit = 800_000;

    /// <summary>
    /// The choices all matches in one text may go back to, over all places tried. Not Excel's: PCRE2 limits each place
    /// alone, so a pattern that nearly runs into the limit at every place of a long text keeps Excel busy for minutes;
    /// here it gives up after some seconds instead, with the result of a runaway pattern (#VALUE!).
    /// </summary>
    public const long Budget = 100_000_000;

    /// <summary>
    /// PCRE2 looks for the required code unit only when fewer than these many code units are left from where a match
    /// is tried, a thousand times as many where the pattern is not anchored (measured: ^(a+)+b on 1998 a's and a c is
    /// FALSE, on 1999 #VALUE!; (a+)+b on 32,000 a's and a c is FALSE).
    /// </summary>
    const int RequiredWithin = 2000;

    readonly PcreProgram program;
    readonly PcreOp[] ops;
    readonly string s;
    readonly int length;
    readonly int[] slots;
    PcreEntry[] stack = new PcreEntry[32];
    int top;
    PcreFrame? frames;
    int pos, pc, keep;
    string? mark;
    long steps, spent;
    readonly long limit;
    int startOffset, attemptStart;
    bool notEmptyAtStart;
    readonly bool notEmpty;
    readonly PcreNewline newline;

    enum Verdict { NoMatch, Commit, Prune, Skip }

    Verdict verdict;
    int skipTo;

    public PcreMachine(PcreProgram program, string subject)
    {
        this.program = program;
        ops = program.Ops;
        s = subject;
        length = subject.Length;
        slots = new int[program.Slots];
        newline = program.Pattern.Newline;
        notEmpty = program.Pattern.NotEmpty;
        limit = program.Pattern.MatchLimit > 0 ? Math.Min(program.Pattern.MatchLimit, Limit) : Limit;
    }

    /// <summary>
    /// The first match from a place on, as pcre2_match finds it: tried at each place in turn (a pair of surrogates
    /// as one, never between the CR and LF of a newline unless the pattern names CR or LF), only there when anchored;
    /// places where no match can start are passed over as PCRE2 passes them over (see <see cref="PcreStart"/>).
    /// </summary>
    public PcreMatch? Search(int from, bool anchored, bool notEmptyAtStart)
    {
        if (from < length && char.IsLowSurrogate(s[from]) && from > 0 && char.IsHighSurrogate(s[from - 1]))
            throw new PcreRunaway("a start inside a surrogate pair");
        startOffset = from;
        this.notEmptyAtStart = notEmptyAtStart || program.Pattern.NotEmptyAtStart;
        var known = program.Start;
        anchored |= known.Anchored;
        var requiredAt = from - 1;
        var start = from;
        while (true)
        {
            if (!anchored)
            {
                if (known.First >= 0)
                {
                    while (start < length && s[start] != known.First && s[start] != known.First2)
                        start++;
                    if (start >= length)
                        return null;
                }
                else if (known.StartLine && start > startOffset)
                {
                    while (start < length && !WasNewline(start))
                        start++;
                    if (start < length && newline is PcreNewline.Any or PcreNewline.AnyCrLf && s[start - 1] == '\r' && s[start] == '\n')
                        start++;
                }
            }
            if (length - start < known.MinLength)
                return null;
            if (known.Required >= 0)
            {
                var p = start + (known.First >= 0 ? 1 : 0);
                var left = length - start;
                if (p > requiredAt && (left < RequiredWithin || !anchored && left < RequiredWithin * 1000))
                {
                    while (p < length && s[p] != known.Required && s[p] != known.Required2)
                        p++;
                    if (p >= length)
                        return null;
                    requiredAt = p;
                }
            }
            if (Attempt(start))
                return new PcreMatch(keep, pos, slots[..(2 * (program.Groups + 1))], mark);
            if (anchored || verdict == Verdict.Commit || start >= length)
                return null;
            var next = start + (char.IsHighSurrogate(s[start]) && start + 1 < length && char.IsLowSurrogate(s[start + 1]) ? 2 : 1);
            if (verdict == Verdict.Skip && skipTo > start)
                next = skipTo;
            if (next > startOffset && next < length && s[next - 1] == '\r' && s[next] == '\n' && !program.Pattern.HasCrOrLf
                && newline is PcreNewline.Any or PcreNewline.AnyCrLf or PcreNewline.CrLf)
                next++;
            start = next;
        }
    }

    // ----------------------------------------------------------------------------------------------------------

    void Push(PcreEntryKind kind, int pc, int pos, int a = 0, int b = 0, object? o = null, string? name = null)
    {
        if (top == stack.Length)
            Array.Resize(ref stack, stack.Length * 2);
        ref var e = ref stack[top++];
        (e.Kind, e.Pc, e.Pos, e.A, e.B, e.O, e.S) = (kind, pc, pos, a, b, o, name);
    }

    void Set(int slot, int value)
    {
        Push(PcreEntryKind.Undo, 0, 0, slot, slots[slot]);
        slots[slot] = value;
    }

    void Count()
    {
        if (++steps > limit)
            throw new PcreRunaway("the match limit");
        if (++spent > Budget)
            throw new PcreRunaway("the choices a text may cost");
    }

    /// <summary>The code point at a place and its length in code units.</summary>
    int Point(int at, out int size)
    {
        int c = s[at];
        if (char.IsHighSurrogate((char)c) && at + 1 < length && char.IsLowSurrogate(s[at + 1]))
        {
            size = 2;
            return char.ConvertToUtf32((char)c, s[at + 1]);
        }
        size = 1;
        return c;
    }

    int Before(int at) => at >= 2 && char.IsLowSurrogate(s[at - 1]) && char.IsHighSurrogate(s[at - 2]) ? at - 2 : at - 1;

    bool One(PcreOp item, int at, out int next)
    {
        next = at;
        if (at >= length)
            return false;
        var c = Point(at, out var size);
        var ok = item.Code switch
        {
            PcreCode.Char => c == item.A,
            PcreCode.Set => item.Set!.Contains(c),
            PcreCode.Dot => !IsNewlineAt(at, out _),
            _ => true,
        };
        next = at + size;
        return ok;
    }

    /// <summary>Whether a newline of the pattern's convention begins at a place, and its length.</summary>
    bool IsNewlineAt(int at, out int size)
    {
        size = 1;
        if (at >= length)
            return false;
        var c = s[at];
        switch (newline)
        {
            case PcreNewline.Lf:
                return c == '\n';
            case PcreNewline.Cr:
                return c == '\r';
            case PcreNewline.Nul:
                return c == '\0';
            case PcreNewline.CrLf:
                size = 2;
                return c == '\r' && at + 1 < length && s[at + 1] == '\n';
            case PcreNewline.Any:
                if (c is '\v' or '\f' or '\u0085' or '\u2028' or '\u2029')
                    return true;
                goto default;
            default:
                if (c == '\r' && at + 1 < length && s[at + 1] == '\n')
                    size = 2;
                return c is '\r' or '\n';
        }
    }

    /// <summary>Whether a newline of the pattern's convention ends right before a place.</summary>
    bool WasNewline(int at)
    {
        if (at <= 0)
            return false;
        var c = s[at - 1];
        return newline switch
        {
            PcreNewline.Lf => c == '\n',
            PcreNewline.Cr => c == '\r',
            PcreNewline.Nul => c == '\0',
            PcreNewline.CrLf => c == '\n' && at >= 2 && s[at - 2] == '\r',
            PcreNewline.Any => c is '\r' or '\n' or '\v' or '\f' or '\u0085' or '\u2028' or '\u2029',
            _ => c is '\r' or '\n',
        };
    }

    bool IsWord(int at, bool before, bool ascii)
    {
        if (before ? at <= 0 : at >= length)
            return false;
        var c = before ? Point(Before(at), out _) : Point(at, out _);
        return (ascii ? PcreUnicode.AsciiWord : PcreUnicode.Word).Contains(c);
    }

    // ----------------------------------------------------------------------------------------------------------
    // One attempt at one place.

    bool Attempt(int start)
    {
        (pos, pc, frames, top, keep, mark, attemptStart) = (start, 0, null, 0, start, null, start);
        // PCRE2 counts toward its limit anew at each place it starts from (measured: (a|a)+$ on 17 a's and a c is
        // FALSE, on 17 a's, a c, 17 a's and a c as well).
        steps = 0;
        Array.Fill(slots, -1);
        verdict = Verdict.NoMatch;
        while (true)
        {
            if (Step())
                continue;
            if (pc < 0)
                return true;
            if (!Backtrack())
                return false;
        }
    }

    /// <summary>Takes one step; false where it fails (or, with pc below zero, where the match is complete).</summary>
    bool Step()
    {
        var op = ops[pc];
        switch (op.Code)
        {
            case PcreCode.Char:
            case PcreCode.Set:
            case PcreCode.Dot:
            case PcreCode.DotAll:
                if (!One(op, pos, out var next))
                    return false;
                pos = next;
                pc++;
                return true;
            case PcreCode.Repeat:
                return Repeat(op);
            case PcreCode.Split:
                Push(PcreEntryKind.Choice, op.B, pos, op.C, 0, frames);
                Count();
                pc = op.A;
                return true;
            case PcreCode.Jump:
                pc = op.A;
                return true;
            case PcreCode.Open:
                Set(program.Pending(op.A), pos);
                pc++;
                return true;
            case PcreCode.Close:
                if (frames is { IsCall: true } call && call.Group == op.A)
                {
                    Return(call);
                    return true;
                }
                Set(2 * op.A, slots[program.Pending(op.A)]);
                Set(2 * op.A + 1, pos);
                pc++;
                return true;
            case PcreCode.LoopMark:
                Set(Register(op.A), pos);
                pc++;
                return true;
            case PcreCode.LoopNext:
                pc = slots[Register(op.A)] == pos ? op.C : op.B;
                return true;
            case PcreCode.AtomicStart:
                Set(Register(op.A), top + 1);
                Push(PcreEntryKind.Barrier, 0, pos, 0);
                pc++;
                return true;
            case PcreCode.AtomicEnd:
                Cut(slots[Register(op.A)], false);
                pc++;
                return true;
            case PcreCode.LookStart:
            {
                var frame = new PcreFrame(frames) { Look = op, Entry = pos, Barrier = top };
                Push(PcreEntryKind.Barrier, 0, pos, 1, 0, frame);
                frames = frame;
                pc++;
                return true;
            }
            case PcreCode.LookEnd:
                return LookMatched(frames!);
            case PcreCode.Back:
            {
                var origin = frames!.Entry;
                var (at, k) = (origin, 0);
                while (k < op.B && at > 0)
                {
                    at = Before(at);
                    k++;
                }
                if (k < op.A)
                    return false;
                if (k > op.A)
                    Push(PcreEntryKind.Back, pc + 1, origin, k, op.A, frames);
                pos = at;
                pc++;
                return true;
            }
            case PcreCode.AtOrigin:
                if (pos != frames!.Entry)
                    return false;
                pc++;
                return true;
            case PcreCode.Backref:
                return Backreference(op);
            case PcreCode.Call:
            {
                for (var f = frames; f != null; f = f.Parent)
                    if (f.IsCall && f.Group == op.A)
                    {
                        if (f.Entry == pos)
                            throw new PcreRunaway("recursion at the same place");
                        break;
                    }
                var frame = new PcreFrame(frames) { Group = op.A, Return = pc + 1, Entry = pos, Saved = (int[])slots.Clone(), Barrier = top };
                Push(PcreEntryKind.CallBarrier, 0, pos, 0, 0, frame);
                frames = frame;
                Count();
                pc = op.B;
                return true;
            }
            case PcreCode.IfGroup:
            {
                var set = false;
                foreach (var group in op.Groups!)
                    set |= slots[2 * group + 1] >= 0;
                pc = set ? pc + 1 : op.C;
                return true;
            }
            case PcreCode.IfRecursion:
            {
                var f = frames;
                while (f != null && !f.IsCall)
                    f = f.Parent;
                var holds = f != null && (op.A < 0 || f.Group == op.A);
                pc = holds ? pc + 1 : op.C;
                return true;
            }
            case PcreCode.Keep:
                Push(PcreEntryKind.UndoKeep, 0, 0, keep);
                keep = pos;
                pc++;
                return true;
            case PcreCode.Accept:
                return Accept(op);
            case PcreCode.Fail:
                return false;
            case PcreCode.Commit:
            case PcreCode.Prune:
            case PcreCode.Skip:
            case PcreCode.SkipTo:
            case PcreCode.Then:
                Push(PcreEntryKind.Verb, 0, pos, (int)op.Code, op.A, frames, op.Name);
                pc++;
                return true;
            case PcreCode.Mark:
                if (op.Name == null)
                {
                    // The start of an alternation a (*THEN) goes back to.
                    Push(PcreEntryKind.AltStart, 0, pos, -2 - op.A);
                    pc++;
                    return true;
                }
                Push(PcreEntryKind.UndoMark, 0, pos, 0, 0, mark, op.Name);
                mark = op.Name;
                pc++;
                return true;
            case PcreCode.Start:
                if (pos != 0)
                    return false;
                pc++;
                return true;
            case PcreCode.End:
                if (pos != length)
                    return false;
                pc++;
                return true;
            case PcreCode.EndOrNewline:
                if (pos != length && !(IsNewlineAt(pos, out var size) && pos + size == length))
                    return false;
                pc++;
                return true;
            case PcreCode.LineStart:
                if (pos != 0 && !WasNewline(pos))
                    return false;
                pc++;
                return true;
            case PcreCode.LineEnd:
                if (pos != length && !IsNewlineAt(pos, out _))
                    return false;
                pc++;
                return true;
            case PcreCode.StartOffset:
                if (pos != startOffset)
                    return false;
                pc++;
                return true;
            case PcreCode.WordBoundary:
            case PcreCode.NotWordBoundary:
            {
                var boundary = IsWord(pos, true, op.Flag) != IsWord(pos, false, op.Flag);
                if (boundary != (op.Code == PcreCode.WordBoundary))
                    return false;
                pc++;
                return true;
            }
            case PcreCode.LineBreak:
            {
                if (pos >= length)
                    return false;
                var c = s[pos];
                if (c == '\r')
                    pos += pos + 1 < length && s[pos + 1] == '\n' ? 2 : 1;
                else if (c == '\n' || !op.Flag && c is '\v' or '\f' or '\u0085' or '\u2028' or '\u2029')
                    pos++;
                else
                    return false;
                pc++;
                return true;
            }
            case PcreCode.Cluster:
                if (pos >= length)
                    return false;
                pos = ClusterEnd(pos);
                pc++;
                return true;
            case PcreCode.Match:
                return Matched();
        }
        return false;
    }

    int Register(int register) => 3 * (program.Groups + 1) + register;

    bool Matched()
    {
        if (frames is { IsCall: true, Group: 0 } call)
        {
            Return(call);
            return true;
        }
        if (keep == pos && (notEmpty || notEmptyAtStart && keep == startOffset))
            return false;
        slots[0] = keep;
        slots[1] = pos;
        pc = -1;
        return false;
    }

    void Return(PcreFrame call)
    {
        // Captures made within a subroutine call are undone when it returns (PCRE2 10.30 on).
        Push(PcreEntryKind.UndoAll, 0, 0, 0, 0, slots.Clone());
        call.Saved!.CopyTo(slots, 0);
        frames = call.Parent;
        pc = call.Return;
    }

    bool Repeat(PcreOp op)
    {
        var item = op.Item!;
        var (min, max) = (op.A, op.B);
        var at = pos;
        var count = 0;
        if (op.Mode == PcreMode.Lazy)
        {
            while (count < min)
            {
                if (!One(item, at, out var next))
                    return false;
                at = next;
                count++;
            }
            if (max < 0 || count < max)
            {
                Push(PcreEntryKind.Lazy, pc + 1, at, count, pc, frames);
                Count();
            }
            pos = at;
            pc++;
            return true;
        }
        while ((max < 0 || count < max) && One(item, at, out var further))
        {
            at = further;
            count++;
        }
        if (count < min)
            return false;
        if (op.Mode == PcreMode.Greedy && count > min)
        {
            Push(PcreEntryKind.Greedy, pc + 1, at, count, min, frames);
            Count();
        }
        pos = at;
        pc++;
        return true;
    }

    bool Backreference(PcreOp op)
    {
        foreach (var group in op.Groups!)
        {
            if (slots[2 * group + 1] < 0)
                continue;
            var (start, end) = (slots[2 * group], slots[2 * group + 1]);
            var at = pos;
            if (!op.Flag)
            {
                var count = end - start;
                if (at + count > length || string.CompareOrdinal(s, start, s, at, count) != 0)
                    return false;
                pos = at + count;
                pc++;
                return true;
            }
            var k = start;
            while (k < end)
            {
                if (at >= length)
                    return false;
                var a = Point(k, out var sizeA);
                var b = Point(at, out var sizeB);
                if (!PcreUnicode.SameCaseless(a, b, op.Restrict))
                    return false;
                k += sizeA;
                at += sizeB;
            }
            pos = at;
            pc++;
            return true;
        }
        // A reference to a group that took no part fails.
        return false;
    }

    /// <summary>An assertion's body matched.</summary>
    bool LookMatched(PcreFrame frame)
    {
        var op = frame.Look!;
        if (!op.Negative)
        {
            if (!op.Loose)
                Cut(frame.Barrier, true);
            (frames, pos, pc) = (frame.Parent, frame.Entry, op.B);
            return true;
        }
        Unwind(frame.Barrier);
        frames = frame.Parent;
        if (op.C < 0)
            return false;
        (pos, pc) = (frame.Entry, op.C);
        return true;
    }

    /// <summary>An assertion's body failed (its barrier was reached going back); true where matching goes on.</summary>
    bool LookFailed(PcreFrame frame)
    {
        var op = frame.Look!;
        frames = frame.Parent;
        if (op.Negative)
        {
            (pos, pc) = (frame.Entry, op.B);
            return true;
        }
        if (op.C < 0)
            return false;
        (pos, pc) = (frame.Entry, op.C);
        return true;
    }

    bool Accept(PcreOp op)
    {
        var frame = frames;
        if (frame is { IsCall: true })
        {
            Return(frame);
            return true;
        }
        foreach (var group in op.Groups!)
        {
            Set(2 * group, slots[program.Pending(group)]);
            Set(2 * group + 1, pos);
        }
        if (frame == null)
        {
            pc = ops.Length - 1;
            return Matched();
        }
        var look = frame.Look!;
        if (!look.Negative)
            return LookMatched(frame);
        if (look.C < 0)
        {
            Unwind(frame.Barrier);
            frames = frame.Parent;
            return false;
        }
        // In a negative condition: the condition is false, the captures stay.
        Cut(frame.Barrier, true);
        (frames, pos, pc) = (frame.Parent, frame.Entry, look.C);
        return true;
    }

    /// <summary>Drops the choices from a barrier on (and the barrier), keeping what undoes the changes made since.</summary>
    void Cut(int barrier, bool hideMarks)
    {
        var write = barrier;
        for (var read = barrier + 1; read < top; read++)
        {
            var kind = stack[read].Kind;
            if (kind is PcreEntryKind.Undo or PcreEntryKind.UndoAll or PcreEntryKind.UndoKeep or PcreEntryKind.UndoMark)
            {
                stack[write] = stack[read];
                if (hideMarks && kind == PcreEntryKind.UndoMark)
                    stack[write].Pos = -1;
                write++;
            }
        }
        top = write;
    }

    /// <summary>Goes back to a barrier (and past it), undoing the changes made since.</summary>
    void Unwind(int barrier)
    {
        while (top > barrier)
            Undo(ref stack[--top]);
    }

    void Undo(ref PcreEntry e)
    {
        switch (e.Kind)
        {
            case PcreEntryKind.Undo:
                slots[e.A] = e.B;
                break;
            case PcreEntryKind.UndoAll:
                ((int[])e.O!).CopyTo(slots, 0);
                break;
            case PcreEntryKind.UndoKeep:
                keep = e.A;
                break;
            case PcreEntryKind.UndoMark:
                mark = (string?)e.O;
                break;
        }
    }

    /// <summary>Goes back to the latest choice; false where there is none left (see <see cref="verdict"/>).</summary>
    bool Backtrack()
    {
        while (top > 0)
        {
            ref var e = ref stack[--top];
            switch (e.Kind)
            {
                case PcreEntryKind.Choice:
                    (pc, pos, frames) = (e.Pc, e.Pos, (PcreFrame?)e.O);
                    return true;
                case PcreEntryKind.Greedy:
                {
                    var at = Before(e.Pos);
                    var count = e.A - 1;
                    (pc, pos, frames) = (e.Pc, at, (PcreFrame?)e.O);
                    if (count > e.B)
                    {
                        e.Pos = at;
                        e.A = count;
                        top++;
                    }
                    Count();
                    return true;
                }
                case PcreEntryKind.Lazy:
                {
                    var repeat = ops[e.B];
                    if (!One(repeat.Item!, e.Pos, out var next))
                        break;
                    var count = e.A + 1;
                    (pc, pos, frames) = (e.Pc, next, (PcreFrame?)e.O);
                    if (repeat.B < 0 || count < repeat.B)
                    {
                        e.Pos = next;
                        e.A = count;
                        top++;
                    }
                    Count();
                    return true;
                }
                case PcreEntryKind.Back:
                {
                    var k = e.A - 1;
                    var at = e.Pos;
                    for (var i = 0; i < k; i++)
                        at = Before(at);
                    (pc, pos, frames) = (e.Pc, at, (PcreFrame?)e.O);
                    if (k > e.B)
                    {
                        e.A = k;
                        top++;
                    }
                    return true;
                }
                case PcreEntryKind.Barrier:
                    if (e.A == 1 && LookFailed((PcreFrame)e.O!))
                        return true;
                    break;
                case PcreEntryKind.Verb:
                    if (VerbReached(e, out var stop))
                        return true;
                    if (stop)
                        return false;
                    break;
                default:
                    Undo(ref e);
                    break;
            }
        }
        return false;
    }

    /// <summary>
    /// Going back reached a backtracking verb. Within a subroutine call COMMIT, PRUNE and SKIP make the call fail,
    /// within a negative assertion the assertion true, within the condition of a conditional group the condition
    /// false; elsewhere COMMIT ends the search, PRUNE this attempt, SKIP this attempt with the next at the place it
    /// was passed. THEN goes on with the next alternative of the alternation it is in.
    /// </summary>
    bool VerbReached(PcreEntry verb, out bool stop)
    {
        stop = false;
        var code = (PcreCode)verb.A;
        var frame = (PcreFrame?)verb.O;
        if (code == PcreCode.Then)
        {
            var id = verb.B;
            while (top > 0)
            {
                ref var e = ref stack[top - 1];
                if (id >= 0 && e.Kind == PcreEntryKind.Choice && e.A == id)
                    return Backtrack();
                if (id >= 0 && e.Kind == PcreEntryKind.AltStart && e.A == id)
                {
                    top--;
                    return false;
                }
                if (e.Kind is PcreEntryKind.Barrier && e.A == 1 || e.Kind == PcreEntryKind.CallBarrier)
                    return false;
                Undo(ref e);
                top--;
            }
            verdict = Verdict.Prune;
            stop = true;
            return false;
        }
        while (frame != null && frame.Look is { Negative: false } look && look.C < 0)
            frame = frame.Parent;
        if (frame != null)
        {
            if (frame.IsCall)
            {
                Unwind(frame.Barrier);
                return false;
            }
            Unwind(frame.Barrier);
            if (frame.Look!.Negative)
            {
                (frames, pos, pc) = (frame.Parent, frame.Entry, frame.Look.B);
                return true;
            }
            (frames, pos, pc) = (frame.Parent, frame.Entry, frame.Look.C);
            return true;
        }
        switch (code)
        {
            case PcreCode.Commit:
                verdict = Verdict.Commit;
                break;
            case PcreCode.Prune:
                verdict = Verdict.Prune;
                break;
            case PcreCode.Skip:
                (verdict, skipTo) = (Verdict.Skip, verb.Pos);
                break;
            default:
            {
                // SKIP:NAME goes to the latest MARK of that name on the way here; without one it is not obeyed.
                for (var i = top - 1; i >= 0; i--)
                    if (stack[i].Kind == PcreEntryKind.UndoMark && stack[i].Pos >= 0 && stack[i].S == verb.S)
                    {
                        (verdict, skipTo) = (Verdict.Skip, stack[i].Pos);
                        stop = true;
                        return false;
                    }
                return false;
            }
        }
        stop = true;
        return false;
    }

    // ----------------------------------------------------------------------------------------------------------
    // Grapheme clusters (\X).

    enum Cluster : byte { Other, CR, LF, Control, Extend, ZWJ, RI, Prepend, SpacingMark, L, V, T, LV, LVT, Pictographic }

    static Cluster ClusterClass(int c)
    {
        if (c == '\r')
            return Cluster.CR;
        if (c == '\n')
            return Cluster.LF;
        if (c == 0x200D)
            return Cluster.ZWJ;
        if (c < 0x20 || c is >= 0x7F and < 0xA0)
            return Cluster.Control;
        if (c < 0x300)
            return c is 0xA9 or 0xAE ? Cluster.Pictographic : c == 0xAD ? Cluster.Control : Cluster.Other;
        if (PcreUnicode.GraphemeExtend.Contains(c))
            return Cluster.Extend;
        if (PcreUnicode.RegionalIndicator.Contains(c))
            return Cluster.RI;
        if (PcreUnicode.GraphemePrepend.Contains(c))
            return Cluster.Prepend;
        if (PcreUnicode.GraphemeControl.Contains(c))
            return Cluster.Control;
        if (PcreUnicode.GraphemeSpacingMark.Contains(c))
            return Cluster.SpacingMark;
        if (c is >= 0x1100 and <= 0x11FF || c is >= 0xA960 and <= 0xA97F || c is >= 0xAC00 and <= 0xD7FF)
        {
            if (PcreUnicode.HangulL.Contains(c))
                return Cluster.L;
            if (PcreUnicode.HangulV.Contains(c))
                return Cluster.V;
            if (PcreUnicode.HangulT.Contains(c))
                return Cluster.T;
            if (PcreUnicode.HangulLV.Contains(c))
                return Cluster.LV;
            if (PcreUnicode.HangulLVT.Contains(c))
                return Cluster.LVT;
        }
        return PcreUnicode.Pictographic.Contains(c) ? Cluster.Pictographic : Cluster.Other;
    }

    int ClusterEnd(int at)
    {
        var first = Point(at, out var size);
        at += size;
        var previous = ClusterClass(first);
        if (previous == Cluster.CR)
            return at < length && s[at] == '\n' ? at + 1 : at;
        if (previous is Cluster.LF or Cluster.Control)
            return at;
        var pictographic = previous == Cluster.Pictographic;
        var joined = false;
        var regional = previous == Cluster.RI ? 1 : 0;
        while (at < length)
        {
            var c = Point(at, out size);
            var current = ClusterClass(c);
            bool keep;
            if (current is Cluster.CR or Cluster.LF or Cluster.Control)
                keep = false;
            else if (previous == Cluster.L && current is Cluster.L or Cluster.V or Cluster.LV or Cluster.LVT)
                keep = true;
            else if (previous is Cluster.LV or Cluster.V && current is Cluster.V or Cluster.T)
                keep = true;
            else if (previous is Cluster.LVT or Cluster.T && current == Cluster.T)
                keep = true;
            else if (current is Cluster.Extend or Cluster.ZWJ or Cluster.SpacingMark)
                keep = true;
            else if (previous == Cluster.Prepend)
                keep = true;
            else if (previous == Cluster.ZWJ && current == Cluster.Pictographic && joined)
                keep = true;
            else
                keep = previous == Cluster.RI && current == Cluster.RI && regional % 2 == 1;
            if (!keep)
                break;
            at += size;
            joined = current == Cluster.ZWJ && pictographic;
            pictographic = current == Cluster.Pictographic || current == Cluster.Extend && pictographic;
            regional = current == Cluster.RI ? regional + 1 : 0;
            previous = current;
        }
        return at;
    }
}
