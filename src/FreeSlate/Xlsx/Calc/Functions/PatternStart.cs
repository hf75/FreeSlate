namespace FreeSlate.Xlsx.Calc;

// What PCRE2 learns of a pattern before it matches, and acts on: whether every match starts where the search does
// (anchored), the code unit every match starts with, whether matches start only where lines do, a code unit every
// match holds and the fewest characters a match takes. Worked out the way pcre2_compile and pcre2_study do it, on the
// parsed pattern. Their effect shows where (*COMMIT) stops a search (measured: (*COMMIT)abc finds the "abc" of
// "xyzabc", as the search goes straight to the "a"; (*COMMIT)[ab]c does not find the "bc" of "xbc", as nothing is
// known of the start) and where a pattern that would run into the match limit gives FALSE at once instead
// ((a+)+b on 32,000 a's and a c, which hold no "b").

/// <summary>What a search may skip, for one pattern.</summary>
sealed class PcreStart
{
    /// <summary>A match is tried only where the search starts (^, \A, \G or (?s).* at the start of every branch).</summary>
    public bool Anchored;

    /// <summary>A match is tried only at the start or after a newline ((?m)^ or .* at the start of every branch).</summary>
    public bool StartLine;

    /// <summary>The code unit every match starts with, and its other case; -1 for none.</summary>
    public int First = -1, First2 = -1;

    /// <summary>A code unit every match holds after its first, and its other case; -1 for none.</summary>
    public int Required = -1, Required2 = -1;

    /// <summary>The fewest characters a match takes.</summary>
    public int MinLength;

    // pcre2_compile's flags for the first and required code units: not met yet, none, or set (caseless, varying).
    const int Unset = -1, None = -2, CaselessUnit = 1, Vary = 2;

    readonly PcrePattern pattern;
    readonly HashSet<int> referenced = [];
    bool hadPruneOrSkip, hadAccept;

    /// <summary>pcre2_compile's req_varyopt: set for good once a repeat of varying length has been compiled.</summary>
    int varyOpt;

    PcreStart(PcrePattern pattern) => this.pattern = pattern;

    public static PcreStart Of(PcrePattern pattern)
    {
        var start = new PcreStart(pattern);
        start.Survey(pattern.Root);
        var (first, firstFlags, required, requiredFlags) = start.Regex(pattern.Root);
        if (start.hadAccept)
            requiredFlags = None;
        start.Anchored = start.IsAnchored(pattern.Root, [], 0, false);
        if (pattern.NoStartOptimize)
            return start;
        if (firstFlags < 0)
            (first, firstFlags) = FirstAsserted(pattern.Root, 0);
        var least = 0;
        if (firstFlags >= 0)
        {
            start.First = first;
            start.First2 = (firstFlags & CaselessUnit) != 0 ? OtherCase(first) : first;
            least++;
        }
        else if (!start.Anchored && start.IsStartLine(pattern.Root, [], 0, false))
            start.StartLine = true;
        if (requiredFlags >= 0)
        {
            // The low surrogate of the first character is no character more.
            if (firstFlags < 0 || !char.IsHighSurrogate((char)first) || !char.IsLowSurrogate((char)required))
                least++;
            if (!start.Anchored || (requiredFlags & Vary) != 0)
            {
                start.Required = required;
                start.Required2 = (requiredFlags & CaselessUnit) != 0 ? OtherCase(required) : required;
            }
        }
        start.MinLength = start.hadAccept ? least : Math.Max(least, Math.Min(MinimumLength(pattern.Root), ushort.MaxValue));
        return start;
    }

    static long Points(PcreSet set)
    {
        long count = 0;
        for (var i = 0; i < set.Count; i++)
            count += set.Last(i) - set.First(i) + 1;
        return count;
    }

    /// <summary>The other case of a character where it has exactly one, else the character itself.</summary>
    static int OtherCasePoint(int c)
    {
        if (c < 128)
            return char.IsAsciiLetter((char)c) ? c ^ 0x20 : c;
        var set = PcreUnicode.Caseless(c, false);
        if (Points(set) != 2)
            return c;
        var low = set.First(0);
        var high = set.Count == 1 ? set.Last(0) : set.First(1);
        return low == c ? high : low;
    }

    /// <summary>The other case of a code unit; a surrogate has none.</summary>
    static int OtherCase(int unit) => char.IsSurrogate((char)unit) ? unit : OtherCasePoint(unit);

    /// <summary>
    /// Whether an item is matched as one character, as pcre2_compile turns it into OP_CHAR or OP_CHARI: a literal, a
    /// letter in either case with only one other case (k has two: the Kelvin sign), one character in brackets, two
    /// that are each other's case in brackets ("[aA]"). The character as written and whether either case is matched.
    /// </summary>
    static bool CharOf(PcreNode node, out int c, out bool caseless)
    {
        (c, caseless) = (-1, false);
        switch (node)
        {
            case PcreLiteral literal:
                (c, caseless) = (literal.Char, literal.Caseless);
                return true;
            case PcreClass { Written: [var one] } @class:
                if (@class.Caseless && Points(@class.Set) > 2)
                    return false;
                (c, caseless) = (one, @class.Caseless);
                return true;
            case PcreClass { Written: [var one, var other] }:
                if (one == other || Points(PcreUnicode.Caseless(one, false)) != 2 || OtherCasePoint(one) != other)
                    return false;
                (c, caseless) = (one, true);
                return true;
        }
        return false;
    }

    /// <summary>A letter in either case that has more than one other case: PCRE2 matches it as a property.</summary>
    static bool IsCaseSet(PcreNode node) => node is PcreClass { Written: [_], Caseless: true } @class && Points(@class.Set) > 2;

    /// <summary>The groups back references name, and whether (*PRUNE), (*SKIP) or (*ACCEPT) occur.</summary>
    void Survey(PcreNode node)
    {
        switch (node)
        {
            case PcreBackreference reference:
                foreach (var group in reference.Groups)
                    referenced.Add(group);
                break;
            case PcreVerb verb:
                if (verb.Kind is PcreVerbKind.Prune or PcreVerbKind.Skip)
                    hadPruneOrSkip = true;
                if (verb.Kind == PcreVerbKind.Accept)
                    hadAccept = true;
                break;
            case PcreSequence sequence:
                foreach (var item in sequence.Items)
                    Survey(item);
                break;
            case PcreAlternation alternation:
                foreach (var branch in alternation.Branches)
                    Survey(branch);
                break;
            case PcreGroup group:
                Survey(group.Body);
                break;
            case PcreRepeat repeat:
                Survey(repeat.Body);
                break;
            case PcreConditional conditional:
                if (conditional.Assertion != null)
                    Survey(conditional.Assertion);
                Survey(conditional.Yes);
                if (conditional.No != null)
                    Survey(conditional.No);
                break;
        }
    }

    static IReadOnlyList<PcreNode> Branches(PcreNode node) => node is PcreAlternation alternation ? alternation.Branches : [node];

    /// <summary>The items of a branch in order, nested sequences opened up.</summary>
    static List<PcreNode> Items(PcreNode node)
    {
        var items = new List<PcreNode>();
        void Add(PcreNode n)
        {
            if (n is PcreSequence sequence)
                foreach (var item in sequence.Items)
                    Add(item);
            else
                items.Add(n);
        }
        Add(node);
        return items;
    }

    // ----------------------------------------------------------------------------------------------------------
    // The first and required code units, as compile_regex and compile_branch track them.

    (int First, int FirstFlags, int Required, int RequiredFlags) Regex(PcreNode body)
    {
        int first = 0, firstFlags = Unset, required = 0, requiredFlags = Unset;
        var branches = Branches(body);
        for (var i = 0; i < branches.Count; i++)
        {
            var (bf, bff, br, brf) = new Branch(this).Run(branches[i]);
            if (i == 0)
            {
                (first, firstFlags, required, requiredFlags) = (bf, bff, br, brf);
                continue;
            }
            // A first code unit all branches share stays; else it may become the required one.
            if (firstFlags != bff || first != bf)
            {
                if (firstFlags >= 0 && requiredFlags < 0)
                    (required, requiredFlags) = (first, firstFlags);
                firstFlags = None;
            }
            if (firstFlags < 0 && bff >= 0 && brf < 0)
                (br, brf) = (bf, bff);
            if ((requiredFlags & ~Vary) != (brf & ~Vary) || required != br)
                requiredFlags = None;
            else
            {
                required = br;
                requiredFlags |= brf;
            }
        }
        return (first, firstFlags, required, requiredFlags);
    }

    enum Previous { Other, Char, Group }

    /// <summary>One branch, item by item, with the values to fall back on where an item may repeat zero times.</summary>
    sealed class Branch(PcreStart owner)
    {
        int first, required, zeroFirst, zeroRequired;
        int firstFlags = Unset, requiredFlags = Unset, zeroFirstFlags = Unset, zeroRequiredFlags = Unset;
        bool groupSetFirst;
        Previous previous;
        int previousUnit;
        bool previousCaseless;

        public (int, int, int, int) Run(PcreNode branch)
        {
            foreach (var item in Items(branch))
                Item(item);
            return (first, firstFlags, required, requiredFlags);
        }

        void SaveZero()
        {
            (zeroFirst, zeroFirstFlags) = (first, firstFlags);
            (zeroRequired, zeroRequiredFlags) = (required, requiredFlags);
        }

        /// <summary>An item that matches characters but no fixed one: a class, ".", \d, \X, \R.</summary>
        void Matcher()
        {
            if (firstFlags == Unset)
                firstFlags = None;
            SaveZero();
            previous = Previous.Other;
        }

        void Item(PcreNode node)
        {
            if (CharOf(node, out var c, out var caseless))
            {
                Char(c, caseless);
                return;
            }
            if (IsCaseSet(node))
            {
                if (firstFlags == Unset)
                    firstFlags = zeroFirstFlags = None;
                previous = Previous.Other;
                return;
            }
            switch (node)
            {
                case PcreClass or PcreDot or PcreCluster or PcreLineBreak:
                    Matcher();
                    return;
                case PcreAnchor anchor:
                    // (?m)^ allows no first code unit. The escapes keep the values for a zero repeat, ^ and $ do not
                    // (\A reads as ^ here: anchors are never repeated, so the difference does not show).
                    if (anchor.Kind == PcreAnchorKind.LineStart)
                    {
                        if (firstFlags == Unset)
                            zeroFirstFlags = firstFlags = None;
                    }
                    else if (anchor.Kind is PcreAnchorKind.WordBoundary or PcreAnchorKind.NotWordBoundary or PcreAnchorKind.End
                        or PcreAnchorKind.StartOffset)
                        SaveZero();
                    previous = Previous.Other;
                    return;
                case PcreKeep:
                    SaveZero();
                    previous = Previous.Other;
                    return;
                case PcreBackreference reference:
                    if (firstFlags == Unset)
                    {
                        if (reference.Groups.Length <= 1)
                            zeroFirstFlags = None;
                        firstFlags = None;
                    }
                    previous = Previous.Other;
                    return;
                case PcreCall:
                    if (firstFlags == Unset)
                        firstFlags = None;
                    (zeroFirst, zeroFirstFlags) = (first, firstFlags);
                    groupSetFirst = false;
                    previous = Previous.Other;
                    return;
                case PcreVerb verb:
                    if (verb.Kind == PcreVerbKind.Accept && firstFlags == Unset)
                        firstFlags = None;
                    previous = Previous.Other;
                    return;
                case PcreGroup group:
                {
                    var tempVary = owner.varyOpt;
                    var (subFirst, subFirstFlags, subRequired, subRequiredFlags) = owner.Regex(group.Body);
                    AfterGroup(group.Kind, subFirst, subFirstFlags, subRequired, subRequiredFlags, tempVary);
                    return;
                }
                case PcreConditional conditional:
                    Conditional(conditional);
                    return;
                case PcreRepeat repeat:
                    Repeat(repeat);
                    return;
                case PcreSequence sequence:
                    foreach (var item in Items(sequence))
                        Item(item);
                    return;
                default:
                    previous = Previous.Other;
                    return;
            }
        }

        /// <summary>
        /// A character: the first code unit where none is met yet, else the required one. A character of two code
        /// units matched in either case sets neither (PCRE2 cannot look for its other case by one code unit).
        /// </summary>
        void Char(int c, bool caseless)
        {
            var units = c > 0xFFFF ? 2 : 1;
            int unit0, unitLast;
            if (units == 2)
            {
                var text = char.ConvertFromUtf32(c);
                (unit0, unitLast) = (text[0], text[1]);
            }
            else
                unit0 = unitLast = c;
            var caseOpt = caseless ? CaselessUnit : 0;
            if (firstFlags == Unset)
            {
                zeroFirstFlags = None;
                (zeroRequired, zeroRequiredFlags) = (required, requiredFlags);
                if (units == 1 || caseOpt == 0)
                {
                    (first, firstFlags) = (unit0, caseOpt);
                    if (units != 1)
                        (required, requiredFlags) = (unitLast, owner.varyOpt);
                }
                else
                    firstFlags = requiredFlags = None;
            }
            else
            {
                SaveZero();
                if (units == 1 || caseOpt == 0)
                    (required, requiredFlags) = (unitLast, caseOpt | owner.varyOpt);
            }
            (previous, previousUnit, previousCaseless) = (units == 1 ? Previous.Char : Previous.Other, unit0, caseless);
        }

        void AfterGroup(PcreGroupKind kind, int subFirst, int subFirstFlags, int subRequired, int subRequiredFlags, int tempVary)
        {
            SaveZero();
            groupSetFirst = false;
            if (kind is PcreGroupKind.Plain or PcreGroupKind.Capture or PcreGroupKind.Atomic)
            {
                if (firstFlags == Unset && subFirstFlags != Unset)
                {
                    if (subFirstFlags >= 0)
                    {
                        (first, firstFlags) = (subFirst, subFirstFlags);
                        groupSetFirst = true;
                    }
                    else
                        firstFlags = None;
                    zeroFirstFlags = None;
                }
                else if (subFirstFlags >= 0 && subRequiredFlags < 0)
                    (subRequired, subRequiredFlags) = (subFirst, subFirstFlags | tempVary);
                if (subRequiredFlags >= 0)
                    (required, requiredFlags) = (subRequired, subRequiredFlags);
                previous = Previous.Group;
                return;
            }
            // A lookahead lends its required code unit where it sets a first one too ((?=abc) requires a "c").
            if (kind is PcreGroupKind.Ahead or PcreGroupKind.LooseAhead && subRequiredFlags >= 0 && subFirstFlags >= 0)
                (required, requiredFlags) = (subRequired, subRequiredFlags);
            previous = Previous.Other;
        }

        void Conditional(PcreConditional conditional)
        {
            if (conditional.Kind == PcreConditionKind.Define)
            {
                previous = Previous.Other;
                return;
            }
            var tempVary = owner.varyOpt;
            // The branches as compile_regex sees them: the assertion of the condition begins the first.
            PcreNode yes = conditional.Assertion != null ? new PcreSequence([conditional.Assertion, conditional.Yes]) : conditional.Yes;
            var body = conditional.No != null ? new PcreAlternation([yes, conditional.No]) : yes;
            var (subFirst, subFirstFlags, subRequired, subRequiredFlags) = owner.Regex(body);
            if (conditional.No == null)
                subFirstFlags = subRequiredFlags = None;
            AfterGroup(PcreGroupKind.Plain, subFirst, subFirstFlags, subRequired, subRequiredFlags, tempVary);
        }

        void Repeat(PcreRepeat repeat)
        {
            Item(repeat.Body);
            var reqVary = repeat.Min == repeat.Max ? 0 : Vary;
            if (repeat.Min == 0)
            {
                (first, firstFlags) = (zeroFirst, zeroFirstFlags);
                (required, requiredFlags) = (zeroRequired, zeroRequiredFlags);
            }
            if (repeat.Min > 1)
            {
                // x{3} requires an "x" though the first is the first code unit; so does a group that set the first
                // code unit and nothing required.
                if (previous == Previous.Char)
                    (required, requiredFlags) = (previousUnit, owner.varyOpt | (previousCaseless ? CaselessUnit : 0));
                else if (previous == Previous.Group && groupSetFirst && requiredFlags < 0)
                    (required, requiredFlags) = (first, firstFlags);
            }
            owner.varyOpt |= reqVary;
            previous = Previous.Other;
        }
    }

    // ----------------------------------------------------------------------------------------------------------
    // find_firstassertedcu, is_anchored and is_startline.

    /// <summary>
    /// The first item of a branch that counts: names of (*MARK) and the like, DEFINE and {0} are passed over; with
    /// assertions, also lookbehinds, negative lookaheads and \b, \B.
    /// </summary>
    static PcreNode? FirstSignificant(PcreNode branch, bool skipAssertions = false)
    {
        foreach (var item in Items(branch))
        {
            if (item is PcreVerb { Name: not null })
                continue;
            if (item is PcreConditional { Kind: PcreConditionKind.Define } or PcreConditional { Kind: PcreConditionKind.Fixed, Holds: false, No: null })
                continue;
            if (item is PcreRepeat { Max: 0 })
                continue;
            if (skipAssertions && item is PcreGroup { IsBehind: true } or PcreGroup { Kind: PcreGroupKind.NotAhead }
                or PcreAnchor { Kind: PcreAnchorKind.WordBoundary or PcreAnchorKind.NotWordBoundary })
                continue;
            return item;
        }
        return null;
    }

    /// <summary>
    /// A first code unit a lookahead asserts in every branch ((?=ab)\w starts with an "a"), where the branches
    /// themselves set none.
    /// </summary>
    static (int Unit, int Flags) FirstAsserted(PcreNode body, int inAssertion)
    {
        int c = 0, flags = None;
        foreach (var branch in Branches(body))
        {
            var item = FirstSignificant(branch, skipAssertions: true);
            // A group repeated at least once starts as the group does; a character repeated so as the character.
            if (item is PcreRepeat { Min: >= 1 } repeat && repeat.Body is PcreGroup or PcreLiteral or PcreClass)
                item = repeat.Body;
            int d, dFlags;
            if (item is PcreGroup { Kind: PcreGroupKind.Plain or PcreGroupKind.Capture or PcreGroupKind.Atomic or PcreGroupKind.Ahead
                or PcreGroupKind.LooseAhead } group)
            {
                (d, dFlags) = FirstAsserted(group.Body, inAssertion + (group.Kind is PcreGroupKind.Ahead or PcreGroupKind.LooseAhead ? 1 : 0));
                if (dFlags < 0)
                    return (0, None);
                if (flags < 0)
                    (c, flags) = (d, dFlags);
                else if (c != d || flags != dFlags)
                    return (0, None);
                continue;
            }
            if (item == null || inAssertion == 0 || !CharOf(item, out var point, out var caseless))
                return (0, None);
            if (caseless && point > 0xFFFF)
                return (0, None);
            d = point > 0xFFFF ? char.ConvertFromUtf32(point)[0] : point;
            if (flags < 0)
                (c, flags) = (d, caseless ? CaselessUnit : 0);
            else if (c != d)
                return (0, None);
        }
        return (c, flags);
    }

    bool Referenced(HashSet<int> groups)
    {
        foreach (var group in groups)
            if (referenced.Contains(group) || group >= 32 && referenced.Any(r => r >= 32))
                return true;
        return false;
    }

    bool DotStarAllowed(HashSet<int> groups, int atomic, bool inAssertion) =>
        !Referenced(groups) && atomic == 0 && !hadPruneOrSkip && !inAssertion && !pattern.NoDotStarAnchor;

    static HashSet<int> With(HashSet<int> groups, PcreGroup group)
    {
        if (group.Kind != PcreGroupKind.Capture)
            return groups;
        return [.. groups, group.Number];
    }

    /// <summary>A group repeated at least once begins as the group does.</summary>
    static PcreNode? Opened(PcreNode? item) =>
        item is PcreRepeat { Min: >= 1, Body: PcreGroup { IsLook: false } group } ? group : item;

    bool IsAnchored(PcreNode body, HashSet<int> groups, int atomic, bool inAssertion)
    {
        foreach (var branch in Branches(body))
        {
            var item = Opened(FirstSignificant(branch));
            switch (item)
            {
                case PcreGroup { Kind: PcreGroupKind.Plain or PcreGroupKind.Capture } group:
                    if (!IsAnchored(group.Body, With(groups, group), atomic, inAssertion))
                        return false;
                    break;
                case PcreGroup { Kind: PcreGroupKind.Ahead or PcreGroupKind.LooseAhead } group:
                    if (!IsAnchored(group.Body, groups, atomic, true))
                        return false;
                    break;
                case PcreGroup { Kind: PcreGroupKind.Atomic } group:
                    if (!IsAnchored(group.Body, groups, atomic + 1, inAssertion))
                        return false;
                    break;
                case PcreConditional conditional:
                {
                    // Both branches must be anchored; the first is where its condition, if an assertion, is.
                    if (conditional.No == null)
                        return false;
                    var yes = conditional.Assertion ?? FirstSignificant(conditional.Yes);
                    if (yes == null || !IsAnchored(yes, groups, atomic, inAssertion))
                        return false;
                    if (!IsAnchored(conditional.No, groups, atomic, inAssertion))
                        return false;
                    break;
                }
                case PcreRepeat { Min: 0, Max: -1, Body: PcreDot { All: true } }:
                    if (!DotStarAllowed(groups, atomic, inAssertion))
                        return false;
                    break;
                case PcreAnchor { Kind: PcreAnchorKind.Start or PcreAnchorKind.StartOffset }:
                    break;
                default:
                    return false;
            }
        }
        return true;
    }

    bool IsStartLine(PcreNode body, HashSet<int> groups, int atomic, bool inAssertion)
    {
        foreach (var branch in Branches(body))
        {
            var item = FirstSignificant(branch);
            // A conditional starts lines where its assertion does and what follows the condition does too; a
            // condition of another kind does not (the second branch is not looked at).
            if (item is PcreConditional conditional)
            {
                if (conditional.Assertion == null || !IsStartLine(conditional.Assertion.Body, groups, atomic, true))
                    return false;
                item = FirstSignificant(conditional.Yes);
            }
            switch (Opened(item))
            {
                case PcreGroup { Kind: PcreGroupKind.Plain or PcreGroupKind.Capture } group:
                    if (!IsStartLine(group.Body, With(groups, group), atomic, inAssertion))
                        return false;
                    break;
                case PcreGroup { Kind: PcreGroupKind.Ahead or PcreGroupKind.LooseAhead } group:
                    if (!IsStartLine(group.Body, groups, atomic, true))
                        return false;
                    break;
                case PcreGroup { Kind: PcreGroupKind.Atomic } group:
                    if (!IsStartLine(group.Body, groups, atomic + 1, inAssertion))
                        return false;
                    break;
                case PcreRepeat { Min: 0, Max: -1, Body: PcreDot { All: false } }:
                    if (!DotStarAllowed(groups, atomic, inAssertion))
                        return false;
                    break;
                case PcreAnchor { Kind: PcreAnchorKind.Start or PcreAnchorKind.LineStart }:
                    break;
                default:
                    return false;
            }
        }
        return true;
    }

    // ----------------------------------------------------------------------------------------------------------
    // The study's minimum length, in characters; back references and calls count nothing.

    static int MinimumLength(PcreNode node)
    {
        switch (node)
        {
            case PcreLiteral or PcreClass or PcreDot or PcreCluster or PcreLineBreak:
                return 1;
            case PcreSequence sequence:
            {
                long sum = 0;
                foreach (var item in sequence.Items)
                    sum = Math.Min(sum + MinimumLength(item), int.MaxValue);
                return (int)sum;
            }
            case PcreAlternation alternation:
            {
                var least = int.MaxValue;
                foreach (var branch in alternation.Branches)
                    least = Math.Min(least, MinimumLength(branch));
                return least == int.MaxValue ? 0 : least;
            }
            case PcreGroup group:
                return group.IsLook ? 0 : MinimumLength(group.Body);
            case PcreRepeat repeat:
                return (int)Math.Min((long)repeat.Min * MinimumLength(repeat.Body), int.MaxValue);
            case PcreConditional conditional:
                if (conditional.Kind == PcreConditionKind.Define || conditional.No == null)
                    return 0;
                return Math.Min(MinimumLength(conditional.Yes), MinimumLength(conditional.No));
            default:
                return 0;
        }
    }
}
