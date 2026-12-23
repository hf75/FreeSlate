using System.Text;

namespace FreeSlate.Vba.Library;

/// <summary>"Microsoft VBScript Regular Expressions 5.5": RegExp and what it finds.</summary>
static class RegExpLibrary
{
    public static readonly VbaLibrary Library = new("VBScript_RegExp_55", l => l.Add(RegExpObject.Described, MatchListObject.Described, MatchObject.Described, SubMatchesObject.Described), "Microsoft VBScript Regular Expressions 5.5");
}

/// <summary>RegExp: a pattern and how it is looked for. A pattern that cannot be read is refused when it is used, not when it is set.</summary>
sealed class RegExpObject : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<RegExpObject>("RegExp", t =>
    {
        t.Property("Pattern As String", o => VbaValue.Text(o.source), (o, value) => o.Change(ref o.source, value.Characters.ToString()), "What is looked for.");
        t.Property("IgnoreCase As Boolean", o => o.ignoresCase, (o, value) => o.Change(ref o.ignoresCase, value.bits != 0), "Whether letters in both cases are one.");
        t.Property("Global As Boolean", o => o.isGlobal, (o, value) => o.isGlobal = value.bits != 0, "Whether all places are found and replaced, not the first only.");
        t.Property("Multiline As Boolean", o => o.isMultiline, (o, value) => o.Change(ref o.isMultiline, value.bits != 0), "Whether ^ and $ stand for the beginning and the end of lines too.");
        // What it finds is an Object to the compiler, here and below: a wrong name behind the dot is an error only when it runs.
        t.Method("Execute(sourceString As String) As Object", (o, a) => o.Execute(a), "Finds the places in a text that match the pattern.");
        t.Method("Test(sourceString As String) As Boolean", (o, a) => o.Test(a), "Whether a text has a place that matches the pattern.");
        t.Method("Replace(sourceString As String, replaceVar) As String", (o, a) => o.Replace(a), "A text with other texts at the places that match the pattern: $1 to $99 are the groups, $& is the place itself, $` and $' are what is before and behind it.");
        t.Create(() => new RegExpObject());
    });

    /// <summary>So many steps of a search are one of the program's, and so many are done before somebody else may have a turn.</summary>
    const int StepsForOne = 16, StepsAtOnce = 1 << 16;

    string source = "";
    bool ignoresCase, isGlobal, isMultiline;
    RegExpPattern? pattern;

    public override VbaType Type => Described;

    void Change<T>(ref T place, T value)
    {
        place = value;
        pattern = null;
    }

    RegExpPattern Pattern => pattern ??= new(source, ignoresCase, isMultiline);

    /// <summary>The next match. A search that takes long is work of the program: it counts for its limit of steps, can be stopped, and lets others have a turn.</summary>
    static async ValueTask<RegExpMatch?> Next(RegExpSearch search, VbaMachine? machine)
    {
        while (true)
        {
            if (search.Advance(StepsAtOnce) is { } isThere)
                return isThere ? search.Found : null;
            if (machine == null)
                continue;
            machine.Count(StepsAtOnce / StepsForOne);
            await machine.Breathe();
        }
    }

    async ValueTask<VbaValue> Execute(VbaArguments a)
    {
        var (text, machine) = (a[0].Characters.ToString(), a.Caller);
        var search = new RegExpSearch(Pattern, text);
        var found = new List<MatchObject>();
        while (await Next(search, machine) is { } match)
        {
            found.Add(new(text, match));
            if (!isGlobal)
                break;
        }
        return new MatchListObject(found);
    }

    async ValueTask<VbaValue> Test(VbaArguments a) => await Next(new(Pattern, a[0].Characters.ToString()), a.Caller) != null;

    async ValueTask<VbaValue> Replace(VbaArguments a)
    {
        var (text, by, machine) = (a[0].Characters.ToString(), Template(a[1], a.Region), a.Caller);
        var search = new RegExpSearch(Pattern, text);
        var changed = new StringBuilder();
        var from = 0;
        while (await Next(search, machine) is { } match)
        {
            changed.Append(text, from, match.Start - from);
            Expand(changed, by, text, match);
            from = match.End;
            if (!isGlobal)
                break;
        }
        return from == 0 && changed.Length == 0 ? text : changed.Append(text, from, text.Length - from).ToString();
    }

    /// <summary>What is put in the places as a text; True is "-1" here.</summary>
    static string Template(VbaValue by, VbaRegion region) => by.kind switch
    {
        VbaKind.Boolean => by.bits != 0 ? "-1" : "0",
        VbaKind.Null or VbaKind.Array or VbaKind.Object or VbaKind.Error => throw VbaErrors.Mismatch(),
        _ => region.ToText(by),
    };

    /// <summary>A group's number has two digits where there is such a group, else one; "$+" is the last group, "$_" the whole text, and what names nothing is text ("$0", "$2" with one group).</summary>
    static void Expand(StringBuilder to, string by, string text, in RegExpMatch match)
    {
        var groups = match.Groups.Length / 2;
        for (var i = 0; i < by.Length; i++)
        {
            if (by[i] != '$' || i + 1 == by.Length)
            {
                to.Append(by[i]);
                continue;
            }
            var next = by[++i];
            switch (next)
            {
                case '$':
                    to.Append('$');
                    break;
                case '&':
                    to.Append(text, match.Start, match.End - match.Start);
                    break;
                case '`':
                    to.Append(text, 0, match.Start);
                    break;
                case '\'':
                    to.Append(text, match.End, text.Length - match.End);
                    break;
                case '_':
                    to.Append(text);
                    break;
                case '+' when groups == 0:
                    to.Append(text, match.Start, match.End - match.Start);
                    break;
                case '+':
                    Put(match, groups);
                    break;
                case >= '0' and <= '9':
                    var two = i + 1 < by.Length && char.IsAsciiDigit(by[i + 1]) ? (next - '0') * 10 + by[i + 1] - '0' : 0;
                    if (two > 0 && two <= groups)
                    {
                        Put(match, two);
                        i++;
                    }
                    else if (next != '0' && next - '0' <= groups)
                    {
                        Put(match, next - '0');
                    }
                    else
                    {
                        to.Append('$').Append(next);
                    }
                    break;
                default:
                    to.Append('$').Append(next);
                    break;
            }
        }

        void Put(in RegExpMatch match, int number)
        {
            var (start, end) = match.Group(number - 1);
            if (start >= 0)
                to.Append(text, start, end - start);
        }
    }
}

/// <summary>MatchCollection: the places RegExp.Execute found.</summary>
sealed class MatchListObject(List<MatchObject> found) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<MatchListObject>("MatchCollection", t =>
    {
        t.Get("Item(index As Long) As Object", (o, a) => a[0].bits >= 0 && a[0].bits < o.found.Count ? o.found[(int)a[0].bits] : throw VbaErrors.Invalid(), "A match by its number, from 0.");
        t.Get("Count As Long", o => o.found.Count, "How many there are.");
        t.Each(o => o.found);
        t.Default("Item");
    });

    readonly List<MatchObject> found = found;

    public override VbaType Type => Described;
}

/// <summary>Match: a place in a text that matches a pattern.</summary>
sealed class MatchObject(string text, RegExpMatch match) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<MatchObject>("Match", t =>
    {
        t.Get("Value As String", o => o.text[o.match.Start..o.match.End], "The text there.");
        t.Get("FirstIndex As Long", o => o.match.Start, "Where it begins, from 0.");
        t.Get("Length As Long", o => o.match.End - o.match.Start, "How long it is.");
        t.Get("SubMatches As Object", o => new SubMatchesObject(o), "The texts of the groups of the pattern.");
        t.Default("Value");
    });

    readonly string text = text;
    readonly RegExpMatch match = match;

    public override VbaType Type => Described;

    public int Groups => match.Groups.Length / 2;

    /// <summary>The text of a group, from 0; Empty where it took no part. One that reaches beyond the match, as groups in "(?=…)" can, is Empty as well.</summary>
    public VbaValue Group(int number) => match.Group(number) is var (start, end) && start >= 0 && end <= match.End ? text[start..end] : VbaValue.Empty;
}

/// <summary>SubMatches: what the groups of a pattern found.</summary>
sealed class SubMatchesObject(MatchObject match) : VbaObject
{
    public static readonly VbaType Described = VbaType.Of<SubMatchesObject>("SubMatches", t =>
    {
        t.Get("Item(index As Long)", (o, a) => a[0].bits >= 0 && a[0].bits < o.match.Groups ? o.match.Group((int)a[0].bits) : throw VbaErrors.Invalid(), "The text of a group by its number, from 0; Empty where the group took no part.");
        t.Get("Count As Long", o => o.match.Groups, "How many groups there are.");
        t.Each(o => Enumerable.Range(0, o.match.Groups).Select(o.match.Group));
        t.Default("Item");
    });

    readonly MatchObject match = match;

    public override VbaType Type => Described;
}
