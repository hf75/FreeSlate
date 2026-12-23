using System.Text;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// The steps of a query, the variables of the let expression its formula is, changed in its text: only what a change
/// touches is written anew, comments and line ends stay. Each step usually works on the one before it; where steps come,
/// go or change their places, those that worked on one work on the one that stands there now.
/// </summary>
sealed class MLet
{
    MLet(string text, MNames names) => (Text, this.names, Steps, Result) = (text, names, names.Variables!, names.Result);

    readonly MNames names;

    public string Text { get; }

    public IReadOnlyList<MVariable> Steps { get; }

    /// <summary>Where the expression behind the word in stands, which says what the query gives.</summary>
    public (int Start, int End) Result { get; }

    /// <summary>Reads a formula; null for one that is no let expression.</summary>
    public static MLet? Read(string formula) => MNames.Read(formula) is { Variables: not null } names ? new MLet(formula, names) : null;

    public string Formula(int step) => Text[Steps[step].Start..Steps[step].End];

    public int Find(string name)
    {
        for (var i = 0; i < Steps.Count; i++)
        {
            if (Steps[i].Name.Value == name)
                return i;
        }
        return -1;
    }

    /// <summary>The step the query gives, where the expression behind the word in is a step's name alone; -1 where it is more.</summary>
    public int Given
    {
        get
        {
            foreach (var use in names.Uses)
            {
                if (use.Token.Start == Result.Start && use.Token.End == Result.End)
                    return Of(use.Declared);
            }
            return -1;
        }
    }

    int Of(int declared)
    {
        for (var i = 0; i < Steps.Count; i++)
        {
            if (Steps[i].Name.Start == declared)
                return i;
        }
        return -1;
    }

    /// <summary>The step a step works on: the first one it names; -1 for one that names none, as a source.</summary>
    public int Base(int step)
    {
        foreach (var use in names.Uses)
        {
            if (use.Token.Start >= Steps[step].Start && use.Token.End <= Steps[step].End && Of(use.Declared) is >= 0 and var found && found != step)
                return found;
        }
        return -1;
    }

    /// <summary>The places that name a step, in the expression of one step (-1: the one behind the word in) or anywhere where none is given.</summary>
    IEnumerable<MToken> Uses(int step, int? within)
    {
        var (from, to) = within switch { null => (0, Text.Length), -1 => Result, var one => (Steps[one.Value].Start, Steps[one.Value].End) };
        return names.Uses.Where(u => u.Declared == Steps[step].Name.Start && u.Token.Start >= from && u.Token.End <= to).Select(u => u.Token);
    }

    MLet With(List<(int Start, int End, string Text)> edits)
    {
        edits.Sort((a, b) => a.Start != b.Start ? a.Start.CompareTo(b.Start) : a.End.CompareTo(b.End));
        var made = new StringBuilder(Text.Length + 64);
        var at = 0;
        foreach (var (start, end, text) in edits)
        {
            made.Append(Text, at, start - at).Append(text);
            at = end;
        }
        made.Append(Text, at, Text.Length - at);
        return Read(made.ToString()) ?? throw new InvalidOperationException("The text is no formula of the language M.");
    }

    static string Closed(string formula) => MLexer.Read(formula, out var open) != null && open ? formula + "\r\n" : formula;

    public MLet Rename(int step, string name)
    {
        var written = MLexer.Name(name);
        var edits = Uses(step, null).Select(t => (t.Start, t.End, written)).ToList();
        edits.Add((Steps[step].Name.Start, Steps[step].Name.End, written));
        return With(edits);
    }

    public MLet SetFormula(int step, string formula) => With([(Steps[step].Start, Steps[step].End, Closed(formula))]);

    /// <summary>
    /// Puts a step in behind another one (-1: as the first). What worked on that one, the next step or what the query
    /// gives, works on the new one from now on.
    /// </summary>
    public MLet Insert(int after, string name, string formula)
    {
        var written = MLexer.Name(name);
        var edits = new List<(int, int, string)>();
        if (after < 0)
        {
            var first = Steps[0].Name.Start;
            edits.Add((first, first, $"{written} = {Closed(formula)},{Space(0)}"));
            return With(edits);
        }
        var end = Steps[after].End;
        edits.Add((end, end, $",{Space(after)}{written} = {Closed(formula)}"));
        foreach (var use in Uses(after, after + 1 < Steps.Count ? after + 1 : -1))
            edits.Add((use.Start, use.End, written));
        return With(edits);
    }

    /// <summary>What stands before a step's name back to the end of its line, for one that is put in beside it; a blank where steps stand in one line.</summary>
    string Space(int step)
    {
        var name = Steps[step].Name.Start;
        var at = name;
        while (at > 0 && Text[at - 1] is ' ' or '\t')
            at--;
        if (at > 0 && Text[at - 1] == '\n')
            return (at > 1 && Text[at - 2] == '\r' ? "\r\n" : "\n") + Text[at..name];
        return at > 0 && Text[at - 1] == '\r' ? "\r" + Text[at..name] : " ";
    }

    /// <summary>Takes a step out; what worked on it works on what it worked on.</summary>
    public MLet Remove(int step)
    {
        if (Steps.Count == 1)
            throw new InvalidOperationException("A query keeps one step at least.");
        var before = Base(step);
        var edits = new List<(int, int, string)>();
        foreach (var use in Uses(step, null))
        {
            if (use.Start >= Steps[step].Start && use.End <= Steps[step].End)
                continue;
            if (before < 0)
                throw new InvalidOperationException($"Other steps work on {Steps[step].Name.Value}.");
            edits.Add((use.Start, use.End, MLexer.Name(Steps[before].Name.Value)));
        }
        edits.Add(step + 1 < Steps.Count ? (Steps[step].Name.Start, Steps[step + 1].Name.Start, "") : (Steps[step - 1].End, Steps[step].End, ""));
        return With(edits);
    }

    /// <summary>Gives a step another place among the steps, counted from zero.</summary>
    public MLet Move(int step, int place)
    {
        if (step == place)
            return this;
        var (name, formula) = (Steps[step].Name.Value, Formula(step));
        var rest = Remove(step);
        // The step works on the one before its new place, as it worked on the one before its old one.
        var after = place - 1;
        if (Base(step) is >= 0 and var before)
        {
            if (after < 0)
                throw new InvalidOperationException($"{name} works on another step and cannot be the first.");
            var offset = Steps[step].Start;
            var written = MLexer.Name(rest.Steps[after].Name.Value);
            foreach (var use in Uses(before, step).OrderByDescending(u => u.Start))
                formula = formula[..(use.Start - offset)] + written + formula[(use.End - offset)..];
        }
        return rest.Insert(after, name, formula);
    }
}
