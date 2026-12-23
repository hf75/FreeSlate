using System.Text;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// The document the formulas of a workbook's queries stand in: one section with a member for each query
/// (section Section1; shared Sales = let … in …;). It is changed where a query is changed, every other character stays.
/// </summary>
sealed class MSection
{
    /// <summary>A member: from behind the one before to its own semicolon, what stands before its name in brackets, its name and its formula.</summary>
    public readonly record struct Member(int Start, int End, (int Start, int End)? Attributes, int First, MToken Name, int FormulaStart, int FormulaEnd);

    const string Empty = "section Section1;", Between = "\r\n\r\n";

    MSection(string text, int head, List<Member> members) => (Text, this.head, Members) = (text, head, members);

    /// <summary>Where the line that names the section ends.</summary>
    readonly int head;

    public string Text { get; }

    public IReadOnlyList<Member> Members { get; }

    public static MSection New() => Read(Empty)!;

    /// <summary>Reads a document; null for one that is none.</summary>
    public static MSection? Read(string text)
    {
        if (MLexer.Read(text, out _) is not { } tokens)
            return null;
        var at = 0;
        Attributes();
        if (!tokens[at].Is("section") || tokens[at + 1].Kind != MTokenKind.Name || !tokens[at + 2].Is(";"))
            return null;
        at += 2;
        var (head, start) = (tokens[at].End, tokens[at].End);
        at++;
        var members = new List<Member>();
        while (tokens[at].Kind != MTokenKind.End)
        {
            var opens = tokens[at].Start;
            var attributes = Attributes();
            var begin = tokens[at].Start;
            if (tokens[at].Is("shared"))
                at++;
            if (tokens[at].Kind != MTokenKind.Name || !tokens[at + 1].Is("="))
                return null;
            var name = tokens[at];
            // Comments before the formula's first word belong to it too.
            var formula = tokens[at + 1].End;
            while (formula < text.Length && char.IsWhiteSpace(text[formula]))
                formula++;
            at += 2;
            var first = at;
            // Nothing within a formula ends with a semicolon: the next one ends the member.
            while (tokens[at].Kind != MTokenKind.End && !tokens[at].Is(";"))
                at++;
            if (tokens[at].Kind == MTokenKind.End || at == first)
                return null;
            var end = tokens[at].Start;
            while (end > formula && char.IsWhiteSpace(text[end - 1]))
                end--;
            members.Add(new Member(start, tokens[at].End, attributes == null ? null : (opens, attributes.Value), begin, name, formula, end));
            start = tokens[at].End;
            at++;
        }
        return new MSection(text, head, members);

        // A record in brackets; where it ends.
        int? Attributes()
        {
            if (!tokens[at].Is("["))
                return null;
            var depth = 0;
            while (tokens[at].Kind != MTokenKind.End)
            {
                var token = tokens[at++];
                if (token.Is("[") || token.Is("{"))
                    depth++;
                else if ((token.Is("]") || token.Is("}")) && --depth == 0)
                    return token.End;
            }
            return null;
        }
    }

    public int Find(string name)
    {
        for (var i = 0; i < Members.Count; i++)
        {
            if (Members[i].Name.Value == name)
                return i;
        }
        return -1;
    }

    /// <summary>
    /// A member's formula. A text that is no formula is kept too, as the language keeps what it cannot read: = #!"1 1"
    /// (measured: Excel takes any text for a formula, and says what is wrong with it only where the query is asked). Blanks
    /// and line breaks around a formula stay in the document but are not its own.
    /// </summary>
    public string Formula(int member)
    {
        var said = Text[Members[member].FormulaStart..Members[member].FormulaEnd];
        return said.StartsWith("#!", StringComparison.Ordinal) && MLexer.Read(said, out _) is [{ Kind: MTokenKind.Literal } literal, { Kind: MTokenKind.End }] ? literal.Value : said.Trim();
    }

    /// <summary>What a member's Description says, the one field Excel writes before a query; null where there is none.</summary>
    public string? Description(int member) => Field(member) is { } field ? field.Said.Value : null;

    /// <summary>The field Description among what stands before a member: its place and the text it says.</summary>
    (MToken Name, MToken Said)? Field(int member)
    {
        if (Members[member].Attributes is not var (start, end) || MLexer.Read(Text[start..end], out _) is not { } tokens)
            return null;
        for (var i = 1; i + 2 < tokens.Count; i++)
        {
            if (tokens[i] is { Kind: MTokenKind.Name, Value: "Description" } && tokens[i + 1].Is("=") && tokens[i + 2].Kind == MTokenKind.Text && (tokens[i - 1].Is("[") || tokens[i - 1].Is(",")))
                return (tokens[i] with { Start = start + tokens[i].Start }, tokens[i + 2] with { Start = start + tokens[i + 2].Start });
        }
        return null;
    }

    /// <summary>The document with another text in a place.</summary>
    MSection With(params List<(int Start, int End, string Text)> edits)
    {
        edits.Sort((a, b) => a.Start.CompareTo(b.Start));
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

    /// <summary>A formula as it can stand before a semicolon: a comment that goes to the end of its line ends with one, a text that is none is written as such.</summary>
    static string Closed(string formula) => MNames.Read(formula) == null ? "#!" + MLexer.Text(formula) : MLexer.Read(formula, out var open) != null && open ? formula + "\r\n" : formula;

    static string Before(string? description) => string.IsNullOrEmpty(description) ? "" : $"[ Description = {MLexer.Text(description)} ]\r\n";

    public MSection Add(string name, string formula, string? description) =>
        With((Text.Length, Text.Length, $"{(Text.EndsWith('\n') ? "\r\n" : Between)}{Before(description)}shared {MLexer.Name(name)} = {Closed(formula)};"));

    public MSection Remove(int member) => With((Members[member].Start, Members[member].End, ""));

    public MSection SetFormula(int member, string formula) => With((Members[member].FormulaStart, Members[member].End - 1, Closed(formula)));

    public MSection SetDescription(int member, string? description)
    {
        var one = Members[member];
        var none = string.IsNullOrEmpty(description);
        if (Field(member) is var (name, said))
        {
            if (!none)
                return With((said.Start, said.End, MLexer.Text(description!)));
            // The field goes with its comma; brackets with nothing left in them go too.
            var (start, end) = one.Attributes!.Value;
            var (from, to) = (name.Start, said.End);
            while (to < end && char.IsWhiteSpace(Text[to]))
                to++;
            if (Text[to] == ',')
            {
                to++;
                while (to < end && char.IsWhiteSpace(Text[to]))
                    to++;
                return With((from, to, ""));
            }
            while (from > start && char.IsWhiteSpace(Text[from - 1]))
                from--;
            return Text[from - 1] == ',' ? With((from - 1, to, "")) : With((start, one.First, ""));
        }
        if (none)
            return this;
        return one.Attributes is var (open, close)
            ? With((open + 1, open + 1, $" Description = {MLexer.Text(description!)}{(string.IsNullOrWhiteSpace(Text[(open + 1)..(close - 1)]) ? "" : ",")}"))
            : With((one.First, one.First, Before(description)));
    }

    /// <summary>
    /// Gives a member another name, and the formulas of all members that use it (measured: = Q1 of another query is
    /// = #"First one" once Q1 is called so). A name that means something the formula defines itself stays.
    /// </summary>
    public MSection Rename(int member, string name)
    {
        var (old, written) = (Members[member].Name.Value, MLexer.Name(name));
        var edits = new List<(int, int, string)> { (Members[member].Name.Start, Members[member].Name.End, written) };
        foreach (var one in Members)
        {
            var formula = Text[one.FormulaStart..one.FormulaEnd];
            if (!formula.Contains(old, StringComparison.Ordinal) || MNames.Read(formula) is not { } names)
                continue;
            foreach (var use in names.Uses)
            {
                if (use.Declared is MNames.Outside or MNames.Member && use.Token.Value == old)
                    edits.Add((one.FormulaStart + use.Token.Start, one.FormulaStart + use.Token.End, written));
            }
        }
        return With(edits);
    }
}
