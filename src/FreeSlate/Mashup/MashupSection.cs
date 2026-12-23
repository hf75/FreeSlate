using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Mashup;

/// <summary>A member of a section: a query with its name and formula.</summary>
/// <param name="Name">The name.</param>
/// <param name="Formula">The expression behind it, with the comments before and after it.</param>
/// <param name="IsShared">Whether other sections see it, as those of Excel's queries are.</param>
/// <param name="Attributes">The record written before it ([Description = "…"]); null where there is none.</param>
public readonly record struct MashupMember(string Name, string Formula, bool IsShared, string? Attributes);

/// <summary>
/// A section: the text that holds all queries of a workbook ("section Section1; shared Orders = …;"), as a program works
/// with it. Changes leave the rest of the text as it is.
/// </summary>
public sealed class MashupSection
{
    SectionNode root;

    MashupSection(string text, SectionNode root) => (Text, this.root) = (text, root);

    /// <summary>A section without members, under the name Excel gives it.</summary>
    public MashupSection(string name = "Section1") : this(Beginning(name))
    {
    }

    MashupSection((string Text, SectionNode Root) begun) : this(begun.Text, begun.Root)
    {
    }

    static (string, SectionNode) Beginning(string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        var text = $"section {MashupNames.Text(name)};\r\n";
        return (text, Read(text));
    }

    /// <summary>Reads a section.</summary>
    /// <exception cref="MashupSyntaxException">The text is none; the exception tells where it stops being one.</exception>
    public static MashupSection Parse(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        return new MashupSection(text, Read(text));
    }

    static SectionNode Read(string text) =>
        MashupParser.ReadDocument(text) as SectionNode ?? throw new MashupSyntaxException(text, 0, 0, "The text is a formula; a section begins with the word section.");

    /// <summary>The section as it is written, with all changes.</summary>
    public string Text { get; private set; }

    /// <summary>The section as a tree. Every change makes a new one.</summary>
    public SectionNode Root => root;

    public override string ToString() => Text;

    /// <summary>The name of the section; empty where the text gives it none.</summary>
    public string Name => root.Name?.Name ?? "";

    /// <summary>The members in the order of the text.</summary>
    public IReadOnlyList<MashupMember> Members => [.. root.Members.Select(m => new MashupMember(m.Name.Name, Written(m), m.IsShared, m.Attributes == null ? null : Text[m.Attributes.Start..m.Attributes.End]))];

    /// <summary>The formula of a member; null where there is none of the name.</summary>
    public string? Formula(string name) => root.Members.FirstOrDefault(m => m.Name.Name == name) is { } member ? Written(member) : null;

    string Written(SectionMember member) => Place(member) is var (start, end) ? Text[start..end] : "";

    /// <summary>
    /// Where a member's formula stands: from behind its equal sign to its semicolon without the blanks at both ends. Comments
    /// there belong to it, as Excel shows them with a query's formula (measured: shared A = /* in front */ 1 // behind).
    /// </summary>
    (int Start, int End) Place(SectionMember member)
    {
        var lexer = new MashupLexer(Text) { Position = member.Name.End };
        lexer.Read();
        var (start, end) = (lexer.End, member.End - 1);
        while (start < end && char.IsWhiteSpace(Text[start]))
            start++;
        while (end > start && char.IsWhiteSpace(Text[end - 1]))
            end--;
        return (start, end);
    }

    /// <summary>Whether there is a member of a name.</summary>
    public bool Contains(string name) => root.Members.Any(m => m.Name.Name == name);

    /// <summary>Adds a member behind the others.</summary>
    /// <param name="name">Its name, as it is meant: "Changed Orders".</param>
    /// <param name="formula">Its expression.</param>
    /// <param name="shared">Whether other sections see it.</param>
    /// <param name="attributes">A record to stand before it ("[Description = ""…""]"); null for none.</param>
    public void Add(string name, string formula, bool shared = true, string? attributes = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        Checked(formula);
        if (Contains(name))
            throw new InvalidOperationException($"The section has a member \"{name}\" already.");
        var line = Line;
        var end = root.Members.Count > 0 ? root.Members[^1].End : Beginning(root);
        Change((end, end, $"{line}{line}{(attributes == null ? "" : Attributes(attributes) + line)}{(shared ? "shared " : "")}{MashupNames.Text(name)} = {Ended(formula, line)};"));
    }

    /// <summary>Gives a member another expression.</summary>
    public void SetFormula(string name, string formula)
    {
        Checked(formula);
        var member = Member(name);
        Change((Place(member).Start, member.End - 1, Ended(formula, Line)));
    }

    /// <summary>Puts a record before a member in place of the one that is there; null takes it away.</summary>
    public void SetAttributes(string name, string? attributes)
    {
        var member = Member(name);
        if (member.Attributes is { } old)
        {
            var behind = old.End;
            while (attributes == null && behind < Text.Length && (char.IsWhiteSpace(Text[behind])))
                behind++;
            Change((old.Start, behind, attributes == null ? "" : Attributes(attributes)));
        }
        else if (attributes != null)
            Change((member.Start, member.Start, Attributes(attributes) + Line));
    }

    /// <summary>Takes a member out. Formulas that use it keep its name, which means nothing then.</summary>
    public void Remove(string name)
    {
        var member = Member(name);
        // With the blanks before it, so that no empty lines pile up; comments stay.
        var start = member.Start;
        while (start > 0 && char.IsWhiteSpace(Text[start - 1]))
            start--;
        Change((start, member.End, ""));
    }

    /// <summary>
    /// Gives a member another name, in all formulas of the section that use it. Formulas that used the new name before there
    /// was anything of it use the member from now on.
    /// </summary>
    /// <remarks>
    /// Excel refuses it too where a step or a parameter of the new name would take the member's place (measured: One renamed to
    /// Rates beside let Rates = 5, T = One in Rates + T); it does not see that a field does so ([Rates = 7, b = One]).
    /// </remarks>
    /// <exception cref="InvalidOperationException">There is a member of the new name, or a formula that uses the member has something of its own of that name.</exception>
    public void Rename(string name, string to)
    {
        ArgumentException.ThrowIfNullOrEmpty(to);
        var member = Member(name);
        if (name == to)
            return;
        if (Contains(to))
            throw new InvalidOperationException($"The section has a member \"{to}\" already.");
        var binding = NameBinding.Of(root);
        var uses = binding.UsesOf(member.Name).ToList();
        var written = MashupNames.Text(to);
        var others = binding.Free.Count(n => n.Name == to) + root.All.OfType<SectionNameExpression>().Count(n => n.Section.Name == Name && n.Member.Name == to);
        var (text, before) = (Text, root);
        Change([(member.Name.Start, member.Name.End, written), .. uses.Select(u => u is SectionNameExpression by ? (by.Member.Start, by.Member.End, written) : (u.Start, u.End, MashupFormula.Used(u, written)))]);
        if (NameBinding.Of(root).UsesOf(Member(to).Name).Count() != uses.Count + others)
        {
            (Text, root) = (text, before);
            throw new InvalidOperationException($"A formula uses \"{to}\" for something else.");
        }
    }

    SectionMember Member(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        return root.Members.FirstOrDefault(m => m.Name.Name == name) ?? throw new InvalidOperationException($"The section has no member \"{name}\".");
    }

    string Line => Text.Contains('\n') && !Text.Contains("\r\n", StringComparison.Ordinal) ? "\n" : "\r\n";

    /// <summary>The end of "section Section1;".</summary>
    static int Beginning(SectionNode root) => root.End;

    /// <summary>A formula whose last line is a comment needs another line before the semicolon.</summary>
    static string Ended(string formula, string line) => MashupLexer.EndsInComment(formula) ? formula + line : formula;

    static void Checked(string formula)
    {
        ArgumentNullException.ThrowIfNull(formula);
        MashupParser.ReadExpression(formula);
    }

    static string Attributes(string record) =>
        MashupParser.ReadExpression(record) is RecordExpression ? record : throw new ArgumentException("The attributes of a member are a record.", nameof(record));

    void Change(params ReadOnlySpan<(int Start, int End, string Text)> changes)
    {
        var text = MashupFormula.Changed(Text, changes);
        root = Read(text);
        Text = text;
    }
}
