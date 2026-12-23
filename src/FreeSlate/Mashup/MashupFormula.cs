using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Mashup;

/// <summary>A step of a formula: a name and the expression behind it.</summary>
public readonly record struct MashupStep(string Name, string Formula);

/// <summary>
/// A formula of a query as a program works with it: its steps, the names it takes from outside, and changes that leave
/// the rest of the text as its writer left it, comments and blanks included.
/// </summary>
/// <example><code>
/// var formula = MashupFormula.Parse("let Source = Orders, Paid = Table.SelectRows(Source, each [Paid]) in Paid");
/// formula.AddStep("First", "Table.FirstN(Paid, 10)");
/// </code></example>
public sealed class MashupFormula
{
    NameBinding? binding;

    MashupFormula(string text, MashupExpression root) => (Text, Root) = (text, root);

    /// <summary>Reads a formula.</summary>
    /// <exception cref="MashupSyntaxException">The text is none; the exception tells where it stops being one.</exception>
    public static MashupFormula Parse(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        return new MashupFormula(text, MashupParser.ReadExpression(text));
    }

    /// <summary>The formula as it is written, with all changes.</summary>
    public string Text { get; private set; }

    /// <summary>The formula as a tree. Every change of the formula makes a new one.</summary>
    public MashupExpression Root { get; private set; }

    public override string ToString() => Text;

    /// <summary>The text of a piece of the tree.</summary>
    public string TextOf(MashupNode node)
    {
        ArgumentNullException.ThrowIfNull(node);
        return Text[node.Start..node.End];
    }

    NameBinding Binding => binding ??= NameBinding.Of(Root);

    LetExpression? Let => Root as LetExpression;

    /// <summary>The steps of the let the formula is; none where it is another expression.</summary>
    public IReadOnlyList<MashupStep> Steps => Let == null ? [] : [.. Let.Steps.Select(s => new MashupStep(s.Name.Name, TextOf(s.Value)))];

    /// <summary>The expression the formula comes to: what stands behind the word in, or the whole formula where it has no steps.</summary>
    public string Result
    {
        get => TextOf(Let?.Result ?? Root);
        set => Replace(Let?.Result ?? Root, value);
    }

    /// <summary>
    /// The names the formula uses and does not define itself, each once and in the order of the text: other queries,
    /// parameters, functions of the library. Those with a number sign (#date) belong to the language and are left out.
    /// </summary>
    public IReadOnlyList<string> OuterNames => [.. Binding.Free.Where(n => n.Quoted || !n.Name.StartsWith('#')).Select(n => n.Name).Distinct()];

    // --- Changes --------------------------------------------------------------------------------------------------

    /// <summary>Puts another text in the place of a piece of the formula. A text that leaves no formula is refused, and nothing changes.</summary>
    /// <exception cref="MashupSyntaxException">The formula is none with the new text.</exception>
    public void Replace(MashupNode node, string text)
    {
        ArgumentNullException.ThrowIfNull(node);
        ArgumentNullException.ThrowIfNull(text);
        Change([(node.Start, node.End, text)]);
    }

    /// <summary>Gives a step another expression.</summary>
    public void SetStep(string name, string formula)
    {
        var value = Step(name).Value;
        Change([(value.Start, value.End, Written(formula))]);
    }

    /// <summary>
    /// Adds a step behind another, or as the last one. What took the value of the step before it takes that of the new
    /// step then: the steps that follow, and the result.
    /// </summary>
    /// <param name="name">The name of the step, as it is meant: "Changed Type".</param>
    /// <param name="formula">Its expression, which may use the steps before it.</param>
    /// <param name="after">The step it stands behind; null for the last.</param>
    /// <exception cref="InvalidOperationException">The formula has a step of that name.</exception>
    public void AddStep(string name, string formula, string? after = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        formula = Written(formula);
        var line = Line;
        var written = MashupNames.Text(name);
        if (Let is not { Steps.Count: > 0 } let)
        {
            if (after != null)
                throw new InvalidOperationException($"The formula has no step \"{after}\".");
            if (name == "Source")
                throw new InvalidOperationException("The formula becomes the step \"Source\" itself; the new one needs another name.");
            var whole = Let != null ? Let.Result : Root;
            Change([(Root.Start, Root.End, $"let{line}    Source = {TextOf(whole)},{line}    {written} = {formula}{line}in{line}    {written}")]);
            return;
        }
        if (let.Steps.Any(s => s.Name.Name == name))
            throw new InvalidOperationException($"The formula has a step \"{name}\" already.");
        var before = after == null ? let.Steps[^1] : Step(after);
        var uses = Binding.UsesOf(before.Name).Where(u => u.Start < before.Start || u.Start >= before.End).ToList();
        Change([(before.End, before.End, "," + Blanks(before) + written + " = " + formula), .. uses.Select(u => (u.Start, u.End, Used(u, written)))],
            () => Binding.UsesOf(Step(name).Name).Count() >= uses.Count, name);
    }

    /// <summary>
    /// Takes a step out. What used it uses the step before it instead.
    /// </summary>
    /// <exception cref="InvalidOperationException">It is the first step and others use it, or the only one.</exception>
    public void RemoveStep(string name)
    {
        var step = Step(name);
        var steps = Let!.Steps;
        var at = steps.Select((s, i) => (s, i)).First(p => ReferenceEquals(p.s, step)).i;
        var uses = Binding.UsesOf(step.Name).Where(u => u.Start < step.Start || u.Start >= step.End).ToList();
        if (steps.Count == 1)
            throw new InvalidOperationException($"\"{name}\" is the only step of the formula.");
        if (at == 0 && uses.Count > 0)
            throw new InvalidOperationException($"\"{name}\" is the first step, and others use it: there is none before it to take its place.");
        // With the comma and the blanks that part it from the step before; the first one from the step behind it.
        if (at == 0)
        {
            Change([(step.Start, steps[1].Start, "")]);
            return;
        }
        var before = steps[at - 1].Name;
        var kept = Binding.UsesOf(before).Count(u => u.Start < step.Start || u.Start >= step.End);
        Change([(steps[at - 1].End, step.End, ""), .. uses.Select(u => (u.Start, u.End, Used(u, MashupNames.Text(before.Name))))],
            () => Binding.UsesOf(Step(before.Name).Name).Count() == kept + uses.Count, before.Name);
    }

    /// <summary>
    /// Gives a step another place. It works on the step it stands behind now where it worked on the one before it; what
    /// follows in the old place and in the new one is joined as when a step is taken out and added.
    /// </summary>
    /// <param name="name">The step.</param>
    /// <param name="place">Its new place among the steps, counted from 0.</param>
    /// <exception cref="InvalidOperationException">Steps that work on others would stand before them.</exception>
    public void MoveStep(string name, int place)
    {
        var step = Step(name);
        var steps = Let!.Steps;
        ArgumentOutOfRangeException.ThrowIfNegative(place);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(place, steps.Count);
        var names = steps.Select(s => s.Name.Name).ToList();
        var at = names.IndexOf(name);
        if (at == place)
            return;
        // The names in the step itself, before anything moves.
        var formula = TextOf(step.Value);
        var used = steps.Where(s => s != step).SelectMany(s => Binding.UsesOf(s.Name).Where(u => u.Start >= step.Value.Start && u.End <= step.Value.End).Select(u => (Use: u, s.Name.Name))).ToList();
        names.RemoveAt(at);
        var (before, after) = (at == 0 ? null : names[at - 1], place == 0 ? null : names[place - 1]);
        foreach (var (_, other) in used)
        {
            if (other == before ? after == null : names.IndexOf(other) >= place)
                throw new InvalidOperationException($"\"{name}\" uses the step \"{other}\" and cannot stand before it.");
        }
        if (after != null)
            formula = Changed(formula, [.. used.Where(u => u.Name == before).Select(u => (u.Use.Start - step.Value.Start, u.Use.End - step.Value.Start, Used(u.Use, MashupNames.Text(after))))]);
        var (text, root) = (Text, Root);
        try
        {
            RemoveStep(name);
            if (after != null)
                AddStep(name, formula, after);
            else
            {
                var first = Let!.Steps[0];
                Change([(first.Start, first.Start, $"{MashupNames.Text(name)} = {Written(formula)},{Blanks(first)}")]);
            }
        }
        catch (InvalidOperationException)
        {
            (Text, Root, binding) = (text, root, null);
            throw;
        }
    }

    /// <summary>What parts a step from the one before it: a line of its own with its blanks where it has one, else a blank.</summary>
    string Blanks(NamedExpression step)
    {
        var blanks = step.Start;
        while (blanks > 0 && Text[blanks - 1] is ' ' or '\t')
            blanks--;
        return blanks == 0 || MashupLexer.IsNewLine(Text[blanks - 1]) ? Line + Text[blanks..step.Start] : " ";
    }

    /// <summary>Gives a step another name, at all places that use it.</summary>
    /// <exception cref="InvalidOperationException">The formula has a step of the new name, or the name would mean something else at one of these places.</exception>
    public void RenameStep(string name, string to)
    {
        ArgumentException.ThrowIfNullOrEmpty(to);
        var step = Step(name);
        if (name == to)
            return;
        if (Let!.Steps.Any(s => s.Name.Name == to))
            throw new InvalidOperationException($"The formula has a step \"{to}\" already.");
        var written = MashupNames.Text(to);
        var uses = Binding.UsesOf(step.Name).ToList();
        // A parameter or a field of the new name may stand between the step and a use of it, and what meant something
        // outside may mean the step now.
        Change([(step.Name.Start, step.Name.End, written), .. uses.Select(u => (u.Start, u.End, Used(u, written)))],
            () => Binding.UsesOf(Step(to).Name).Count() == uses.Count, to);
    }

    /// <summary>Gives something outside another name wherever the formula uses it: a query that was renamed.</summary>
    public void RenameOuter(string name, string to)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        ArgumentException.ThrowIfNullOrEmpty(to);
        var uses = Binding.Free.Where(n => n.Name == name).ToList();
        if (uses.Count == 0 || name == to)
            return;
        var written = MashupNames.Text(to);
        var others = Binding.Free.Count(n => n.Name == to);
        Change([.. uses.Select(u => (u.Start, u.End, Used(u, written)))], () => Binding.Free.Count(n => n.Name == to) == uses.Count + others, to);
    }

    NamedExpression Step(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        return Let?.Steps.FirstOrDefault(s => s.Name.Name == name) ?? throw new InvalidOperationException($"The formula has no step \"{name}\".");
    }

    /// <summary>A name in the way a place uses it: behind its @, or as the member of its section.</summary>
    internal static string Used(MashupNode use, string written) => use is NameExpression { IsInclusive: true } ? "@" + written : written;

    /// <summary>An expression that is one by itself ("1, b = 2" would be two steps), ready to have something put behind it.</summary>
    string Written(string formula)
    {
        ArgumentNullException.ThrowIfNull(formula);
        MashupParser.ReadExpression(formula);
        return MashupLexer.EndsInComment(formula) ? formula + Line : formula;
    }

    string Line => Text.Contains("\r\n", StringComparison.Ordinal) ? "\r\n" : "\n";

    /// <summary>Changes some pieces of the text at once, or none where the names do not mean then what they are to.</summary>
    void Change((int Start, int End, string Text)[] changes, Func<bool>? holds = null, string name = "")
    {
        var (text, root) = (Text, Root);
        var changed = Changed(text, changes);
        (Root, Text, binding) = (MashupParser.ReadExpression(changed), changed, null);
        if (holds == null || holds())
            return;
        (Text, Root, binding) = (text, root, null);
        throw new InvalidOperationException($"The formula uses \"{name}\" for something else.");
    }

    /// <summary>A text with some pieces replaced.</summary>
    internal static string Changed(string text, ReadOnlySpan<(int Start, int End, string Text)> changes)
    {
        var sorted = changes.ToArray();
        Array.Sort(sorted, (a, b) => a.Start != b.Start ? a.Start.CompareTo(b.Start) : a.End.CompareTo(b.End));
        var made = new System.Text.StringBuilder(text.Length + 64);
        var at = 0;
        foreach (var (start, end, other) in sorted)
        {
            // What lies in a piece that was taken out is gone with it.
            if (start < at)
                continue;
            made.Append(text, at, start - at).Append(other);
            at = end;
        }
        return made.Append(text, at, text.Length - at).ToString();
    }
}
