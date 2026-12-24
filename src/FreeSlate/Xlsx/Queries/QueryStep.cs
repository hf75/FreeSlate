using System.Collections;
using FreeSlate.Mashup;
using FreeSlate.Mashup.Syntax;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// A step of a query: a name and the expression that makes its table out of the table of the step before
/// (#"Changed Type" = Table.TransformColumnTypes(Source, …)), as the list "Applied Steps" of Excel's query editor has them.
/// </summary>
public sealed class QueryStep
{
    internal QueryStep(QuerySteps steps, string name) => (this.steps, this.name) = (steps, name);

    readonly QuerySteps steps;
    string name;

    /// <summary>The step's name. A new one takes the place of the old wherever the query names the step.</summary>
    /// <exception cref="InvalidOperationException">The query has a step of the name, or something else in it that would take the step's place.</exception>
    public string Name
    {
        get => name;
        set
        {
            Change(formula => formula.RenameStep(name, value));
            name = value;
        }
    }

    /// <summary>The step's expression in the language M.</summary>
    /// <exception cref="InvalidOperationException">The text is no expression.</exception>
    public string Formula
    {
        get => Now.Steps.First(s => s.Name == name).Formula;
        set => Change(formula => formula.SetStep(name, value));
    }

    /// <summary>The step's place among the steps, counted from zero. Moved elsewhere it works on the step before its new place, and what follows on it.</summary>
    /// <exception cref="InvalidOperationException">The step works on others that would stand behind it.</exception>
    public int Index
    {
        get => Now.Steps.TakeWhile(s => s.Name != name).Count();
        set => Change(formula => formula.MoveStep(name, value));
    }

    /// <summary>
    /// Evaluates the query up to this step and gives what it makes, as Excel's query editor does where the step is
    /// chosen. What is wrong with the steps behind it does not matter.
    /// </summary>
    /// <param name="options">What the preview is to show; null for the first 1,000 rows and a profile of their columns.</param>
    /// <param name="cancel">Ends the evaluation.</param>
    public Task<QueryPreview> PreviewAsync(PreviewOptions? options = null, CancellationToken cancel = default)
    {
        _ = Now;
        return Previewing.Look(steps.Query, name, MashupNames.Text(name), options, cancel);
    }

    /// <summary>Does what <see cref="PreviewAsync"/> does and waits for it (in a browser only the other one works with sources that take their time).</summary>
    public QueryPreview Preview(PreviewOptions? options = null, CancellationToken cancel = default) => Refreshing.Wait(() => PreviewAsync(options, cancel));

    /// <summary>Takes the step out of the query; what worked on it works on the step before it.</summary>
    /// <exception cref="InvalidOperationException">It is the only step, or the first one and others work on it.</exception>
    public void Delete() => Change(formula => formula.RemoveStep(name));

    MashupFormula Now => SectionText.Read(steps.Query.Formula) is { } formula && formula.Steps.Any(s => s.Name == name) ? formula : throw new InvalidOperationException($"The query {steps.Query.Name} has no step {name} any more.");

    void Change(Action<MashupFormula> change) => steps.Change(Now, change);

    public override string ToString() => name;
}

/// <summary>The steps of a query in their order. A query whose formula is no let expression has none.</summary>
public sealed class QuerySteps : IReadOnlyList<QueryStep>
{
    internal QuerySteps(Query query) => Query = query;

    internal Query Query { get; }

    (string Formula, QueryStep[] Steps) read = ("", []);

    QueryStep[] All
    {
        get
        {
            var formula = Query.Formula;
            if (read.Formula != formula)
                read = (formula, SectionText.Read(formula) is { } said ? [.. said.Steps.Select(s => new QueryStep(this, s.Name))] : []);
            return read.Steps;
        }
    }

    public int Count => All.Length;

    public QueryStep this[int index] => All[index];

    /// <summary>The step of a name; null where there is none.</summary>
    public QueryStep? this[string name] => Array.Find(All, s => s.Name == name);

    public IEnumerator<QueryStep> GetEnumerator() => ((IEnumerable<QueryStep>)All).GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>
    /// Adds a step behind another one, behind the last where none is given. What worked on that step, those that follow and
    /// what the query gives, works on the new one. A formula without steps becomes the step Source, on which the new one works.
    /// </summary>
    /// <param name="name">The step's name.</param>
    /// <param name="formula">Its expression in the language M, which usually names the step before.</param>
    /// <exception cref="InvalidOperationException">The query has a step of the name, its formula is no text in M, or the text given is no expression.</exception>
    public QueryStep Add(string name, string formula, QueryStep? after = null)
    {
        Change(SectionText.Read(Query.Formula) ?? throw new InvalidOperationException($"The formula of the query {Query.Name} cannot be read."), said => said.AddStep(name, formula, after?.Name));
        return this[name]!;
    }

    /// <summary>Changes the query's formula, or leaves it where what is asked for is refused.</summary>
    internal void Change(MashupFormula formula, Action<MashupFormula> change)
    {
        try
        {
            change(formula);
        }
        catch (MashupSyntaxException wrong)
        {
            throw new InvalidOperationException($"The text is no expression of the language M. {wrong.Message}", wrong);
        }
        Query.Formula = formula.Text;
    }
}
