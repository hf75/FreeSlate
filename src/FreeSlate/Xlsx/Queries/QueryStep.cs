using System.Collections;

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
    /// <exception cref="InvalidOperationException">The query has a step of the name, or the name is empty.</exception>
    public string Name
    {
        get => name;
        set
        {
            var (let, at) = Now;
            if (value == name)
                return;
            QuerySteps.Check(let, value);
            steps.Query.Formula = let.Rename(at, value).Text;
            name = value;
        }
    }

    /// <summary>The step's expression in the language M.</summary>
    /// <exception cref="InvalidOperationException">The text is no expression.</exception>
    public string Formula
    {
        get
        {
            var (let, at) = Now;
            return let.Formula(at);
        }
        set
        {
            var (let, at) = Now;
            steps.Query.Formula = let.SetFormula(at, QuerySteps.Expression(value)).Text;
        }
    }

    /// <summary>The step's place among the steps, counted from zero. Moved elsewhere it works on the step before its new place, and the one behind it on it.</summary>
    /// <exception cref="InvalidOperationException">A step that works on another cannot be the first.</exception>
    public int Index
    {
        get => Now.At;
        set
        {
            var (let, at) = Now;
            ArgumentOutOfRangeException.ThrowIfNegative(value);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(value, let.Steps.Count);
            steps.Query.Formula = let.Move(at, value).Text;
        }
    }

    /// <summary>Takes the step out of the query; steps that worked on it work on the one it worked on.</summary>
    /// <exception cref="InvalidOperationException">It is the only step, or one that others need and that works on none itself.</exception>
    public void Delete()
    {
        var (let, at) = Now;
        steps.Query.Formula = let.Remove(at).Text;
    }

    (MLet Let, int At) Now => MLet.Read(steps.Query.Formula) is { } let && let.Find(name) is >= 0 and var at ? (let, at) : throw new InvalidOperationException($"The query {steps.Query.Name} has no step {name} any more.");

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
                read = (formula, MLet.Read(formula) is { } let ? [.. let.Steps.Select(s => new QueryStep(this, s.Name.Value))] : []);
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
    /// Adds a step behind another one, behind the last where none is given. What worked on that step, the next one or
    /// what the query gives, works on the new one, as in Excel's query editor.
    /// </summary>
    /// <param name="name">The step's name.</param>
    /// <param name="formula">Its expression in the language M, which usually names the step before.</param>
    /// <exception cref="InvalidOperationException">The query has a step of the name, its formula has no steps, or the text is no expression.</exception>
    public QueryStep Add(string name, string formula, QueryStep? after = null)
    {
        if (MLet.Read(Query.Formula) is not { } let)
            throw new InvalidOperationException($"The formula of the query {Query.Name} has no steps.");
        Check(let, name);
        var at = after == null ? let.Steps.Count - 1 : let.Find(after.Name);
        if (at < 0)
            throw new InvalidOperationException($"The query {Query.Name} has no step {after!.Name} any more.");
        Query.Formula = let.Insert(at, name, Expression(formula)).Text;
        return this[name]!;
    }

    internal static void Check(MLet let, string name)
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        if (let.Find(name) >= 0)
            throw new InvalidOperationException($"The query has a step {name}.");
    }

    internal static string Expression(string formula)
    {
        ArgumentNullException.ThrowIfNull(formula);
        return MNames.Read(formula) != null ? formula.Trim() : throw new InvalidOperationException("The text is no expression of the language M.");
    }
}
