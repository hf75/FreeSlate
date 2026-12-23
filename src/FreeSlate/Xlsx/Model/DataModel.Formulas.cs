using FreeSlate.Xlsx.Model.Dax;

namespace FreeSlate.Xlsx.Model;

// What Excel asks of a measure's formula before it takes it.
public sealed partial class DataModel
{
    /// <summary>
    /// Makes sure that a formula can be one of a measure: that it can be read, and does not need the measure itself, by whatever way. Names that are
    /// not in the model, functions there are not and values that do not fit are no reason to refuse it (all measured): the measure has no value then.
    /// </summary>
    /// <param name="name">What the measure is called.</param>
    /// <returns>The formula without blanks at its ends.</returns>
    /// <exception cref="DaxException">It cannot.</exception>
    internal string Checked(string name, string formula)
    {
        formula = formula.Trim();
        // A formula of the model has no equals sign before it: =SUM(Sales[Qty]) is refused.
        if (formula.StartsWith('='))
            throw new DaxException(DaxError.Syntax, "A formula of the data model begins without an equals sign.").In($"[{name}]");
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var open = new Stack<Syntax>([DaxParser.Formula(formula)]);
        while (open.TryPop(out var syntax))
        {
            foreach (var part in syntax.All().OfType<NameSyntax>())
            {
                // Before a measure's name may stand that of its table, which has no column of the name.
                if (part.Column is not { } called || part.Table != null && this[part.Table]?[called] != null)
                    continue;
                if (Same(called, name))
                    throw new DaxException(DaxError.Circle, $"The measure {name} would need its own value.").In($"[{name}]");
                if (!seen.Add(called) || Measure(called) is not { } measure)
                    continue;
                try
                {
                    open.Push(DaxParser.Formula(measure.Formula));
                }
                catch (DaxException)
                {
                    // One of a file that cannot be read has no value, and needs none.
                }
            }
        }
        return formula;
    }
}
