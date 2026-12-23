using FreeSlate.Xlsx.Model.Dax;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// Finds columns that need themselves. A column of names cannot be sorted by one a formula makes of the names: the engine behind Excel opens such a
/// model and then answers no question about its calculated columns (measured: Place = SWITCH(Items[Name],"tea",1,"pen",2,3) and Name sorted by Place).
/// </summary>
static class ModelCircles
{
    /// <summary>Whether a calculated column needs another one of its model, also through measures and further calculated columns.</summary>
    public static bool Needs(ModelColumn calculated, ModelColumn column)
    {
        var model = calculated.Table.Model;
        var seen = new HashSet<object>(ReferenceEqualityComparer.Instance);
        var open = new Stack<(string? Formula, ModelTable Home)>([(calculated.Formula, calculated.Table)]);
        while (open.TryPop(out var item))
        {
            foreach (var name in Names(item.Formula))
            {
                var table = name.Table == null ? null : model[name.Table];
                if (model.Measure(name.Column!) is { } measure && (table == null || table == measure.Table))
                {
                    if (seen.Add(measure))
                        open.Push((measure.Formula, measure.Table));
                }
                else if ((table ?? (name.Table == null ? item.Home : null))?[name.Column!] is { } needed)
                {
                    if (needed == column)
                        return true;
                    if (seen.Add(needed))
                        open.Push((needed.Formula, needed.Table));
                }
            }
        }
        return false;
    }

    /// <summary>The names in brackets in a formula; none in one that cannot be read, which is wrong for other reasons.</summary>
    static List<NameSyntax> Names(string? formula)
    {
        if (formula == null)
            return [];
        try
        {
            return [.. DaxParser.Formula(formula).All().OfType<NameSyntax>().Where(n => n.Column != null)];
        }
        catch (DaxException)
        {
            return [];
        }
    }
}
