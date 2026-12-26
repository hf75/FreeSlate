using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// The templates of charts a session of Excel knows, and the chart it begins with. Excel keeps both for its user, here they are the program's to keep.
public sealed partial class ExcelApplication
{
    /// <summary>What charts look like that macros and users insert without saying of what kind; null for <see cref="DefaultChartKind"/> in the usual looks.</summary>
    public ChartTemplate? DefaultChart { get; set; }

    /// <summary>The kind of such charts: columns, until somebody says another.</summary>
    public ChartKind DefaultChartKind { get; set; } = ChartKind.Column;

    /// <summary>The kinds of charts a user made and gave a name.</summary>
    public IDictionary<string, ChartTemplate> ChartTemplates { get; } = new Dictionary<string, ChartTemplate>(StringComparer.OrdinalIgnoreCase);

    /// <summary>Where a template lies: a name alone is one in the folder Excel keeps the user's in.</summary>
    internal string TemplatePath(VbaArguments a, string name, bool isNew)
    {
        if (name.Trim().Length == 0)
            throw ExcelErrors.Failed();
        // Whatever it ends in, Excel puts its own ending behind it (measured).
        if (!name.EndsWith(".crtx", StringComparison.OrdinalIgnoreCase))
            name += ".crtx";
        return name.Contains('\\', StringComparison.Ordinal) || name.Contains('/', StringComparison.Ordinal) || name.Contains(':', StringComparison.Ordinal) || !isNew && HasFile(PathOf(a, name))
            ? PathOf(a, name) : SettingsFolder + "\\Templates\\Charts\\" + name;
    }

    /// <summary>A template by its name or its file; null where there is none.</summary>
    internal ChartTemplate? ReadTemplate(VbaArguments a, string name)
    {
        if (ChartTemplates.TryGetValue(name, out var known))
            return known;
        var path = TemplatePath(a, name, false);
        if (!HasFile(path))
            return null;
        try
        {
            return ChartTemplate.Open(ReadFile(path));
        }
        catch (InvalidDataException)
        {
            throw new VbaException(-2134163456, "The file is no chart template.");
        }
    }

    /// <summary>Has charts begin as a kind, or as a template of a name.</summary>
    internal void SetDefaultChart(VbaArguments a, VbaValue what)
    {
        if (what.Kind != VbaKind.String)
        {
            // xlBuiltIn is what Excel came with.
            (DefaultChart, DefaultChartKind) = (null, what.ToInt32() == 21 ? ChartKind.Column : ChartChoices.KindOf(what)?.Kind ?? throw ExcelErrors.MethodFailed("SetDefaultChart", "Chart"));
            return;
        }
        DefaultChart = ReadTemplate(a, what.ToText()) ?? throw ExcelErrors.MethodFailed("SetDefaultChart", "Chart");
    }

    /// <summary>Gives a new chart of no kind the one charts begin with.</summary>
    internal void Begin(Chart chart)
    {
        if (DefaultChart is { } template)
            chart.Apply(template);
        else if (DefaultChartKind != ChartKind.Column)
            chart.Kind = DefaultChartKind;
    }
}
