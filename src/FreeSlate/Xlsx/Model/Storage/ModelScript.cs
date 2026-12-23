using System.Xml.Linq;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// The script of a model ([MS-XLDM] 2.6.9): statements that create the measures and key figures, and behind them how each is shown. Excel gives
/// every measure a command of its own; older files have one for all.
/// </summary>
static partial class ModelScript
{
    /// <summary>What a statement of the script creates.</summary>
    sealed record Measure(string Table, string Name, string Formula, bool Implicit);

    sealed record Indicator(string Name, string Goal, string Status, string Trend, string StatusPicture, string TrendPicture);

    /// <summary>Puts the measures of a script into the tables of the model.</summary>
    public static void Read(XElement script, DataModel model)
    {
        var measures = new List<Measure>();
        var indicators = new List<Indicator>();
        foreach (var command in script.Items("Commands"))
        {
            var made = command.Annotation("Type")?.Value == "Implicit";
            foreach (var statement in ScriptText.Statements(command.Text("Text")))
                Read(statement.Text, made, measures, indicators);
        }

        // The formulas of a key figure's goal, state and trend are measures of their own, which field lists do not show.
        var helpers = new Dictionary<string, Measure>(StringComparer.OrdinalIgnoreCase);
        foreach (var indicator in indicators)
        {
            foreach (var name in (string[])[indicator.Goal, indicator.Status, indicator.Trend])
            {
                if (name.StartsWith('_') && measures.Find(m => DataModel.Same(m.Name, name)) is { } helper)
                    helpers[name] = helper;
            }
        }
        var looks = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
        foreach (var look in script.Items("CalculationProperties"))
            looks.TryAdd(Reference(look.Text("CalculationReference")), look);

        foreach (var measure in measures)
        {
            if (helpers.ContainsKey(measure.Name) || model[measure.Table] is not { } table || model.Measure(measure.Name) != null || table[measure.Name] != null || measure.Name.Length == 0)
                continue;
            var added = table.AddMeasure(measure.Name, measure.Formula);
            added.Implicit = measure.Implicit;
            if (looks.TryGetValue(measure.Name, out var look))
            {
                added.Description = look.Text("Description");
                added.Hidden = look.Text("Visible") == "false";
                added.Format = Format(look);
            }
            if (indicators.Find(i => DataModel.Same(i.Name, measure.Name)) is { } indicator)
            {
                added.Kpi = new ModelKpi
                {
                    Target = Formula(indicator.Goal),
                    Status = Formula(indicator.Status),
                    Trend = Formula(indicator.Trend),
                    StatusPicture = indicator.StatusPicture,
                    TrendPicture = indicator.TrendPicture,
                    TargetFormat = looks.TryGetValue(indicator.Goal, out var goal) ? Format(goal) : "",
                };
            }
        }

        // A goal that is a measure of its own ("Budget") is a formula that asks for it.
        string Formula(string name) => name.Length == 0 ? "" : helpers.TryGetValue(name, out var helper) ? helper.Formula : ScriptText.Quote(name, '[', ']');

        // The format is an expression of the script: a text in quotation marks.
        static string Format(XElement look) => look.Text("FormatString") is ['\'' or '"', ..] quoted ? new ScriptText.Reader(quoted).Name() : look.Text("FormatString");
    }

    static void Read(string statement, bool made, List<Measure> measures, List<Indicator> indicators)
    {
        var reader = new ScriptText.Reader(statement);
        if (!reader.Take("CREATE"))
            return;
        if (reader.Take("MEASURE"))
        {
            // CREATE MEASURE 'Sales'[Total]=SUM(Sales[Amount]); those Excel makes for a pivot table say of which cube they are: [Model].'Sales'[Sum of Amount]
            var table = reader.Name();
            while (reader.Take("."))
                table = reader.Name();
            var name = reader.Name();
            if (reader.Take("="))
                measures.Add(new Measure(table, name, reader.Rest, made));
        }
        else if (reader.Take("KPI") && reader.Take("CURRENTCUBE") && reader.Take("."))
        {
            // CREATE KPI CURRENTCUBE.[Total] AS Measures.[Total], ASSOCIATED_MEASURE_GROUP = 'Sales', GOAL = Measures.[_Total Goal], …
            var name = reader.Name();
            var parts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (reader.Take("AS"))
                parts["VALUE"] = reader.Expression();
            while (!reader.AtEnd)
            {
                var part = reader.Name();
                if (part.Length == 0 || !reader.Take("="))
                    break;
                parts[part] = reader.Expression();
            }
            indicators.Add(new Indicator(Reference(parts.GetValueOrDefault("VALUE", name)), Part("GOAL"), Part("STATUS"), Part("TREND"), Picture("STATUS_GRAPHIC"), Picture("TREND_GRAPHIC")));

            string Part(string word) => Reference(parts.GetValueOrDefault(word, ""));
            string Picture(string word) => new ScriptText.Reader(parts.GetValueOrDefault(word, "")).Name();
        }
    }

    /// <summary>The name a reference to a measure ends with: Measures.[Total] or [Total].</summary>
    public static string Reference(string text)
    {
        var reader = new ScriptText.Reader(text);
        var name = reader.Name();
        while (reader.Take("."))
            name = reader.Name();
        return name;
    }
}
