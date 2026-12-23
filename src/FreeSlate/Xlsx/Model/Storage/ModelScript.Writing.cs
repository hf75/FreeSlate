using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Model.Storage;

static partial class ModelScript
{
    /// <summary>
    /// The note that makes the measures of a command a key figure: which of goal, state and trend follow the measure in this order, and the names of
    /// the pictures ("Goal Status|Three Traffic Lights Rimmed|"). Excel does not open a model with a statement CREATE KPI,
    /// whatever else says of the figure what Power Pivot may say of it (measured in some hundred forms: "the given key was not present in the
    /// dictionary"); without the statement it opens the model, with goal, state and trend as measures nobody sees. Statements of files stay.
    /// </summary>
    const string KeyFigure = "FreeSlate.KeyFigure";

    const string Goal = "Goal", Status = "Status", Trend = "Trend";

    const string Line = "----------------------------------------------------------", ByUser = "-- PowerPivot measures command (do not modify manually) --", ByExcel = "-- Excel measure command (do not modify manually) --";

    /// <summary>
    /// Puts the measures of a model into its script. Commands of measures that say what they said stay as they are; one that says something else
    /// gets a new command in the place of the old.
    /// </summary>
    /// <param name="stored">The model the script was read with, null for a new script.</param>
    public static void Write(XElement script, DataModel model, StoredModel? stored)
    {
        XElement commands = script.Child("Commands")!, looks = script.Child("CalculationProperties")!;
        var before = stored?.Measures.Keys.ToDictionary(m => m.Name, StringComparer.OrdinalIgnoreCase) ?? [];
        // Which measures of the file are what they were, by what they were called.
        var changed = new List<(ModelMeasure Measure, ModelMeasure? Was)>();
        var gone = new Dictionary<string, ModelMeasure>(before, StringComparer.OrdinalIgnoreCase);
        var kept = new List<(ModelMeasure Measure, ModelMeasure Was)>();
        foreach (var measure in model.Measures)
        {
            var was = model.Stored?.Measures.GetValueOrDefault(measure) is { } name ? before.GetValueOrDefault(name) : null;
            if (was != null && was.Name == measure.Name && was.Table.Name == measure.Table.Name && was.Formula == measure.Formula && was.Implicit == measure.Implicit && Same(was.Kpi, measure.Kpi))
            {
                gone.Remove(was.Name);
                kept.Add((measure, was));
            }
            else
                changed.Add((measure, was));
        }

        // The key figures among those that are gone or change, and the measures for their goals, states and trends.
        var figures = new Dictionary<string, Indicator>(StringComparer.OrdinalIgnoreCase);
        var helpers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (gone.Values.Any(m => m.Kpi != null))
        {
            foreach (var figure in Created(script).Indicators.Where(i => gone.ContainsKey(i.Name) && figures.TryAdd(i.Name, i)))
            {
                foreach (var part in (string[])[figure.Goal, figure.Status, figure.Trend])
                {
                    if (Indicator.IsHelper(part) && !before.ContainsKey(part))
                        helpers[part] = figure.Name;
                }
            }
        }

        // Take out what creates measures that are gone or change; a command stands where the first of its statements stood.
        var places = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
        if (gone.Count > 0)
        {
            foreach (var command in commands.Elements().ToList())
            {
                var text = command.Text("Text");
                var rest = new StringBuilder();
                int at = 0, left = 0;
                foreach (var (statement, start, end) in ScriptText.Statements(text))
                {
                    var name = Created(statement);
                    if (name != null && (gone.ContainsKey(name) || helpers.TryGetValue(name, out name)))
                    {
                        places.TryAdd(name, command);
                        rest.Append(text, at, start - at);
                        at = end;
                    }
                    else
                        left++;
                }
                if (at == 0)
                    continue;
                if (left > 0)
                    command.Put("Text", rest.Append(text, at, text.Length - at).ToString());
                else
                    command.AddAnnotation(places); // it goes, as soon as others have taken its place
            }
        }
        var written = new Dictionary<ModelMeasure, List<Part>>();
        foreach (var (measure, was) in changed)
        {
            var figure = was == null ? null : figures.GetValueOrDefault(was.Name);
            var own = was == null || figure?.Statement == null ? null : Parts(measure, was, figure, helpers);
            var command = Command(measure, written[measure] = own ?? Parts(measure), figure?.Statement, own != null);
            if (was != null && places.TryGetValue(was.Name, out var place))
                place.AddBeforeSelf(command);
            else
                commands.Add(command);
        }
        foreach (var command in commands.Elements().ToList())
        {
            if (command.Annotation<Dictionary<string, XElement>>() != null)
                command.Remove();
        }

        // How they are shown.
        var known = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
        foreach (var look in looks.Elements())
            known.TryAdd(Shown(look), look);
        foreach (var (measure, was) in kept)
            Show(known.GetValueOrDefault(measure.Name) ?? Add(), measure, was);
        foreach (var (name, measure) in gone)
        {
            var now = changed.Find(c => c.Was == measure).Measure;
            if (now == null)
                Forget(name);
            if (measure.Kpi == null)
                continue;
            foreach (var part in helpers.Where(h => DataModel.Same(h.Value, name)).Select(h => h.Key))
            {
                if (now == null || !written[now].Exists(p => DataModel.Same(p.Name, part)))
                    Forget(part);
            }
            if (now?.Kpi == null)
                Forget($"{KeyFigures}.{name}");
            else if (now.Name != name && known.GetValueOrDefault($"{KeyFigures}.{name}") is { } figure)
                figure.Put("CalculationReference", $"{KeyFigures}.{ScriptText.Quote(now.Name, '[', ']')}");
        }
        foreach (var (measure, was) in changed)
        {
            var look = was == null ? null : known.GetValueOrDefault(was.Name);
            if (look != null && was!.Implicit != measure.Implicit)
            {
                look.Remove();
                look = null;
            }
            Show(look ?? Add(), measure, look == null ? null : was);
            foreach (var part in written[measure].Skip(1))
            {
                var format = part.Kind == Goal ? measure.Kpi!.TargetFormat : "";
                if (!known.TryGetValue(part.Name, out var shown))
                    ShowHelper(Add(), part.Name, format);
                else if (part.Kind == Goal && format != was?.Kpi?.TargetFormat)
                    ShowHelper(shown, part.Name, format);
            }
        }

        void Forget(string name)
        {
            if (known.Remove(name, out var look))
                look.Remove();
        }

        XElement Add()
        {
            // The last one is that of the member that stands for no measure, which comes with the first measure.
            if (looks.Elements().LastOrDefault() is not { } last || !last.Text("CalculationReference").StartsWith("Measures.", StringComparison.OrdinalIgnoreCase))
            {
                looks.Add(last = Look());
                last.Put("CalculationReference", $"Measures.{ScriptText.Quote(Definitions.NoMeasure, '[', ']')}");
                last.Put("Visible", "false", "Description");
            }
            var look = Look();
            last.AddBeforeSelf(look);
            return look;
        }

        static XElement Look() => Definitions.New("CalculationProperty").With("CalculationReference CalculationType=Member Description FormatString ForeColor BackColor FontName FontSize FontFlags " +
            "NonEmptyBehavior AssociatedMeasureGroupID DisplayFolder Language Translations");
    }

    /// <summary>What the look of a measure has its annotations behind.</summary>
    const string LastOfLook = "Language";

    static bool Same(ModelKpi? a, ModelKpi? b) => a == null ? b == null : b != null && a.Target == b.Target && a.Status == b.Status && a.Trend == b.Trend
        && a.StatusPicture == b.StatusPicture && a.TrendPicture == b.TrendPicture && a.TargetFormat == b.TargetFormat;

    /// <summary>The measure a statement creates, or that of the key figure it creates; null for other statements.</summary>
    static string? Created(string statement)
    {
        var measures = new List<Measure>();
        var indicators = new List<Indicator>();
        Read(statement, false, measures, indicators);
        return measures.Count > 0 ? measures[0].Name : indicators.Count > 0 ? indicators[0].Name : null;
    }

    /// <summary>A measure as a command creates it: the user's own, or one for the goal, the state or the trend of a key figure.</summary>
    /// <param name="Kind">What it says of the key figure; empty for the measure itself.</param>
    sealed record Part(string Kind, string Name, string Formula);

    /// <summary>The same for a measure whose statement in the file is to stay: null where that would not say any more what the model says.</summary>
    static List<Part>? Parts(ModelMeasure measure, ModelMeasure was, Indicator figure, Dictionary<string, string> helpers)
    {
        if (measure.Kpi is not { } kpi || was.Kpi is not { } old || measure.Name != was.Name || measure.Table.Name != was.Table.Name
            || (kpi.StatusPicture, kpi.TrendPicture) != (old.StatusPicture, old.TrendPicture))
            return null;
        var parts = new List<Part> { new("", measure.Name, measure.Formula) };
        return Add(Goal, figure.Goal, kpi.Target, old.Target) && Add(Status, figure.Status, kpi.Status, old.Status) && Add(Trend, figure.Trend, kpi.Trend, old.Trend) ? parts : null;

        bool Add(string kind, string name, string formula, string before)
        {
            if (!helpers.ContainsKey(name) || formula.Trim().Length == 0)
                return formula == before;
            parts.Add(new Part(kind, name, formula));
            return true;
        }
    }

    /// <summary>A measure and those that belong to it as a key figure, with their formulas.</summary>
    static List<Part> Parts(ModelMeasure measure)
    {
        var parts = new List<Part> { new("", measure.Name, measure.Formula) };
        if (measure.Kpi is { } kpi)
        {
            foreach (var (kind, formula) in ((string, string)[])[(Goal, kpi.Target), (Status, kpi.Status), (Trend, kpi.Trend)])
            {
                if (formula.Trim().Length > 0)
                    parts.Add(new Part(kind, Free($"_{measure.Name} {kind}"), formula));
            }
        }
        return parts;

        string Free(string name)
        {
            var free = name;
            for (var i = 2; measure.Table.Model.Measure(free) != null || measure.Table[free] != null; i++)
                free = string.Create(CultureInfo.InvariantCulture, $"{name} {i}");
            return free;
        }
    }

    /// <summary>The command that creates a measure, as Excel writes it.</summary>
    /// <param name="parts">The measure, and those that belong to it as a key figure.</param>
    /// <param name="figure">The statement of the file that made the measure a key figure; null where there was none.</param>
    /// <param name="stays">Whether that statement says what the model says.</param>
    static XElement Command(ModelMeasure measure, List<Part> parts, string? figure, bool stays)
    {
        var text = new StringBuilder();
        if (measure.Implicit)
            text.Append(ByExcel);
        else
            text.Append(Line).Append('\n').Append(ByUser).Append('\n').Append(Line);
        text.Append("\n\n\n");
        var table = ScriptText.Quote(measure.Table.Name, '\'', '\'');
        foreach (var (_, name, formula) in parts)
        {
            if (name.Length > DataModel.LongestMeasure)
                throw new InvalidOperationException($"The name of the key figure {measure.Name} is too long: that of its measure {name} has more than {DataModel.LongestMeasure} characters.");
            string closed;
            try
            {
                closed = ScriptText.Closed(formula);
            }
            catch (FormatException e)
            {
                throw new InvalidOperationException($"The formula of the measure {name} cannot be written: {e.Message}", e);
            }
            text.Append("CREATE MEASURE ").Append(measure.Implicit ? "[Model]." : "").Append(table).Append(ScriptText.Quote(name, '[', ']')).Append('=').Append(closed).Append(";\n");
        }
        if (stays)
            text.Append(figure).Append(";\n");
        else if (measure.Kpi is { } kpi && figure != null)
        {
            var name = ScriptText.Quote(measure.Name, '[', ']');
            text.Append("CREATE KPI CURRENTCUBE.").Append(name).Append(" AS Measures.").Append(name).Append(", ASSOCIATED_MEASURE_GROUP = ").Append(table);
            foreach (var part in parts.Skip(1))
                text.Append(", ").Append(part.Kind.ToUpperInvariant()).Append(" = Measures.").Append(ScriptText.Quote(part.Name, '[', ']'));
            foreach (var (kind, picture) in ((string, string)[])[(Status, kpi.StatusPicture), (Trend, kpi.TrendPicture)])
            {
                if (picture.Length > 0)
                    text.Append(", ").Append(kind.ToUpperInvariant()).Append("_GRAPHIC = ").Append(ScriptText.Quote(picture, '\'', '\''));
            }
            text.Append(";\n");
        }
        var command = Definitions.New("Command", Definitions.New("Text", text.ToString()));
        var notes = Definitions.New("Annotations");
        if (measure.Implicit)
        {
            notes.Add(Definitions.Note("Type", "Implicit"));
            notes.Add(Definitions.Note("Application", "Excel"));
            // SUM('Sales'[Amount]): what it does with which column.
            var reader = new ScriptText.Reader(measure.Formula);
            var function = reader.Name();
            if (reader.Take("("))
            {
                reader.Name();
                notes.Add(Definitions.Note("Column", reader.Name()));
                notes.Add(Definitions.Note("Aggregation", Aggregation(function)));
            }
        }
        notes.Add(Definitions.Note("FullName", measure.Name));
        notes.Add(Definitions.Note("Table", measure.Table.Name));
        if (measure.Kpi is { } own && figure == null)
            notes.Add(Definitions.Note(KeyFigure, $"{string.Join(' ', parts.Skip(1).Select(p => p.Kind))}|{own.StatusPicture}|{own.TrendPicture}"));
        command.Add(notes);
        return command;
    }

    /// <summary>What Excel calls what a function does with the values of a column (measured with the eleven functions pivot tables offer).</summary>
    static string Aggregation(string function) => function.ToUpperInvariant() switch
    {
        "SUM" => "Sum",
        "COUNTA" or "COUNT" => "Count",
        "AVERAGE" => "Average",
        "MIN" => "Min",
        "MAX" => "Max",
        "DISTINCTCOUNT" => "DistinctCount",
        "STDEV.S" => "StdDev",
        "STDEV.P" => "StdDevp",
        "VAR.S" => "Var",
        "VAR.P" => "Varp",
        _ => function,
    };

    /// <summary>Puts into the look of a measure what the model says otherwise than before.</summary>
    static void Show(XElement look, ModelMeasure measure, ModelMeasure? was)
    {
        if (was?.Name != measure.Name)
            look.Put("CalculationReference", ScriptText.Quote(measure.Name, '[', ']'));
        if ((was?.Description ?? "") != measure.Description)
            look.Put("Description", measure.Description);
        if ((was?.Hidden ?? false) != measure.Hidden)
        {
            // Excel writes "Visible" anew by its own note as soon as it adds a measure: without the note a hidden one is seen again.
            look.Child("Visible")?.Remove();
            if (measure.Hidden)
                look.Put("Visible", "false", "Description");
            if (look.Child("Annotations") != null)
                look.Note("IsPrivate", measure.Hidden ? "True" : "False", LastOfLook);
        }
        if (was == null && measure.Implicit)
        {
            Notes(look, "Implicit", measure.Hidden);
            look.Add(Definitions.New("ddl300:VisualizationProperties", Definitions.New("ddl300:IsSimpleMeasure", "true")));
        }
        if (was == null || was.Format != measure.Format)
        {
            if (!measure.Implicit || measure.Format.Length > 0)
                look.Put("FormatString", ScriptText.Quote(measure.Format, '\'', '\''));
            if (!measure.Implicit)
            {
                Notes(look, "User", measure.Hidden);
                look.Note("Format", ModelFormats.Kept(measure.Format), LastOfLook);
            }
        }
    }

    static void Notes(XElement look, string type, bool hidden)
    {
        if (look.Child("Annotations") != null)
            return;
        look.Note("Type", type, LastOfLook);
        look.Note("IsPrivate", hidden ? "True" : "False", LastOfLook);
    }

    /// <summary>The goal, the state and the trend of a key figure are measures nobody sees.</summary>
    static void ShowHelper(XElement look, string name, string format)
    {
        look.Put("CalculationReference", ScriptText.Quote(name, '[', ']'));
        look.Put("Visible", "false", "Description");
        look.Put("FormatString", ScriptText.Quote(format, '\'', '\''));
        Notes(look, "User", true);
        look.Note("Format", ModelFormats.Kept(format), LastOfLook);
    }
}
