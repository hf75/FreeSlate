using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Model.Storage;

static partial class ModelScript
{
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
        // The key figures Excel made: those it takes with their statement.
        var figures = new List<Indicator>();
        foreach (var command in commands.Elements())
        {
            foreach (var statement in ScriptText.Statements(command.Text("Text")))
                Read(statement.Text, false, [], figures);
        }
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

        // Take out what creates measures that are gone or change; a command stands where the first of its statements stood.
        var places = new Dictionary<string, XElement>(StringComparer.OrdinalIgnoreCase);
        if (gone.Count > 0)
        {
            var helpers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var measure in gone.Values.Where(m => m.Kpi != null))
            {
                foreach (var part in Helpers(measure.Name))
                    helpers[part] = measure.Name;
            }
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
        foreach (var (measure, was) in changed)
        {
            var command = Command(measure, was != null && figures.Exists(f => DataModel.Same(f.Name, was.Name)));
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
        foreach (var look in looks.Elements().Where(IsOfMeasure))
            known.TryAdd(Reference(look.Text("CalculationReference")), look);
        foreach (var (measure, was) in kept)
            Show(known.GetValueOrDefault(measure.Name) ?? Add(), measure, was);
        foreach (var (name, measure) in gone)
        {
            foreach (var part in measure.Kpi == null ? [] : Helpers(name))
                known.GetValueOrDefault(part)?.Remove();
            if (!changed.Exists(c => c.Was == measure))
                known.GetValueOrDefault(name)?.Remove();
        }
        foreach (var (measure, was) in changed)
        {
            var look = was == null ? null : known.GetValueOrDefault(was.Name);
            if (look != null && was!.Implicit != measure.Implicit)
            {
                look.Remove();
                look = null;
            }
            var shown = look == null ? null : was;
            Show(look ??= Add(), measure, shown);
            if (measure.Kpi is { } kpi && !(was != null && figures.Exists(f => DataModel.Same(f.Name, was.Name))))
                look.Note(Pictures, kpi.StatusPicture + "|" + kpi.TrendPicture, LastOfLook);
            else
                look.Child("Annotations")?.Elements().FirstOrDefault(n => n.Text("Name") == Pictures)?.Remove();
            foreach (var (part, _) in Parts(measure).Where(p => p.Name != measure.Name))
                ShowHelper(Add(), part, part == Helpers(measure.Name)[0] ? measure.Kpi!.TargetFormat : "");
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

    /// <summary>What the measures for the goal, the state and the trend of a key figure are called.</summary>
    static string[] Helpers(string name) => [$"_{name} Goal", $"_{name} Status", $"_{name} Trend"];

    /// <summary>The measure a statement creates, or that of the key figure it creates; null for other statements.</summary>
    static string? Created(string statement)
    {
        var measures = new List<Measure>();
        var indicators = new List<Indicator>();
        Read(statement, false, measures, indicators);
        return measures.Count > 0 ? measures[0].Name : indicators.Count > 0 ? indicators[0].Name : null;
    }

    /// <summary>A measure and those that belong to it as a key figure, with their formulas.</summary>
    static List<(string Name, string Formula)> Parts(ModelMeasure measure)
    {
        var parts = new List<(string, string)> { (measure.Name, measure.Formula) };
        if (measure.Kpi is { } kpi)
        {
            var names = Helpers(measure.Name);
            parts.Add((names[0], kpi.Target));
            parts.Add((names[1], kpi.Status));
            parts.Add((names[2], kpi.Trend));
            parts.RemoveAll(p => p.Item2.Trim().Length == 0);
        }
        return parts;
    }

    /// <summary>The command that creates a measure, as Excel writes it.</summary>
    /// <param name="figure">Whether the measure is a key figure by a statement Excel wrote.</param>
    static XElement Command(ModelMeasure measure, bool figure)
    {
        var text = new StringBuilder();
        if (measure.Implicit)
            text.Append(ByExcel);
        else
            text.Append(Line).Append('\n').Append(ByUser).Append('\n').Append(Line);
        text.Append("\n\n\n");
        var table = ScriptText.Quote(measure.Table.Name, '\'', '\'');
        var parts = Parts(measure);
        foreach (var (name, formula) in parts)
        {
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
        if (figure && measure.Kpi is { } kpi)
        {
            var name = ScriptText.Quote(measure.Name, '[', ']');
            text.Append("CREATE KPI CURRENTCUBE.").Append(name).Append(" AS Measures.").Append(name).Append(", ASSOCIATED_MEASURE_GROUP = ").Append(table);
            var names = Helpers(measure.Name);
            for (var i = 0; i < names.Length; i++)
            {
                if (parts.Exists(p => p.Name == names[i]))
                    text.Append(", ").Append(i switch { 0 => "GOAL", 1 => "STATUS", _ => "TREND" }).Append(" = Measures.").Append(ScriptText.Quote(names[i], '[', ']'));
                if (i == 1 && kpi.StatusPicture.Length > 0)
                    text.Append(", STATUS_GRAPHIC = ").Append(ScriptText.Quote(kpi.StatusPicture, '\'', '\''));
                if (i == 2 && kpi.TrendPicture.Length > 0)
                    text.Append(", TREND_GRAPHIC = ").Append(ScriptText.Quote(kpi.TrendPicture, '\'', '\''));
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
            look.Child("Visible")?.Remove();
            if (measure.Hidden)
                look.Put("Visible", "false", "Description");
        }
        if (was == null && measure.Implicit)
        {
            Notes(look, "Implicit");
            look.Add(Definitions.New("ddl300:VisualizationProperties", Definitions.New("ddl300:IsSimpleMeasure", "true")));
        }
        if (was == null || was.Format != measure.Format)
        {
            if (!measure.Implicit || measure.Format.Length > 0)
                look.Put("FormatString", ScriptText.Quote(measure.Format, '\'', '\''));
            if (!measure.Implicit)
            {
                Notes(look);
                look.Note("Format", ModelFormats.Kept(measure.Format), LastOfLook);
            }
        }
    }

    static void Notes(XElement look, string type = "User")
    {
        if (look.Child("Annotations") != null)
            return;
        look.Note("Type", type, LastOfLook);
        look.Note("IsPrivate", "False", LastOfLook);
    }

    /// <summary>The goal, the state and the trend of a key figure are measures nobody sees.</summary>
    static void ShowHelper(XElement look, string name, string format)
    {
        look.Put("CalculationReference", ScriptText.Quote(name, '[', ']'));
        look.Put("Visible", "false", "Description");
        look.Put("FormatString", ScriptText.Quote(format, '\'', '\''));
        Notes(look);
        look.Note("Format", ModelFormats.Kept(format), LastOfLook);
    }
}
