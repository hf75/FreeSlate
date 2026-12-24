using System.Runtime.CompilerServices;
using System.Xml.Linq;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Model.Mdx;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>A hierarchy or a measure of the data model as a pivot cache lists it (cacheHierarchy): every column is a hierarchy with one level, beside those made of several.</summary>
sealed class ModelEntry
{
    /// <summary>What MDX calls it: [Products].[Color], [Dates].[Calendar], [Measures].[Total].</summary>
    public required string Unique { get; init; }

    public required string Caption { get; init; }

    /// <summary>The table of the column, or the one the measure belongs to.</summary>
    public ModelTable? Table { get; init; }

    public bool Hidden { get; init; }

    /// <summary>The hierarchy; null for a measure and for a set.</summary>
    public Hierarchy? Hierarchy { get; init; }

    /// <summary>The set somebody made; its levels are the hierarchies its members are of.</summary>
    public ModelSet? Set { get; init; }

    public ModelMeasure? Measure { get; init; }

    public bool IsMeasure => Hierarchy == null && Set == null;

    /// <summary>Whether somebody made the hierarchy of columns, or the set; else it is a column's own.</summary>
    public bool IsMade => Hierarchy is { IsMade: true } || Set != null;

    /// <summary>The number of its levels, without (All).</summary>
    public int Depth => Set?.Hierarchies.Count ?? (Hierarchy == null ? 0 : Hierarchy.Levels.Length - 1);

    /// <summary>What a cache calls the field of a level, counted from 1, or of the measure.</summary>
    public string Field(int depth) => Set is { Hierarchies.Count: > 1 } ? $"{Unique}.{Set.Hierarchies[depth - 1].Unique}" : Hierarchy == null ? Unique : Hierarchy.Levels[depth].UniqueName;

    /// <summary>What a field is called; those of a set of several hierarchies by their tables (measured: make 57, "a set of two columns of a table").</summary>
    public string FieldCaption(int depth) => Set is { Hierarchies.Count: > 1 } ? Set.Hierarchies[depth - 1].Table!.Name : Hierarchy == null ? Caption : Hierarchy.Levels[depth].Name;

    public string All => Unique + ".[All]";
}

/// <summary>
/// What pivot tables on the data model can show, in the order Excel lists it in their caches (measured: make 41): the columns and hierarchies of
/// the tables that are seen, table by table, then the hidden ones, the measures that are seen in the order of the model, a count of the rows of
/// each table, and the hidden measures, those Excel made itself among them.
/// </summary>
sealed partial class ModelFields
{
    static readonly ConditionalWeakTable<DataModel, ModelFields> Known = [];

    readonly DataModel model;
    readonly int version;
    readonly Dictionary<string, int> places = new(StringComparer.OrdinalIgnoreCase);

    public List<ModelEntry> Entries { get; } = [];

    /// <summary>Those a cache lists, in their places: all but the sets of members the model does not have any more, which stand at the end.</summary>
    public List<ModelEntry> Shown { get; private init; }

    ModelFields(DataModel model, Culture culture)
    {
        (this.model, version) = (model, model.Version);
        var cube = Cube.Of(model, culture);
        var hierarchies = new List<ModelEntry>();
        foreach (var hierarchy in cube.Hierarchies)
        {
            var table = hierarchy.Dimension.Table!.Table!;
            var hidden = table.Hidden || (hierarchy.IsMade ? table.Hierarchies.FirstOrDefault(h => Cube.Same(h.Name, hierarchy.Name))?.Hidden == true : hierarchy.Levels[1].Column!.Model!.Hidden);
            hierarchies.Add(new ModelEntry { Unique = hierarchy.UniqueName, Caption = hierarchy.Name, Table = table, Hidden = hidden, Hierarchy = hierarchy });
        }
        // In the order of the model, or by name where one of its tables is hidden (measured: make 56 and the shop of make 41 without its hidden table).
        // Between the columns the hierarchies made of them have places nobody saw a rule in: here they stand behind.
        var named = model.Tables.Any(t => t.Hidden);
        Entries.AddRange(hierarchies.OrderBy(h => h.Hidden).ThenBy(h => h.Table!.Name, StringComparer.OrdinalIgnoreCase)
            .ThenBy(h => named ? 0 : h.IsMade ? int.MaxValue : IndexOf(h.Table!.Columns, h.Hierarchy!.Levels[1].Column!.Model!)).ThenBy(h => h.Caption, StringComparer.OrdinalIgnoreCase));
        var measures = model.Tables.SelectMany(t => t.Measures).ToList();
        Entries.AddRange(measures.Where(m => !m.Hidden).Select(Of));
        Entries.AddRange(model.Tables.Select(t => new ModelEntry { Unique = $"[Measures].{Cube.Bracket("__XL_Count " + t.Name)}", Caption = "__XL_Count " + t.Name, Table = t, Hidden = true }));
        Entries.Add(new ModelEntry { Unique = "[Measures].[__No measures defined]", Caption = "__No measures defined", Hidden = true });
        Entries.AddRange(measures.Where(m => m.Hidden).Select(Of));
        for (var i = 0; i < Entries.Count; i++)
            places.TryAdd(Entries[i].Unique, i);
        Shown = Entries;

        static int IndexOf(IReadOnlyList<ModelColumn> columns, ModelColumn column)
        {
            for (var i = 0; i < columns.Count; i++)
            {
                if (columns[i] == column)
                    return i;
            }
            return columns.Count;
        }

        static ModelEntry Of(ModelMeasure measure) =>
            new() { Unique = $"[Measures].{Cube.Bracket(measure.Name)}", Caption = measure.Name, Table = measure.Table, Hidden = measure.Hidden, Measure = measure };
    }

    public static ModelFields Of(Workbook book)
    {
        var model = book.Model;
        lock (Known)
        {
            if (!Known.TryGetValue(model, out var fields) || fields.version != model.Version)
                Known.AddOrUpdate(model, fields = new ModelFields(model, book.Culture));
            return fields;
        }
    }

    /// <summary>The place of a hierarchy or measure in the list; -1 for one the model does not have.</summary>
    public int Place(string unique) => places.GetValueOrDefault(unique, -1);

    public ModelEntry Of(ModelMeasure measure) => this[$"[Measures].{Cube.Bracket(measure.Name)}"]!;

    public ModelEntry Of(ModelColumn column) => this[$"{Cube.Bracket(column.Table.Name)}.{Cube.Bracket(column.Name)}"]!;

    public ModelEntry? this[string unique] => places.TryGetValue(unique, out var place) ? Entries[place] : null;

    /// <summary>
    /// What a name means: as in DAX "Products[Color]", "[Total]", for a hierarchy "Dates[Calendar]", for a level of it "Dates[Calendar][Year]", or as
    /// in MDX "[Products].[Color]", "[Measures].[Total]", "[Dates].[Calendar].[Year]". The level is 1 where none is named.
    /// </summary>
    public (ModelEntry Entry, int Level)? Find(string name)
    {
        foreach (var set in Sets)
        {
            var made = this[set.Unique]!;
            for (var level = 1; level <= made.Depth; level++)
            {
                if (Cube.Same(made.Field(level), name))
                    return (made, level);
            }
            if (Cube.Same(set.Unique, name) && set.Hierarchies.Count > 0)
                return (made, 1);
        }
        var parts = Parts(name);
        if (parts == null || parts.Count is 0 or > 3)
            return null;
        if (parts.Count == 1)
            parts.Insert(0, "Measures");
        if (this[$"{Cube.Bracket(parts[0])}.{Cube.Bracket(parts[1])}"] is not { } entry)
            return null;
        if (parts.Count < 3)
            return (entry, 1);
        for (var level = 1; level <= entry.Depth; level++)
        {
            if (Cube.Same(entry.FieldCaption(level), parts[2]))
                return (entry, level);
        }
        return null;
    }

    /// <summary>The hierarchy a column has by itself, of its field: [Products].[Color] for "[Products].[Color].[Color]"; null for other fields.</summary>
    public static string? OwnHierarchy(string field) =>
        field.StartsWith('[') && Parts(field) is { Count: 3 } parts && Cube.Same(parts[1], parts[2]) ? Cube.Bracket(parts[0]) + "." + Cube.Bracket(parts[1]) : null;

    /// <summary>The parts of a name: 'My table'[Column] and [My table].[Column] have two; null for a text that is no such name.</summary>
    static List<string>? Parts(string name)
    {
        name = name.Trim();
        var parts = new List<string>();
        var at = 0;
        if (name.Length > 0 && name[0] != '[')
        {
            var bracket = name.IndexOf('[');
            if (bracket <= 0)
                return null;
            var table = name[..bracket].Trim();
            parts.Add(table.Length > 1 && table[0] == '\'' && table[^1] == '\'' ? table[1..^1].Replace("''", "'", StringComparison.Ordinal) : table);
            at = bracket;
        }
        while (at < name.Length)
        {
            if (name[at] == '.' && parts.Count > 0)
                at++;
            if (at >= name.Length || name[at] != '[')
                return null;
            var end = at + 1;
            while (end < name.Length && (name[end] != ']' || end + 1 < name.Length && name[end + 1] == ']'))
                end += name[end] == ']' ? 2 : 1;
            if (end >= name.Length)
                return null;
            parts.Add(name[(at + 1)..end].Replace("]]", "]", StringComparison.Ordinal));
            at = end + 1;
        }
        return parts;
    }

    // ------------------------------------------------------------------------------------------------------------
    // What a cache says of the model

    static readonly XNamespace X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";

    /// <summary>Writes into a cache what the model has: its hierarchies and measures with the fields made of them, tables, and which of them measures can be shown by.</summary>
    /// <param name="root">The cache's definition.</param>
    /// <param name="used">For the hierarchies and measures the cache has fields of the places of these, level by level.</param>
    public void Write(XElement root, Dictionary<string, List<int>> used)
    {
        var main = root.Name.Namespace;
        var list = new XElement(main + "cacheHierarchies", new XAttribute("count", Shown.Count));
        foreach (var entry in Shown)
            list.Add(Element(main, entry, used.GetValueOrDefault(entry.Unique)));
        PivotMarkup.Replace(root, "cacheHierarchies", list, PivotMarkup.CacheOrder);
        if (root.Element(main + "kpis") == null)
            PivotMarkup.Replace(root, "kpis", new XElement(main + "kpis", new XAttribute("count", "0")), PivotMarkup.CacheOrder);

        // The tables that are seen, and the measures among them; then all tables again as groups of measures, and which tables each reaches.
        var tables = model.Tables.OrderBy(t => t.Name, StringComparer.OrdinalIgnoreCase).ToList();
        var dimensions = tables.Where(t => !t.Hidden).Select(t => t.Name).Append("Measures").Order(StringComparer.OrdinalIgnoreCase).ToList();
        PivotMarkup.Replace(root, "dimensions", new XElement(main + "dimensions", new XAttribute("count", dimensions.Count), dimensions.Select(d => new XElement(main + "dimension",
            d == "Measures" ? new XAttribute("measure", "1") : null, new XAttribute("name", PivotMarkup.Encode(d)), new XAttribute("uniqueName", PivotMarkup.Encode(Cube.Bracket(d))), new XAttribute("caption", PivotMarkup.Encode(d))))), PivotMarkup.CacheOrder);
        PivotMarkup.Replace(root, "measureGroups", new XElement(main + "measureGroups", new XAttribute("count", tables.Count), tables.Select(t => new XElement(main + "measureGroup",
            new XAttribute("name", PivotMarkup.Encode(t.Name)), new XAttribute("caption", PivotMarkup.Encode(t.Name))))), PivotMarkup.CacheOrder);
        var maps = new XElement(main + "maps");
        for (var g = 0; g < tables.Count; g++)
        {
            foreach (var place in Reached(tables[g]).Where(t => !t.Hidden).Select(t => dimensions.IndexOf(t.Name)).Order())
                maps.Add(new XElement(main + "map", new XAttribute("measureGroup", g), new XAttribute("dimension", place)));
        }
        maps.SetAttributeValue("count", maps.Elements().Count());
        PivotMarkup.Replace(root, "maps", maps.HasElements ? maps : null, PivotMarkup.CacheOrder);
    }

    /// <summary>A table with those its rows have one row of each.</summary>
    HashSet<ModelTable> Reached(ModelTable table)
    {
        var reached = new HashSet<ModelTable> { table };
        var next = new Queue<ModelTable>([table]);
        while (next.TryDequeue(out var from))
        {
            foreach (var relationship in model.Relationships)
            {
                if (relationship.Active && relationship.From.Table == from && reached.Add(relationship.To.Table))
                    next.Enqueue(relationship.To.Table);
            }
        }
        return reached;
    }

    XElement Element(XNamespace main, ModelEntry entry, List<int>? fields)
    {
        var element = new XElement(main + "cacheHierarchy", new XAttribute("uniqueName", PivotMarkup.Encode(entry.Unique)), new XAttribute("caption", PivotMarkup.Encode(entry.Caption)));
        void Set(string name, string? value) => element.SetAttributeValue(name, value);
        if (entry.IsMeasure)
        {
            Set("measure", "1");
            Set("displayFolder", "");
            Set("measureGroup", entry.Table == null ? null : PivotMarkup.Encode(entry.Table.Name));
            Set("count", "0");
            if (fields != null)
            {
                Set("oneField", "1");
                element.Add(Usage(fields));
            }
            if (entry.Hidden)
                Set("hidden", "1");
            if (entry.Measure is { Implicit: true } measure && Column(measure) is { } column && Place($"{Cube.Bracket(column.Table.Name)}.{Cube.Bracket(column.Name)}") is >= 0 and var place)
                element.Add(new XElement(main + "extLst", new XElement(main + "ext", new XAttribute("uri", "{B97F6D7D-B522-45F9-BDA1-12C45D357490}"), new XAttribute(XNamespace.Xmlns + "x15", X15.NamespaceName),
                    new XElement(X15 + "cacheHierarchy", new XAttribute("aggregatedColumn", place)))));
            return element;
        }
        if (entry.Set != null)
            return SetElement(main, entry, fields);
        if (!entry.IsMade)
            Set("attribute", "1");
        var type = entry.Hierarchy!.Levels[1].Column!.Model!.Type;
        if (entry.Table!.DateColumn != null || !entry.IsMade && type == ModelType.Date)
            Set("time", "1");
        Set("defaultMemberUniqueName", PivotMarkup.Encode(entry.All));
        Set("allUniqueName", PivotMarkup.Encode(entry.All));
        Set("dimensionUniqueName", PivotMarkup.Encode(Cube.Bracket(entry.Table.Name)));
        Set("displayFolder", "");
        Set("count", PivotMarkup.Text(fields == null ? 0 : entry.Depth + 1));
        if (!entry.IsMade)
            Set("memberValueDatatype", type switch { ModelType.WholeNumber => "20", ModelType.TrueFalse => "11", ModelType.Currency => "6", ModelType.DecimalNumber => "5", ModelType.Date => "7", _ => "130" });
        Set("unbalanced", "0");
        if (entry.Hidden)
            Set("hidden", "1");
        if (fields != null)
            element.Add(Usage([-1, .. fields]));
        return element;

        XElement Usage(List<int> places) => new(main + "fieldsUsage", new XAttribute("count", places.Count), places.Select(p => new XElement(main + "fieldUsage", new XAttribute("x", p))));
    }

    // ------------------------------------------------------------------------------------------------------------
    // Measures made for a column

    /// <summary>The functions with what they are in DAX (measured: make 41, "implicit measures of all kinds"); a count is one of what is not blank.</summary>
    static readonly (PivotFunction Function, string Dax)[] Functions =
    [
        (PivotFunction.Sum, "SUM"), (PivotFunction.Count, "COUNTA"), (PivotFunction.Average, "AVERAGE"), (PivotFunction.Max, "MAX"), (PivotFunction.Min, "MIN"), (PivotFunction.CountNumbers, "COUNT"),
        (PivotFunction.StdDev, "STDEV.S"), (PivotFunction.StdDevP, "STDEV.P"), (PivotFunction.Var, "VAR.S"), (PivotFunction.VarP, "VAR.P"), (PivotFunction.DistinctCount, "DISTINCTCOUNT"),
    ];

    static string Formula(ModelColumn column, string function) => $"{function}('{column.Table.Name.Replace("'", "''", StringComparison.Ordinal)}'{Cube.Bracket(column.Name)})";

    /// <summary>The column a measure of Excel's own summarizes; null where its formula is another one.</summary>
    static ModelColumn? Column(ModelMeasure measure) => measure.Table.Columns.FirstOrDefault(c => Array.Exists(Functions, f => Same(measure.Formula, Formula(c, f.Dax))));

    /// <summary>Whether two formulas are the same, whether or not quotes stand around the table's name or blanks between.</summary>
    static bool Same(string a, string b) => Cube.Same(Plain(a), Plain(b));

    static string Plain(string formula) => string.Concat(formula.Where(c => c is not ('\'' or ' ')));

    /// <summary>The column a measure Excel made summarizes, and by what function; null for another measure.</summary>
    public static (ModelColumn Column, PivotFunction Function)? Summarized(ModelMeasure? measure) =>
        measure is { Implicit: true } && Column(measure) is { } column ? (column, Array.Find(Functions, f => Same(measure.Formula, Formula(column, f.Dax))).Function) : null;

    /// <summary>
    /// The measure that summarizes a column, made where the model has none yet: "Sum of Qty". Excel hides those it makes from its lists, and uses one
    /// that is there again, whatever it is called.
    /// </summary>
    public static ModelMeasure Summary(Workbook book, ModelColumn column, PivotFunction function)
    {
        var dax = Array.Find(Functions, f => f.Function == function).Dax ?? throw new InvalidOperationException("The data model has no such function for the values of a column.");
        if (function is not (PivotFunction.Count or PivotFunction.DistinctCount) && column.Type is ModelType.Text or ModelType.TrueFalse or ModelType.Binary)
            throw new InvalidOperationException($"The field {column.Name} holds no numbers: its values can be counted alone.");
        var formula = Formula(column, dax);
        if (column.Table.Measures.FirstOrDefault(m => m.Implicit && Same(m.Formula, formula)) is { } known)
            return known;
        var name = PivotSource.Unique(PivotWords.For(book.Culture).ModelCaption(function, column.Name), column.Table.Model.Measures.Select(m => m.Name).ToHashSet(StringComparer.OrdinalIgnoreCase));
        var made = column.Table.AddMeasure(name, formula);
        (made.Implicit, made.Hidden) = (true, true);
        return made;
    }
}
