using System.Runtime.CompilerServices;
using System.Xml.Linq;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Model.Mdx;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// A named set of a cache on the data model (calculatedMember with set="1"): members, or tuples of members of several hierarchies, by an expression
/// in MDX. It stands among the hierarchies of the cache, behind all others, with a field for each hierarchy of its tuples (measured: make 57).
/// </summary>
sealed class ModelSet(string unique, string caption, string mdx, string folder, bool keepsOrder)
{
    /// <summary>What MDX calls it, [Two colors].</summary>
    public string Unique { get; } = unique;

    public string Caption { get; } = caption;
    public string Mdx { get; } = mdx;
    public string Folder { get; } = folder;

    /// <summary>Whether its members come as the expression gives them; else in the model's order, each once.</summary>
    public bool KeepsOrder { get; } = keepsOrder;

    /// <summary>Whether members of several levels of a hierarchy show in fields of their own.</summary>
    public bool SeparatesLevels { get; init; } = true;

    /// <summary>The same set with something said otherwise.</summary>
    public ModelSet With(string? caption = null, bool? keepsOrder = null, bool? separatesLevels = null) =>
        new(Unique, caption ?? Caption, Mdx, Folder, keepsOrder ?? KeepsOrder) { SeparatesLevels = separatesLevels ?? SeparatesLevels };

    /// <summary>The hierarchies its tuples are of; none where the model no longer has what it names.</summary>
    public List<ModelEntry> Hierarchies = [];

    /// <summary>The set as an axis asks for it (measured: PivotTable.MDX).</summary>
    public string Members => KeepsOrder ? $"{{{Unique}}}" : $"{{Hierarchize(Distinct({{{Unique}}}))}}";

    static readonly XNamespace X14 = PivotDefinition.X14;

    /// <summary>The sets a cache has, in its order.</summary>
    public static List<ModelSet> Read(PivotCache cache)
    {
        var (main, sets) = (cache.Main, new List<ModelSet>());
        foreach (var member in cache.Root.Element(main + "calculatedMembers")?.Elements(main + "calculatedMember") ?? [])
        {
            if (!PivotMarkup.Flag(member, "set", false) || PivotMarkup.Decode((string?)member.Attribute("name")) is not { Length: > 2 } name || sets.Exists(s => Cube.Same(s.Unique, name)))
                continue;
            var more = member.Descendants(X14 + "calculatedMember").FirstOrDefault();
            var listed = cache.Root.Element(main + "cacheHierarchies")?.Elements(main + "cacheHierarchy").FirstOrDefault(h => PivotMarkup.Flag(h, "set", false) && Cube.Same(PivotMarkup.Decode((string?)h.Attribute("uniqueName")) ?? "", name));
            sets.Add(new ModelSet(name, PivotMarkup.Decode((string?)listed?.Attribute("caption")) ?? name.Trim('[', ']'), PivotMarkup.Decode((string?)member.Attribute("mdx") ?? (string?)more?.Attribute("mdxLong")) ?? "",
                PivotMarkup.Decode((string?)more?.Attribute("displayFolder")) ?? "", more != null && !PivotMarkup.Flag(more, "hierarchizeDistinct", true))
            {
                SeparatesLevels = more == null || PivotMarkup.Flag(more, "flattenHierarchies", true),
            });
        }
        return sets;
    }

    /// <summary>Writes a set into the list of a cache.</summary>
    public XElement Markup(XNamespace main)
    {
        var member = new XElement(main + "calculatedMember", new XAttribute("name", PivotMarkup.Encode(Unique)), new XAttribute("mdx", PivotMarkup.Encode(Mdx)), new XAttribute("set", "1"));
        if (Folder.Length > 0 || KeepsOrder || !SeparatesLevels)
            member.Add(new XElement(main + "extLst", new XElement(main + "ext", new XAttribute("uri", "{0C70D0D5-359C-4a49-802D-23BBF952B5CE}"), new XAttribute(XNamespace.Xmlns + "x14", X14.NamespaceName),
                new XElement(X14 + "calculatedMember", Folder.Length > 0 ? new XAttribute("displayFolder", PivotMarkup.Encode(Folder)) : null, SeparatesLevels ? null : new XAttribute("flattenHierarchies", "0"), KeepsOrder ? new XAttribute("hierarchizeDistinct", "0") : null))));
        return member;
    }

    /// <summary>What a query says of the sets it names.</summary>
    public static string With(IEnumerable<ModelSet> sets) =>
        string.Concat(sets.Select((s, i) => $"{(i == 0 ? "WITH" : "")} SET {s.Unique} AS '{s.Mdx.Replace("'", "''", StringComparison.Ordinal)}' ")).TrimStart();
}

sealed partial class ModelFields
{
    static readonly ConditionalWeakTable<PivotCache, WithSets> KnownSets = [];

    sealed record WithSets(ModelFields Model, XElement List, ModelFields Fields);

    /// <summary>The sets of the cache the fields are for.</summary>
    public List<ModelSet> Sets { get; private init; } = [];

    ModelFields(ModelFields fields, List<ModelSet> sets)
    {
        (model, version, Sets) = (fields.model, fields.version, sets);
        Entries.AddRange(fields.Entries);
        foreach (var set in sets.OrderBy(s => s.Hierarchies.Count == 0))
            Entries.Add(new ModelEntry { Unique = set.Unique, Caption = set.Caption, Set = set });
        for (var i = 0; i < Entries.Count; i++)
            places.TryAdd(Entries[i].Unique, i);
        Shown = Entries.FindAll(e => e.Set is not { Hierarchies.Count: 0 });
    }

    /// <summary>What the tables of a cache can show: the model's fields and the cache's own sets behind them.</summary>
    public static ModelFields Of(PivotCache cache)
    {
        var fields = Of(cache.Workbook);
        if (cache.Root.Element(cache.Main + "calculatedMembers") is not { HasElements: true } list)
            return fields;
        lock (KnownSets)
        {
            if (KnownSets.TryGetValue(cache, out var known) && known.Model == fields && known.List == list)
                return known.Fields;
            var sets = ModelSet.Read(cache);
            foreach (var set in sets)
            {
                try
                {
                    set.Hierarchies = [.. Asked(cache.Workbook, set).Select(h => fields[h]).OfType<ModelEntry>()];
                }
                catch (Exception e) when (e is FormatException or InvalidOperationException or ArgumentException or MdxException)
                {
                    // What it names is gone from the model: tables show it no more and do not list it, though it stays defined (measured: the header
                    // of a column renamed in the sheet, the workbook refreshed, then the table).
                }
            }
            var made = new ModelFields(fields, sets);
            KnownSets.AddOrUpdate(cache, new WithSets(fields, list, made));
            return made;
        }
    }

    /// <summary>The names of the hierarchies of a set's tuples.</summary>
    static IReadOnlyList<string> Asked(Workbook book, ModelSet set)
    {
        var result = book.Model.EvaluateMdx($"{ModelSet.With([set])}SELECT {{{set.Unique}}} ON COLUMNS FROM [Model]");
        return result.Axes[0].Hierarchies;
    }

    /// <summary>A set that is asked for the first time.</summary>
    /// <exception cref="InvalidOperationException">Its expression is none of members of the model.</exception>
    public void Check(Workbook book, ModelSet set)
    {
        IReadOnlyList<string> names;
        try
        {
            names = Asked(book, set);
        }
        catch (Exception e) when (e is FormatException or ArgumentException or MdxException)
        {
            throw new InvalidOperationException($"The set {set.Unique} cannot be made: {e.Message}", e);
        }
        if (names.Any(n => this[n] is not { IsMeasure: false }))
            throw new InvalidOperationException($"The set {set.Unique} cannot be made: its tuples are to be of columns and hierarchies of the model.");
        set.Hierarchies = [.. names.Select(n => this[n]!)];
    }

    XElement SetElement(XNamespace main, ModelEntry entry, List<int>? fields)
    {
        var set = entry.Set!;
        var element = new XElement(main + "cacheHierarchy", new XAttribute("uniqueName", PivotMarkup.Encode(set.Unique)), new XAttribute("caption", PivotMarkup.Encode(set.Caption)), new XAttribute("set", "1"),
            set.Hierarchies.Count == 1 ? new XAttribute("parentSet", Place(set.Hierarchies[0].Unique)) : null, new XAttribute("displayFolder", PivotMarkup.Encode(set.Folder)),
            new XAttribute("count", "0"), new XAttribute("unbalanced", "0"), new XAttribute("unbalancedGroup", "0"));
        if (fields != null)
            element.Add(new XElement(main + "fieldsUsage", new XAttribute("count", fields.Count), fields.Select(p => new XElement(main + "fieldUsage", new XAttribute("x", p)))));
        if (set.Hierarchies.Count > 0)
            element.Add(new XElement(main + "extLst", new XElement(main + "ext", new XAttribute("uri", "{8CF416AD-EC4C-4aba-99F5-12A058AE0983}"), new XAttribute(XNamespace.Xmlns + "x14", PivotDefinition.X14.NamespaceName),
                new XElement(PivotDefinition.X14 + "cacheHierarchy", set.SeparatesLevels ? null : new XAttribute("flattenHierarchies", "0"), set.KeepsOrder ? new XAttribute("hierarchizeDistinct", "0") : null, new XElement(PivotDefinition.X14 + "setLevels", new XAttribute("count", set.Hierarchies.Count),
                    set.Hierarchies.Select(h => new XElement(PivotDefinition.X14 + "setLevel", new XAttribute("hierarchy", Place(h.Unique)))))))));
        return element;
    }
}

/// <summary>
/// A set of members with a name that pivot tables on the data model show in place of a field: chosen members of a column or a hierarchy, or
/// combinations of members of several, "red in 2023 and blue in 2022". Tables that share a cache share its sets.
/// </summary>
public sealed class PivotSet
{
    internal PivotSet(PivotTable table, string unique) => (Table, UniqueName) = (table, unique);

    public PivotTable Table { get; }

    /// <summary>The set's name as MDX writes it, in brackets: [Two colors].</summary>
    public string UniqueName { get; }

    ModelEntry Entry => ModelFields.Of(Table.Cache)[UniqueName] is { Set: not null } entry ? entry : throw new InvalidOperationException($"The set {UniqueName} has been removed.");

    /// <summary>The set's name without brackets.</summary>
    public string Name => UniqueName[1..^1].Replace("]]", "]", StringComparison.Ordinal);

    /// <summary>The members of the set as an expression in MDX.</summary>
    public string Mdx => Entry.Set!.Mdx;

    /// <summary>The folder the set stands in among the fields; "" for none.</summary>
    public string Folder => Entry.Set!.Folder;

    /// <summary>Whether the set's members show in the order its expression gives them; else in the model's order, each once.</summary>
    public bool KeepsOrder
    {
        get => Entry.Set!.KeepsOrder;
        set
        {
            if (Entry.Set!.KeepsOrder != value)
                Table.ChangeCache(() => Table.WriteSets([.. ModelFields.Of(Table.Cache).Sets.Select(s => s.Unique == UniqueName ? s.With(keepsOrder: value) : s)]));
        }
    }

    /// <summary>Whether members of several levels of a hierarchy show in fields of their own, as at first; else they stand in one.</summary>
    public bool SeparatesLevels
    {
        get => Entry.Set!.SeparatesLevels;
        set
        {
            if (Entry.Set!.SeparatesLevels != value)
                Table.ChangeCache(() => Table.WriteSets([.. ModelFields.Of(Table.Cache).Sets.Select(s => s.Unique == UniqueName ? s.With(separatesLevels: value) : s)]));
        }
    }

    /// <summary>What the table calls the set. No text gives back the caption it was made with.</summary>
    public string Caption
    {
        get => PivotMarkup.Decode((string?)Table.HierarchyElement(Entry).Attribute("caption")) ?? Entry.Caption;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            Table.Change(() =>
            {
                Table.HierarchyElement(Entry).SetAttributeValue("caption", value.Length == 0 ? null : PivotMarkup.Encode(value));
                Table.Changed();
            });
        }
    }

    /// <summary>Calls the set something else in all tables, as CubeFields.AddSet of a macro does.</summary>
    internal void Call(string caption) => Table.ChangeCache(() =>
    {
        foreach (var listed in Table.Cache.Root.Element(Table.Cache.Main + "cacheHierarchies")?.Elements().Where(h => PivotMarkup.Decode((string?)h.Attribute("uniqueName")) == UniqueName) ?? [])
            listed.SetAttributeValue("caption", PivotMarkup.Encode(caption));
        Table.WriteSets([.. ModelFields.Of(Table.Cache).Sets.Select(s => s.Unique == UniqueName ? s.With(caption) : s)]);
    });

    /// <summary>The fields the set has in the table while it shows there: one for each column or hierarchy of its members.</summary>
    public IReadOnlyList<PivotField> Fields
    {
        get
        {
            var entry = Entry;
            return [.. Table.Fields.Where(f => f.Orientation != PivotAxis.None && f.Meaning?.Entry == entry)];
        }
    }

    /// <summary>Whether the set shows on the rows, the columns or not at all.</summary>
    /// <exception cref="InvalidOperationException">It is to be a filter above the table, or the table shows one of its columns already.</exception>
    public PivotAxis Orientation
    {
        get => Fields.FirstOrDefault()?.Orientation ?? PivotAxis.None;
        set
        {
            var entry = Entry;
            if (value != Orientation)
                Table.Change(() => Table.PlaceEntry(entry, value));
        }
    }

    /// <summary>Takes the set away, off all tables that show it, too.</summary>
    public void Remove()
    {
        var entry = Entry;
        Table.ChangeCache(() =>
        {
            foreach (var table in Table.Cache.PivotTables)
            {
                if (table.Fields.Any(f => f.Orientation != PivotAxis.None && f.Meaning?.Entry == entry))
                    table.PlaceEntry(entry, PivotAxis.None);
            }
            Table.WriteSets([.. ModelFields.Of(Table.Cache).Sets.Where(s => s.Unique != entry.Unique)]);
        });
    }

    public override string ToString() => Caption;
}

public sealed partial class PivotTable
{
    /// <summary>The named sets that tables of this one's cache can show; none in a table that is not on the data model.</summary>
    public IReadOnlyList<PivotSet> Sets => IsOnModel ? [.. ModelFields.Of(Cache).Sets.Select(s => new PivotSet(this, s.Unique))] : [];

    /// <summary>
    /// Makes a named set of members of the data model, which can stand on the rows or the columns as a field does (<see cref="PivotSet.Orientation"/>,
    /// or <see cref="AddRowField"/> with its name in brackets). A total shows where the set holds the member of all, "[Products].[Color].[All]".
    /// </summary>
    /// <param name="name">The set's name, with or without brackets.</param>
    /// <param name="mdx">Its members: "{[Products].[Color].&amp;[Red], [Products].[Color].&amp;[Blue]}", for several columns in tuples "{([Products].[Color].&amp;[Red], [Dates].[Year].&amp;[2023])}", or any other set in MDX.</param>
    /// <param name="caption">What the table calls it; its name where nothing is said.</param>
    /// <param name="folder">The folder it stands in among the fields.</param>
    /// <param name="keepOrder">Whether its members show in the order given; else in the model's, each once.</param>
    /// <exception cref="InvalidOperationException">The table is not on the data model, there is a set or a measure of that name, or the model cannot tell the members.</exception>
    public PivotSet AddSet(string name, string mdx, string? caption = null, string? folder = null, bool keepOrder = false)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        ArgumentException.ThrowIfNullOrWhiteSpace(mdx);
        if (!IsOnModel)
            throw new InvalidOperationException("Only a PivotTable report on the data model has sets.");
        var unique = name.StartsWith('[') && name.EndsWith(']') ? name : Model.Mdx.Cube.Bracket(name);
        var fields = ModelFields.Of(Cache);
        if (fields[unique] != null || fields["[Measures]." + unique] != null)
            throw new InvalidOperationException($"There is a set or a measure called {unique} already.");
        var set = new ModelSet(unique, caption ?? unique[1..^1].Replace("]]", "]", StringComparison.Ordinal), mdx, folder ?? "", keepOrder);
        fields.Check(Workbook, set);
        ChangeCache(() => WriteSets([.. fields.Sets, set]));
        return new PivotSet(this, unique);
    }

    /// <summary>Notes the sets of the cache; part of a change.</summary>
    internal void WriteSets(List<ModelSet> sets)
    {
        var (main, root) = (Cache.Main, Cache.Root);
        // What is calculated beside the sets, for a cube of another kind, stays.
        var others = root.Element(main + "calculatedMembers")?.Elements().Where(m => !PivotMarkup.Flag(m, "set", false)).ToList() ?? [];
        var list = new XElement(main + "calculatedMembers", new XAttribute("count", others.Count + sets.Count), others, sets.Select(s => s.Markup(main)));
        // Their captions stand among the hierarchies, where the next list of them takes them from.
        if (root.Element(main + "cacheHierarchies") is { } hierarchies)
        {
            foreach (var set in sets.Where(s => !hierarchies.Elements().Any(h => PivotMarkup.Decode((string?)h.Attribute("uniqueName")) == s.Unique)))
                hierarchies.Add(new XElement(main + "cacheHierarchy", new XAttribute("uniqueName", PivotMarkup.Encode(set.Unique)), new XAttribute("caption", PivotMarkup.Encode(set.Caption)), new XAttribute("set", "1")));
        }
        PivotMarkup.Replace(root, "calculatedMembers", list.HasElements ? list : null, PivotMarkup.CacheOrder);
        Cache.Write();
        Cache.FieldsChanged();
    }

    /// <summary>Refuses what Excel does not place: a set above the table, or beside one of the hierarchies its members are of (measured: make 57).</summary>
    void CheckPlace(ModelEntry entry, PivotAxis axis)
    {
        if (axis == PivotAxis.None)
            return;
        if (entry.Set != null && axis is not (PivotAxis.Row or PivotAxis.Column))
            throw new InvalidOperationException("A set can stand on the rows or the columns alone.");
        if (entry.Set is { Hierarchies.Count: 0 })
            throw new InvalidOperationException($"The data model no longer has the members of the set {entry.Unique}.");
        foreach (var shown in Fields.Where(f => f.Orientation is PivotAxis.Row or PivotAxis.Column or PivotAxis.Page).Select(f => f.Meaning?.Entry).OfType<ModelEntry>().Distinct())
        {
            if (shown == entry || shown.Set == null && entry.Set == null)
                continue;
            if (Of(shown).Intersect(Of(entry)).Any())
                throw new InvalidOperationException("A PivotTable report cannot show a set together with the fields its members are of.");
        }

        static IEnumerable<ModelEntry> Of(ModelEntry entry) => entry.Set?.Hierarchies ?? [entry];
    }
}
