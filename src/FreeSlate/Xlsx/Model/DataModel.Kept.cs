namespace FreeSlate.Xlsx.Model;

// What a model says at a moment, to be put back when a step is undone (see Workbook.History). The values of columns are never changed but given
// anew as a whole: a moment holds the same ones the model has, and costs no more than its names do.
public sealed partial class DataModel
{
    /// <summary>What the model says at a moment.</summary>
    internal sealed class Kept
    {
        public required int Version { get; init; }
        public required int Language { get; init; }
        public required ModelTable.Kept[] Tables { get; init; }
        public required (ModelRelationship Relationship, bool Active)[] Relationships { get; init; }
        public required IReadOnlyDictionary<string, IReadOnlyList<Queries.SourceName>> Wanted { get; init; }
    }

    /// <summary>What the model says now; the moment before, where it says the same.</summary>
    internal Kept Take(Kept? before) => before != null && before.Version == Version ? before : new Kept
    {
        Version = Version, Language = Language, Tables = [.. tables.Select(t => t.Take())], Relationships = [.. relationships.Select(r => (r, r.Active))], Wanted = Wanted,
    };

    /// <summary>Lets the model say again what it said: its tables, columns and measures are the same objects as then.</summary>
    internal void Restore(Kept kept)
    {
        if (kept.Version == Version)
            return;
        (Language, Wanted) = (kept.Language, kept.Wanted);
        tables.Clear();
        foreach (var table in kept.Tables)
        {
            table.Table.Restore(table);
            tables.Add(table.Table);
        }
        relationships.Clear();
        foreach (var (relationship, active) in kept.Relationships)
        {
            relationship.Restore(active);
            relationships.Add(relationship);
        }
        Version = kept.Version;
    }
}

public sealed partial class ModelTable
{
    internal sealed record Kept(ModelTable Table, string Name, string? Id, string? DataSourceId, string Description, bool Hidden, string? Formula, ModelSourceKind SourceKind, string? Connection,
        string? Source, string? Command, string? Reached, ModelColumn? DateColumn, ModelColumn.Kept[] Columns, ModelMeasure.Kept[] Measures, ModelHierarchy.Kept[] Hierarchies);

    internal Kept Take() => new(this, Name, Id, DataSourceId, Description, Hidden, Formula, SourceKind, Connection, SaidSource, Command, Reached, DateColumn,
        [.. columns.Select(c => c.Take())], [.. measures.Select(m => m.Take())], [.. hierarchies.Select(h => h.Take())]);

    internal void Restore(Kept kept)
    {
        (Name, Id, DataSourceId, Description, Hidden, Formula) = (kept.Name, kept.Id, kept.DataSourceId, kept.Description, kept.Hidden, kept.Formula);
        (SourceKind, Connection, SaidSource, Command, Reached, dateColumn) = (kept.SourceKind, kept.Connection, kept.Source, kept.Command, kept.Reached, kept.DateColumn);
        columns.Clear();
        foreach (var column in kept.Columns)
        {
            column.Column.Restore(column);
            columns.Add(column.Column);
        }
        measures.Clear();
        foreach (var measure in kept.Measures)
        {
            measure.Measure.Restore(measure);
            measures.Add(measure.Measure);
        }
        hierarchies.Clear();
        foreach (var hierarchy in kept.Hierarchies)
        {
            hierarchy.Hierarchy.Restore(hierarchy);
            hierarchies.Add(hierarchy.Hierarchy);
        }
    }
}

public sealed partial class ModelColumn
{
    /// <summary>A column at a moment.</summary>
    /// <param name="Data">Its values, or null where they were still in the file and <paramref name="Load"/> reads them.</param>
    /// <param name="Loaded">What gave the values.</param>
    internal sealed record Kept(ModelColumn Column, string Name, ModelData? Data, Func<ModelData>? Load, Func<ModelData>? Loaded, string? Formula, string Format, string Description, bool Hidden,
        ModelColumn? SortBy, string Category, string? Source, (ModelColumn Dates, string Kind, bool Chosen)? Grouping);

    internal Kept Take() => new(this, Name, data, load, loaded, Formula, Format, Description, Hidden, SortBy, Category, Source, grouping);

    /// <summary>
    /// Where Excel made the column for a pivot table that groups dates by years, quarters, months …: the column of dates, what it tells of them
    /// ("months", or "monthsindex", by which these are sorted), and whether a table is grouped by it now. The workbook keeps it, not the model.
    /// </summary>
    internal (ModelColumn Dates, string Kind, bool Chosen)? Grouping
    {
        get => grouping;
        set
        {
            if (grouping == value)
                return;
            grouping = value;
            Table.Model.Changed();
        }
    }

    /// <summary>The same as a file says it.</summary>
    internal (ModelColumn Dates, string Kind, bool Chosen)? grouping;

    internal void Restore(Kept kept)
    {
        // Values of the file that somebody has read since stay read.
        if (kept.Data != null || data == null || loaded != kept.Load)
            (data, load, loaded) = (kept.Data, kept.Load, kept.Loaded);
        (Name, Formula, Format, Description, Hidden) = (kept.Name, kept.Formula, kept.Format, kept.Description, kept.Hidden);
        (sortBy, Category, Source, grouping) = (kept.SortBy, kept.Category, kept.Source, kept.Grouping);
    }
}

public sealed partial class ModelMeasure
{
    internal sealed record Kept(ModelMeasure Measure, string Name, string Formula, string Format, string Description, bool Hidden, (string Target, string Status, string Trend, string Format)? Kpi, bool Implicit);

    internal Kept Take() => new(this, Name, Formula, Format, Description, Hidden, Goals, Implicit);

    /// <summary>What the key figure says, whose object may be changed later.</summary>
    (string Target, string Status, string Trend, string Format)? Goals => Kpi is { } kpi ? (kpi.Target, kpi.Status, kpi.Trend, kpi.TargetFormat) : null;

    internal void Restore(Kept kept)
    {
        (name, formula, Format, Description, Hidden, Implicit) = (kept.Name, kept.Formula, kept.Format, kept.Description, kept.Hidden, kept.Implicit);
        if (Goals != kept.Kpi)
            Kpi = kept.Kpi is { } said ? new ModelKpi { Target = said.Target, Status = said.Status, Trend = said.Trend, TargetFormat = said.Format } : null;
    }
}

public sealed partial class ModelHierarchy
{
    internal sealed record Kept(ModelHierarchy Hierarchy, string Name, string Description, bool Hidden, ModelLevel[] Levels);

    internal Kept Take() => new(this, Name, Description, Hidden, [.. Levels]);

    internal void Restore(Kept kept)
    {
        (Name, Description, Hidden) = (kept.Name, kept.Description, kept.Hidden);
        if (!Levels.SequenceEqual(kept.Levels))
        {
            Levels.Clear();
            Levels.AddRange(kept.Levels);
        }
    }
}
