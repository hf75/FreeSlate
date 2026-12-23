using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>Which cells of a pivot table a conditional format is for.</summary>
public enum PivotConditionScope
{
    /// <summary>The values of the items and totals it was given to, wherever the table shows them.</summary>
    Cells,

    /// <summary>All values of a data field where the items of two fields cross, without the totals.</summary>
    Fields,

    /// <summary>All values of a data field, the totals too.</summary>
    Values,
}

/// <summary>Which values a rule takes together that compares them with each other: the highest ones, those above the average, duplicates.</summary>
public enum PivotConditionGroups
{
    /// <summary>All values it is for.</summary>
    All,

    /// <summary>The items of the rows among each other: the values below one another in a column, for each item of the outer row field by themselves.</summary>
    Rows,

    /// <summary>The items of the columns among each other: the values of a row side by side, for each item of the outer column field by themselves.</summary>
    Columns,
}

/// <summary>A conditional format of a pivot table: its rule, its place in the order the sheet's rules are looked at, and what it is for.</summary>
public sealed record PivotCondition(ConditionalRule Rule, int Priority, PivotConditionScope Scope, PivotConditionGroups Groups, IReadOnlyList<PivotArea> Areas);

// Conditional formats of the table's parts. A rule given to values of the table on its sheet (Worksheet.AddConditionalFormat)
// is one of the table's, too: it goes where the table shows the items, and where it is given to more than cells it holds
// for all values of the fields or of the data field, however many the table shows later.
public sealed partial class PivotTable
{
    /// <summary>The conditional formats of the table's parts, in the order they are looked at.</summary>
    public IReadOnlyList<PivotCondition> Conditions
    {
        get
        {
            var list = new List<PivotCondition>();
            var rules = Sheet.PivotRules();
            foreach (var listed in PivotConditions.Listed(this))
            {
                if (rules.Find(r => PivotConditions.Is(listed, r.Element)).Rule is { } rule)
                    list.Add(new PivotCondition(rule, PivotMarkup.Int(listed, "priority") ?? 0, PivotConditions.Scope(listed), PivotConditions.Groups(listed), PivotConditions.Areas(listed)));
            }
            return [.. list.OrderBy(c => c.Priority)];
        }
    }

    /// <summary>
    /// Gives the values of a part of the table a conditional format: the cells that show them now, and those that will when
    /// the table is laid out anew.
    /// </summary>
    /// <param name="first">Whether the rule is looked at before all others of the sheet.</param>
    /// <exception cref="InvalidOperationException">The table shows no values of the part.</exception>
    public void AddConditionalFormat(PivotArea area, ConditionalRule rule, bool first = false)
    {
        ArgumentNullException.ThrowIfNull(area);
        var report = new PivotReport(this);
        var values = report.ValueCells is { } data ? report.Cells(area).Select(r => r.Intersect(data)).OfType<RangeRef>().ToList() : [];
        if (values.Count == 0)
            throw new InvalidOperationException("The PivotTable report shows no values of this part.");
        Sheet.AddConditionalFormat(values, rule, first);
    }

    /// <summary>
    /// Gives values of the table a conditional format as one of them stands for: that cell alone, all values of its data
    /// field where the items of its two fields cross, or all values of its data field with the totals.
    /// </summary>
    /// <param name="cell">A cell of the table's values, "B5".</param>
    /// <param name="scope">Which values are meant.</param>
    /// <param name="rule">What the format looks at, and what it makes of the cells.</param>
    /// <param name="groups">Which values a rule for the highest ones or for those above the average takes together; row by row and column by column only for the values of two fields.</param>
    /// <param name="first">Whether the rule is looked at before all others of the sheet.</param>
    /// <exception cref="InvalidOperationException">The cell shows no value of the table, or the rule cannot be taken in groups.</exception>
    public void AddConditionalFormat(string cell, PivotConditionScope scope, ConditionalRule rule, PivotConditionGroups? groups = null, bool first = false)
    {
        ArgumentNullException.ThrowIfNull(rule);
        var at = CellRef.Parse(cell);
        Grouped(rule, scope, groups);
        if (new PivotReport(this).ValueCells is not { } data || !data.Contains(at))
            throw new InvalidOperationException("The cell shows no value of the PivotTable report.");
        Sheet.AddConditionalFormat([new RangeRef(at)], rule, first);
        if (scope != PivotConditionScope.Cells)
            SetConditionScope(first ? 1 : Conditions.Max(c => c.Priority), scope, groups, at);
    }

    /// <summary>
    /// Has a conditional format of the table be for other values, as the first cell it is for now stands for them: this
    /// cell alone, all values of its data field where the items of its two fields cross, or all values of its data field.
    /// </summary>
    /// <param name="priority">The place of the format in the order of the sheet's rules (<see cref="PivotCondition.Priority"/>).</param>
    /// <param name="scope">Which values are meant.</param>
    /// <param name="groups">Which values a rule for the highest ones or for those above the average takes together; null for all of them.</param>
    /// <exception cref="ArgumentException">The table has no conditional format of this place.</exception>
    /// <exception cref="InvalidOperationException">The table shows none of the format's values, or the rule cannot be taken in groups.</exception>
    public void SetConditionScope(int priority, PivotConditionScope scope, PivotConditionGroups? groups = null)
    {
        var condition = Conditions.FirstOrDefault(c => c.Priority == priority) ?? throw new ArgumentException($"The PivotTable report has no conditional format {priority}.", nameof(priority));
        Grouped(condition.Rule, scope, groups);
        var report = new PivotReport(this);
        var cells = condition.Areas.SelectMany(report.Cells).ToList();
        if (cells.Count == 0)
            throw new InvalidOperationException("The PivotTable report shows none of the values the conditional format is for.");
        SetConditionScope(priority, scope, groups, cells[0].First);
    }

    void SetConditionScope(int priority, PivotConditionScope scope, PivotConditionGroups? groups, CellRef cell)
    {
        Sheet.Formattable("formatCells");
        PivotConditions.Set(this, PivotConditions.Listed(this).Find(l => PivotMarkup.Int(l, "priority") == priority)!, cell, scope, groups);
    }

    static void Grouped(ConditionalRule rule, PivotConditionScope scope, PivotConditionGroups? groups)
    {
        // Excel lets only the highest and lowest values and those beside the average be told apart by groups, and rows and
        // columns not where all values of a data field are meant (measured: p4, "the top for rows", "duplicates of the
        // fields for rows, shown").
        if (groups != null && rule.Kind is not (ConditionKind.Top or ConditionKind.Average))
            throw new InvalidOperationException("Only rules for the highest or lowest values and for those above or below the average take rows and columns of the report by themselves.");
        if (groups is PivotConditionGroups.Rows or PivotConditionGroups.Columns && scope == PivotConditionScope.Values)
            throw new InvalidOperationException("Rows and columns of the report are taken by themselves only where the values of two fields are meant.");
    }
}
