using FreeSlate.Xlsx.Model.Dax;

namespace FreeSlate.Xlsx.Model;

// The language of the model: queries, and measures under filters.
public sealed partial class DataModel
{
    /// <summary>What calculation keeps of the model until it changes.</summary>
    internal ModelStore? Store;

    internal readonly Lock StoreLock = new();

    /// <summary>
    /// The table a query in DAX gives: EVALUATE with a table, before it DEFINE with measures and variables of its own, behind it ORDER BY. Of a query
    /// with several EVALUATE it is the first one's (see <see cref="EvaluateAll"/>).
    /// </summary>
    /// <param name="filters">What all of the query is calculated under, as if CALCULATETABLE stood around it.</param>
    /// <exception cref="DaxException">The query is wrong or has no result; <see cref="DaxException.Error"/> says which, <see cref="DaxException.Position"/> where.</exception>
    /// <exception cref="OperationCanceledException">The run was ended by <see cref="DaxOptions.Cancellation"/>.</exception>
    public DaxTable Evaluate(string query, IEnumerable<DaxFilter>? filters = null, DaxOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(query);
        return Query.Run(this, query, filters, options ?? DaxOptions.Default, true)[0];
    }

    /// <summary>The tables a query gives, one for each EVALUATE.</summary>
    /// <exception cref="DaxException">The query is wrong or has no result.</exception>
    public IReadOnlyList<DaxTable> EvaluateAll(string query, IEnumerable<DaxFilter>? filters = null, DaxOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(query);
        return Query.Run(this, query, filters, options ?? DaxOptions.Default, false);
    }

    /// <summary>
    /// The value of a formula, as one cell of a pivot table shows it: "[Total]" for a measure, or any formula that gives one value. For many cells
    /// <see cref="Cells"/> and <see cref="Group"/> are much faster.
    /// </summary>
    /// <param name="filters">What the cell stands for.</param>
    /// <exception cref="DaxException">The formula is wrong, or has no value there (<see cref="DaxError.Value"/>).</exception>
    public ModelValue Calculate(string formula, IEnumerable<DaxFilter>? filters = null, DaxOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(formula);
        return new Request(this, filters, options ?? DaxOptions.Default).Value(formula);
    }

    /// <summary>
    /// The values of formulas for many cells in one go, each of which stands for one value of some columns: all cells of a pivot table, or the cube
    /// functions of a sheet. One pass over the rows then does for all of them.
    /// </summary>
    /// <param name="columns">The columns by which the cells differ.</param>
    /// <param name="cells">For each cell its value in each of the columns; null where the cell stands for all values, as totals do.</param>
    /// <param name="formulas">What is calculated: "[Total]" for a measure, or any formula that gives one value.</param>
    /// <param name="filters">What holds for all cells. ALLSELECTED goes back to it.</param>
    /// <returns>A row for each cell in their order, a column for each formula; an error stands in its cell (<see cref="DaxTable.Error"/>).</returns>
    /// <exception cref="DaxException">A filter is wrong, or a limit of the run was passed.</exception>
    public DaxTable Cells(IEnumerable<ModelColumn> columns, IReadOnlyList<IReadOnlyList<ModelValue?>> cells, IEnumerable<string> formulas, IEnumerable<DaxFilter>? filters = null, DaxOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(columns);
        ArgumentNullException.ThrowIfNull(cells);
        ArgumentNullException.ThrowIfNull(formulas);
        return new Request(this, filters, options ?? DaxOptions.Default).Cells([.. columns], cells, [.. formulas]);
    }

    /// <summary>
    /// The values of some columns for which formulas give something, and what they give: the rows of a pivot table with these fields. Of columns of
    /// one table only values that stand together in a row are combined. Without formulas these are all combinations.
    /// </summary>
    /// <param name="formulas">What is calculated: "[Total]" for a measure, or any formula that gives one value.</param>
    /// <param name="filters">What holds for all of the table. ALLSELECTED goes back to it.</param>
    /// <returns>
    /// The columns and behind them a column for each formula, sorted by the columns (by <see cref="ModelColumn.SortBy"/> where one has it); an error
    /// stands in its cell (<see cref="DaxTable.Error"/>).
    /// </returns>
    /// <exception cref="DaxException">A filter is wrong, or a limit of the run was passed.</exception>
    public DaxTable Group(IEnumerable<ModelColumn> columns, IEnumerable<string> formulas, IEnumerable<DaxFilter>? filters = null, DaxOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(columns);
        ArgumentNullException.ThrowIfNull(formulas);
        return new Request(this, filters, options ?? DaxOptions.Default).Group([.. columns], [.. formulas]);
    }

    /// <summary>
    /// Calculates all columns and tables again that formulas give, each after those it needs: for when values of the model have changed. Measures
    /// need it not, they are calculated whenever somebody asks.
    /// </summary>
    /// <returns>
    /// What is wrong with those that cannot be calculated (<see cref="DaxException.Object"/> says which); they keep the values they had.
    /// </returns>
    public IReadOnlyList<DaxException> Recalculate(DaxOptions? options = null) => new Recalculation(this, options ?? DaxOptions.Default).Run();
}
