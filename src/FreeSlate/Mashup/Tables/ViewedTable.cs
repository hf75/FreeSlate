namespace FreeSlate.Mashup;

/// <summary>
/// A table that answers for itself (<c>Table.View</c>): functions of a formula are asked for what is done to it, so that
/// the formula can have a source of data do it. One that is not there, ends in an error or gives no table leaves the step
/// to what is always done (all measured, questions/m/tables-view.txt).
/// </summary>
/// <param name="of">The table the view is of; null where its functions give all there is.</param>
/// <param name="handlers">The functions by their names; what has a name nobody knows is passed over.</param>
/// <param name="layout">The columns.</param>
sealed class ViewedTable(MTable? of, MRecord handlers, MTableType layout) : MadeTable(layout)
{
    MTable? plain;

    /// <summary>Columns and rows come from the functions GetType and GetRows; a view of no table has to have both.</summary>
    public static MTable Of(MTable? table, MRecord handlers)
    {
        var type = Function(handlers, "GetType");
        if (table == null && (type == null || Function(handlers, "GetRows") == null))
            throw MException.Expression("A view of no table needs the functions GetType and GetRows.", handlers);
        if (type == null)
            return new ViewedTable(table, handlers, table!.Layout);
        var given = type.Invoke();
        var layout = (given as MType ?? throw MException.NotOfType(given, MType.TypeType)).NonNullable as MTableType ?? throw MException.NotOfType(given, MType.Table);
        return new ViewedTable(table, handlers, layout);
    }

    static MFunction? Function(MRecord handlers, string name) =>
        handlers.Find(name) is { } handler ? handler as MFunction ?? throw MException.NotOfType(handler, MType.Function) : null;

    /// <summary>What the steps are done to that no function answers: the table under the view, not what GetRows gives, where there is both.</summary>
    public MTable Plain => plain ??= of == null ? this : new Given(() => of, Layout, of);

    protected override IEnumerable<MRecord> Read() => Function(handlers, "GetRows") is { } rows
        ? new Given(() => rows.Invoke() is var given && given is MTable table ? table : throw MException.NotOfType(given, MType.Table), Layout, null).Rows : Plain.Rows;

    public override bool TryCount(out long count)
    {
        count = 0;
        return of?.TryCount(out count) ?? base.TryCount(out count);
    }

    public override long Count => of?.Count ?? base.Count;

    /// <summary>The rows of a table under the columns of the view, of which there have to be as many.</summary>
    sealed class Given(Func<MTable> read, MTableType layout, MTable? counted) : MTable(layout)
    {
        public override IEnumerable<MRecord> Rows =>
            read() is var table && table.Columns.Count == Columns.Count ? table.Rows.Select(Typed) : throw MException.NotOfType(table, Layout);

        // Its rows know the types of their fields, where those of other tables do not (measured).
        MRecord Typed(MRecord row) => row.Error is { } error ? MRecord.Failed(Columns, error) : new MRecord(Columns, row.FieldArray, MMarks.Of(Layout.Row, null));

        public override bool TryCount(out long count)
        {
            count = 0;
            return counted?.TryCount(out count) ?? false;
        }

        public override long Count => counted?.Count ?? base.Count;
    }

    // --- The next step ---------------------------------------------------------------------------------------------

    /// <summary>The view that is asked for what is done to a table; null where that is none.</summary>
    public static ViewedTable? Asked(MValue table) => table switch
    {
        ViewedTable view => view,
        Step step => Asked(step.Answer),
        _ => null,
    };

    /// <summary>What a function says; null where there is none or it ends in an error, but for one made by <c>Table.ViewError</c>.</summary>
    public MValue? Ask(string name, params MValue[] arguments)
    {
        if (Function(handlers, name) is not { } function)
            return null;
        try
        {
            return function.Invoke(arguments);
        }
        catch (MException error) when (!error.EndsRun && !error.IsOfView)
        {
            return null;
        }
    }

    public bool Answers(string name) => handlers.Names.Contains(name);

    /// <summary>The number of rows as a function gives it; what is no function is passed over here (measured).</summary>
    public MNumber? Counted => handlers.Find("GetRowCount") is MFunction ? Ask("GetRowCount") as MNumber : null;

    /// <summary>A step as a function answers it, or as it is always done.</summary>
    /// <param name="name">The name of the function.</param>
    /// <param name="arguments">What it is given.</param>
    /// <param name="made">What is always done; its columns are those of the step in any case.</param>
    /// <param name="over">For a step row by row the same on another table: the first rows are taken before it.</param>
    /// <param name="beneath">For a step that leaves the rows what they are the same on another table: conditions are looked at before it.</param>
    public MTable Done(string name, MValue[] arguments, MTable made, Func<MTable, MTable>? over = null, Func<MTable, MTable>? beneath = null) =>
        Answers(name) ? new Step(this, name, arguments, made, over, beneath ?? over) : made;

    public override MTable? First(long count) => count > 0 ? Done("OnTake", [MNumber.Of(count)], TableRows.Head(Plain == this ? new TableRows.Slice(this, 0, long.MaxValue) : Plain, count)) : null;

    public override MTable? Skip(long count) => count > 0 ? Done("OnSkip", [MNumber.Of(count)], TableRows.Skipped(Plain == this ? new TableRows.Slice(this, 0, long.MaxValue) : Plain, count)) : this;

    /// <summary>
    /// Some of the columns. The function is asked for those that are there; one of nulls comes beside what it gives. Where
    /// all are there and only their order is another one, the first rows are taken before it.
    /// </summary>
    public MTable Choose(MTableType layout, int[] places, bool raises)
    {
        int[] known = [.. places.Where(p => p >= 0)];
        var names = MKeys.Unique([.. places.Zip(layout.Columns).Where(p => p.First >= 0).Select(p => p.Second)]);
        var some = MTableType.Of(MRecordType.Exactly(names, [.. places.Zip(layout.Row.Fields.ToArray()).Where(p => p.First >= 0).Select(p => p.Second)], false), known.Length == places.Length ? layout.Keys : []);
        var asked = Done("OnSelectColumns", [MList.OfTexts(known.Select(p => Columns[p]))], TableTools.Picked(Plain, some, known, raises),
            known.Length == Columns.Count ? table => TableTools.Chosen(table, some, known, raises) : null);
        if (known.Length == places.Length)
            return asked;
        return MTable.Stream(layout, () => asked.Rows.Select(row =>
        {
            var missing = new MRecord([.. layout.Columns.Where((_, i) => places[i] < 0).Select(n => (n, (MReference)MNull.Value))]);
            return row.Error is { } error ? MRecord.Failed(layout.Columns, error) : ((MRecord)row.Bare).With(missing);
        }));
    }

    public override MList Column(int column) => !Answers("OnSelectColumns") ? base.Column(column)
        : Choose(MTableType.Of(MRecordType.Exactly(MKeys.Unique([Columns[column]]), [Layout.Row.Fields[column]], false)), [column], true).Rows.Select(r => r.TakenOut[0]) is var cells
            ? MList.Stream(() => cells).Typed(Layout.Row.Fields[column].Type) : MList.Empty;

    public override MTable? Choose(RowCondition condition) => !Answers("OnSelectRows") ? null
        : Done("OnSelectRows", [TableViews.Item(condition.Function ?? MFunction.Of(TableViews.OfAny, a => MLogical.Of(condition.Holds((MRecord)a[0]))))], Chosen(Plain == this ? new TableRows.Slice(this, 0, long.MaxValue) : Plain, condition));

    /// <summary>A step on a view. Its function is asked when somebody reads the rows or goes on with them, so that of first rows of first rows it is asked once.</summary>
    sealed class Step(ViewedTable view, string name, MValue[] arguments, MTable made, Func<MTable, MTable>? over, Func<MTable, MTable>? beneath) : MadeTable(made.Layout)
    {
        MTable? answer;

        /// <summary>What the function gave: a table, whose rows are taken as they are.</summary>
        public MTable Answer => answer ??= view.Ask(name, arguments) as MTable ?? made;

        protected override IEnumerable<MRecord> Read() => Answer.Rows;

        public override bool TryCount(out long count) => Answer.TryCount(out count);

        public override long Count => Answer.Count;

        public override MTable? First(long count) => name == "OnTake" ? view.First(Math.Min(count, ((MNumber)arguments[0]).TryWhole(out var before) ? before : count))
            : over != null && view.First(count) is { } first ? over(first) : (Answer as MadeTable)?.First(count);

        // Of the first rows without the first of them those are left out before the others are counted (measured).
        public override MTable? Skip(long count) => name == "OnSkip" && ((MNumber)arguments[0]).TryWhole(out var before) ? view.Skip(before + count)
            : name == "OnTake" && ((MNumber)arguments[0]).TryWhole(out var taken) ? view.Skip(count) is { } later ? TableRows.Head(later, Math.Max(taken - count, 0)) : null
            : over != null && view.Skip(count) is { } rest ? over(rest) : (Answer as MadeTable)?.Skip(count);

        public override MTable? Choose(RowCondition condition) =>
            beneath != null && condition.Places?.All(p => p < view.Columns.Count) == true && view.Choose(condition) is { } chosen ? beneath(chosen) : (Answer as MadeTable)?.Choose(condition);

        public override MTable? Distinguish(DistinctRows alike) => (Answer as MadeTable)?.Distinguish(alike);
    }
}
