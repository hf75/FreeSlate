namespace FreeSlate.Mashup;

/// <summary>Tables that answer for themselves, and which step asks which of their functions (questions/m/tables-view.txt).</summary>
static class TableViews
{
    static readonly MRecord Normalized = new(("ItemExpression.IsNormalized", MLogical.True));

    public static readonly MFunctionType OfAny = LibraryBuilder.Signature("(_ as any) as any");

    /// <summary>Stands behind the groups with the functions that ask.</summary>
    public static void Add(LibraryBuilder to)
    {
        to.Function("Table.View", "(table as nullable table, handlers as record) as table", c => ViewedTable.Of(c[0] as MTable, c.Record(1)));
        to.Function("Table.ViewError", "(errorRecord as record) as record",
            c => c.Record(0) is var record && record.Names.Contains("Reason") ? new MRecord(record.Names, record.FieldArray, record.Marks) { IsOfView = true } : throw MException.NoField(record, "Reason"));
        to.Function("Table.ViewFunction", "(function as function) as function", c => new ViewFunction(c.Callback(0)));

        Leftovers(to);

        // The view of a table is asked how many rows it has, and nobody else: what stands behind it counts its own (measured).
        to.Around("Table.RowCount", code => c => ViewedTable.Asked(c[0]) is { } view ? view.Counted ?? code(On(c, 0, view.Plain)) : code(c));
        to.Around("Table.SelectRows", code => c => ViewedTable.Asked(c[0]) != null && c.Callback(1).Constant == null
            && ((MadeTable)c[0]).Choose(RowCondition.Of(c.Table(0), c.Callback(1))) is { } chosen ? chosen : code(c));
        Asks("Table.Distinct", "OnDistinct", (view, c, _) => c.Has(1) ? c[1] is MText || c[1] is MList list && list.Values.All(v => v is MText) ? [MList.OfTexts(TableTools.Names(c[1]))] : null
            : [MList.OfTexts(view.Columns)]);
        Asks("Table.Group", "OnGroup", (_, c, made) => c.Has(3) || c.Has(4) ? null : [Names(c[1]), Constructors(c.List(2), made)]);
        Asks("Table.AddColumn", "OnAddColumns", (_, c, made) => [MList.Of(Constructor(c[1], c.Callback(2), made.Layout.Row.Fields[^1].Type))], true);
        Asks("Table.Pivot", "OnPivot", (_, c, _) => [c[1], c[2], c[3], c.Has(4) ? c[4] : c.Engine.Named("List.SingleOrDefault")!.Value]);
        Asks("Table.Unpivot", "OnUnpivot", (_, c, _) => [Names(c[1]), c[2], c[3]]);
        Asks("Table.UnpivotOtherColumns", "OnUnpivot", (view, c, _) => [MList.OfTexts(view.Columns.Except(TableTools.Names(c[1]))), c[2], c[3]]);
        foreach (var name in (ReadOnlySpan<string>)["Table.Join", "Table.AddIndexColumn", "Table.SplitColumn", "Table.PromoteHeaders"])
            to.Around(name, code => name == "Table.Join" ? c => Joined(c, code) : c => Invoked(c, code));

        // The step is worked out as always, for its columns and for the case that nobody answers.
        void Asks(string function, string handler, Func<ViewedTable, Call, MTable, MValue[]?> arguments, bool isRowByRow = false) => to.Around(function, code => c =>
        {
            if (ViewedTable.Asked(c[0]) is not { } view || !isRowByRow && ReferenceEquals(view.Plain, view) && !view.Answers(handler))
                return code(c);
            if (!view.Answers(handler))
                return code(isRowByRow ? c : On(c, 0, view.Plain));
            var made = (MTable)code(On(c, 0, view.Plain));
            return arguments(view, c, made) is not { } given ? code(c)
                : view.Done(handler, given, made, isRowByRow ? table => (MTable)((MFunction)c.Self).Invoke([table, .. c.Arguments[1..]]) : null);
        });
    }

    /// <summary>A table sorted; a view is asked for it, where columns alone say how.</summary>
    /// <param name="turned">Whether the other way around, as for the greatest rows.</param>
    public static MTable Sorted(MTable table, MValue criteria, bool turned, CancellationToken cancel)
    {
        if (ViewedTable.Asked(table) is not { } view || !view.Answers("OnSort") || SortedTable.Read(view, criteria) is not { } rules || rules.Any(r => r.Column == null || r.Function != null))
            return SortedTable.Of(table, criteria, turned, cancel);
        var order = MList.Of([.. rules.Select(r => new MRecord(("Name", MText.Of(r.Column!)), ("Order", MNumber.Of(r.Descends != turned ? 1 : 0))))]);
        return view.Done("OnSort", [order], SortedTable.Of(view.Plain, criteria, turned, cancel), null, chosen => Sorted(chosen, criteria, turned, cancel));
    }

    static readonly MTableType Relationships = MTableType.OfAny(MKeys.Of(["Table", "Columns", "OtherTable", "OtherColumns"]));

    /// <summary>
    /// What formulas of Excel's own use among themselves. Relationships between tables come from sources that know them,
    /// and none does here; what a value was told of one is passed over.
    /// </summary>
    static void Leftovers(LibraryBuilder to)
    {
        to.Function("Tables.GetRelationships", "(tables as table, optional dataColumn as nullable text) as table", c =>
        {
            var tables = c.Table(0);
            TableTools.Place(tables, c.TextOrNull(1) ?? "dataColumn");
            return tables.Layout.Keys.Any(k => k.IsPrimary) ? MTable.Of(Relationships, []) : throw MException.Expression("The table of the tables needs a primary key.");
        });
        to.Function("Table.ReplaceRelationshipIdentity", "(value as any, identity as text) as any", c => c[0]);
        // The rows of a table are read with all their cells, whose errors come up then (measured).
        to.Function("Table.WithErrorContext", "(value as any, context as text) as any", c => c[0] is not MTable table ? c[0] : MTable.Stream(table.Layout, () => table.Rows.Select(row =>
        {
            foreach (var cell in row.TakenOut.Fields)
                _ = cell.Value;
            return row;
        })));
        to.Function("Table.ConformToPageReader", "(table as table, shapingFunction as function) as table", c => c.Callback(1).Invoke(c[0]) is var made && made is MTable ? made : throw MException.NotOfType(made, MType.Table));
        to.Function("Table.FilterWithDataTable", "(table as table, dataTableIdentifier as text) as any", _ => throw MException.Expression("There is no table of a report the rows could be chosen by."));
    }

    /// <summary>The call with another value for one of its arguments.</summary>
    static Call On(Call call, int parameter, MValue value)
    {
        MValue[] arguments = [.. call.Arguments];
        arguments[parameter] = value;
        return new Call(call.Engine, call.Function, arguments);
    }

    static MList Names(MValue names) => MList.OfTexts(TableTools.Names(names));

    /// <summary>A function of a row as the functions of a view are given it.</summary>
    public static MValue Item(MFunction function) => (function.Signature.Names is ["_"] ? function : MFunction.Of(OfAny, a => function.Invoke(a))).WithMetadata(Normalized);

    static MRecord Constructor(MValue name, MFunction function, MType type) => new(("Name", name), ("Function", Item(function)), ("Type", type));

    static MList Constructors(MList aggregates, MTable made)
    {
        var several = TableGroups.Aggregate.Several(aggregates);
        return MList.Of([.. several.Select((a, i) => Constructor(MText.Of(a.Name), a.Function, made.Layout.Row.Fields[made.Columns.Count - several.Length + i].Type))]);
    }

    /// <summary>The view on the left is asked first, then that on the right; each is told on which side it stands.</summary>
    static MValue Joined(Call call, LibraryCode code)
    {
        for (var side = 0; side < 2; side++)
        {
            if (ViewedTable.Asked(call[side * 2]) is not { } view || !view.Answers("OnJoin"))
                continue;
            var made = (MTable)code(On(call, side * 2, view.Plain));
            var (left, right) = (TableTools.Names(call[1]), TableTools.Names(call[3]));
            var comparers = call.Arguments.Length > 6 && call[6] is MList list ? list.ToArray() : null;
            var equals = call.Engine.Named("Value.Equals")!;
            var columns = MKeys.Unique(["Left", "Right", "EqualityComparer"]);
            var keys = MTable.Of(MTableType.OfAny(columns), [.. left.Zip(right).Select((k, i) => new MRecord(columns, MText.Of(k.First), MText.Of(k.Second), comparers != null && i < comparers.Length ? comparers[i] : equals))]);
            return view.Done("OnJoin", [MNumber.Of(side), call[0], call[2], keys, call.Has(4) ? call[4] : MNumber.Zero], made);
        }
        return code(call);
    }

    /// <summary>Some functions of the library are for views what a formula makes with <c>Table.ViewFunction</c>.</summary>
    static MValue Invoked(Call call, LibraryCode code)
    {
        if (ViewedTable.Asked(call[0]) is not { } view)
            return code(call);
        var count = call.Arguments.Length;
        while (count > 1 && call[count - 1].IsNull)
            count--;
        return view.Ask("OnInvoke", call.Self, MList.Of(call.Arguments[..count]), MNumber.Zero) ?? code(call);
    }

    /// <summary>A function that asks the views it is given: the first whose function for that gives a value has it.</summary>
    sealed class ViewFunction(MFunction function) : MFunction
    {
        public override MFunctionType Signature => function.Signature;

        public override MValue Invoke(params MValue[] arguments)
        {
            for (var i = 0; i < arguments.Length; i++)
            {
                if (ViewedTable.Asked(arguments[i])?.Ask("OnInvoke", this, MList.Of(arguments), MNumber.Of(i)) is { } answer)
                    return answer;
            }
            return function.Invoke(arguments);
        }
    }
}
