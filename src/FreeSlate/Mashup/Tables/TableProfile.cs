namespace FreeSlate.Mashup;

/// <summary>What lies in the columns of a table (<c>Table.Profile</c>), as Excel's answers show it (questions/m/tables-info.txt).</summary>
static class TableProfile
{
    static readonly MTableType Layout = (MTableType)LibraryBuilder.Type(
        "table [Column = text, Min = any, Max = any, Average = any, StandardDeviation = nullable number, Count = number, NullCount = any, DistinctCount = any]");

    public static void Add(LibraryBuilder to) => to.Function("Table.Profile", "(table as table, optional additionalAggregates as nullable list) as table", Profile);

    /// <summary>One more thing to say of the columns: of which, and what makes it of their values.</summary>
    sealed record Aggregate(string Name, bool[] Applies, MFunction Function);

    /// <summary>
    /// A row for each column, by the names of the columns. Which values it has goes by the type of the column alone: one of
    /// any values has neither least nor greatest, whatever lies in it (measured).
    /// </summary>
    static MTable Profile(Call call)
    {
        var table = call.Table(0);
        var types = Array.ConvertAll(table.Layout.Row.Fields.ToArray(), f => f.Type);
        Aggregate[] more = call.Has(1) ? [.. call.List(1).Values.Select(v => More(v, types))] : [];
        var layout = more.Length == 0 ? Layout : MTableType.Of(MRecordType.Exactly(MKeys.Of([.. Layout.Columns, .. more.Select(m => m.Name)]),
            [.. Layout.Row.Fields, .. more.Select(m => new MField(m.Function.Signature.Result, false))], false));
        return MTable.Stream(layout, () =>
        {
            MRecord[] rows = [.. table.Rows.Select(r => r.TakenOut)];
            return Enumerable.Range(0, types.Length).OrderBy(i => table.Columns[i], StringComparer.Ordinal).Select(Row);

            MRecord Row(int column)
            {
                var values = MList.Of(Array.ConvertAll(rows, r => r[column])).Typed(types[column]);
                var measures = Of(call.Engine, types[column], values);
                return new MRecord(layout.Columns, [
                    MText.Of(table.Columns[column]),
                    measures.Min,
                    measures.Max,
                    measures.Average,
                    measures.Deviation,
                    MNumber.Of(rows.Length),
                    MDelayed.Of(() => MNumber.Of(values.Values.Count(v => v.IsNull))),
                    // Nulls together are one sort of value.
                    IsOrdered(types[column]) || types[column].Base == MTypeBase.None && types[column].IsNullable ? MDelayed.Of(() => MNumber.Of(new HashSet<MValue>(values.Values, ValueEquality.Default).Count)) : MNull.Value,
                    .. more.Select(m => m.Applies[column] ? MDelayed.Of(() => m.Function.Invoke(values)) : (MReference)MNull.Value)]);
            }
        });
    }

    /// <summary>The least, the greatest, the average and the deviation of the values of a column; null for what its type has not.</summary>
    public readonly record struct Measures(MReference Min, MReference Max, MReference Average, MReference Deviation);

    static bool IsOrdered(MType type) => type.Base is MTypeBase.Number or MTypeBase.Text or MTypeBase.Logical or MTypeBase.Date or MTypeBase.DateTime or MTypeBase.DateTimeZone or MTypeBase.Time or MTypeBase.Duration;

    /// <summary>Measures the values of a column by its type, each measure when somebody asks for it.</summary>
    public static Measures Of(MashupEngine engine, MType type, MList values)
    {
        var isOrdered = IsOrdered(type);
        var hasMiddle = isOrdered && type.Base is not (MTypeBase.Text or MTypeBase.Logical or MTypeBase.Time);
        return new(By("List.Min"), By("List.Max"), hasMiddle ? MDelayed.Of(() => Average(values)) : MNull.Value, type.Base == MTypeBase.Number ? MDelayed.Of(() => Deviation(values)) : MNull.Value);

        MReference By(string function) => isOrdered ? MDelayed.Of(() => Library(function).Invoke(values, MNull.Value)) : MNull.Value;

        // Counted from the first value on, which the last digits show (measured: that of 1, 2 and 2 is 1.6666666666666665).
        static MValue Average(MList values)
        {
            MValue? first = null, sum = null;
            var count = 0;
            foreach (var value in values.Values)
            {
                if (value.IsNull)
                    continue;
                first ??= value;
                var more = MOperators.Subtract(value, first);
                sum = sum == null ? more : MOperators.Add(sum, more);
                count++;
            }
            return first == null ? MNull.Value : MOperators.Add(first, MOperators.Divide(sum!, MNumber.Of(count)));
        }

        MFunction Library(string name) => (MFunction)engine.Named(name)!.Value;

        // A single number does not deviate at all, where the function for lists has no answer.
        MValue Deviation(MList values) => Library("List.StandardDeviation").Invoke(values) is MNumber number ? number : values.Values.Any(v => !v.IsNull) ? MNumber.Of(0) : MNull.Value;
    }

    /// <summary>A name, a condition on the type of a column, and what is worked out of the values where it is met: exactly these three.</summary>
    static Aggregate More(MValue value, MType[] types)
    {
        var parts = (value as MList ?? throw MException.NotOfType(value, MType.List)).ToArray();
        if (parts.Length != 3)
            throw MException.Expression("A name, a condition and a function are asked for.", MNumber.Of(parts.Length));
        var name = TableTools.Name(parts[0].Value);
        var condition = parts[1].Value as MFunction ?? throw MException.NotOfType(parts[1].Value, MType.Function);
        var applies = Array.ConvertAll(types, t => condition.Invoke(t) switch
        {
            MNull => false,
            MLogical logical => logical.IsTrue,
            var other => throw MException.NotOfType(other, MType.Logical),
        });
        // What the error shows is the type of what is no function (measured).
        return new Aggregate(name, applies, parts[2].Value as MFunction ?? throw MException.NotOfType(parts[2].Value.Type, MType.Function));
    }
}
