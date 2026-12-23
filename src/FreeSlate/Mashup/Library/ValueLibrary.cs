namespace FreeSlate.Mashup;

/// <summary>The functions about values of all kinds, and about functions.</summary>
static class ValueLibrary
{
    public static void Add(LibraryBuilder to)
    {
        to.Function("Value.Type", "(value as any) as type", c => c[0].Type);
        to.Function("Value.ReplaceType", "(value as any, type as type) as any", c => Retyped(c[0], c.Type(1)));
        to.Function("Value.Is", "(value as any, type as type) as logical", c => MLogical.Of(c.Type(1).Accepts(c[0])));
        to.Function("Value.As", "(value as any, type as type) as any", c => c.Type(1).Accepts(c[0]) ? c[0] : throw MException.NotOfType(c[0], c.Type(1)));
        to.Function("Value.Metadata", "(value as any) as any", c => c[0].Metadata);
        to.Function("Value.RemoveMetadata", "(value as any, optional metaValue as any) as any", c =>
        {
            if (!c.Has(1))
                return c[0].WithMetadata(null);
            var names = RecordLibrary.Names(c[1]);
            var all = c[0].Metadata;
            var kept = Enumerable.Range(0, all.Count).Where(i => !names.Contains(all.Names[i])).ToArray();
            return c[0].WithMetadata(new MRecord(MKeys.Unique([.. kept.Select(i => all.Names[i])]), [.. kept.Select(i => all[i])]));
        });
        to.Function("Value.ReplaceMetadata", "(value as any, metaValue as any) as any", c => c[1] switch
        {
            MRecord record => c[0].WithMetadata(record),
            MNull => c[0].WithMetadata(null),
            _ => throw MException.NotOfType(c[1], MType.Record),
        });

        to.Function("Value.Equals", "(value1 as any, value2 as any, optional precision as any) as logical", c => MLogical.Of(Equal(c)));
        to.Function("Value.NullableEquals", "(value1 as any, value2 as any, optional precision as nullable number) as nullable logical",
            c => c.Has(0) && c.Has(1) ? MLogical.Of(Equal(c)) : MNull.Value);
        to.Function("Value.Compare", "(value1 as any, value2 as any, optional precision as any) as number", c =>
        {
            if (c[2] is MFunction comparer)
                return comparer.Invoke(c[0], c[1]);
            return c[0] is MNumber a && c[1] is MNumber b && IsDecimal(c[2]) && a.TryDecimal(out var x) && b.TryDecimal(out var y)
                ? MNumber.Of(x.CompareTo(y)) : MNumber.Of(Math.Sign(Order.Compare(c[0], c[1])));
        });
        Arithmetic("Value.Add", MOperators.Add, decimal.Add);
        Arithmetic("Value.Subtract", MOperators.Subtract, decimal.Subtract);
        Arithmetic("Value.Multiply", MOperators.Multiply, decimal.Multiply);
        Arithmetic("Value.Divide", MOperators.Divide, decimal.Divide);

        to.Function("Function.Invoke", "(function as function, args as list) as any", c => c.Callback(0).Invoke([.. c.List(1).Values]));
        to.Function("Function.InvokeAfter", "(function as function, delay as duration) as any", c =>
        {
            var length = ((MDuration)c[1]).Length;
            if (length > TimeSpan.Zero && c.Engine.Cancellation.WaitHandle.WaitOne(length < TimeSpan.FromDays(20) ? length : TimeSpan.FromDays(20)))
                c.Engine.Cancellation.ThrowIfCancellationRequested();
            return c.Callback(0).Invoke();
        });
        to.Function("Function.IsDataSource", "(function as function) as logical", _ => MLogical.False);
        to.Function("Function.From", "(functionType as type, function as function) as function", c =>
        {
            var signature = c.Type(0).NonNullable as MFunctionType ?? throw MException.NotOfType(c[0], MType.Function);
            var function = c.Callback(1);
            return MFunction.Of(signature, arguments => function.Invoke(MList.Of([.. arguments])));
        });
        to.Function("Function.ScalarVector", "(scalarFunctionType as type, vectorFunction as function) as function", c =>
        {
            var signature = c.Type(0).NonNullable as MFunctionType ?? throw MException.NotOfType(c[0], MType.Function);
            var function = c.Callback(1);
            return MFunction.Of(signature, arguments =>
            {
                var layout = MTableType.Of(MRecordType.Of(signature.Names, [.. signature.Types]));
                var row = new MRecord(signature.Names, [.. arguments], layout.RowMarks);
                return function.Invoke(MTable.Of(layout, [row])) switch
                {
                    MList results => results.At(0)?.Value ?? throw MException.Expression("The function gave no result."),
                    var other => throw MException.NotOfType(other, MType.List),
                };
            });
        });

        void Arithmetic(string name, Func<MValue, MValue, MValue> plain, Func<decimal, decimal, decimal> exact) =>
            to.Function(name, "(value1 as any, value2 as any, optional precision as nullable number) as any", c => IsDecimal(c[2]) ? Exactly(c[0], c[1], exact, plain) : plain(c[0], c[1]));
    }

    /// <summary>Calculates with decimals where both values are numbers these hold, and otherwise as the operators do.</summary>
    public static MValue Exactly(MValue a, MValue b, Func<decimal, decimal, decimal> exact, Func<MValue, MValue, MValue> plain)
    {
        if (a is MNumber x && b is MNumber y && x.TryDecimal(out var left) && y.TryDecimal(out var right))
        {
            try
            {
                return MNumber.Of(exact(left, right));
            }
            catch (Exception e) when (e is OverflowException or DivideByZeroException)
            {
                // Beyond what decimals hold it is a matter of doubles.
            }
        }
        return plain(a, b);
    }

    /// <summary>Whether an argument asks to calculate with decimals (<c>Precision.Decimal</c>).</summary>
    public static bool IsDecimal(MValue precision) => precision is MNumber { Double: 1 };

    static bool Equal(Call call)
    {
        if (call[2] is MFunction comparer)
            return comparer.Invoke(call[0], call[1]) is MNumber { Double: 0 };
        return IsDecimal(call[2]) && call[0] is MNumber a && call[1] is MNumber b && a.TryDecimal(out var x) && b.TryDecimal(out var y) ? x == y : MOperators.Equal(call[0], call[1]);
    }

    /// <summary>A value with another type, where the type is one for it.</summary>
    static MValue Retyped(MValue value, MType type)
    {
        if (!type.Accepts(value))
            throw MException.NotOfType(value, type);
        switch (value, type.NonNullable)
        {
            case (MRecord record, MRecordType fields):
                if (record.Names.Any(n => !fields.Names.Contains(n)) && !fields.IsOpen || fields.Names.Where((n, i) => !fields.Fields[i].IsOptional).Any(n => !record.Names.Contains(n)))
                    throw MException.NotOfType(value, type);
                break;
            case (MTable table, MTableType layout):
                return Relaid(table, layout).WithMetadata(value.Marks?.Metadata);
            case (MTable, _):
                return value;
            case (MFunction function, MFunctionType signature):
                if (signature.Names.Count != function.Signature.Names.Count || signature.Required != function.Signature.Required)
                    throw MException.NotOfType(value, type);
                break;
        }
        return value.WithType(type);
    }

    /// <summary>The rows of a table under the columns of another layout, one for one.</summary>
    static MTable Relaid(MTable table, MTableType layout)
    {
        if (layout.Columns.Count != table.Columns.Count)
            throw MException.NotOfType(table, layout);
        return MTable.Stream(layout, () => table.Rows.Select(row => new MRecord(layout.Columns, row.FieldArray, layout.RowMarks)));
    }
}
