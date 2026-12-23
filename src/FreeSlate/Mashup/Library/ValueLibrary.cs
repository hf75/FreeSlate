namespace FreeSlate.Mashup;

/// <summary>The functions about values of all kinds, and about functions, as Excel's answers show them (questions/m/types.txt).</summary>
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
            var names = RecordLibrary.Names(c[1] as MList ?? throw MException.NotOfType(c[1], MType.List));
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

        to.Function("Value.Equals", "(value1 as any, value2 as any, optional precision as nullable number) as logical", c => MLogical.Of(Equal(c)));
        to.Function("Value.NullableEquals", "(value1 as any, value2 as any, optional precision as nullable number) as nullable logical",
            c => c.Has(0) && c.Has(1) ? MLogical.Of(Equal(c)) : MNull.Value);
        to.Function("Value.Compare", "(value1 as any, value2 as any, optional precision as nullable number) as number", c =>
            c[0] is MNumber a && c[1] is MNumber b && IsDecimal(c[2]) && a.TryDecimal(out var x) && b.TryDecimal(out var y)
                ? MNumber.Of(x.CompareTo(y)) : MNumber.Of(Math.Sign(Order.Compare(c[0], c[1]))));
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
            var (signature, function) = (TypeLibrary.Function(c[0]), c.Callback(1));
            return new Collecting(signature, arguments => function.Invoke(MList.Of([.. arguments])));
        });
        to.Function("Function.ScalarVector", "(scalarFunctionType as type, vectorFunction as function) as function", c =>
        {
            var (signature, function) = (TypeLibrary.Function(c[0]), c.Callback(1));
            return MFunction.Of(signature, arguments =>
            {
                var layout = MTableType.Of(MRecordType.Of(signature.Names, [.. signature.Types]));
                var row = new MRecord(signature.Names, [.. arguments]);
                return function.Invoke(MTable.Of(layout, [row])) switch
                {
                    MList results => results.At(0)?.Value ?? throw MException.Expression("The function gave no result."),
                    var other => throw MException.NotOfType(other, MType.List),
                };
            });
        });

        // --- What a source of data may tell of a value; for those that come from none.
        to.Function("Value.FromText", "(text as any, optional culture as nullable text) as any", c => c[0] is MText text ? FromText(c.Engine, text, c.Culture(1)) : c[0]);
        to.Function("Value.VersionIdentity", "(value as any) as any", _ => MNull.Value);
        to.Function("Value.Versions", "(value as any) as table", c => throw MException.Expression("The value comes from no source that keeps versions.", c[0]));
        to.Function("Value.Optimize", "(value as any) as any", c => c[0]);
        to.Function("Value.Lineage", "(value as any) as any", c => new MRecord(("Name", MText.Empty), ("Value", MNull.Value), ("To", MList.Empty)));
        var traits = MTable.Of(MTableType.Of(MRecordType.Of(MKeys.Of("Provider", "Identifier", "Value"), [MType.Text, MType.Text, MType.Any])), []);
        to.Function("Value.Traits", "(value as any) as table", _ => traits);
        to.Function("Value.Expression", "(value as any) as nullable record", _ => throw MException.Expression("No expression is known for the value."));
        to.Function("Value.ResourceExpression", "(value as any) as any", _ => throw MException.Expression("No expression is known for the value."));
        to.Function("Value.Alternates", "(alternates as list) as any", c => throw MException.Expression("The values stand for nothing a source could choose from.", c.Self));
        to.Function("Value.NativeQuery", "(target as any, query as text, optional parameters as any, optional options as nullable record) as any",
            c => throw MException.Expression("The value takes no queries in a language of its own.", c[0]));
        to.Function("Value.ViewError", "(errorRecord as record) as record", c => c[0]);
        to.Function("Value.ViewFunction", "(function as function) as function", c => c[0]);
        to.Function("Embedded.Value", "(value as any, path as text) as any", c => c[0]);
        to.Function("Function.InvokeWithErrorContext", "(function as function, context as text) as any", c => c.Callback(0).Invoke());
        to.Function("Action.WithErrorContext", "(action as anynonnull, context as text) as anynonnull", c => c[0]);

        void Arithmetic(string name, Func<MValue, MValue, MValue> plain, Func<decimal, decimal, decimal> exact) =>
            to.Function(name, "(value1 as any, value2 as any, optional precision as nullable number) as any", c => IsDecimal(c[2]) ? Exactly(c[0], c[1], exact, plain) : plain(c[0], c[1]));
    }

    /// <summary>A function that is given all its arguments as one list: as many as the call has, their kinds not looked at (measured).</summary>
    sealed class Collecting(MFunctionType signature, Func<MValue[], MValue> body) : MFunction
    {
        public override MFunctionType Signature => signature;

        internal override object Identity => body;

        public override MValue Invoke(params MValue[] arguments) =>
            arguments.Length <= signature.Names.Count && arguments.Length >= signature.Required ? body(arguments) : throw WrongCount(arguments);
    }

    /// <summary>
    /// Calculates with decimals where both values are numbers, and otherwise as the operators do. Numbers decimals do not
    /// hold are an error; a result they do not hold is infinite, that of 0 / 0 no number (measured).
    /// </summary>
    public static MValue Exactly(MValue a, MValue b, Func<decimal, decimal, decimal> exact, Func<MValue, MValue, MValue> plain)
    {
        if (a is not MNumber x || b is not MNumber y)
            return plain(a, b);
        if (!x.TryDecimal(out var left))
            throw MException.Expression("The number is too large for a decimal.", a);
        if (!y.TryDecimal(out var right))
            throw MException.Expression("The number is too large for a decimal.", b);
        try
        {
            return MNumber.Of(exact(left, right));
        }
        catch (OverflowException)
        {
            return MNumber.Of(((MNumber)plain(a, b)).Double < 0 ? double.NegativeInfinity : double.PositiveInfinity);
        }
        catch (DivideByZeroException)
        {
            return MNumber.Of(left == 0 ? double.NaN : left < 0 ? double.NegativeInfinity : double.PositiveInfinity);
        }
    }

    /// <summary>Whether an argument asks to calculate with decimals (<c>Precision.Decimal</c>).</summary>
    public static bool IsDecimal(MValue precision) => precision switch
    {
        MNull or MNumber { Double: 0 } => false,
        MNumber { Double: 1 } => true,
        _ => throw MException.Expression("The number stands for nothing here: Precision.Double and Precision.Decimal do.", precision),
    };

    static bool Equal(Call call) =>
        IsDecimal(call[2]) && call[0] is MNumber a && call[1] is MNumber b && a.TryDecimal(out var x) && b.TryDecimal(out var y) ? x == y : MOperators.Equal(call[0], call[1]);

    /// <summary>
    /// The value a text looks like: null, a logical value, a number, a date, a time, a moment, a duration, and otherwise the
    /// text itself (<c>Value.FromText</c>). Where points part the groups of numbers, "31.01.2024" is the number 31012024 (measured).
    /// </summary>
    static MValue FromText(MashupEngine engine, MText text, MCulture culture)
    {
        var written = text.Text.AsSpan().Trim();
        if (written.Length == 0 || written.Equals("null", StringComparison.OrdinalIgnoreCase))
            return MNull.Value;
        if (written.Equals("true", StringComparison.OrdinalIgnoreCase) || written.Equals("false", StringComparison.OrdinalIgnoreCase))
            return MLogical.Of(written.Length == 4);
        if (NumberReader.TryRead(text.Text, culture, out var number))
            return number;
        return MomentReader.Any(engine, text.Text, culture) ?? text;
    }

    /// <summary>
    /// A value with another type. It has to be one of the value's kind and of no other, not even of null; fields and columns
    /// are taken one for one, whatever their names (measured: [a = 1] with type [b = number] is [b = 1]).
    /// </summary>
    static MValue Retyped(MValue value, MType type)
    {
        if (value.IsNull ? !type.IsNullable || type.Base != MTypeBase.None : type.IsNullable || type.Base == MTypeBase.AnyNonNull || !type.Accepts(value))
            throw MException.NotOfType(value, type);
        switch (value)
        {
            case MRecord record:
                return type is MRecordType { IsOpen: false } fields && fields.Names.Count == record.Count && !fields.Fields.Any(f => f.IsOptional)
                    ? new MRecord(fields.Names, record.FieldArray, MMarks.Of(type, record.Marks?.Metadata)) : throw MException.NotOfType(value, type);
            case MTable table:
                return type is MTableType layout ? Relaid(table, layout).WithMetadata(value.Marks?.Metadata) : throw MException.NotOfType(value, type);
            case MFunction function:
                var signature = TypeLibrary.Function(type);
                return signature.Names.Count == function.Signature.Names.Count && signature.Required == function.Signature.Required ? value.WithType(type) : throw MException.NotOfType(value, type);
            default:
                return value.WithType(type.IsPlain && type.Metadata.Count == 0 ? null : type);
        }
    }

    /// <summary>The rows of a table under the columns of another layout, one for one.</summary>
    static MTable Relaid(MTable table, MTableType layout)
    {
        if (layout.Columns.Count != table.Columns.Count)
            throw MException.NotOfType(table, layout);
        return MTable.Stream(layout, () => table.Rows.Select(row => new MRecord(layout.Columns, row.FieldArray)));
    }
}
