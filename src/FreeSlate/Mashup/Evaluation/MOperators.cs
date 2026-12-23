namespace FreeSlate.Mashup;

/// <summary>What the operators of the language make of values of all kinds, as Excel's answers show it (questions/m/operators.txt).</summary>
static class MOperators
{
    // --- Calculating ----------------------------------------------------------------------------------------------

    public static MValue Add(MValue a, MValue b)
    {
        if (a is MNumber x && b is MNumber y)
            return MNumber.Of(x.Double + y.Double);
        switch (a.Kind, b.Kind)
        {
            case (MKind.Null, MKind.Null):
                return MNull.Value;
            // With null in front the operands change places before anybody looks at them.
            case (MKind.Null, _):
                return Counts(b.Kind) ? MNull.Value : throw MException.Operator("+", b, a);
            case (_, MKind.Null):
                return Counts(a.Kind) ? MNull.Value : throw MException.Operator("+", a, b);
            case (MKind.Duration, MKind.Duration):
                return Length((decimal)((MDuration)a).Length.Ticks + ((MDuration)b).Length.Ticks);
            case (MKind.Duration, MKind.Date or MKind.Time or MKind.DateTime or MKind.DateTimeZone):
                return Moved(b, ((MDuration)a).Length);
            case (MKind.Date or MKind.Time or MKind.DateTime or MKind.DateTimeZone, MKind.Duration):
                return Moved(a, ((MDuration)b).Length);
            default:
                throw MException.Operator("+", a, b);
        }
    }

    /// <summary>Whether sums, differences and the like are made of values of a kind.</summary>
    static bool Counts(MKind kind) => kind is MKind.Number or MKind.Time or MKind.Date or MKind.DateTime or MKind.DateTimeZone or MKind.Duration;

    public static MValue Subtract(MValue a, MValue b)
    {
        if (a is MNumber x && b is MNumber y)
            return MNumber.Of(x.Double - y.Double);
        switch (a.Kind, b.Kind)
        {
            case (MKind.Null, MKind.Null):
                return MNull.Value;
            case (MKind.Null, _):
                return Counts(b.Kind) ? MNull.Value : throw MException.Operator("-", b, a);
            case (_, MKind.Null):
                return Counts(a.Kind) ? MNull.Value : throw MException.Operator("-", a, b);
            case (MKind.Duration, MKind.Duration):
                return Length((decimal)((MDuration)a).Length.Ticks - ((MDuration)b).Length.Ticks);
            case (MKind.Date or MKind.Time or MKind.DateTime or MKind.DateTimeZone, MKind.Duration):
                return Moved(a, ((MDuration)b).Length.Negate());
            case (MKind.Date, MKind.Date):
                return new MDuration(((MDate)a).Start - ((MDate)b).Start);
            case (MKind.Time, MKind.Time):
                // Whole days fall away: #time(24,0,0) - #time(0,0,0) is no time at all, #time(1,0,0) - #time(24,0,0) are -23 hours (measured).
                return new MDuration(new TimeSpan((((MTime)a).SinceMidnight - ((MTime)b).SinceMidnight).Ticks % TimeSpan.TicksPerDay));
            case (MKind.DateTime, MKind.DateTime):
                return new MDuration(((MDateTime)a).Moment - ((MDateTime)b).Moment);
            case (MKind.DateTimeZone, MKind.DateTimeZone):
                return new MDuration(((MDateTimeZone)a).Moment - ((MDateTimeZone)b).Moment);
            default:
                throw MException.Operator("-", a, b);
        }
    }

    public static MValue Multiply(MValue a, MValue b)
    {
        if (a is MNumber x && b is MNumber y)
            return MNumber.Of(x.Double * y.Double);
        return (a.Kind, b.Kind) switch
        {
            (MKind.Null, MKind.Null) => MNull.Value,
            (MKind.Null, _) => b.Kind is MKind.Number or MKind.Duration ? MNull.Value : throw MException.Operator("*", b, a),
            (_, MKind.Null) => a.Kind is MKind.Number or MKind.Duration ? MNull.Value : throw MException.Operator("*", a, b),
            (MKind.Duration, MKind.Number) => Length(((MDuration)a).Length.Ticks * ((MNumber)b).Double),
            (MKind.Number, MKind.Duration) => Length(((MDuration)b).Length.Ticks * ((MNumber)a).Double),
            _ => throw MException.Operator("*", a, b),
        };
    }

    public static MValue Divide(MValue a, MValue b)
    {
        if (a is MNumber x && b is MNumber y)
            return MNumber.Of(x.Double / y.Double);
        return (a.Kind, b.Kind) switch
        {
            (MKind.Null, MKind.Null) => MNull.Value,
            (MKind.Null, _) => b.Kind is MKind.Number or MKind.Duration ? MNull.Value : throw MException.Operator("/", b, a),
            (_, MKind.Null) => a.Kind is MKind.Number or MKind.Duration ? MNull.Value : throw MException.Operator("/", a, b),
            (MKind.Duration, MKind.Number) => Length(((MDuration)a).Length.Ticks / ((MNumber)b).Double),
            (MKind.Duration, MKind.Duration) => MNumber.Of((double)((MDuration)a).Length.Ticks / ((MDuration)b).Length.Ticks),
            _ => throw MException.Operator("/", a, b),
        };
    }

    /// <summary>A length of time of so many ticks (tenths of a microsecond), parts of one left out; an error where there is none so long.</summary>
    static MDuration Length(double ticks) =>
        double.IsNaN(ticks) || Math.Abs(ticks) >= 9.2233720368547758E18 ? throw MException.Expression("The duration is longer than one can be.") : new(new TimeSpan((long)ticks));

    static MDuration Length(decimal ticks) =>
        ticks is < long.MinValue or > long.MaxValue ? throw MException.Expression("The duration is longer than one can be.") : new(new TimeSpan((long)ticks));

    /// <summary>A moment some time later. A date stays a date: the day the moment lies in.</summary>
    static MValue Moved(MValue moment, TimeSpan by)
    {
        try
        {
            return moment switch
            {
                MDate date => new MDate(DateOnly.FromDateTime(date.Start + by)),
                MTime time => MTime.Around(time.SinceMidnight.Ticks % TimeSpan.TicksPerDay + by.Ticks % TimeSpan.TicksPerDay),
                MDateTime time => new MDateTime(time.Moment + by),
                _ => new MDateTimeZone(((MDateTimeZone)moment).Moment + by),
            };
        }
        catch (ArgumentOutOfRangeException)
        {
            throw MException.Expression("The date lies beyond the years 1 to 9999.");
        }
    }

    public static MValue Negate(MValue value) => value switch
    {
        MNumber number => number.Negated,
        MNull => MNull.Value,
        MDuration duration => duration.Length == TimeSpan.MinValue ? throw MException.Expression("The duration is longer than one can be.") : new MDuration(duration.Length.Negate()),
        _ => throw MException.Operator("-", value),
    };

    public static MValue Plus(MValue value) => value.Kind is MKind.Number or MKind.Null or MKind.Duration ? value.Marked(null) : throw MException.Operator("+", value);

    public static MValue Not(MValue value) => value switch
    {
        MLogical logical => MLogical.Of(!logical.IsTrue),
        MNull => MNull.Value,
        _ => throw MException.Operator("not", value),
    };

    /// <summary>The operator &amp;: joins texts, lists, records and tables, a date with a time.</summary>
    public static MValue Combine(MValue a, MValue b)
    {
        switch (a.Kind, b.Kind)
        {
            case (MKind.Text, MKind.Text):
                return MText.Of(((MText)a).Text + ((MText)b).Text);
            case (MKind.Null, MKind.Null or MKind.Text or MKind.Date or MKind.Time):
            case (MKind.Text or MKind.Date or MKind.Time, MKind.Null):
                return MNull.Value;
            case (MKind.Date, MKind.Time):
                return Joined((MDate)a, (MTime)b);
            case (MKind.Time, MKind.Date):
                return Joined((MDate)b, (MTime)a);
            case (MKind.List, MKind.List):
                return Joined((MList)a, (MList)b);
            case (MKind.Record, MKind.Record):
                return ((MRecord)a).With((MRecord)b);
            case (MKind.Table, MKind.Table):
                return Joined((MTable)a, (MTable)b);
            case (MKind.Null, _):
                throw MException.Operator("&", b, a);
            default:
                throw MException.Operator("&", a, b);
        }
    }

    static MDateTime Joined(MDate date, MTime time) =>
        date.Date == DateOnly.MaxValue && time.SinceMidnight.Days > 0 ? throw MException.Expression("The date lies beyond the years 1 to 9999.") : new(date.Start + time.SinceMidnight);

    /// <summary>The items of both; what their types have in common stays (measured: {number} and {nullable number} make {nullable number}).</summary>
    static MList Joined(MList a, MList b)
    {
        var both = a.TryCount(out var before) && b.TryCount(out var behind) && before + behind <= 64 ? MList.Of([.. a.Items, .. b.Items]) : MList.Stream(() => a.Items.Concat(b.Items));
        return a.Type is MListType x && b.Type is MListType y ? both.Typed(MType.Joined(y.Item, x.Item)) : both;
    }

    /// <summary>
    /// The columns of both tables: those of the first, then what the second has besides. One that only one of them has may be
    /// null; keys do not stay.
    /// </summary>
    internal static MTableType Joined(MTableType a, MTableType b)
    {
        var names = a.Columns.ToList();
        var types = new List<MType>();
        foreach (var (name, field) in a.Columns.Zip(a.Row.Fields))
            types.Add(b.Columns.IndexOf(name) is var at && at >= 0 ? MType.Joined(b.Row.Fields[at].Type, field.Type) : field.Type.Nullable);
        foreach (var (name, field) in b.Columns.Zip(b.Row.Fields))
        {
            if (a.Columns.Contains(name))
                continue;
            names.Add(name);
            types.Add(field.Type.Nullable);
        }
        return MTableType.Of(MRecordType.Of(names.Count == a.Columns.Count ? a.Columns : MKeys.Unique([.. names]), [.. types]));
    }

    /// <summary>The rows of one table and then those of another, under the columns of both; what one lacks is null.</summary>
    static MTable Joined(MTable a, MTable b)
    {
        var layout = Joined(a.Layout, b.Layout);
        var columns = layout.Columns;
        var places = b.Columns.Select(columns.IndexOf).ToArray();
        var same = columns.Same(b.Columns);
        return MTable.Stream(layout, Rows);

        IEnumerable<MRecord> Rows()
        {
            foreach (var row in a.Rows)
            {
                if (row.Count == columns.Count)
                {
                    yield return new MRecord(columns, row.FieldArray);
                    continue;
                }
                var cells = new MReference[columns.Count];
                row.Fields.CopyTo(cells);
                Array.Fill(cells, MNull.Value, row.Count, cells.Length - row.Count);
                yield return new MRecord(columns, cells);
            }
            foreach (var row in b.Rows)
            {
                if (same)
                {
                    yield return new MRecord(columns, row.FieldArray);
                    continue;
                }
                var cells = new MReference[columns.Count];
                Array.Fill(cells, MNull.Value);
                for (var i = 0; i < places.Length; i++)
                    cells[places[i]] = row[i];
                yield return new MRecord(columns, cells);
            }
        }
    }

    // --- Comparing ------------------------------------------------------------------------------------------------

    /// <summary>Whether two values are equal. Values of different kinds are not; lists, records and tables are by what is in them.</summary>
    public static bool Equal(MValue a, MValue b)
    {
        if (a is MNumber x && b is MNumber y)
            return x.Double == y.Double;
        if (a.Kind != b.Kind)
            return false;
        switch (a)
        {
            case MText text:
                return text.Text == ((MText)b).Text;
            case MNull:
                return true;
            case MLogical logical:
                return logical.IsTrue == ((MLogical)b).IsTrue;
            case MDate date:
                return date.Date == ((MDate)b).Date;
            case MTime time:
                return time.SinceMidnight == ((MTime)b).SinceMidnight;
            case MDateTime moment:
                return moment.Moment == ((MDateTime)b).Moment;
            case MDateTimeZone moment:
                return moment.Moment == ((MDateTimeZone)b).Moment;
            case MDuration duration:
                return duration.Length == ((MDuration)b).Length;
            case MBinary binary:
                return binary.Bytes.AsSpan().SequenceEqual(((MBinary)b).Bytes);
            case MType type:
                return type.Same((MType)b);
            case MFunction function:
                return function.Identity.Equals(((MFunction)b).Identity);
        }
        return DeepStack.IsLow ? DeepStack.Go(() => EqualParts(a, b), MException.TooDeep) : EqualParts(a, b);
    }

    static bool EqualParts(MValue a, MValue b)
    {
        if (ReferenceEquals(a, b) && a is MRecord { Count: 0 })
            return true;
        switch (a)
        {
            case MList list:
            {
                var other = (MList)b;
                if (list.TryCount(out var count) && other.TryCount(out var counted) && count != counted)
                    return false;
                using var left = list.Items.GetEnumerator();
                using var right = other.Items.GetEnumerator();
                while (left.MoveNext())
                {
                    if (!right.MoveNext() || !Equal(left.Current.Value, right.Current.Value))
                        return false;
                }
                return !right.MoveNext();
            }
            case MRecord record:
                return Equal(record, (MRecord)b, null);
            default:
            {
                // The rows are compared as records: tables without rows are equal whatever their columns (measured).
                var (table, other) = ((MTable)a, (MTable)b);
                if (table.TryCount(out var count) && other.TryCount(out var counted) && count != counted)
                    return false;
                var places = table.Columns.Count == other.Columns.Count ? table.Columns.Select(other.Columns.IndexOf).ToArray() : [-1];
                using var left = table.Rows.GetEnumerator();
                using var right = other.Rows.GetEnumerator();
                while (left.MoveNext())
                {
                    if (!right.MoveNext() || places.Contains(-1) || !Equal(left.Current, right.Current, places))
                        return false;
                }
                return !right.MoveNext();
            }
        }
    }

    static bool Equal(MRecord a, MRecord b, int[]? places)
    {
        if (a.Count != b.Count)
            return false;
        if (places == null)
        {
            places = new int[a.Count];
            for (var i = 0; i < places.Length; i++)
            {
                if ((places[i] = b.Names.IndexOf(a.Names[i])) < 0)
                    return false;
            }
        }
        for (var i = 0; i < places.Length; i++)
        {
            if (!Equal(a[i].Value, b[places[i]].Value))
                return false;
        }
        return true;
    }

    /// <summary>
    /// The operators &lt;, &lt;=, &gt; and &gt;=. With null nothing is said (null). An error names the operator that was
    /// used and its operands where the left one has no order at all; where null is in front, the operator turned round;
    /// and where the kinds differ, always &lt; with the operands changed over (measured: 1 &gt;= "a" tells of "a" &lt; 1).
    /// </summary>
    public static MValue Less(MValue a, MValue b) => Ordered(a, b, "<", ">", out var order) ? MLogical.Of(order < 0) : MNull.Value;

    public static MValue LessOrEqual(MValue a, MValue b) => Ordered(a, b, "<=", ">=", out var order) ? MLogical.Of(order <= 0) : MNull.Value;

    public static MValue Greater(MValue a, MValue b) => Ordered(a, b, ">", "<", out var order) ? MLogical.Of(order > 0) : MNull.Value;

    public static MValue GreaterOrEqual(MValue a, MValue b) => Ordered(a, b, ">=", "<=", out var order) ? MLogical.Of(order >= 0) : MNull.Value;

    static bool Ordered(MValue a, MValue b, string sign, string turned, out int order)
    {
        order = 0;
        if (a is MNumber x && b is MNumber y)
        {
            // Not a number stands before all numbers here (measured: #nan < 1 is true).
            order = x.Double.CompareTo(y.Double);
            return true;
        }
        var (left, right) = (a.Kind, b.Kind);
        if (left == MKind.Null)
            return right == MKind.Null || IsOrdered(right) ? false : throw MException.Operator(turned, b, a);
        if (!IsOrdered(left))
            throw MException.Operator(sign, a, b);
        if (right == MKind.Null)
            return false;
        if (left != right)
            throw MException.Operator("<", b, a);
        order = CompareLike(a, b);
        return true;
    }

    /// <summary>Whether the values of a kind have an order.</summary>
    public static bool IsOrdered(MKind kind) => kind is >= MKind.Logical and <= MKind.Binary;

    /// <summary>The order of two values of one kind that has an order.</summary>
    public static int CompareLike(MValue a, MValue b) => a switch
    {
        MNumber number => number.Double.CompareTo(((MNumber)b).Double),
        MText text => string.CompareOrdinal(text.Text, ((MText)b).Text),
        MLogical logical => logical.IsTrue.CompareTo(((MLogical)b).IsTrue),
        MDate date => date.Date.CompareTo(((MDate)b).Date),
        MTime time => time.SinceMidnight.CompareTo(((MTime)b).SinceMidnight),
        MDateTime moment => moment.Moment.CompareTo(((MDateTime)b).Moment),
        MDateTimeZone moment => moment.Moment.CompareTo(((MDateTimeZone)b).Moment),
        MDuration duration => duration.Length.CompareTo(((MDuration)b).Length),
        MBinary binary => binary.Bytes.AsSpan().SequenceCompareTo(((MBinary)b).Bytes),
        _ => throw MException.Operator("<", a, b),
    };

    // --- Parts of structures --------------------------------------------------------------------------------------

    /// <summary>The operator x{y}: an item of a list, a row of a table by its place or by some of its cells.</summary>
    public static MValue Item(MValue of, MValue selector, bool optional)
    {
        switch (of)
        {
            case MList list:
            {
                var place = Place(list, selector);
                return list.At(place) is { } item ? item.Value : optional ? MNull.Value : throw MException.Expression("The list has fewer items.", list);
            }
            case MTable table when selector is MRecord key:
                return Row(table, key, optional);
            case MTable table:
            {
                var place = Place(table, selector);
                return (MValue?)table.At(place)?.TakenOut ?? (optional ? MNull.Value : throw MException.Expression("The table has fewer rows.", table));
            }
            case MNull when optional:
                return MNull.Value;
            default:
                throw MException.NotOfType(of, MType.List);
        }
    }

    static int Place(MValue of, MValue selector)
    {
        if (selector is MRecord)
            throw MException.NotOfType(selector, MType.Number);
        if (selector is not MNumber number)
            throw MException.Expression("An item is chosen by its number.", new MRecord(("Value", of), ("Index", selector)));
        if (!number.TryWhole(out var place) || place > int.MaxValue || place < int.MinValue)
            throw MException.Expression("The number is no whole one of 32 bits.", number);
        return place >= 0 ? (int)place : throw MException.Expression("An item cannot be chosen by a negative number.", new MRecord(("Value", of), ("Index", selector)));
    }

    /// <summary>The one row of a table that has certain values in some columns.</summary>
    static MValue Row(MTable table, MRecord key, bool optional)
    {
        MRecord? found = null;
        var places = key.Names.Select(table.Columns.IndexOf).ToArray();
        if (!places.Contains(-1))
        {
            foreach (var row in table.Rows)
            {
                var fits = true;
                for (var i = 0; i < places.Length && fits; i++)
                    fits = Equal(row[places[i]].Value, key[i].Value);
                if (!fits)
                    continue;
                if (found != null)
                    throw MException.Expression("The key fits more than one row of the table.", new MRecord(("Key", key), ("Table", table)));
                found = row;
            }
        }
        return (MValue?)found ?? (optional ? MNull.Value : throw MException.Expression("The key fits no row of the table.", new MRecord(("Key", key), ("Table", table))));
    }

    /// <summary>The operator x[y]: a field of a record, a column of a table.</summary>
    public static MValue Field(MValue of, string name, bool optional)
    {
        switch (of)
        {
            case MRecord record:
                return record.Names.IndexOf(name) is var field && field >= 0 ? record[field].Value : optional ? MNull.Value : throw MException.NoField(record, name);
            case MTable table:
                return table.Columns.IndexOf(name) is var column && column >= 0 ? table.Column(column) : optional ? MNull.Value : throw MException.NoColumn(name);
            case MNull when optional:
                return MNull.Value;
            default:
                throw optional ? MException.NotOfType(of, MType.List)
                    : MException.Expression($"A value of the kind {of.KindName} has no fields.", new MRecord(("Value", of), ("Key", MText.Of(name))));
        }
    }

    /// <summary>The operator x[[y],[z]]: some fields of a record, some columns of a table.</summary>
    public static MValue Fields(MValue of, MKeys names, bool optional)
    {
        switch (of)
        {
            case MRecord record:
            {
                var fields = new MReference[names.Count];
                var types = record.Types != null ? new MType[names.Count] : null;
                for (var i = 0; i < fields.Length; i++)
                {
                    var at = record.Names.IndexOf(names[i]);
                    if (at < 0 && !optional)
                        throw MException.NoField(record, names[i]);
                    if (at < 0 && types == null)
                    {
                        types = new MType[names.Count];
                        Array.Fill(types, MType.Any);
                    }
                    fields[i] = at < 0 ? MNull.Value : record[at];
                    types?[i] = at < 0 ? MType.Null : record.TypeOf(at);
                }
                return new MRecord(names, fields, types == null ? null : MMarks.Of(MRecordType.Of(names, types), null));
            }
            case MTable table:
                return Columns(table, names, optional);
            case MNull when optional:
                return MNull.Value;
            default:
                throw MException.NotOfType(of, MType.Record);
        }
    }

    /// <summary>Some columns of a table; where it may, one that is not there is a column of nulls.</summary>
    public static MTable Columns(MTable table, MKeys names, bool optional)
    {
        var places = new int[names.Count];
        var fields = new MField[names.Count];
        for (var i = 0; i < places.Length; i++)
        {
            places[i] = table.Columns.IndexOf(names[i]);
            if (places[i] < 0 && !optional)
                throw MException.NoColumn(names[i]);
            fields[i] = places[i] < 0 ? new MField(MType.Null) : table.Layout.Row.Fields[places[i]];
        }
        // A key goes on being one as long as all its columns are there.
        var layout = MTableType.Of(MRecordType.Exactly(names, fields, false), [.. table.Layout.Keys.Where(k => k.Columns.All(names.Contains))]);
        return MTable.Stream(layout, () => table.Rows.Select(row =>
        {
            var cells = new MReference[places.Length];
            for (var i = 0; i < cells.Length; i++)
                cells[i] = places[i] < 0 ? MNull.Value : row[places[i]];
            return new MRecord(names, cells);
        }));
    }
}
