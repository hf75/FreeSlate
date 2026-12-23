using System.Data.Common;
using System.Globalization;

namespace FreeSlate.Mashup;

/// <summary>A column of a table made of a program's own values.</summary>
/// <param name="Name">Its name.</param>
/// <param name="Type">
/// What its cells hold: <see cref="string"/>, <see cref="bool"/>, a type of numbers, <see cref="DateTime"/>,
/// <see cref="DateOnly"/>, <see cref="TimeOnly"/>, <see cref="DateTimeOffset"/>, <see cref="TimeSpan"/>, <see cref="Guid"/>,
/// an array of bytes, <see cref="MTable"/>; <see cref="object"/> where they hold this and that.
/// </param>
/// <param name="IsNullable">Whether some may hold nothing.</param>
public sealed record MashupColumn(string Name, Type Type, bool IsNullable = true);

/// <summary>
/// Values and tables for formulas, made of a program's own: what a host gives that has a database or another source behind
/// it (<see cref="IMashupHost.Connect"/>).
/// </summary>
/// <example>
/// A host that lets formulas see two tables of a database:
/// <code>
/// public MValue Connect(string function, IReadOnlyList&lt;MValue&gt; arguments) =>
///     function == "Sql.Database" ? MashupTables.Database([("dbo", "Orders", () => Read("Orders")), ("dbo", "Customers", () => Read("Customers"))])
///     : throw IMashupHost.Refused(function);
///
/// MTable Read(string table)
/// {
///     using var command = connection.CreateCommand();
///     command.CommandText = $"select * from dbo.{table}";
///     using var reader = command.ExecuteReader();
///     return MashupTables.Of(reader);
/// }
/// </code>
/// </example>
public static class MashupTables
{
    /// <summary>
    /// A value of a program as formulas have it: null and <see cref="DBNull"/> are null, all numbers are numbers, a
    /// <see cref="TimeSpan"/> is a duration, a <see cref="Guid"/> a text; an <see cref="MValue"/> stays what it is.
    /// </summary>
    /// <exception cref="ArgumentException">Formulas have nothing for values of this type.</exception>
    public static MValue Value(object? value) => value switch
    {
        null or DBNull => MNull.Value,
        MValue made => made,
        string text => MText.Of(text),
        char letter => MText.Of(letter.ToString()),
        bool logical => MLogical.Of(logical),
        byte or sbyte or short or ushort or int or uint or long => MNumber.Of(Convert.ToInt64(value, CultureInfo.InvariantCulture)),
        ulong large => MNumber.Of((decimal)large),
        decimal exact => MNumber.Of(exact),
        float real => MNumber.Of((double)real),
        double real => MNumber.Of(real),
        DateTime moment => new MDateTime(moment),
        DateOnly date => new MDate(date),
        TimeOnly time => new MTime(time.ToTimeSpan()),
        DateTimeOffset moment => new MDateTimeZone(moment),
        TimeSpan length => new MDuration(length),
        byte[] bytes => new MBinary(bytes),
        Guid id => MText.Of(id.ToString()),
        _ => throw new ArgumentException($"Formulas have no value for a {value.GetType().Name}.", nameof(value)),
    };

    /// <summary>
    /// A table of a program's rows. They are gone through when a formula looks at them, and again each time it does: a
    /// source that has many may hand them out one by one (<c>yield return</c>), and only those are read that are needed.
    /// </summary>
    /// <param name="columns">The columns.</param>
    /// <param name="rows">The rows, each with a value for each column, as <see cref="Value"/> takes them; a function is asked for its value when a formula needs it.</param>
    /// <param name="key">The names of the columns that tell the rows apart, if the source knows them.</param>
    public static MTable Of(IReadOnlyList<MashupColumn> columns, IEnumerable<IReadOnlyList<object?>> rows, params IReadOnlyList<string> key)
    {
        ArgumentNullException.ThrowIfNull(columns);
        ArgumentNullException.ThrowIfNull(rows);
        ArgumentNullException.ThrowIfNull(key);
        var names = MKeys.Of([.. columns.Select(c => c.Name)]);
        if (key.FirstOrDefault(k => !names.Contains(k)) is { } none)
            throw new ArgumentException($"The table has no column \"{none}\".", nameof(key));
        var row = MRecordType.Of(names, [.. columns.Select(c => c.IsNullable ? TypeOf(c.Type).Nullable : TypeOf(c.Type))]);
        var layout = key.Count == 0 ? MTableType.Of(row) : MTableType.Of(row, new MTableKey(key, true));
        return rows is IReadOnlyList<IReadOnlyList<object?>> held ? MTable.Of(layout, [.. held.Select(Made)]) : MTable.Stream(layout, () => rows.Select(Made));

        MRecord Made(IReadOnlyList<object?> values)
        {
            if (values.Count != names.Count)
                throw new InvalidOperationException($"A row has {values.Count} values for {names.Count} columns.");
            var cells = new MReference[names.Count];
            for (var i = 0; i < cells.Length; i++)
                cells[i] = values[i] is Func<MValue> later ? MDelayed.Of(later) : Value(values[i]);
            return new MRecord(names, cells);
        }
    }

    /// <summary>What a query of a database gave, read to its end: names twice get a number, and what the database calls a date or a time is one.</summary>
    /// <param name="reader">The reader; it stays open.</param>
    /// <param name="key">The names of the columns that tell the rows apart, if they are known.</param>
    public static MTable Of(DbDataReader reader, params IReadOnlyList<string> key)
    {
        ArgumentNullException.ThrowIfNull(reader);
        var columns = new MashupColumn[reader.FieldCount];
        var isDay = new bool[columns.Length];
        var names = Once(Enumerable.Range(0, columns.Length).Select(reader.GetName));
        for (var i = 0; i < columns.Length; i++)
        {
            var (type, kind) = (reader.GetFieldType(i), reader.GetDataTypeName(i));
            // A reader has no type of its own for these two.
            isDay[i] = type == typeof(DateTime) && kind.Equals("date", StringComparison.OrdinalIgnoreCase);
            var isTime = type == typeof(TimeSpan) && kind.StartsWith("time", StringComparison.OrdinalIgnoreCase);
            columns[i] = new(names[i], isDay[i] ? typeof(DateOnly) : isTime ? typeof(TimeOnly) : type);
        }
        var rows = new List<object?[]>();
        while (reader.Read())
        {
            var values = new object?[columns.Length];
            for (var i = 0; i < values.Length; i++)
            {
                values[i] = reader.GetValue(i) switch
                {
                    DateTime moment when isDay[i] => DateOnly.FromDateTime(moment),
                    TimeSpan time when columns[i].Type == typeof(TimeOnly) => TimeOnly.FromTimeSpan(time),
                    var value => value,
                };
            }
            rows.Add(values);
        }
        return Of(columns, rows, key);
    }

    /// <summary>The names of the columns a database gives, each once: one that is there already gets a number, one that is empty its place.</summary>
    internal static string[] Once(IEnumerable<string> names)
    {
        var known = new HashSet<string>();
        return [.. names.Select((name, i) =>
        {
            var first = name.Length == 0 ? $"Column{i + 1}" : name;
            var once = first;
            for (var number = 1; !known.Add(once); number++)
                once = $"{first}.{number}";
            return once;
        })];
    }

    /// <summary>
    /// What Excel's functions for databases give (<c>Sql.Database</c>, <c>PostgreSQL.Database</c>, <c>Access.Database</c> …): a
    /// table of tables, in which steps find one by its schema and its name:
    /// <c>Source{[Schema = "dbo", Item = "Orders"]}[Data]</c>.
    /// </summary>
    /// <param name="tables">The tables; the function is asked for one when a formula looks into it.</param>
    public static MTable Database(IEnumerable<(string Schema, string Item, Func<MTable> Data)> tables) =>
        Of([new("Name", typeof(string)), new("Data", typeof(MTable)), new("Schema", typeof(string), false), new("Item", typeof(string), false), new("Kind", typeof(string))],
            (List<object?[]>)[.. tables.Select(t => (object?[])[t.Schema.Length > 0 ? t.Schema + "." + t.Item : t.Item, (Func<MValue>)t.Data, t.Schema, t.Item, "Table"])], "Schema", "Item");

    static MType TypeOf(Type type)
    {
        type = Nullable.GetUnderlyingType(type) ?? type;
        return type == typeof(string) || type == typeof(char) || type == typeof(Guid) || type == typeof(MText) ? MType.Text
            : type == typeof(bool) || type == typeof(MLogical) ? MType.Logical
            : type == typeof(DateTime) || type == typeof(MDateTime) ? MType.DateTime
            : type == typeof(DateOnly) || type == typeof(MDate) ? MType.Date
            : type == typeof(TimeOnly) || type == typeof(MTime) ? MType.Time
            : type == typeof(DateTimeOffset) || type == typeof(MDateTimeZone) ? MType.DateTimeZone
            : type == typeof(TimeSpan) || type == typeof(MDuration) ? MType.Duration
            : type == typeof(byte[]) || type == typeof(MBinary) ? MType.Binary
            : type == typeof(MTable) ? MType.Table : type == typeof(MList) ? MType.List : type == typeof(MRecord) ? MType.Record
            : Number(type) is { } number ? MType.Named[number] : type == typeof(MNumber) ? MType.Number : MType.Any;

        static string? Number(Type type) =>
            type == typeof(byte) ? "Byte.Type" : type == typeof(sbyte) ? "Int8.Type" : type == typeof(short) ? "Int16.Type" : type == typeof(int) || type == typeof(ushort) ? "Int32.Type"
            : type == typeof(long) || type == typeof(uint) ? "Int64.Type" : type == typeof(float) ? "Single.Type" : type == typeof(double) ? "Double.Type"
            : type == typeof(decimal) || type == typeof(ulong) ? "Decimal.Type" : null;
    }
}
