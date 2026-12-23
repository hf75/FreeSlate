namespace FreeSlate.Mashup;

/// <summary>
/// The first functions of tables, one of each sort: what a table knows without its rows, a part of the rows, a column of
/// its own, rows that meet a condition, a new column worked out where somebody reads it.
/// </summary>
static class TableLibrary
{
    public static void Add(LibraryBuilder to)
    {
        to.Function("Table.ColumnNames", "(table as table) as list", c => MList.OfTexts(c.Table(0).Columns).Typed(MType.Text));
        to.Function("Table.ColumnCount", "(table as table) as number", c => MNumber.Of(c.Table(0).Columns.Count));
        to.Function("Table.RowCount", "(table as table) as number", c => MNumber.Of(c.Table(0).Count));
        to.Function("Table.IsEmpty", "(table as table) as logical", c => MLogical.Of(!c.Table(0).Rows.Any()));
        to.Function("Table.AddKey", "(table as table, columns as {text}, isPrimary as logical) as table", c =>
        {
            var table = c.Table(0);
            var names = RecordLibrary.Names(c[1]);
            if (c.Logical(2) && table.Layout.Keys.Any(k => k.IsPrimary))
                throw MException.Expression("The table has a primary key already.", table.Layout);
            foreach (var name in names)
            {
                if (!table.Columns.Contains(name))
                    throw MException.NoColumn(name);
            }
            return (MTable)table.WithType(table.Layout.WithKeys([.. table.Layout.Keys, new MTableKey(names, c.Logical(2))]));
        });
        to.Function("Table.FirstN", "(table as table, countOrCondition as any) as table", c =>
        {
            var table = c.Table(0);
            if (c[1] is MFunction condition)
                return MTable.Stream(table.Layout, () => table.Rows.TakeWhile(row => ListLibrary.Holds(condition, row)));
            var count = c.Whole(1);
            return count >= 0 ? MTable.Stream(table.Layout, () => table.Rows.Take(count)) : throw MException.Expression("The number must not be negative.", c[1]);
        });
        to.Function("Table.Column", "(table as table, column as text) as list", c =>
        {
            var table = c.Table(0);
            return table.Columns.IndexOf(c.Text(1)) is var column && column >= 0 ? table.Column(column) : throw MException.NoColumn(c.Text(1));
        });
        to.Function("Table.SelectRows", "(table as table, condition as function) as table", c =>
        {
            var (table, condition) = (c.Table(0), c.Callback(1));
            return MTable.Stream(table.Layout, () => table.Rows.Where(row => ListLibrary.Holds(condition, row)));
        });
        to.Function("Table.AddColumn", "(table as table, newColumnName as text, columnGenerator as function, optional columnType as nullable type) as table", c =>
        {
            var (table, name, generator) = (c.Table(0), c.Text(1), c.Callback(2));
            if (table.Columns.Contains(name))
                throw MException.Expression($"The table has a column \"{name}\" already.", c[1]);
            var type = c[3] as MType ?? generator.Signature.Result;
            var layout = MTableType.Of(MRecordType.Of(table.Columns.And(name), [.. table.Layout.Row.Fields.Select(f => f.Type), type]), table.Layout.Keys);
            return MTable.Stream(layout, () => table.Rows.Select(row => row.Error is { } error ? MRecord.Failed(layout.Columns, error)
                : new MRecord(layout.Columns, [.. row.Fields, MDelayed.Of(() => generator.Invoke(row))])));
        });
    }
}
