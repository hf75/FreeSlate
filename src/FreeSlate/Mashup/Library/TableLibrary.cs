namespace FreeSlate.Mashup;

/// <summary>The functions of tables.</summary>
static class TableLibrary
{
    public static void Add(LibraryBuilder to)
    {
        TableMaking.Add(to);
        TableColumns.Add(to);
        TableRows.Add(to);
        TableOrder.Add(to);
        TableJoins.Add(to);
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
    }
}
