using FreeSlate.Xlsx.Databases;

namespace FreeSlate.Odf;

// A database of Firebird, the other choice of LibreOffice Base: the backup its file holds, as tables.
sealed partial class OdfDatabase
{
    void Firebird(byte[] file)
    {
        var backup = FirebirdBackup.Read(file, MaxRows);
        foreach (var relation in backup.Relations.Where(r => r.Columns.Count > 0))
        {
            var table = new DatabaseTable(relation.Name) { Statement = relation.Statement, Description = relation.Remark is { Length: > 0 } remark ? remark : null };
            // The rows have their values in the order of the records; the table shows its columns by their places.
            var order = relation.Columns.OrderBy(c => c.Position).ToList();
            table.Fields.AddRange(order.Select(Described));
            var stored = relation.Stored;
            var places = order.Select(c => Array.IndexOf(stored, c)).ToArray();
            foreach (var (_, _, values) in relation.Rows)
                table.Rows.Add([.. places.Select(p => p < 0 ? null : values[p])]);
            OdfStatement.Reckon(table.Fields, table.Rows, OdfDialect.Firebird);
            if (order.Find(c => c.Counter != null)?.Counter is { } counter && backup.Counters.TryGetValue(counter, out var last))
                table.Next = last.Value + 1;
            Tables.Add(table);
        }
        foreach (var bond in backup.Bonds)
        {
            if (Tables.Find(t => t.Name == bond.Table) is not { } table || bond.Index == null || !backup.Indexes.TryGetValue(bond.Index, out var index))
                continue;
            if (bond.Kind == "PRIMARY KEY")
            {
                foreach (var name in index.Columns)
                {
                    if (table.Fields.FindIndex(f => f.Name == name) is >= 0 and var at)
                        table.Fields[at] = table.Fields[at] with { IsKey = true };
                }
            }
            else if (bond.Kind == "FOREIGN KEY" && index.Key != null && backup.Indexes.TryGetValue(index.Key, out var key))
            {
                var (update, delete) = backup.Rules.GetValueOrDefault(bond.Name);
                table.Names.Add(new(index.Columns, key.Table, key.Columns, Rule(update), Rule(delete)));
            }
        }
        foreach (var (name, index) in backup.Indexes)
        {
            if (index is { IsUnique: true, Columns.Count: > 0 } && !backup.Bonds.Exists(b => b.Index == name && b.Kind == "PRIMARY KEY"))
                Tables.Find(t => t.Name == index.Table)?.Uniques.Add(index.Columns);
        }
    }

    static DatabaseColumn Described(FirebirdBackup.Column column)
    {
        var type = column switch
        {
            { IsArray: true } or { IsBytes: true } => DatabaseType.Bytes, { Type: 7 or 8 or 16 or 26, Scale: < 0 } => DatabaseType.Decimal, { Type: 7 or 8 or 16 or 26 } => DatabaseType.Whole, { Type: 10 or 11 or 27 } => DatabaseType.Real,
            { Type: 12 } => DatabaseType.Date, { Type: 13 } => DatabaseType.Time, { Type: 35 } => DatabaseType.Moment, { Type: 23 } => DatabaseType.Logical, _ => DatabaseType.Text,
        };
        var name = column.Type switch
        {
            7 => "SMALLINT", 8 => "INTEGER", 16 => "BIGINT", 26 => "INT128", 10 => "FLOAT", 11 or 27 => "DOUBLE PRECISION", 12 => "DATE", 13 => "TIME", 35 => "TIMESTAMP", 23 => "BOOLEAN", 14 => "CHAR", 37 => "VARCHAR", _ => "BLOB",
        };
        return new(column.Name, type, Math.Max(0, -column.Scale), column.Type is 14 or 37 ? column.Letters : type == DatabaseType.Decimal ? column.Precision : 0)
        {
            Kind = type == DatabaseType.Decimal ? column.Subtype == 1 ? "NUMERIC" : "DECIMAL" : name, IsRequired = column.IsRequired, IsCounted = column.Counter != null, Default = column.Default, Description = column.Remark, Formula = column.Formula,
        };
    }
}
