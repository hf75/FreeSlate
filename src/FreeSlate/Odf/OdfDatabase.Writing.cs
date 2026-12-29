using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Databases;

namespace FreeSlate.Odf;

// A database as LibreOffice Base keeps it: HSQLDB 1.8 with everything in its script, the tables of its kind "memory".
sealed partial class OdfDatabase
{
    /// <summary>The bytes of a database file with these tables and queries.</summary>
    public static byte[] Write(IReadOnlyList<DatabaseTable> tables, IReadOnlyList<DatabaseQuery> queries, Culture culture)
    {
        var writer = new OdfPackageWriter("application/vnd.oasis.opendocument.base");
        var (db, link) = (OdfNs.Database, OdfNs.XLink);
        static XAttribute Said(XName name, string value) => new(name, value);
        writer.Add("content.xml", OdfOutput.Root("document-content", new XElement(OdfNs.Office + "body", new XElement(OdfNs.Office + "database", new XElement(db + "data-source",
            new XElement(db + "connection-data", new XElement(db + "connection-resource", Said(link + "href", "sdbc:embedded:hsqldb"), Said(link + "type", "simple")), new XElement(db + "login", Said(db + "is-password-required", "false"))),
            new XElement(db + "driver-settings", Said(db + "system-driver-settings", ""), Said(db + "base-dn", ""), Said(db + "parameter-name-substitution", "false")),
            new XElement(db + "application-connection-settings", Said(db + "is-table-name-length-limited", "false"), Said(db + "append-table-alias-name", "false"), Said(db + "max-row-count", "100"),
                new XElement(db + "table-filter", new XElement(db + "table-include-filter", new XElement(db + "table-filter-pattern", "%"))))),
            queries.Count > 0 ? new XElement(db + "queries", queries.Select(q => new XElement(db + "query", Said(db + "name", q.Name), Said(db + "command", q.Statement), q.Description is { Length: > 0 } remark ? Said(db + "description", remark) : null))) : null))));
        writer.Add("database/properties", "", Encoding.ASCII.GetBytes(string.Join('\n', "#HSQL Database Engine 1.8.0.10", "hsqldb.script_format=0", "runtime.gc_interval=0", "sql.enforce_strict_size=true",
            "hsqldb.cache_size_scale=8", "readonly=false", "hsqldb.nio_data_file=false", "hsqldb.cache_scale=13", "version=1.8.0", "hsqldb.default_table_type=cached", "hsqldb.cache_file_scale=1", "hsqldb.lock_file=true",
            "hsqldb.log_size=10", "modified=no", "hsqldb.cache_version=1.7.0", "hsqldb.original_version=1.8.0", "hsqldb.compatible_version=1.8.0", "")));
        writer.Add("database/script", "", Encoding.ASCII.GetBytes(Script(tables, culture)));
        return writer.ToArray();
    }

    static string Script(IReadOnlyList<DatabaseTable> tables, Culture culture)
    {
        var text = new StringBuilder();
        // One statement a line; what is not a plain sign stands by its number.
        void Line(string line)
        {
            for (var i = 0; i < line.Length; i++)
            {
                if (line[i] is >= ' ' and <= '~' && !(line[i] == '\\' && i + 1 < line.Length && line[i + 1] == 'u'))
                    text.Append(line[i]);
                else
                    text.Append("\\u").Append(((int)line[i]).ToString("x4", CultureInfo.InvariantCulture));
            }
            text.Append('\n');
        }
        static string Name(string name) => '"' + name.Replace("\"", "\"\"", StringComparison.Ordinal) + '"';
        var used = new HashSet<string>(StringComparer.Ordinal);
        var names = tables.Select(t =>
        {
            var free = t.Name;
            for (var n = 2; !used.Add(free); n++)
                free = t.Name + n.ToString(CultureInfo.InvariantCulture);
            return Name(free);
        }).ToList();
        Line($"SET DATABASE COLLATION \"{(culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "German" : "Latin1_General")}\"");
        Line("CREATE SCHEMA PUBLIC AUTHORIZATION DBA");
        for (var i = 0; i < tables.Count; i++)
        {
            if (tables[i].Columns.Count > 0)
                Line($"CREATE MEMORY TABLE {names[i]}({string.Join(',', tables[i].Columns.Select(c => Name(c.Name) + " " + Type(c) + (c.IsKey ? " NOT NULL PRIMARY KEY" : "")))})");
        }
        Line("CREATE USER SA PASSWORD \"\"");
        Line("GRANT DBA TO SA");
        Line("SET WRITE_DELAY 60");
        if (tables.Any(t => t.Rows.Count > 0 && t.Columns.Count > 0))
            Line("SET SCHEMA PUBLIC");
        for (var i = 0; i < tables.Count; i++)
        {
            foreach (var row in tables[i].Rows)
                Line($"INSERT INTO {names[i]} VALUES({string.Join(',', row.Select((value, c) => Literal(value, tables[i].Columns[c].Type)))})");
        }
        return text.ToString();
    }

    static string Type(DatabaseColumn column) => column.Type switch
    {
        DatabaseType.Whole => column.Length <= 9 ? "INTEGER" : "BIGINT",
        DatabaseType.Decimal => $"DECIMAL({Math.Max(10, column.Length + column.Digits)},{column.Digits})",
        DatabaseType.Real => "DOUBLE",
        DatabaseType.Logical => "BOOLEAN",
        DatabaseType.Date => "DATE",
        DatabaseType.Time => "TIME",
        DatabaseType.Moment => "TIMESTAMP",
        DatabaseType.Bytes => "LONGVARBINARY",
        _ => column.Length <= 50 ? "VARCHAR(50)" : column.Length <= 100 ? "VARCHAR(100)" : column.Length <= 250 ? "VARCHAR(250)" : column.Length <= 4000 ? "VARCHAR(4000)" : "LONGVARCHAR",
    };

    static string Literal(object? value, DatabaseType type) => value switch
    {
        null => "NULL",
        bool logical => logical ? "TRUE" : "FALSE",
        decimal number => number.ToString(CultureInfo.InvariantCulture),
        double number => double.IsFinite(number) ? Short(number) : "NULL",
        DateTime moment => $"'{moment.ToString(type == DatabaseType.Date ? "yyyy-MM-dd" : "yyyy-MM-dd HH:mm:ss.fffffff00", CultureInfo.InvariantCulture)}'",
        TimeSpan time => $"'{time.ToString("hh\\:mm\\:ss", CultureInfo.InvariantCulture)}'",
        byte[] bytes => $"'{Convert.ToHexStringLower(bytes)}'",
        _ => $"'{((string)value).Replace("'", "''", StringComparison.Ordinal)}'",
    };

    /// <summary>A double is told from a decimal number by its exponent.</summary>
    static string Short(double number)
    {
        var text = number.ToString("R", CultureInfo.InvariantCulture).Replace("E+", "E", StringComparison.Ordinal);
        return text.Contains('E', StringComparison.Ordinal) ? text : text + "E0";
    }
}
