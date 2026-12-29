using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Databases;

namespace FreeSlate.Odf;

/// <summary>A form or a report of a database: a document of its own in a folder of the file, or within its content.</summary>
/// <param name="Name">Its name behind those of the folders it lies in, with a slash between them.</param>
/// <param name="Element">What the content says of it (db:component).</param>
/// <param name="Folder">The folder of the file its document lies in, "forms/Obj11/"; null for one within the content.</param>
sealed record OdfComponent(string Name, XElement Element, string? Folder)
{
    public string? Title => (string?)Element.Attribute(OdfNs.Database + "title");
    public string? Description => (string?)Element.Attribute(OdfNs.Database + "description");
}

/// <summary>
/// A database of OpenDocument (.odb). The file itself holds forms, reports, queries and how tables are shown; its data lie beside them in
/// the files of the database: a script of SQL statements and a file of rows of HSQLDB 1.8, which LibreOffice Base keeps them in, or
/// a backup of Firebird, its other choice. A file may also only name a database that lies elsewhere: nothing is fetched from there.
/// </summary>
sealed partial class OdfDatabase
{
    /// <summary>The most rows and values that are read of one database.</summary>
    const int MaxRows = 5_000_000;

    /// <summary>How deep folders of forms, reports and queries may lie within each other.</summary>
    const int MaxFolders = 64;

    static readonly XNamespace Db = OdfNs.Database;

    /// <summary>The tables with their rows, and the views, which have none.</summary>
    public List<DatabaseTable> Tables { get; } = [];

    public List<DatabaseQuery> Queries { get; } = [];

    public List<OdfComponent> Forms { get; } = [];

    public List<OdfComponent> Reports { get; } = [];

    /// <summary>The content of the file (content.xml); null for one without.</summary>
    public XDocument? Content { get; private set; }

    /// <summary>What the content says of the database (office:database).</summary>
    public XElement? Body { get; private set; }

    /// <summary>Where the data lie, as the file says it: "sdbc:embedded:hsqldb", a file, a server.</summary>
    public string Address { get; private set; } = "";

    /// <summary>Whether the data lie in the file.</summary>
    public bool IsEmbedded { get; private set; }

    /// <summary>Whether the data are a backup of Firebird.</summary>
    public bool IsFirebird { get; private set; }

    /// <summary>Whether texts stand in the order of a language rather than by the numbers of their letters.</summary>
    public bool IsCollated => defining.Exists(l => l.StartsWith("SET DATABASE COLLATION", StringComparison.OrdinalIgnoreCase));

    /// <summary>Reads what a database file holds.</summary>
    /// <exception cref="InvalidDataException">The file is damaged.</exception>
    public static OdfDatabase Read(OdfPackage package)
    {
        var result = new OdfDatabase();
        try
        {
            result.Content = package.TryRead("content.xml") is { Length: > 0 } bytes ? OdfPackage.Xml(bytes) : null;
        }
        catch (System.Xml.XmlException e)
        {
            throw new InvalidDataException("The content of the OpenDocument file is damaged.", e);
        }
        result.Body = result.Content?.Root?.Element(OdfNs.Office + "body")?.Element(OdfNs.Office + "database");
        result.Address = result.Where();
        // One nobody has put a table into yet has no files of its data at all.
        result.IsEmbedded = result.Address.StartsWith("sdbc:embedded:", StringComparison.Ordinal);
        if (package.Exists("database/script"))
        {
            result.IsEmbedded = true;
            result.Hsql(package);
        }
        else if (package.TryRead("database/firebird.fbk") is { Length: > 0 } backup)
        {
            result.IsEmbedded = result.IsFirebird = true;
            result.Firebird(backup);
        }
        else
            result.IsFirebird = result.Address.EndsWith(":firebird", StringComparison.Ordinal);
        if (result.Body is not { } body)
            return result;
        result.Said(body);
        foreach (var queries in body.Elements(Db + "queries"))
            result.Asked(queries, "", 0);
        foreach (var (kind, list) in new[] { ("forms", result.Forms), ("reports", result.Reports) })
        {
            foreach (var holder in body.Elements(Db + kind))
                Components(holder, "", list, 0);
        }
        return result;
    }

    /// <summary>Where the data lie: a resource by its address, a file, or a server, whose parts stand in attributes of their own.</summary>
    string Where()
    {
        var source = Body?.Element(Db + "data-source");
        foreach (var said in source?.DescendantsAndSelf() ?? [])
        {
            if (said.Name == Db + "server-database")
            {
                string? Part(string name) => (string?)said.Attribute(Db + name) is { Length: > 0 } text ? text : null;
                var server = Part("hostname") is { } host ? "//" + host + (Part("port") is { } port ? ":" + port : "") + "/" : Part("local-socket") is { } socket ? socket + "/" : "";
                return $"{Part("type") ?? "server"}:{server}{Part("database-name")}";
            }
            if (said.Name.LocalName is "connection-resource" or "file-based-database" or "data-source" && (string?)said.Attribute(OdfNs.XLink + "href") is { Length: > 0 } address)
                return address;
        }
        return "";
    }

    void Asked(XElement within, string before, int depth)
    {
        foreach (var e in within.Elements())
        {
            if ((string?)e.Attribute(Db + "name") is not { Length: > 0 } name)
                continue;
            if (e.Name == Db + "query" && (string?)e.Attribute(Db + "command") is { } command && command.Trim().TrimEnd(';').TrimEnd() is { Length: > 0 } statement)
                Queries.Add(new(before + name, statement, (string?)e.Attribute(Db + "description") is { Length: > 0 } remark ? remark : null) { Element = e });
            else if (e.Name == Db + "query-collection" && depth < MaxFolders)
                Asked(e, before + name + "/", depth + 1);
        }
    }

    static void Components(XElement within, string before, List<OdfComponent> to, int depth)
    {
        foreach (var e in within.Elements())
        {
            if ((string?)e.Attribute(Db + "name") is not { Length: > 0 } name)
                continue;
            if (e.Name == Db + "component")
            {
                var href = (string?)e.Attribute(OdfNs.XLink + "href");
                to.Add(new(before + name, e, href is { Length: > 0 } ? (href.StartsWith("./", StringComparison.Ordinal) ? href[2..] : href).Trim('/') + "/" : null));
            }
            else if (e.Name == Db + "component-collection" && depth < MaxFolders)
                Components(e, before + name + "/", to, depth + 1);
        }
    }

    /// <summary>What the content says of a table by its name; those of other databases may have the names of a schema or catalog before it.</summary>
    public static XElement? Shown(XElement? body, string table)
    {
        XElement? near = null;
        foreach (var e in body?.Elements(Db + "table-representations").Elements(Db + "table-representation") ?? [])
        {
            if ((string?)e.Attribute(Db + "name") is not { } name)
                continue;
            if (name == table)
                return e;
            if (name.EndsWith("." + table, StringComparison.Ordinal) || name.Equals(table, StringComparison.OrdinalIgnoreCase))
                near ??= e;
        }
        return near;
    }

    /// <summary>
    /// Adds what the content says of the tables beside the data: remarks, and, where the data lie elsewhere, the tables themselves as far as the file
    /// tells of them, with their definitions (db:schema-definition).
    /// </summary>
    void Said(XElement body)
    {
        // A database in the file knows its tables best itself.
        foreach (var definition in IsEmbedded ? [] : body.Elements(Db + "schema-definition").Elements(Db + "table-definitions").Elements(Db + "table-definition"))
        {
            if ((string?)definition.Attribute(Db + "name") is not { Length: > 0 } name)
                continue;
            if (Tables.Find(t => t.Name == name) is not { } table)
                Tables.Add(table = new DatabaseTable(name));
            Defined(definition, table);
        }
        foreach (var shown in body.Elements(Db + "table-representations").Elements(Db + "table-representation"))
        {
            if ((string?)shown.Attribute(Db + "name") is not { Length: > 0 } name)
                continue;
            var bare = name[(name.LastIndexOf('.') + 1)..];
            if ((Tables.Find(t => t.Name == name) ?? Tables.Find(t => t.Name == bare)) is not { } table)
            {
                if (IsEmbedded)
                    continue;
                Tables.Add(table = new DatabaseTable(bare.Length > 0 ? bare : name));
            }
            table.Description ??= Text(shown, "description");
            foreach (var column in shown.Elements(Db + "columns").Elements(Db + "column"))
            {
                if ((string?)column.Attribute(Db + "name") is not { Length: > 0 } called)
                    continue;
                var at = table.Fields.FindIndex(f => f.Name == called);
                if (at < 0 && !IsEmbedded)
                {
                    at = table.Fields.Count;
                    table.Fields.Add(new(called, DatabaseType.Text));
                }
                if (at >= 0 && table.Fields[at].Description == null && Text(column, "description") is { } remark)
                    table.Fields[at] = table.Fields[at] with { Description = remark };
            }
        }
    }

    static string? Text(XElement e, string name) => (string?)e.Attribute(Db + name) is { Length: > 0 } text ? text : null;

    /// <summary>The columns, keys and relations a definition names: those the database itself does not tell of.</summary>
    static void Defined(XElement definition, DatabaseTable table)
    {
        foreach (var column in definition.Elements(Db + "column-definitions").Elements(Db + "column-definition"))
        {
            if (Text(column, "name") is not { } name || table.Fields.Exists(f => f.Name == name))
                continue;
            int Number(string attribute) => int.TryParse((string?)column.Attribute(Db + attribute), NumberStyles.None, CultureInfo.InvariantCulture, out var value) ? value : 0;
            var kind = (Text(column, "data-type") ?? Text(column, "type-name") ?? "varchar").ToUpperInvariant();
            table.Fields.Add(new(name, Kind(kind), Kind(kind) == DatabaseType.Decimal ? Number("scale") : 0, Number("precision"))
            {
                Kind = kind, IsRequired = Text(column, "is-nullable") == "no-nulls", IsCounted = Text(column, "is-autoincrement") == "true",
                Default = (string?)(column.Attribute(OdfNs.Office + "string-value") ?? column.Attribute(OdfNs.Office + "value") ?? column.Attribute(OdfNs.Office + "date-value") ?? column.Attribute(OdfNs.Office + "time-value")
                    ?? column.Attribute(OdfNs.Office + "boolean-value")),
            });
        }
        foreach (var key in definition.Elements(Db + "keys").Elements(Db + "key"))
        {
            var columns = key.Elements(Db + "key-columns").Elements(Db + "key-column").Where(c => Text(c, "name") != null).ToList();
            if (Text(key, "type") == "primary" && !table.Fields.Exists(f => f.IsKey))
            {
                foreach (var column in columns)
                {
                    if (table.Fields.FindIndex(f => f.Name == Text(column, "name")) is >= 0 and var at)
                        table.Fields[at] = table.Fields[at] with { IsKey = true };
                }
            }
            else if (Text(key, "type") == "foreign" && Text(key, "referenced-table-name") is { } other && columns.Count > 0 && table.Names.TrueForAll(n => n.Table != other))
                table.Names.Add(new([.. columns.Select(c => Text(c, "name")!)], other, [.. columns.Select(c => Text(c, "related-column-name")).OfType<string>()], Rule(Text(key, "update-rule")), Rule(Text(key, "delete-rule"))));
        }
    }

    static DatabaseRule Rule(string? said) => said?.ToUpperInvariant().Replace('-', ' ') switch
    {
        "CASCADE" => DatabaseRule.Cascade, "SET NULL" => DatabaseRule.SetNull, "SET DEFAULT" => DatabaseRule.SetDefault, _ => DatabaseRule.Refuse,
    };

    /// <summary>What the values of a type are, by the names HSQLDB, Firebird and the standard have for it.</summary>
    internal static DatabaseType Kind(string type) => type switch
    {
        "TINYINT" or "SMALLINT" or "INTEGER" or "INT" or "BIGINT" => DatabaseType.Whole,
        "NUMERIC" or "DECIMAL" => DatabaseType.Decimal,
        "REAL" or "FLOAT" or "DOUBLE" => DatabaseType.Real,
        "BOOLEAN" or "BIT" => DatabaseType.Logical,
        "DATE" => DatabaseType.Date,
        "TIME" => DatabaseType.Time,
        "TIMESTAMP" or "DATETIME" or "TIMESTMP" => DatabaseType.Moment,
        "BINARY" or "VARBINARY" or "LONGVARBINARY" or "BLOB" or "OTHER" or "OBJECT" => DatabaseType.Bytes,
        _ => DatabaseType.Text,
    };
}
