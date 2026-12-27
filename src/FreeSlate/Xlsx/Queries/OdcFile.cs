using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.XmlData;
using XmlText = FreeSlate.Xlsx.XmlData.XmlText;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// Office's files that describe a connection (.odc): a page for a browser, in whose head two pieces of XML say what the connection leads to and what it is called. The rest of the page is for who
/// opens it by itself; Excel reads the pieces alone. Measured: questions/vba/vbaexcel3/34-connectionfiles.
/// </summary>
static class OdcFile
{
    static readonly XNamespace Data = "urn:schemas-microsoft-com:office:odc", Office = "urn:schemas-microsoft-com:office:office", Queries = "http://schemas.microsoft.com/DataMashup",
        Instance = "http://www.w3.org/2001/XMLSchema-instance";

    /// <summary>The kinds of commands as the files name them.</summary>
    static readonly (CommandKind Kind, string Name)[] Commands =
        [(CommandKind.Cube, "Cube"), (CommandKind.Sql, "SQL"), (CommandKind.Table, "Table"), (CommandKind.Default, "Default"), (CommandKind.List, "List")];

    /// <summary>Writes the file of a connection to a database.</summary>
    /// <exception cref="InvalidOperationException">The connection is of a kind such files do not describe.</exception>
    public static byte[] Write(WorkbookConnection connection, string description, string keywords)
    {
        var isOdbc = connection.Kind == ConnectionKind.Odbc;
        if (!isOdbc && connection.Kind is not (ConnectionKind.OleDb or ConnectionKind.DataFeed or ConnectionKind.Other))
            throw new InvalidOperationException($"The connection {connection.Name} leads to no database: files of connections describe those alone.");
        var (kind, query) = (isOdbc ? "ODBC" : "OLEDB", connection.Query);
        var said = new XElement(Data + (query != null ? "PowerQueryConnection" : "Connection"), new XAttribute(Data + "Type", kind),
            new XElement(Data + "ConnectionString", connection.SavePassword || !isOdbc ? connection.FullConnectionString : connection.ConnectionString));
        foreach (var parameter in isOdbc ? connection.Parameters : [])
            said.Add(new XElement(Data + "Parameter", new XElement(Data + "Name", parameter.Name), new XElement(Data + "DataType", parameter.SqlType)));
        if (!isOdbc && Array.Find(Commands, c => c.Kind == connection.CommandKind).Name is { } command)
            said.Add(new XElement(Data + "CommandType", command));
        if (connection.Command.Length > 0)
            said.Add(new XElement(Data + "CommandText", connection.Command));
        if (connection.SignOnId is { } id)
            said.Add(new XElement(Data + "SSOApplicationID", id));
        if (connection.Credentials is ConnectionCredentials.None or ConnectionCredentials.Stored)
            said.Add(new XElement(Data + "CredentialsMethod", connection.Credentials == ConnectionCredentials.None ? "None" : "Stored"));
        if (connection.AlwaysUseConnectionFile)
            said.Add(new XElement(Data + "AlwaysUseConnectionFile"));
        var island = new XElement(Data + "OfficeDataConnection", new XAttribute(XNamespace.Xmlns + "odc", Data.NamespaceName), said,
            query == null ? null : new XElement(Data + "PowerQueryMashupData", Written(Mashup(query), false)));
        var properties = new XElement(Office + "DocumentProperties", new XAttribute(XNamespace.Xmlns + "o", Office.NamespaceName), description.Length == 0 ? null : new XElement(Office + "Description", description),
            new XElement(Office + "Name", connection.Name), keywords.Length == 0 ? null : new XElement(Office + "Keywords", keywords));
        var title = new XText(connection.Name).ToString();
        var sort = query != null ? "Database" : connection.CommandKind == CommandKind.Cube ? "Cube" : "Table";
        var page = $"""
            <html xmlns:o="{Office}" xmlns="http://www.w3.org/TR/REC-html40">
            <head>
            <meta http-equiv=Content-Type content="text/x-ms-odc; charset=utf-8">
            <meta name=ProgId content=ODC.{sort}>
            <meta name=SourceType content={kind}>
            <title>{title}</title>
            <xml id=docprops>{Written(properties)}</xml>
            <xml id=msodc>{Written(island)}</xml>
            </head>
            <body>
            <h1>{title}</h1>
            <p>{new XText(description)}</p>
            </body>
            </html>

            """;
        return new UTF8Encoding(false).GetBytes(page.Replace("\r\n", "\n", StringComparison.Ordinal).Replace("\n", "\r\n", StringComparison.Ordinal));
    }

    /// <summary>The XML without breaks between its elements; those within its texts are written by their numbers where it stands in a page.</summary>
    static string Written(XElement element, bool inPage = true)
    {
        var text = new StringBuilder();
        using (var writer = XmlWriter.Create(text, new XmlWriterSettings { OmitXmlDeclaration = true, NewLineHandling = NewLineHandling.None }))
            element.Save(writer);
        return inPage ? text.Replace("\r", "&#13;").Replace("\n", "&#10;").Replace(" />", "/>").ToString() : text.ToString();
    }

    /// <summary>A query with those it uses, as Excel gives queries to other programs.</summary>
    static XElement Mashup(Query query)
    {
        var used = new List<Query> { query };
        for (var i = 0; i < used.Count; i++)
            used.AddRange(used[i].Uses.Where(u => !used.Contains(u)));
        var all = query.Workbook.Queries.Where(used.Contains);
        return new XElement(Queries + "Mashup", new XAttribute(XNamespace.Xmlns + "xsi", Instance.NamespaceName), new XElement(Queries + "Client", "EXCEL"), new XElement(Queries + "Version", "2.160.1228.0"),
            new XElement(Queries + "MinVersion", "2.21.0.0"), new XElement(Queries + "Culture", query.Workbook.Culture.Name), new XElement(Queries + "SafeCombine", "true"),
            new XElement(Queries + "Items", all.Select(q => new XElement(Queries + "Query", new XAttribute("Name", q.Name), q.Description.Length == 0 ? null : new XElement(Queries + "Description", q.Description),
                new XElement(Queries + "Formula", q.Formula.Contains("]]>", StringComparison.Ordinal) ? new XText(q.Formula) : new XCData(q.Formula)),
                new XElement(Queries + "IsParameterQuery", new XAttribute(Instance + "nil", "true")), new XElement(Queries + "IsDirectQuery", new XAttribute(Instance + "nil", "true"))))));
    }

    /// <summary>Adds the connection a file describes. Queries in it join those of the workbook; one the workbook has with the same formula is used.</summary>
    /// <param name="path">Where the file lies, which the connection remembers; null for nowhere.</param>
    /// <exception cref="InvalidDataException">The file describes no connection.</exception>
    public static WorkbookConnection Read(Workbook book, byte[] file, string? path)
    {
        using var reader = new StreamReader(new MemoryStream(file, false), Encoding.UTF8, true);
        var page = reader.ReadToEnd();
        var island = Island(page, "msodc") ?? throw new InvalidDataException("The file describes no connection.");
        var properties = Island(page, "docprops");
        var said = Child(island, "Connection") ?? Child(island, "PowerQueryConnection") ?? throw new InvalidDataException("The file describes no connection.");
        var text = Text(said, "ConnectionString") ?? "";
        var isOdbc = string.Equals((string?)said.Attributes().FirstOrDefault(a => a.Name.LocalName == "Type"), "ODBC", StringComparison.OrdinalIgnoreCase);
        var (name, description, command) = (Text(properties, "Name"), Text(properties, "Description") ?? "", Text(said, "CommandText") ?? "");
        if (Text(island, "PowerQueryMashupData") is { } mashup && ConnectionWords.QueryOf(text) is { } wanted)
        {
            var names = Take(book, mashup);
            var query = book.Queries[names.GetValueOrDefault(wanted, wanted)] ?? throw new InvalidDataException($"The file does not hold the query {wanted} it loads.");
            if (book.Connections.FirstOrDefault(c => c.Query == query) is not { } loaded)
            {
                loaded = book.Connections.AddFor(query);
                if (name is { Length: > 0 } && loaded.Name != name)
                    loaded.Name = book.Connections.Free(name);
            }
            if (path != null)
                loaded.ConnectionFile = path;
            return loaded;
        }
        var kind = Array.Find(Commands, c => string.Equals(c.Name, Text(said, "CommandType"), StringComparison.OrdinalIgnoreCase)) is { Name: not null } known ? known.Kind : CommandKind.Sql;
        var made = book.Connections.Add(name ?? (path == null ? "" : Path.GetFileNameWithoutExtension(path.Replace('\\', '/'))), isOdbc ? ConnectionKind.Odbc : ConnectionKind.OleDb, text, command, kind, description);
        made.KeepOpen = !isOdbc;
        made.ConnectionFile = path;
        made.SignOnId = Text(said, "SSOApplicationID") is { Length: > 0 } id ? id : null;
        made.Credentials = Text(said, "CredentialsMethod")?.ToUpperInvariant() switch { "NONE" => ConnectionCredentials.None, "STORED" => ConnectionCredentials.Stored, _ => ConnectionCredentials.Integrated };
        made.AlwaysUseConnectionFile = Child(said, "AlwaysUseConnectionFile") != null;
        foreach (var parameter in said.Elements().Where(e => e.Name.LocalName == "Parameter"))
        {
            made.AddParameter(Text(parameter, "Name") ?? "").SqlType = int.TryParse(Text(parameter, "DataType"), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out var type) ? type : 0;
        }
        return made;
    }

    /// <summary>Takes queries into the workbook and says what each is called there: a name another query has gets a number behind it.</summary>
    static Dictionary<string, string> Take(Workbook book, string mashup)
    {
        XElement data;
        try
        {
            data = XmlText.Read(mashup);
        }
        catch (FormatException damage)
        {
            throw new InvalidDataException("The queries of the file cannot be read.", damage);
        }
        var names = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var query in data.Descendants().Where(e => e.Name.LocalName == "Query"))
        {
            if ((string?)query.Attribute("Name") is not { Length: > 0 } name || Text(query, "Formula") is not { } formula)
                continue;
            var free = name;
            for (var n = 2; book.Queries[free] is { } other && other.Formula != formula; n++)
                free = $"{name} ({n.ToString(CultureInfo.InvariantCulture)})";
            if (book.Queries[free] == null)
                book.Queries.Add(free, formula, Text(query, "Description") ?? "");
            names[name] = free;
        }
        return names;
    }

    static XElement? Child(XElement? owner, string name) => owner?.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    static string? Text(XElement? owner, string name) => Child(owner, name)?.Value;

    /// <summary>The XML a page holds between &lt;xml id=…&gt; and &lt;/xml&gt;; null where it has none of the name.</summary>
    static XElement? Island(string page, string name)
    {
        for (var at = 0; (at = page.IndexOf("<xml", at, StringComparison.OrdinalIgnoreCase)) >= 0; at++)
        {
            var close = page.IndexOf('>', at);
            var end = close < 0 ? -1 : page.IndexOf("</xml", close, StringComparison.OrdinalIgnoreCase);
            if (end < 0)
                return null;
            var head = page[(at + 4)..close].Split('=');
            if (head.Length != 2 || !head[0].Trim().Equals("id", StringComparison.OrdinalIgnoreCase) || !head[1].Trim(' ', '"', '\'').Equals(name, StringComparison.OrdinalIgnoreCase))
                continue;
            try
            {
                return XmlText.Read(page[(close + 1)..end]);
            }
            catch (FormatException damage)
            {
                throw new InvalidDataException("What the file says of its connection is no XML.", damage);
            }
        }
        return null;
    }
}
