using System.Collections;
using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Queries;

/// <summary>
/// The connections of a workbook to what is outside of it, as its list "Queries and Connections" has them: how a database, a
/// text file, a page or a service is reached and what is asked of it. Tables and pivot tables take their rows from them;
/// Excel makes some itself, for each query that loads somewhere, for the data model and for the tables in it.
/// </summary>
public sealed class WorkbookConnections : IReadOnlyList<WorkbookConnection>
{
    internal const string RelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections",
        ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml";

    /// <summary>What a query is loaded through: a provider of OLE DB that calculates the workbook's own queries.</summary>
    internal const string QueryProvider = "Microsoft.Mashup.OleDb.1";

    internal static readonly XNamespace X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main";
    internal const string Extension = "{DE250136-89BD-433C-8126-D09CA5730AF9}";

    readonly Workbook book;
    readonly Dictionary<int, WorkbookConnection> known = [];
    XDocument? read;
    WorkbookConnection[] list = [];

    internal WorkbookConnections(Workbook book) => this.book = book;

    internal Workbook Workbook => book;

    string? Part => book.Package.FirstRelationship(book.PartName, "connections") is { External: false } relationship && book.Package.Exists(relationship.Target) ? relationship.Target : null;

    /// <summary>The connections as the part says them now, each the same object as long as the workbook has it.</summary>
    internal WorkbookConnection[] All
    {
        get
        {
            XDocument? now = null;
            try
            {
                now = Part is { } part ? book.Parts.Read(part) : null;
            }
            catch (System.Xml.XmlException)
            {
                // A part nobody can read stays as it is; the workbook opens without its connections.
            }
            if (ReferenceEquals(now, read))
                return list;
            var made = new List<WorkbookConnection>();
            var gone = new Dictionary<int, WorkbookConnection>(known);
            foreach (var element in now?.Root?.Elements().Where(e => e.Name.LocalName == "connection") ?? [])
            {
                if (!int.TryParse((string?)element.Attribute("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id) || made.Exists(c => c.Id == id))
                    continue;
                if (!known.TryGetValue(id, out var connection))
                    known.Add(id, connection = new WorkbookConnection(this, id));
                gone.Remove(id);
                connection.Element = element;
                made.Add(connection);
            }
            foreach (var (id, connection) in gone)
            {
                connection.Element = null;
                known.Remove(id);
            }
            read = now;
            return list = [.. made];
        }
    }

    public int Count => All.Length;

    public WorkbookConnection this[int index] => All[index];

    /// <summary>The connection of a name (letters in either case); null where there is none.</summary>
    public WorkbookConnection? this[string name] => Array.Find(All, c => string.Equals(c.Known, name, StringComparison.OrdinalIgnoreCase));

    public IEnumerator<WorkbookConnection> GetEnumerator() => ((IEnumerable<WorkbookConnection>)All).GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>
    /// What answers for the connections when they are refreshed, and for the files, addresses and databases the formulas of
    /// queries ask for (<see cref="QueryHost"/>). The engine itself opens none of them: a program adds here what it lets a
    /// workbook reach. Each is asked in turn until one gives an answer.
    /// </summary>
    public IList<IConnectionSource> Sources { get; } = [];

    /// <summary>
    /// Asks the user for the value of a parameter that says so (<see cref="ParameterSource.Prompt"/>); null for an answer
    /// that was refused, which ends the refresh. Without it such a connection cannot be refreshed.
    /// </summary>
    public Func<ConnectionParameter, CellValue?>? Ask { get; set; }

    internal WorkbookConnection? Find(int id) => Array.Find(All, c => c.Id == id);

    /// <summary>
    /// Adds a connection, as Excel's Connections.Add2 does. A name that is taken gets a number behind it, an empty one is
    /// Excel's word for a connection. A password in the string for a driver of ODBC is left out as long as
    /// <see cref="WorkbookConnection.SavePassword"/> is off; one in the string for a provider of OLE DB stays, as in Excel.
    /// </summary>
    /// <param name="name">Its name.</param>
    /// <param name="kind">What it connects to: OLE DB, ODBC, a text file, a page or a data feed. The others are made by what needs them.</param>
    /// <param name="connection">The string a provider or driver is given (Provider=…;Data Source=…), the path of a text file, or a page's address.</param>
    /// <param name="command">What is asked of the source; empty for a file or a page.</param>
    /// <param name="commandKind">What the command is.</param>
    /// <param name="description">What the connection is for.</param>
    /// <exception cref="ArgumentException">A connection of the kind is made by what needs it.</exception>
    public WorkbookConnection Add(string name, ConnectionKind kind, string connection, string command = "", CommandKind commandKind = CommandKind.Sql, string description = "")
    {
        ArgumentNullException.ThrowIfNull(name);
        ArgumentNullException.ThrowIfNull(connection);
        ArgumentNullException.ThrowIfNull(command);
        ArgumentNullException.ThrowIfNull(description);
        var type = kind switch
        {
            ConnectionKind.Odbc => 1,
            ConnectionKind.Web => 4,
            ConnectionKind.OleDb => 5,
            ConnectionKind.Text => 6,
            ConnectionKind.DataFeed => 101,
            _ => throw new ArgumentException($"A connection of the kind {kind} is made by what needs it.", nameof(kind)),
        };
        return Add(name, type, description, (element, main) =>
        {
            switch (kind)
            {
                case ConnectionKind.Text:
                    // The way Excel writes one of a text file: no file is asked for, numbers are read as the user writes them.
                    var (point, thousands) = (book.Culture.DecimalSeparator, book.Culture.GroupSeparator);
                    element.Add(new XElement(main + "textPr", new XAttribute("prompt", "0"), new XAttribute("sourceFile", XString.Encode(connection)),
                        point == '.' ? null : new XAttribute("decimal", XString.Encode(point.ToString())), thousands == ',' ? null : new XAttribute("thousands", XString.Encode(thousands.ToString())),
                        new XElement(main + "textFields", new XElement(main + "textField"))));
                    break;
                case ConnectionKind.Web:
                    // As QueryTables.Add makes one of an address: all tables of the page, with all of their formats (measured).
                    element.Add(new XElement(main + "webPr", new XAttribute("xl2000", "1"), new XAttribute("url", XString.Encode(connection)), new XAttribute("htmlTables", "1"), new XAttribute("htmlFormat", "all")));
                    WorkbookConnection.NameParameters(element);
                    break;
                case ConnectionKind.DataFeed:
                    element.Add(new XElement(main + "extLst", new XElement(main + "ext", new XAttribute(XNamespace.Xmlns + "x15", X15.NamespaceName), new XAttribute("uri", Extension),
                        new XElement(X15 + "connection", new XAttribute("id", ""), new XElement(X15 + "dataFeedPr", new XAttribute("connection", XString.Encode(connection)),
                            command.Length == 0 ? null : new XElement(X15 + "dbTables", new XElement(X15 + "dbTable", new XAttribute("name", XString.Encode(command)))))))));
                    break;
                default:
                    element.Add(new XElement(main + "dbPr", new XAttribute("connection", XString.Encode(kind == ConnectionKind.Odbc ? ConnectionWords.WithoutPassword(connection) : connection)),
                        command.Length == 0 ? null : new XAttribute("command", XString.Encode(command)), commandKind == CommandKind.Sql ? null : new XAttribute("commandType", (int)commandKind)));
                    if (commandKind == CommandKind.Cube)
                        element.Add(new XElement(main + "olapPr", new XAttribute("sendLocale", "1"), new XAttribute("rowDrillCount", "1000")));
                    break;
            }
        });
    }

    /// <summary>
    /// Adds the connection a file of Office describes (.odc). One that loads a query brings the query and those it uses along: a query the workbook has with the same formula is used, another of its
    /// name stays and the new one gets a number behind it. Nothing is fetched: refresh the connection, or what loads through it.
    /// </summary>
    /// <param name="file">What the file holds.</param>
    /// <param name="path">Where it lies: the connection remembers it (<see cref="WorkbookConnection.ConnectionFile"/>); null for nowhere.</param>
    /// <exception cref="InvalidDataException">The file describes no connection.</exception>
    public WorkbookConnection AddFile(byte[] file, string? path = null)
    {
        ArgumentNullException.ThrowIfNull(file);
        return OdcFile.Read(book, file, path);
    }

    /// <summary>Adds a connection with what its element says beside its name.</summary>
    internal WorkbookConnection Add(string name, int type, string description, Action<XElement, XNamespace> fill)
    {
        var id = All.Select(c => c.Id).DefaultIfEmpty(0).Max() + 1;
        name = Free(name);
        Change(root =>
        {
            var main = root.Name.Namespace;
            var element = new XElement(main + "connection", new XAttribute("id", id), new XAttribute("name", XString.Encode(name)),
                description.Length == 0 ? null : new XAttribute("description", XString.Encode(description)), new XAttribute("type", type), new XAttribute("refreshedVersion", "0"),
                new XAttribute("background", "1"));
            fill(element, main);
            root.Add(element);
        });
        return Find(id)!;
    }

    /// <summary>Makes the connection a query loads through, as Excel names and describes it.</summary>
    internal WorkbookConnection AddFor(Query query)
    {
        var made = Add(QueryName(query.Name), ConnectionKind.OleDb, ConnectionWords.OfQuery(query.Name), ConnectionWords.CommandOf(query.Name), CommandKind.Sql, QueryDescription(query.Name));
        made.KeepOpen = true;
        return made;
    }

    /// <summary>
    /// The connection for the copy of a table: that of the query's copy (measured), or else one that says what the table's says
    /// under a name of its own.
    /// </summary>
    internal WorkbookConnection Copy(WorkbookConnection connection, Query? query)
    {
        if (query != null)
        {
            var made = AddFor(query);
            made.InBackground = connection.InBackground;
            made.Refreshed(place: true, (string?)connection.Now.Attribute("saveData") is "1" or "true");
            return made;
        }
        var (id, name) = (All.Select(c => c.Id).DefaultIfEmpty(0).Max() + 1, Free(connection.Name));
        var said = new XElement(connection.Now);
        said.Attributes().Where(a => a.Name.LocalName == "uid").Remove();
        said.SetAttributeValue("id", id);
        said.SetAttributeValue("name", XString.Encode(name));
        Change(root => root.Add(said));
        return Find(id)!;
    }

    /// <summary>A name no other connection has: the one given, or with the smallest number behind it that makes it one of its own (measured: "ole" beside "Ole" and "Ole1" is "ole2").</summary>
    internal string Free(string name)
    {
        if (name.Length == 0)
            name = Word;
        if (this[name] == null)
            return name;
        for (var n = 1; ; n++)
        {
            var free = name + n.ToString(CultureInfo.InvariantCulture);
            if (this[free] == null)
                return free;
        }
    }

    bool German => book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);

    /// <summary>Excel's word for a connection without a name, in the workbook's language where it is known.</summary>
    string Word => German ? "Verbindung" : "Connection";

    /// <summary>The name Excel gives the connection through which a query loads.</summary>
    internal string QueryName(string query) => (German ? "Abfrage - " : "Query - ") + query;

    /// <summary>What Excel says the connection through which a query loads is for.</summary>
    internal string QueryDescription(string query) => German ? $"Verbindung mit der Abfrage '{query}' in der Arbeitsmappe." : $"Connection to the '{query}' query in the workbook.";

    /// <summary>Changes the part of the connections, which a workbook without gets now.</summary>
    internal void Change(Action<XElement> change)
    {
        var package = book.Package;
        if (Part is { } part)
        {
            var document = new XDocument(book.Parts.Read(part));
            change(document.Root!);
            book.Parts.Write(part, document);
        }
        else
        {
            var root = new XElement(XNamespace.Get("http://schemas.openxmlformats.org/spreadsheetml/2006/main") + "connections");
            change(root);
            part = PackageParts.Sibling(book.PartName, "connections.xml");
            if (package.Exists(part))
                part = SheetParts.Free(package, PackageParts.Sibling(book.PartName, "connections"), ".xml");
            SheetParts.Add(package, book.PartName, part, PackageParts.Bytes(new XDocument(root)), RelationshipType, ContentType);
        }
        book.Revision++;
    }

    /// <summary>Takes the part away once it lists no connection any more: Excel writes none for a workbook without.</summary>
    internal void Tidy()
    {
        if (Part is { } part && book.Parts.Read(part).Root is { } root && !root.Elements().Any(e => e.Name.LocalName == "connection")
            && book.Package.FirstRelationship(book.PartName, "connections") is { } relationship)
            PackageEdits.Remove(book.Package, book.PartName, relationship);
    }
}
