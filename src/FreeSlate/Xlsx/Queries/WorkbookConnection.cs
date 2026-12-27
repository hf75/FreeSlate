using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Queries;

/// <summary>What a connection connects to, as Excel's list of connections tells them apart.</summary>
public enum ConnectionKind
{
    /// <summary>Something else, as the data access of old.</summary>
    Other,
    /// <summary>A provider of OLE DB: a database, a cube, or a query of the workbook.</summary>
    OleDb,
    /// <summary>A driver of ODBC.</summary>
    Odbc,
    /// <summary>A text file.</summary>
    Text,
    /// <summary>A page of the web.</summary>
    Web,
    /// <summary>A service that gives rows as a feed (OData).</summary>
    DataFeed,
    /// <summary>The file of an XML map.</summary>
    XmlMap,
    /// <summary>A table or range of the workbook that is in its data model.</summary>
    Worksheet,
    /// <summary>The workbook's own data model.</summary>
    Model,
    /// <summary>Nothing any more: it was deleted, and what was filled through it keeps its rows.</summary>
    None,
}

/// <summary>What a connection's command is.</summary>
public enum CommandKind
{
    /// <summary>The name of a cube.</summary>
    Cube = 1,
    /// <summary>A statement in the source's language, mostly SQL.</summary>
    Sql,
    /// <summary>The name of a table.</summary>
    Table,
    /// <summary>Whatever the provider takes it for.</summary>
    Default,
    /// <summary>A list of a service that has lists.</summary>
    List,
    /// <summary>The names of several tables.</summary>
    Tables,
    /// <summary>A range of the workbook.</summary>
    Range,
    /// <summary>A query in DAX.</summary>
    Dax,
}

/// <summary>How a connection proves who asks.</summary>
public enum ConnectionCredentials
{
    /// <summary>As the user who is signed in to Windows.</summary>
    Integrated,
    /// <summary>With what the connection string says.</summary>
    None,
    /// <summary>With what a service keeps for the workbook (<see cref="WorkbookConnection.SignOnId"/>).</summary>
    Stored,
    /// <summary>The user is asked.</summary>
    Prompt,
}

/// <summary>A connection of a workbook to a source of data outside of it.</summary>
public sealed partial class WorkbookConnection
{
    readonly WorkbookConnections connections;

    internal WorkbookConnection(WorkbookConnections connections, int id) => (this.connections, Id) = (connections, id);

    /// <summary>The number by which tables and pivot tables name the connection.</summary>
    internal int Id { get; }

    /// <summary>What the part says of the connection, as it was read last; null once it is gone.</summary>
    internal XElement? Element;

    internal XElement Now
    {
        get
        {
            _ = connections.All;
            return Element ?? throw new InvalidOperationException("The workbook has the connection no more.");
        }
    }

    internal Workbook Workbook => connections.Workbook;

    /// <summary>Whether the workbook has the connection still.</summary>
    public bool Exists
    {
        get
        {
            _ = connections.All;
            return Element != null;
        }
    }

    /// <summary>The name as it was read last.</summary>
    internal string Known => Said(Element, "name") ?? "";

    static string? Said(XElement? element, string attribute) => (string?)element?.Attribute(attribute) is { } text ? XString.Decode(text) : null;

    static bool Flag(XElement? element, string attribute, bool missing = false) => (string?)element?.Attribute(attribute) switch { null => missing, "1" or "true" => true, _ => false };

    static int Number(XElement? element, string attribute, int missing) =>
        int.TryParse((string?)element?.Attribute(attribute), NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : missing;

    internal XElement? Child(string name) => Now.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    /// <summary>What newer versions of Excel say of the connection (in an extension); null for nothing.</summary>
    XElement? Newer => Extension(Now);

    static XElement? Extension(XElement element) => element.Elements().FirstOrDefault(e => e.Name.LocalName == "extLst")?.Elements().SelectMany(e => e.Elements()).FirstOrDefault(e => e.Name == WorkbookConnections.X15 + "connection");

    /// <summary>What Excel's list calls it. A name another connection has is refused.</summary>
    /// <exception cref="InvalidOperationException">Another connection has the name, or it is empty.</exception>
    public string Name
    {
        get => Said(Now, "name") ?? "";
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (value == Name)
                return;
            if (value.Length == 0 || connections[value] is { } other && other != this)
                throw new InvalidOperationException(value.Length == 0 ? "A connection has a name." : $"There is a connection {value}.");
            var old = Known;
            Set("name", value);
            Renamed(old, value);
        }
    }

    /// <summary>What the connection is for; empty where nobody said.</summary>
    public string Description
    {
        get => Said(Now, "description") ?? "";
        set => Set("description", string.IsNullOrEmpty(value) ? null : value);
    }

    /// <summary>What the connection to the workbook's own data model says of its source, in files of every version.</summary>
    internal const string ModelSource = "Data Model Connection";

    /// <summary>What it leads to.</summary>
    public ConnectionKind Kind
    {
        get
        {
            var element = Now;
            if (Flag(element, "deleted"))
                return ConnectionKind.None;
            return Number(element, "type", 0) switch
            {
                1 => ConnectionKind.Odbc,
                4 => Flag(Child("webPr"), "xml") ? ConnectionKind.XmlMap : ConnectionKind.Web,
                5 => Flag(Newer, "model") || FullConnectionString == ModelSource ? ConnectionKind.Model : ConnectionKind.OleDb,
                6 or 103 => ConnectionKind.Text,
                100 => ConnectionKind.OleDb,
                101 => ConnectionKind.DataFeed,
                102 => ConnectionKind.Worksheet,
                _ => ConnectionKind.Other,
            };
        }
    }

    /// <summary>The element that says how the source is reached, and which of its attributes.</summary>
    static (XElement? Element, string Attribute) Source(XElement connection)
    {
        foreach (var child in connection.Elements())
        {
            switch (child.Name.LocalName)
            {
                case "dbPr":
                    return (child, "connection");
                case "webPr":
                    return (child, "url");
                case "textPr":
                    return (child, "sourceFile");
            }
        }
        foreach (var child in Extension(connection)?.Elements() ?? [])
        {
            switch (child.Name.LocalName)
            {
                case "textPr":
                    return (child, "sourceFile");
                case "rangePr":
                    return (child, "sourceName");
                case "oledbPr" or "dataFeedPr":
                    return (child, "connection");
            }
        }
        return (null, "");
    }

    /// <summary>
    /// How the source is reached: the string a provider or driver is given (Provider=…;Data Source=…), the path of a text
    /// file, the address of a page, the name of a range in the data model. A password in it is not shown (see
    /// <see cref="HasPassword"/>).
    /// </summary>
    public string ConnectionString
    {
        get => Kind is ConnectionKind.OleDb or ConnectionKind.Odbc or ConnectionKind.DataFeed or ConnectionKind.Other ? ConnectionWords.WithoutPassword(FullConnectionString) : FullConnectionString;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            if (Modeled is { Count: > 0 } tables)
            {
                foreach (var table in tables)
                    table.Reached = value;
                return;
            }
            Change(element =>
            {
                var (source, attribute) = Source(element);
                if (source == null)
                    throw new InvalidOperationException($"The connection {Name} is to nothing a string describes.");
                source.SetAttributeValue(attribute, XString.Encode(value));
                NameParameters(element);
            });
        }
    }

    /// <summary>The string with the password, for what connects.</summary>
    internal string FullConnectionString => Source(Now) is (var element, var attribute) && element != null ? Said(element, attribute) ?? "" : Modeled is [{ Reached: { } reached }, ..] ? reached : "";

    /// <summary>Whether the file keeps a password in the connection string: anyone who can open the file can read it.</summary>
    public bool HasPassword => Kind is ConnectionKind.OleDb or ConnectionKind.Odbc or ConnectionKind.DataFeed or ConnectionKind.Other && ConnectionWords.HasPassword(FullConnectionString);

    /// <summary>
    /// What is asked of the source, in its own language; empty for a file or a page. A connection that fills tables of the data model has their names
    /// in quotation marks ("Goods","Orders"), or a statement; what is set there comes with the next refresh.
    /// </summary>
    public string Command
    {
        get => Said(Child("dbPr"), "command") ?? Said(Child2("dbCommand"), "text") ?? (Modeled is { Count: > 0 } tables ? CommandOf(tables)
            : string.Join(',', Newer?.Descendants().Where(e => e.Name.LocalName == "dbTable").Select(e => Said(e, "name")) ?? []));
        set
        {
            if (Modeled is { Count: > 0 } tables)
                Ask(tables, value);
            else
                ChangeCommand(command => command.SetAttributeValue("command", string.IsNullOrEmpty(value) ? null : XString.Encode(value)));
        }
    }

    XElement? Child2(string name) => Newer?.Descendants().FirstOrDefault(e => e.Name.LocalName == name);

    /// <summary>What <see cref="Command"/> is: a statement, the name of a table, a cube.</summary>
    public CommandKind CommandKind
    {
        get => Modeled is { Count: > 0 } tables ? tables[0].InSource == null ? CommandKind.Sql : CommandKind.Tables : Number(Child("dbPr"), "commandType", 2) is >= 1 and <= 8 and var kind ? (CommandKind)kind : CommandKind.Default;
        set => ChangeCommand(command => command.SetAttributeValue("commandType", value == CommandKind.Sql ? null : (int)value));
    }

    void ChangeCommand(Action<XElement> change) => Change(element =>
        change(element.Elements().FirstOrDefault(e => e.Name.LocalName == "dbPr") ?? throw new InvalidOperationException($"The connection {Name} takes no command.")));

    /// <summary>
    /// Whether the connection is refreshed as the workbook is opened. Excel does so; opening a workbook here fetches nothing, a
    /// program says when: <c>workbook.Refresh(new RefreshOptions { Which = c =&gt; c.RefreshOnOpen })</c>.
    /// </summary>
    public bool RefreshOnOpen
    {
        get => Flag(Now, "refreshOnLoad");
        set => Set("refreshOnLoad", value ? "1" : null);
    }

    /// <summary>
    /// After how many minutes the connection is refreshed again as long as the workbook is open; 0 for never. The engine has no
    /// timer: a program that shows the workbook runs one and refreshes the connection.
    /// </summary>
    public int RefreshEvery
    {
        get => Number(Now, "interval", 0);
        set
        {
            // Excel's own bounds.
            ArgumentOutOfRangeException.ThrowIfNegative(value);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(value, 32767);
            Set("interval", value == 0 ? null : value.ToString(CultureInfo.InvariantCulture));
        }
    }

    /// <summary>Whether the user can go on working while the connection is refreshed.</summary>
    public bool InBackground
    {
        get => Flag(Now, "background");
        set => Set("background", value ? "1" : null);
    }

    /// <summary>Whether the connection stays open after a refresh, for the next one.</summary>
    public bool KeepOpen
    {
        get => Flag(Now, "keepAlive");
        set => Set("keepAlive", value ? "1" : null);
    }

    /// <summary>
    /// Whether the password goes into the file, where anyone can read it. Where it does not, an ODBC connection loses the one
    /// a new string has at once, as there is no place to remember it: say this before the string is set.
    /// </summary>
    public bool SavePassword
    {
        get => Flag(Now, "savePassword");
        set => Set("savePassword", value ? "1" : null);
    }

    /// <summary>Whether "Refresh All" refreshes the connection.</summary>
    public bool RefreshWithAll
    {
        get => !Flag(Newer, "excludeFromRefreshAll");
        set => Change(element => Extended(element).SetAttributeValue("excludeFromRefreshAll", value ? null : "1"));
    }

    /// <summary>How the connection proves who asks.</summary>
    public ConnectionCredentials Credentials
    {
        get => (string?)Now.Attribute("credentials") switch { "none" => ConnectionCredentials.None, "stored" => ConnectionCredentials.Stored, "prompt" => ConnectionCredentials.Prompt, _ => ConnectionCredentials.Integrated };
        set => Set("credentials", value switch { ConnectionCredentials.None => "none", ConnectionCredentials.Stored => "stored", ConnectionCredentials.Prompt => "prompt", _ => null });
    }

    /// <summary>By what a service knows the credentials it keeps for the workbook; null where none does.</summary>
    public string? SignOnId
    {
        get => Said(Now, "singleSignOnId");
        set => Set("singleSignOnId", value);
    }

    /// <summary>The file the connection was made from (.odc); null where it was made from none.</summary>
    public string? ConnectionFile
    {
        get => Said(Now, "odcFile");
        set => Set("odcFile", value);
    }

    /// <summary>Whether the file is read each time, and not what the workbook keeps of it.</summary>
    public bool AlwaysUseConnectionFile
    {
        get => Flag(Now, "onlyUseConnectionFile");
        set => Set("onlyUseConnectionFile", value ? "1" : null);
    }

    /// <summary>The database file the source is, where it is one; null else.</summary>
    public string? SourceFile
    {
        get => Said(Now, "sourceFile");
        set => Set("sourceFile", value);
    }

    /// <summary>The query of the workbook the connection loads; null for a connection to something else.</summary>
    public Query? Query => QueryName is { } name ? Workbook.Queries[name] : null;

    /// <summary>The name of the query the connection loads, whether the workbook has it or not.</summary>
    internal string? QueryName => Element is { } element && Number(element, "type", 0) == 5 && Said(Source(element).Element, Source(element).Attribute) is { } text ? ConnectionWords.QueryOf(text) : null;

    /// <summary>How the connection's text file is taken apart; null for a connection to something else.</summary>
    public TextSettings? Text => (Child("textPr") ?? Newer?.Elements().FirstOrDefault(e => e.Name.LocalName == "textPr")) is { } text ? new TextSettings(this, text) : null;

    /// <summary>What of the connection's page is taken; null for a connection to something else.</summary>
    public WebSettings? Web => Child("webPr") is { } web && !Flag(web, "xml") ? new WebSettings(this, web) : null;

    /// <summary>The values the command asks for (a question mark in it, or ["name"] in an address), in their order.</summary>
    public IReadOnlyList<ConnectionParameter> Parameters => [.. ParameterElements.Select((_, i) => new ConnectionParameter(this, i))];

    internal IEnumerable<XElement> ParameterElements => Child("parameters")?.Elements().Where(e => e.Name.LocalName == "parameter") ?? [];

    /// <summary>Adds a parameter behind the others, asked for by a text until it is told where its value comes from.</summary>
    public ConnectionParameter AddParameter(string name, string? prompt = null)
    {
        ArgumentNullException.ThrowIfNull(name);
        Change(element =>
        {
            var main = element.Name.Namespace;
            var list = element.Element(main + "parameters");
            if (list == null)
            {
                list = new XElement(main + "parameters");
                if (element.Element(main + "extLst") is { } extensions)
                    extensions.AddBeforeSelf(list);
                else
                    element.Add(list);
            }
            list.Add(new XElement(main + "parameter", new XAttribute("name", XString.Encode(name)), prompt == null ? null : new XAttribute("prompt", XString.Encode(prompt))));
            list.SetAttributeValue("count", list.Elements().Count());
        });
        return Parameters[^1];
    }

    /// <summary>
    /// Has a page's connection have the parameters its address and what is sent to it name, as Excel does (measured: an address
    /// with ["first","Give the first"] and ["second"] has these two, asked for by that text and by none). One that was there
    /// stays as it is.
    /// </summary>
    internal static void NameParameters(XElement connection)
    {
        var main = connection.Name.Namespace;
        if (connection.Element(main + "webPr") is not { } web)
            return;
        var known = connection.Element(main + "parameters")?.Elements().ToList() ?? [];
        var named = new[] { Said(web, "url"), Said(web, "post") }.SelectMany(t => WebImport.Parameters(t ?? "")).DistinctBy(p => p.Name, StringComparer.OrdinalIgnoreCase)
            .Select(p => known.Find(e => string.Equals(Said(e, "name"), p.Name, StringComparison.OrdinalIgnoreCase))
                ?? new XElement(main + "parameter", new XAttribute("name", XString.Encode(p.Name)), p.Prompt == null ? null : new XAttribute("prompt", XString.Encode(p.Prompt)))).ToList();
        connection.Element(main + "parameters")?.Remove();
        if (named.Count == 0)
            return;
        var list = new XElement(main + "parameters", new XAttribute("count", named.Count), named);
        if (connection.Element(main + "extLst") is { } extensions)
            extensions.AddBeforeSelf(list);
        else
            connection.Add(list);
    }

    /// <summary>Takes all parameters away.</summary>
    public void ClearParameters() => Change(element => element.Elements().Where(e => e.Name.LocalName == "parameters").Remove());

    /// <summary>Whether a table or a pivot table of the workbook takes its rows from the connection, or an XML map its document.</summary>
    internal bool Used => Workbook.QueryTableParts.All.Any(q => q.ConnectionId == Id) || Workbook.PivotCaches.Any(c => c.ConnectionId == Id) || Workbook.XmlMaps.Any(m => m.Connection?.Id == Id);

    /// <summary>
    /// Takes the connection out of the workbook. What was filled through it keeps its rows but cannot be refreshed any more;
    /// the file keeps an empty connection for it, as Excel's does. Tables of the data model leave it with their connection.
    /// </summary>
    public void Delete()
    {
        if (LeaveModel())
            return;
        if (Kind == ConnectionKind.XmlMap && Used)
        {
            // That of an XML map still says where the document was (measured).
            Change(element => element.SetAttributeValue("deleted", "1"));
            return;
        }
        if (Used)
        {
            // Measured: the element stays with its name and kind, marked, and says of the source nothing any more.
            Change(element =>
            {
                element.SetAttributeValue("deleted", "1");
                foreach (var child in element.Elements().Where(e => e.Name.LocalName is not ("dbPr" or "extLst")).ToList())
                    child.Remove();
                element.Elements().Where(e => e.Name.LocalName == "dbPr").Remove();
                element.AddFirst(new XElement(element.Name.Namespace + "dbPr", new XAttribute("connection", ""), new XAttribute("command", "")));
            });
            return;
        }
        Remove();
    }

    /// <summary>Takes the connection out, whatever is filled through it.</summary>
    internal void Remove()
    {
        var id = Id.ToString(CultureInfo.InvariantCulture);
        connections.Change(root => root.Elements().First(e => e.Name.LocalName == "connection" && (string?)e.Attribute("id") == id).Remove());
        connections.Tidy();
    }

    /// <summary>
    /// The connection loads into no table any more, but stays in the workbook: Excel forgets by what version it was refreshed
    /// and, of a query's, what was asked of it (measured with ListObject.Unlink, with a table and with its sheet taken out).
    /// Not so the connection it made for a query itself ("Query - Sales"), which stays as it is.
    /// </summary>
    internal void Unused()
    {
        if (!Exists || Used || QueryName is { } query && Name.EndsWith(" - " + query, StringComparison.Ordinal))
            return;
        Change(element =>
        {
            element.SetAttributeValue("refreshedVersion", "0");
            element.SetAttributeValue("background", "1");
            element.SetAttributeValue("saveData", null);
            if (QueryName == null || element.Elements().FirstOrDefault(e => e.Name.LocalName == "dbPr") is not { } source)
                return;
            source.SetAttributeValue("command", null);
            source.SetAttributeValue("commandType", "0");
        });
    }

    /// <summary>
    /// The query the connection loads has another name: the string and the command say it, and the connection's own name and
    /// description where they are those Excel gave them, as Excel's list of queries does it.
    /// </summary>
    internal void Follow(string old, string name)
    {
        var free = Name.EndsWith(" - " + old, StringComparison.Ordinal) ? connections.Free(Name[..^old.Length] + name) : null;
        Change(element =>
        {
            if (free != null)
                element.SetAttributeValue("name", XString.Encode(free));
            if (Said(element, "description") is { } said && said.Contains($"'{old}'", StringComparison.Ordinal))
                element.SetAttributeValue("description", XString.Encode(said.Replace($"'{old}'", $"'{name}'", StringComparison.Ordinal)));
            var (source, attribute) = Source(element);
            source!.SetAttributeValue(attribute, XString.Encode(ConnectionWords.With(Said(source, attribute) ?? "", "Location", name)));
            if (Said(source, "command") is { } command)
                source.SetAttributeValue("command", XString.Encode(command.Replace(ConnectionWords.CommandOf(old), ConnectionWords.CommandOf(name), StringComparison.Ordinal)));
        });
    }

    internal void Set(string attribute, string? value) => Change(element => element.SetAttributeValue(attribute, value == null ? null : XString.Encode(value)));

    /// <summary>The newer Excel's element of the connection, made where there is none.</summary>
    static XElement Extended(XElement element)
    {
        if (Extension(element) is { } there)
            return there;
        var main = element.Name.Namespace;
        var list = element.Element(main + "extLst");
        if (list == null)
            element.Add(list = new XElement(main + "extLst"));
        var made = new XElement(WorkbookConnections.X15 + "connection", new XAttribute("id", ""));
        list.Add(new XElement(main + "ext", new XAttribute(XNamespace.Xmlns + "x15", WorkbookConnections.X15.NamespaceName), new XAttribute("uri", WorkbookConnections.Extension), made));
        return made;
    }

    /// <summary>Changes what the part says of the connection.</summary>
    internal void Change(Action<XElement> change)
    {
        _ = Now;
        var id = Id.ToString(CultureInfo.InvariantCulture);
        connections.Change(root => change(root.Elements().First(e => e.Name.LocalName == "connection" && (string?)e.Attribute("id") == id)));
    }

    /// <summary>
    /// The connection as a file of its own (.odc), from which other workbooks take it (<see cref="WorkbookConnections.AddFile"/>), as Excel's "Export Connection File" writes one. One that loads a
    /// query of the workbook holds the query and those it uses. A password of an ODBC connection goes along only where <see cref="SavePassword"/> says so.
    /// </summary>
    /// <param name="description">What the file says the connection is for; it has a place of its own beside <see cref="Description"/>.</param>
    /// <param name="keywords">Words to find the file by.</param>
    /// <exception cref="InvalidOperationException">The connection leads to no database: files of connections describe those alone.</exception>
    public byte[] ToConnectionFile(string description = "", string keywords = "")
    {
        ArgumentNullException.ThrowIfNull(description);
        ArgumentNullException.ThrowIfNull(keywords);
        return OdcFile.Write(this, description, keywords);
    }

    public override string ToString() => Known;
}
