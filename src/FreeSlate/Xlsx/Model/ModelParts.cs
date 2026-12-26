using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Model;

/// <summary>
/// What a workbook says of its data model beside the part the model is in: which tables it has and which connection of the workbook fills each
/// (x15:dataModel in the workbook part), the connection pivot tables and cube functions reach the model by, one connection for each table, and
/// hidden names for the tables and ranges of the workbook that are in the model ([MS-XLSX] 2.6.119 to 2.6.132).
/// </summary>
/// <remarks>
/// What Power Pivot keeps in customXml (widths of columns, its diagrams, the table it showed last) is the state of its window: it stays as it is,
/// and may be missing.
/// </remarks>
static class ModelParts
{
    const string Kind = "powerPivotData", ContentType = "application/vnd.openxmlformats-officedocument.model+data";
    const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    const string ConnectionsType = "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml";

    /// <summary>The numbers of the extensions of the workbook part and of a connection.</summary>
    const string ListExtension = "{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}", ConnectionExtension = "{DE250136-89BD-433C-8126-D09CA5730AF9}";

    static readonly XNamespace X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main", X16 = "http://schemas.microsoft.com/office/spreadsheetml/2014/11/main";

    /// <summary>What connection strings call the model, and the connection that stands for it in every workbook with one.</summary>
    public const string ModelConnection = "ThisWorkbookDataModel";

    /// <summary>
    /// Kinds of connections only the model has: a source of data by OLE DB, a feed, a range or table of the workbook, a text ([MS-XLSX] 2.6.119), and
    /// one for a table whose rows come from nowhere: Excel refuses a workbook where a table of the model has no connection, and gives such a table
    /// one of this kind, called "Connection" in the user's language.
    /// </summary>
    const int Database = 100, Worksheet = 102, Nothing = 104, LastKind = Nothing;

    /// <summary>The name of the part a workbook's model is in; null for a workbook without one.</summary>
    public static string? PartOf(OpcPackage package, string workbook) =>
        package.FirstRelationship(workbook, Kind) is { External: false } relationship && package.Exists(relationship.Target) ? relationship.Target : null;

    /// <summary>Reads the model of a workbook, and which connections fill its tables; null for a workbook without one.</summary>
    /// <param name="workbook">The name of the workbook part, and what it says now.</param>
    /// <exception cref="InvalidDataException">The model is damaged.</exception>
    public static DataModel? Read(OpcPackage package, string workbook, XElement root, DefinedNames names)
    {
        if (PartOf(package, workbook) is not { } part)
            return null;
        var model = ModelFile.Read(package.ReadBytes(part));
        var main = root.Name.Namespace;
        var filled = List(root)?.Element(X15 + "modelTables")?.Elements(X15 + "modelTable")
            .GroupBy(t => (string?)t.Attribute("id") ?? "").ToDictionary(t => t.Key, t => (string?)t.First().Attribute("connection") ?? "") ?? [];
        var connections = Connections(package, workbook)?.Root!.Elements(main + "connection").ToList() ?? [];
        foreach (var table in model.Tables)
        {
            if (!filled.TryGetValue(table.Id ?? "", out var name) || name.Length == 0)
                continue;
            table.Connection = name;
            var connection = connections.Find(c => (string?)c.Attribute("name") == name);
            if (connection == null)
                continue;
            if (KindOf(connection) == Nothing)
                continue;
            if (KindOf(connection) != Worksheet)
            {
                // The model tells how the source is reached; else its name does: Excel calls the connections of its queries "Query - Sales", in the user's language: "Abfrage - Sales".
                table.SourceKind = table.Reached is { } reached ? Queries.ConnectionWords.QueryOf(reached) != null ? ModelSourceKind.Query : ModelSourceKind.External : table.Source is { Length: > 0 } source && name.TrimEnd("0123456789".ToCharArray()) is var plain && (name.EndsWith(" - " + source, StringComparison.OrdinalIgnoreCase) || plain.EndsWith(" - " + source, StringComparison.OrdinalIgnoreCase)) && Extension(connection)?.HasElements != true
                    ? ModelSourceKind.Query : ModelSourceKind.External;
                if (table.SourceKind == ModelSourceKind.Query)
                    (table.Command, table.Reached) = (null, null);
                continue;
            }
            // A range or a table of the workbook has a hidden name that means it: "Data!$A$1:$C$4", "Sales[]".
            table.SourceKind = ModelSourceKind.Worksheet;
            var range = (string?)Extension(connection)?.Element(X15 + "rangePr")?.Attribute("sourceName");
            table.Source = range != null && names[range] is { } place ? place.Text.EndsWith("[]", StringComparison.Ordinal) ? place.Text[..^2] : place.Text : range;
        }
        Grouped(List(root), model);
        return model;
    }

    /// <summary>
    /// Puts a model into a workbook, or takes it out: the part, the list of its tables, the connections, the names. Tables that have no connection
    /// yet get one named as Excel names them ("WorksheetConnection_Sales", "Query - Sales").
    /// </summary>
    /// <param name="root">What the workbook part says, to be changed; the caller writes it.</param>
    /// <returns>Whether the workbook part says something else than before.</returns>
    /// <exception cref="InvalidOperationException">Excel would not take the model.</exception>
    public static bool Write(OpcPackage package, string workbook, XElement root, DefinedNames names, DataModel? model)
    {
        var changed = Settle(package, workbook, root, names, model);
        if (model == null)
        {
            if (package.FirstRelationship(workbook, Kind) is { External: false } relationship)
                SheetParts.Remove(package, workbook, relationship);
            return changed;
        }
        var bytes = ModelFile.Write(model);
        if (PartOf(package, workbook) is not { } part)
            SheetParts.Add(package, workbook, "/xl/model/item.data", bytes, Relationships + Kind, ContentType);
        else if (!package.ReadBytes(part).AsSpan().SequenceEqual(bytes))
            package.Replace(part, bytes);
        return changed;
    }

    /// <summary>Puts the model itself among the parts to be saved, or takes it out, as <see cref="Write"/> puts it into the package.</summary>
    /// <param name="parts">The parts that differ from the file's.</param>
    /// <exception cref="InvalidOperationException">Excel would not take the model.</exception>
    public static void Save(OpcPackage package, Dictionary<string, byte[]?> parts, string workbook, DataModel? model)
    {
        var part = PartOf(package, workbook);
        if (model == null)
        {
            if (part != null)
                PackageParts.Remove(package, parts, workbook, package.FirstRelationship(workbook, Kind)!);
            return;
        }
        if (part == null)
            PackageParts.Add(package, parts, workbook, part = "/xl/model/item.data", Kind, ContentType);
        parts[part] = ModelFile.Write(model);
    }

    /// <summary>
    /// Brings what the workbook says of the model in step with it, but for the model's own part: the list of its tables, the connections, the names.
    /// </summary>
    /// <returns>Whether the workbook part says something else than before.</returns>
    public static bool Settle(OpcPackage package, string workbook, XElement root, DefinedNames names, DataModel? model)
    {
        var main = root.Name.Namespace;
        var before = List(root)?.Element(X15 + "modelTables")?.Elements(X15 + "modelTable").ToList() ?? [];
        var document = Connections(package, workbook) ?? new XDocument(new XElement(main + "connections"));
        var connections = document.Root!;
        string was = connections.ToString(SaveOptions.DisableFormatting), said = Listed();
        // The model knows the connections of its queries by name.
        foreach (var table in model?.Tables ?? [])
            Name(table, connections);
        if (model != null)
            Storage.ModelIds.Give(model);

        foreach (var gone in before)
        {
            // The connections of tables that are gone, or of all where there is no model any longer.
            var name = (string?)gone.Attribute("connection");
            if (name == null || model?.Tables.Any(t => t.Connection == name || t.Id == (string?)gone.Attribute("id")) == true
                || Find(connections, name) is not { } connection || KindOf(connection) is < Database or > LastKind)
                continue;
            if ((string?)Extension(connection)?.Element(X15 + "rangePr")?.Attribute("sourceName") is { } range)
                names.Remove(range);
            connection.Remove();
        }
        if (model == null)
        {
            connections.Elements(main + "connection").Where(IsModel).Remove();
            List(root)?.Parent!.Remove();
            if (root.Element(main + "extLst") is { HasElements: false } empty)
                empty.Remove();
        }
        else
        {
            if (!connections.Elements(main + "connection").Any(IsModel))
                connections.Add(Connection(main, connections, ModelConnection, 5, X15 + "connection", "", [new XAttribute("keepAlive", 1)],
                    // In the language of the program that makes it (measured in German; other languages are not known here).
                    [new XAttribute("description", model.Book?.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) == true ? "Datenmodell" : "Data Model"), new XAttribute("background", 1)],
                    [new XElement(main + "dbPr", new XAttribute("connection", "Data Model Connection"), new XAttribute("command", "Model"), new XAttribute("commandType", 1)),
                        new XElement(main + "olapPr", new XAttribute("sendLocale", 1), new XAttribute("rowDrillCount", 1000))]));
            foreach (var table in model.Tables)
                Connect(table, main, connections, names);
            Put(root, model);
        }

        var changed = Listed() != said;
        if (connections.ToString(SaveOptions.DisableFormatting) == was)
            return changed;
        var place = package.FirstRelationship(workbook, "connections") is { External: false } known ? known : null;
        if (!connections.HasElements)
        {
            if (place != null)
                SheetParts.Remove(package, workbook, place);
        }
        else if (place != null && package.Exists(place.Target))
            package.Replace(place.Target, PackageParts.Bytes(document));
        else
            SheetParts.Add(package, workbook, "/xl/connections.xml", PackageParts.Bytes(document), Relationships + "connections", ConnectionsType);
        return changed;

        string Listed() => List(root)?.ToString(SaveOptions.DisableFormatting) ?? "";
    }

    /// <summary>Gives a table that has no connection the name of one there is not yet.</summary>
    static void Name(ModelTable table, XElement connections)
    {
        if (table.Connection is { Length: > 0 })
            return;
        if (table.SourceKind != ModelSourceKind.None)
            table.Source ??= table.Name;
        var plainest = table.SourceKind switch
        {
            ModelSourceKind.None => "Connection",
            ModelSourceKind.Worksheet => "WorksheetConnection_" + table.Source,
            _ => QueryConnection(table.Source!),
        };
        var name = plainest;
        for (var number = 1; Find(connections, name) != null || table.Model.Tables.Any(t => DataModel.Same(t.Connection ?? "", name)); number++)
            name = plainest + number.ToString(CultureInfo.InvariantCulture);
        table.Connection = name;
    }

    /// <summary>Sees to it that a table has the connection that fills it.</summary>
    static void Connect(ModelTable table, XNamespace main, XElement connections, DefinedNames names)
    {
        if (table.Connection is not { Length: > 0 } name)
            return;
        // What the connection fills: the table, or the source of data in the model that asks the query.
        var filled = table.SourceKind is ModelSourceKind.None or ModelSourceKind.Worksheet ? table.Id : table.DataSourceId;
        if (Find(connections, name) is { } known)
        {
            if (filled != null && KindOf(known) is >= Database and <= LastKind && Extension(known) is { } own && (string?)own.Attribute("id") != filled)
                own.SetAttributeValue("id", filled);
            return;
        }
        filled ??= "";
        if (table.SourceKind == ModelSourceKind.None)
        {
            var empty = Connection(main, connections, name, Nothing, X15 + "connection", filled, [], [new XAttribute("background", 1)], []);
            empty.SetAttributeValue("refreshedVersion", 0);
            empty.SetAttributeValue("minRefreshableVersion", null);
            connections.Add(empty);
            return;
        }
        if (table.SourceKind != ModelSourceKind.Worksheet)
        {
            connections.Add(Connection(main, connections, name, Database, X15 + "connection", filled, [], [], []));
            return;
        }
        var source = table.Source ?? table.Name;
        // "WorksheetConnection_Data!$A$1:$C$4" becomes the name "_xlcn.WorksheetConnection_DataA1C4": what a name cannot have is left out. A table's name
        // has nothing a name cannot have: "WorksheetConnection_T.1\x" is "_xlcn.WorksheetConnection_T.1\x".
        var plain = string.Concat(name.Where(c => char.IsLetterOrDigit(c) || c is '_' or '.' or '\\'));
        var range = "_xlcn." + plain;
        for (var number = 1; names[range] != null; number++)
            range = $"_xlcn.{plain}{number}";
        names.Put(range, source.Contains('!') ? source : source + "[]", null).Hidden = true;
        connections.Add(Connection(main, connections, name, Worksheet, X15 + "connection", filled, [], [], [], new XElement(X15 + "rangePr", new XAttribute("sourceName", range))));
    }

    /// <summary>Whether a name is one of the hidden ones by which connections of the model find their table or range.</summary>
    public static bool IsPlace(DefinedName name) => name.Hidden && name.Name.StartsWith("_xlcn.", StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// What a file says for a hidden name. Excel does not open a workbook in which it is an error, as #REF! is once the table or range is deleted
    /// (measured). It writes the name of a deleted table then ("Sales"), and says at a refresh that it is not there; here a deleted range has a name
    /// that is nowhere too ("DataA1B3" for Data!$A$1:$B$3). Where another table has the name by now, it stands for that one.
    /// </summary>
    public static string Written(Workbook book, DefinedName name)
    {
        const string prefix = "_xlcn.WorksheetConnection_";
        if (!name.Text.Contains("#REF!", StringComparison.Ordinal))
            return name.Text;
        var gone = name.Name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) ? name.Name[prefix.Length..] : name.Name;
        return book.Tables[gone] == null ? gone : gone + "[]";
    }

    /// <summary>
    /// Lets the hidden names of a table that is about to be a range stand for that range, with the row of the headers and without that of the
    /// totals. Excel writes a link of the workbook to itself there ("[1]Data!$A$1:$B$3"), and finds the rows no more; here a refresh goes on.
    /// </summary>
    public static void Follow(DefinedNames names, Table table)
    {
        var range = table.Range with { LastRow = table.Range.LastRow - table.TotalsRows };
        foreach (var name in names.Where(n => IsPlace(n) && string.Equals(n.Text, table.Name + "[]", StringComparison.OrdinalIgnoreCase)).ToList())
            names.Put(name.Name, DataModel.PlaceOf(table.Sheet, range), name.Sheet).Hidden = true;
    }

    /// <summary>
    /// The table ("Sales[]") or the range ("Data!$A$1:$C$4") of the workbook that fills a table of the model, as its hidden name says now: names
    /// follow what happens to sheets and tables. Null where the table has no such name.
    /// </summary>
    public static string? Place(OpcPackage package, string workbook, DefinedNames names, ModelTable table) =>
        table.Connection is { } name && Connections(package, workbook)?.Root is { } connections && Find(connections, name) is { } connection
            && (string?)Extension(connection)?.Element(X15 + "rangePr")?.Attribute("sourceName") is { } range ? names[range]?.Text : null;

    /// <summary>What the connection of a query is called.</summary>
    public static string QueryConnection(string query) => "Query - " + query;

    /// <summary>How the engine behind the model reaches a query of the workbook.</summary>
    public static string ConnectionString(string query)
    {
        var plain = query.All(c => char.IsAsciiLetterOrDigit(c) || c == '_');
        return $"Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={(plain ? query : $"\"{query.Replace("\"", "\"\"", StringComparison.Ordinal)}\"")};Extended Properties=\"\"";
    }

    /// <summary>A connection as Excel writes one that belongs to the model.</summary>
    static XElement Connection(XNamespace main, XElement connections, string name, int kind, XName extension, string id, XAttribute[] first, XAttribute[] last, XElement[] content, XElement? source = null)
    {
        var numbers = connections.Elements(main + "connection").Select(c => int.TryParse((string?)c.Attribute("id"), NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : 0);
        var own = new XElement(extension, new XAttribute("id", id), id.Length == 0 && kind == 5 ? new XAttribute("model", 1) : null, source);
        return new XElement(main + "connection", new XAttribute("id", numbers.DefaultIfEmpty(0).Max() + 1), first, new XAttribute("name", name), new XAttribute("type", kind),
            new XAttribute("refreshedVersion", 8), new XAttribute("minRefreshableVersion", 5), last, content,
            new XElement(main + "extLst", new XElement(main + "ext", new XAttribute(XNamespace.Xmlns + "x15", X15), new XAttribute("uri", ConnectionExtension), own)));
    }

    /// <summary>Writes the list of tables and of active relationships (it does not have the others) into the workbook part.</summary>
    static void Put(XElement root, DataModel model)
    {
        var main = root.Name.Namespace;
        var list = List(root);
        if (list == null)
        {
            var extensions = root.Element(main + "extLst");
            if (extensions == null)
                root.Add(extensions = new XElement(main + "extLst"));
            extensions.AddFirst(new XElement(main + "ext", new XAttribute(XNamespace.Xmlns + "x15", X15), new XAttribute("uri", ListExtension), list = new XElement(X15 + "dataModel")));
        }
        list.Elements().Where(e => e.Name == X15 + "modelTables" || e.Name == X15 + "modelRelationships").Remove();
        var active = model.Relationships.Where(r => r.Active).Select(r => new XElement(X15 + "modelRelationship", new XAttribute("fromTable", r.From.Table.Name), new XAttribute("fromColumn", r.From.Name),
            new XAttribute("toTable", r.To.Table.Name), new XAttribute("toColumn", r.To.Name))).ToList();
        if (active.Count > 0)
            list.AddFirst(new XElement(X15 + "modelRelationships", active));
        Groupings(list, model);
        if (model.Tables.Count > 0)
            list.AddFirst(new XElement(X15 + "modelTables", model.Tables.Select(t => new XElement(X15 + "modelTable", new XAttribute("id", t.Id ?? t.Name), new XAttribute("name", t.Name),
                new XAttribute("connection", t.Connection ?? ModelConnection)))));
    }

    const string GroupingsExtension = "{9835A34E-60A6-4A7C-AAB8-D5F71C897F49}";

    /// <summary>
    /// Writes which columns were made to group the dates of a pivot table by years, quarters and months (x16:modelTimeGroupings; measured: make 56).
    /// </summary>
    static void Groupings(XElement list, DataModel model)
    {
        var extensions = list.Element(X15 + "extLst");
        extensions?.Elements().Where(e => string.Equals((string?)e.Attribute("uri"), GroupingsExtension, StringComparison.OrdinalIgnoreCase)).Remove();
        var groupings = new XElement(X16 + "modelTimeGroupings", model.Tables.SelectMany(t => t.Columns).Where(c => c.Grouping is { } g && c.Table.Columns.Contains(g.Dates)).GroupBy(c => c.Grouping!.Value.Dates).Select(g =>
            new XElement(X16 + "modelTimeGrouping", new XAttribute("tableName", g.Key.Table.Name), new XAttribute("columnName", g.Key.Name), new XAttribute("columnId", g.Key.Name),
                g.OrderBy(c => Array.IndexOf(Pivot.ModelDates.Kinds, c.Grouping!.Value.Kind)).Select(c => new XElement(X16 + "calculatedTimeColumn", new XAttribute("columnName", c.Name), new XAttribute("columnId", c.Name),
                    new XAttribute("contentType", c.Grouping!.Value.Kind), new XAttribute("isSelected", c.Grouping.Value.Chosen ? "1" : "0"))))));
        if (groupings.HasElements)
        {
            if (extensions == null)
                list.Add(extensions = new XElement(X15 + "extLst"));
            // Within the list of the extension the elements have the namespace of sheets (measured).
            extensions.Add(new XElement(list.Parent!.Name.Namespace + "ext", new XAttribute("uri", GroupingsExtension), new XAttribute(XNamespace.Xmlns + "x16", X16.NamespaceName), groupings));
        }
        if (extensions is { HasElements: false, Parent: not null })
            extensions.Remove();
    }

    /// <summary>Notes for the columns of a model that are there to group dates what the workbook says of them.</summary>
    static void Grouped(XElement? list, DataModel model)
    {
        foreach (var grouping in list?.Descendants(X16 + "modelTimeGrouping") ?? [])
        {
            if (model[(string?)grouping.Attribute("tableName") ?? ""] is not { } table || table[(string?)grouping.Attribute("columnName") ?? ""] is not { } dates)
                continue;
            foreach (var made in grouping.Elements(X16 + "calculatedTimeColumn"))
            {
                if (table[(string?)made.Attribute("columnName") ?? ""] is { } column && column != dates && (string?)made.Attribute("contentType") is { } kind && Pivot.ModelDates.Kinds.Contains(kind))
                    column.grouping = (dates, kind, (string?)made.Attribute("isSelected") is "1" or "true");
            }
        }
    }

    /// <summary>The workbook part's x15:dataModel; null where there is none.</summary>
    static XElement? List(XElement root)
    {
        var main = root.Name.Namespace;
        return root.Element(main + "extLst")?.Elements(main + "ext").FirstOrDefault(e => string.Equals((string?)e.Attribute("uri"), ListExtension, StringComparison.OrdinalIgnoreCase))?.Element(X15 + "dataModel");
    }

    /// <summary>The part with the workbook's connections; null where there is none.</summary>
    static XDocument? Connections(OpcPackage package, string workbook) =>
        package.FirstRelationship(workbook, "connections") is { External: false } relationship && package.Exists(relationship.Target) ? package.ReadXml(relationship.Target) : null;

    static XElement? Find(XElement connections, string name) =>
        connections.Elements(connections.Name.Namespace + "connection").FirstOrDefault(c => string.Equals((string?)c.Attribute("name"), name, StringComparison.OrdinalIgnoreCase));

    static int KindOf(XElement connection) => int.TryParse((string?)connection.Attribute("type"), NumberStyles.None, CultureInfo.InvariantCulture, out var kind) ? kind : 0;

    /// <summary>What a connection says of the source in the model it stands for.</summary>
    static XElement? Extension(XElement connection)
    {
        var main = connection.Name.Namespace;
        return connection.Element(main + "extLst")?.Elements(main + "ext").Elements(X15 + "connection").FirstOrDefault();
    }

    /// <summary>The number of the connection to the model itself, by which pivot caches name it; null where the workbook has none.</summary>
    public static int? ModelConnectionId(OpcPackage package, string workbook) =>
        Connections(package, workbook)?.Root is { } root && root.Elements(root.Name.Namespace + "connection").FirstOrDefault(IsModel) is { } connection
            && int.TryParse((string?)connection.Attribute("id"), NumberStyles.None, CultureInfo.InvariantCulture, out var id) ? id : null;

    /// <summary>Whether a connection is the one to the model itself.</summary>
    static bool IsModel(XElement connection) => (string?)Extension(connection)?.Attribute("model") is "1" or "true";
}
