namespace FreeSlate.Mashup;

/// <summary>
/// The functions of Excel's connectors to databases, services and other programs. The engine knows what they are given and
/// checks it; what comes of it the host has to say (<see cref="IMashupHost.Connect"/>). The signatures are Excel's answers
/// (questions/m/signatures.txt), what stands around them those in questions/m/sources-others.txt.
/// </summary>
static class ConnectorSource
{
    /// <summary>What Excel counts as a function that reads data (<c>Function.IsDataSource</c>), besides the connectors.</summary>
    static readonly HashSet<string> Others = ["Resource.Access", "OData.Feed", "Excel.CurrentWorkbook", "File.Contents", "Folder.Contents", "Folder.Files", "Web.Contents", "Web.Headers", "Web.BrowserContents", "WebAction.Request"];

    public static void Add(LibraryBuilder to)
    {
        var names = new HashSet<string>(Others);
        foreach (var line in Connectors.AsSpan().EnumerateLines())
        {
            var end = line.IndexOf('(');
            var name = line[..end].ToString();
            to.Function(name, line[end..].ToString(), Connected);
            // A database in a file is one of its bytes, which somebody else has read.
            if (name != "Access.Database")
                names.Add(name);
        }
        to.Function("Function.IsDataSource", "(function as function) as logical", c => MLogical.Of(c[0] is LibraryFunction function && names.Contains(function.Name)));
        to.Function("Value.NativeQuery", "(target as any, query as text, optional parameters as any, optional options as nullable record) as any", c =>
            ViewedTable.Asked(c[0])?.Ask("OnNativeQuery", c[1], c[2], c[3]) ?? c.Ask(MNull.Value, NativeKey(c), (h, cancel) => h.NativeQuery(c[0], c.Text(1), c[2], c[3], cancel))
                ?? throw MException.Expression("The value takes no queries in a language of its own.", c[0]));
        to.Function("Resource.Access", "(resource as any, optional nativeQuery as nullable text, optional options as nullable record) as any", c =>
            throw new MException("DataSource.Error", "There is no access to the source.", c.Self));
        to.Function("DirectQueryCapabilities.From", "(value as any) as table [Name = any, Value = any]", _ =>
            MTable.Of(MTableType.Of(MRecordType.OfAny(MKeys.Of("Name", "Value"))), []));
        to.Function("SqlExpression.SchemaFrom", "(schema as any) as any", c =>
            throw (c[0] is MTable ? MException.Expression("The table comes from no database whose types it could tell.", MText.Of("NativeDefaultExpression")) : MException.NotOfType(c[0], MType.Table)));
        // Excel writes it into queries it has taken apart to keep sources from each other, and knows the parts by these keys;
        // in a formula of somebody else's it ends the run (measured).
        to.Function("Value.Firewall", "(key as text) as any", c =>
            throw MException.NoPart(c.Text(0)));
        to.Function("RData.FromBinary", "(stream as binary) as any", _ => throw MException.Format("The bytes are no data of R that can be read here."));
        // Excel counts what a run has read so far; here nobody does.
        var progress = MTable.Of(MTableType.OfAny(MKeys.Of("Data Source Type", "Data Source", "Rows Read", "Rows Written", "Bytes Read", "Bytes Written")), []);
        to.Function("Progress.DataSourceProgress", "() as any", _ => progress);
        to.Function("Graph.Nodes", "(graph as record) as list", c => MList.Of([.. Nodes(c.Record(0))]));
        Cubes(to);
        Identities(to);
    }

    /// <summary>The values in a graph as <c>Value.Lineage</c> has it, a record of [Name, Value, To]: each once, however many ways lead to it.</summary>
    static List<MReference> Nodes(MRecord graph)
    {
        var (values, known, open) = (new List<MReference>(), new HashSet<string>(), new Queue<MRecord>([graph]));
        while (open.TryDequeue(out var node))
        {
            var name = node["Name"] as MText ?? throw MException.NotOfType(node["Name"], MType.Text);
            var (value, to) = (node["Value"], node["To"] as MList ?? throw MException.NotOfType(node["To"], MType.List));
            if (!known.Add(name.Text))
                continue;
            values.Add(value);
            foreach (var next in to.Values)
                open.Enqueue(next as MRecord ?? throw MException.NotOfType(next, MType.Record));
        }
        return values;
    }

    /// <summary>What makes two queries in a source's own language the same: the source, where it is the one a connector gave in this run, and what it is asked.</summary>
    static string? NativeKey(Call call) =>
        call.Engine.Answers.KeyOf(call[0]) is { } source && Asking.Key(call.Function, call[1], call[2], call[3]) is { } asked ? source + "\n" + asked : null;

    static MValue Connected(Call call)
    {
        for (var i = 0; i < call.Arguments.Length; i++)
        {
            if (call[i] is MRecord)
                call.Options(i);
        }
        var value = call.Ask(MNull.Value, Asking.Key(call.Function, call.Arguments), (h, cancel) => h.Connect(call.Function, call.Arguments, cancel)) ?? throw new InvalidOperationException($"The host gave nothing for {call.Function}.");
        var result = ((MFunction)call.Self).Signature.Result;
        return result.Accepts(value) ? value : throw MException.NotOfType(value, result);
    }

    /// <summary>What is done to a cube, by a table that is none: Excel's cubes come from its connectors alone.</summary>
    static void Cubes(LibraryBuilder to)
    {
        foreach (var name in (string[])["Dimensions", "DisplayFolders", "MeasureProperties", "Parameters", "Properties"])
            to.Function("Cube." + name, "(cube as table) as table", NoCube);
        to.Function("Cube.Measures", "(cube as any) as table", NoCube);
        to.Function("Cube.AddAndExpandDimensionColumn", "(cube as table, dimensionSelector as any, attributeNames as {text}, optional newColumnNames as any) as table", NoCube);
        to.Function("Cube.AddMeasureColumn", "(cube as table, column as text, measureSelector as any) as table", NoCube);
        to.Function("Cube.ApplyParameter", "(cube as table, parameter as any, optional arguments as nullable list) as table", NoCube);
        to.Function("Cube.CollapseAndRemoveColumns", "(cube as table, columnNames as {text}) as table", NoCube);
        to.Function("Cube.ReplaceDimensions", "(cube as table, dimensions as any) as table", NoCube);
        to.Function("Cube.Transform", "(cube as table, transforms as list) as table", c => c.List(1).At(0) == null ? c[0] : NoCube(c));
        to.Function("Cube.AttributeMemberId", "(attribute as any) as any", _ => MNull.Value);
        to.Function("Cube.AttributeMemberProperty", "(attribute as any, propertyName as text) as any", NoMember);
        to.Function("Cube.MeasureProperty", "(measure as any, propertyName as text) as any", NoMember);
        to.Function("Cube.PropertyKey", "(property as any) as any", NoMember);

        static MValue NoCube(Call call) => throw MException.Expression("The table is no cube.", call[0]);
        static MValue NoMember(Call call) => throw MException.Expression("The value comes from no cube.");
    }

    /// <summary>Who somebody is and what he may do, which concerns connectors that share data; in a workbook nobody asks.</summary>
    static void Identities(LibraryBuilder to)
    {
        const string provider = "identityProvider as function () as any", identity = "[IdentityProvider = function () as any, Token = any]";
        var known = (MRecordType)LibraryBuilder.Type(identity);
        to.Function("IdentityProvider.Default", "() as any", _ => throw MException.Expression("Nobody is known here."));
        to.Function("Identity.From", $"({provider}, value as any) as {identity}", c =>
            c[0] is LibraryFunction { Name: "IdentityProvider.Default" } ? new MRecord(known.Names, c[0], c[1]).WithType(known) : throw MException.Expression("The function names nobody.", c[0]));
        to.Function("Identity.IsMemberOf", $"(identity as {identity}, collection as {identity}) as logical", _ => throw MException.Expression("Nobody is known here."));
        to.Function("AccessControlEntry.ConditionToIdentities",
            $"({provider}, condition as function (context as [IdentityProvider = function () as any, User = {identity}, ActionArguments = list]) as logical) as {{{identity}}}",
            _ => throw MException.Expression("Nobody is known here."));
    }

    const string Connectors = """
        Access.Database(database as binary, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function]) as table
        ActiveDirectory.Domains(optional forestRootDomainName as nullable text) as table
        AdoDotNet.DataSource(providerName as text, connectionString as any, optional options as nullable [optional CommandTimeout = nullable duration, optional SqlCompatibleWindowsAuth = nullable logical, optional TypeMap = nullable list]) as table
        AdoDotNet.Query(providerName as text, connectionString as any, query as text, optional options as nullable [optional CommandTimeout = nullable duration, optional SqlCompatibleWindowsAuth = nullable logical]) as table
        AdobeAnalytics.Cubes(optional options as nullable [optional HierarchicalNavigation = nullable logical, optional MaxRetryCount = nullable Int32.Type, optional RetryInterval = nullable duration, optional Implementation = nullable text]) as table
        AnalysisServices.Database(server as text, database as text, optional options as nullable [optional Query = nullable text, optional TypedMeasureColumns = nullable logical, optional Culture = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional SubQueries = nullable number, optional Implementation = nullable text]) as table
        AnalysisServices.Databases(server as text, optional options as nullable [optional TypedMeasureColumns = nullable logical, optional Culture = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional SubQueries = nullable number, optional Implementation = nullable text]) as table
        AzureDataExplorer.Contents(cluster as text, optional database as nullable text, optional tableOrQuery as nullable text, optional options as nullable [optional MaxRows = number, optional MaxSize = number, optional NoTruncate = logical, optional AdditionalSetStatements = text]) as table
        AzureDataExplorer.Databases(cluster as text, optional options as nullable record) as list
        AzureDataExplorer.KqlDatabase(optional cluster as nullable text, optional database as nullable text, optional tableOrQuery as nullable text, optional options as nullable [optional MaxRows = number, optional MaxSize = number, optional NoTruncate = logical, optional AdditionalSetStatements = text]) as table
        AzureStorage.BlobContents(url as text, optional options as nullable [optional BlockSize = nullable number, optional RequestSize = nullable number, optional ConcurrentRequests = nullable number]) as binary
        AzureStorage.Blobs(account as text, optional options as nullable [optional BlockSize = nullable number, optional RequestSize = nullable number, optional ConcurrentRequests = nullable number]) as table [Content = any, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key Name
        AzureStorage.DataLake(endpoint as text, optional options as nullable [optional BlockSize = nullable number, optional RequestSize = nullable number, optional ConcurrentRequests = nullable number, optional HierarchicalNavigation = nullable logical]) as table [Content = any, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key Name
        AzureStorage.DataLakeContents(url as text, optional options as nullable [optional BlockSize = nullable number, optional RequestSize = nullable number, optional ConcurrentRequests = nullable number]) as binary
        AzureStorage.Tables(account as text, optional options as nullable [optional Timeout = nullable duration]) as table
        CommonDataService.Database(optional server as nullable text, optional options as nullable [optional CreateNavigationProperties = nullable logical, ...]) as table
        DB2.Database(server as text, database as text, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional HierarchicalNavigation = nullable logical, optional Implementation = nullable text, optional BinaryCodePage = nullable Int32.Type, optional PackageCollection = nullable text, optional UseDb2ConnectGateway = nullable logical]) as table
        DataLake.Contents(url as text, optional options as nullable [optional PageSize = number]) as table
        DataLake.Files(url as text, optional options as nullable record) as table
        Exchange.Contents(optional mailboxAddress as nullable text) as table
        Fabric.Warehouse(optional options as nullable [optional HierarchicalNavigation = logical]) as table
        HdInsight.Containers(account as text) as table [Content = any, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key Name
        HdInsight.Contents(account as text) as table [Content = any, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key Name
        HdInsight.Files(account as text, containerName as text) as table [Content = any, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key Name
        Hdfs.Contents(url as text) as table [Content = any, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key Name
        Hdfs.Files(url as text) as table [Content = binary, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key #"Folder Path"+Name
        Informix.Database(server as text, database as text, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional HierarchicalNavigation = nullable logical]) as table
        Kusto.Contents(cluster as text, optional database as nullable text, optional tableOrQuery as nullable text, optional options as nullable [optional MaxRows = number, optional MaxSize = number, optional NoTruncate = logical, optional AdditionalSetStatements = text]) as table
        Kusto.Databases(cluster as text, optional options as nullable record) as list
        Lakehouse.Contents(optional options as nullable [optional HierarchicalNavigation = logical, optional EnableVorder = logical, optional OutputMetadataRefresh = logical]) as table
        MicrosoftGraphMail.Contents(optional options as nullable [optional HierarchicalNavigation = logical, optional ColumnView = text]) as table
        MySQL.Database(server as text, database as text, optional options as nullable [optional Encoding = nullable number, optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional TreatTinyAsBoolean = nullable logical, optional OldGuids = nullable logical, optional ReturnSingleDatabase = nullable logical, optional HierarchicalNavigation = nullable logical]) as table
        Odbc.DataSource(connectionString as any, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional HierarchicalNavigation = nullable logical, optional ConnectionTimeout = nullable duration, optional CommandTimeout = nullable duration, optional SqlCompatibleWindowsAuth = nullable logical, optional TableTypes = any]) as table
        Odbc.InferOptions(connectionString as any) as record
        Odbc.Query(connectionString as any, query as text, optional options as nullable [optional ConnectionTimeout = nullable duration, optional CommandTimeout = nullable duration, optional SqlCompatibleWindowsAuth = nullable logical]) as table
        OleDb.DataSource(connectionString as any, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional HierarchicalNavigation = nullable logical, optional ConnectionTimeout = nullable duration, optional CommandTimeout = nullable duration, optional SqlCompatibleWindowsAuth = nullable logical]) as table
        OleDb.Query(connectionString as any, query as text, optional options as nullable [optional ConnectionTimeout = nullable duration, optional CommandTimeout = nullable duration, optional SqlCompatibleWindowsAuth = nullable logical]) as table
        OneLake.Contents(path as text, optional options as nullable record) as table
        OneLake.SqlAnalytics(workspace as text, database as text, artifactType as text, optional options as nullable record) as table
        Oracle.Database(server as text, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional HierarchicalNavigation = nullable logical]) as table
        PostgreSQL.Database(server as text, database as text, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional HierarchicalNavigation = nullable logical, optional EnableBulkInsert = nullable logical]) as table
        PowerPlatform.Dataflows(optional options as nullable record) as table
        Salesforce.Data(optional loginUrl as any, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional ApiVersion = nullable number, optional Timeout = nullable duration]) as table
        Salesforce.Reports(optional loginUrl as nullable text, optional options as nullable [optional ApiVersion = nullable number, optional Timeout = nullable duration]) as table
        SapBusinessWarehouse.Cubes(server as text, systemNumberOrSystemId as text, clientId as text, optional optionsOrLogonGroup as any, optional options as nullable [optional Culture = nullable text, optional LanguageCode = nullable text, optional Query = nullable text, optional ScaleMeasures = nullable logical, optional EnableStructures = nullable logical, optional Implementation = nullable text, optional ExecutionMode = nullable number, optional BatchSize = nullable Int32.Type]) as table
        SapHana.Database(server as text, optional options as nullable [optional Query = nullable text, optional Distribution = nullable Int32.Type, optional Implementation = nullable text, optional EnableColumnBinding = nullable logical, optional ConnectionTimeout = nullable duration, optional CommandTimeout = nullable duration]) as table
        SharePoint.Contents(url as text, optional options as nullable [optional ApiVersion = any, optional Implementation = nullable text]) as table [Content = any, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key Name
        SharePoint.Files(url as text, optional options as nullable [optional ApiVersion = any]) as table [Content = binary, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key #"Folder Path"+Name
        SharePoint.Tables(url as text, optional options as nullable [optional ApiVersion = any, optional Implementation = nullable text, ViewMode = text, optional DisableAppendNoteColumns = nullable logical]) as table
        Soda.Feed(url as text) as table
        Sql.Database(server as text, database as text, optional options as nullable [optional Query = nullable text, optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional MaxDegreeOfParallelism = nullable Int32.Type, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional EnableBulkInsert = nullable logical, optional HierarchicalNavigation = nullable logical, optional MultiSubnetFailover = nullable logical, optional UnsafeTypeConversions = nullable logical, optional ContextInfo = nullable binary, optional OmitSRID = nullable binary, optional EnableCrossDatabaseFolding = nullable logical]) as table
        Sql.Databases(server as text, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional MaxDegreeOfParallelism = nullable Int32.Type, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional EnableBulkInsert = nullable logical, optional HierarchicalNavigation = nullable logical, optional MultiSubnetFailover = nullable logical, optional UnsafeTypeConversions = nullable logical, optional ContextInfo = nullable binary, optional OmitSRID = nullable binary, optional EnableCrossDatabaseFolding = nullable logical]) as table
        Sybase.Database(server as text, database as text, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional HierarchicalNavigation = nullable logical]) as table
        Teradata.Database(server as text, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional HierarchicalNavigation = nullable logical]) as table
        """;
}
