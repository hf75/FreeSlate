namespace FreeSlate.Mashup;

/// <summary>
/// The names this Excel's library has and this one has no function for: a formula may name them, their types are known, and
/// a call is an error that says what is missing. It comes first of all groups, so a group that makes one of them replaces
/// what stands here. The signatures are Excel's answers (questions/m/signatures.txt).
/// </summary>
static class MissingLibrary
{
    public static void Add(LibraryBuilder to)
    {
        foreach (var line in Signatures.AsSpan().EnumerateLines())
        {
            var end = line.IndexOf('(');
            to.Missing(line[..end].ToString(), line[end..].ToString());
        }
        Names(to);
    }

    /// <summary>What the functions of tables, web pages and databases are given as choices, and some types.</summary>
    static void Names(LibraryBuilder to)
    {
        to.Choices("JoinKind", "Inner", "LeftOuter", "RightOuter", "FullOuter", "LeftAnti", "RightAnti", "LeftSemi", "RightSemi");
        to.Choices("JoinSide", "Left", "Right");
        to.Choices("JoinAlgorithm", "Dynamic", "PairwiseHash", "SortMerge", "LeftHash", "RightHash", "LeftIndex", "RightIndex");
        to.Choices("GroupKind", "Local", "Global");
        to.Choices("RankKind", "Competition", "Dense", "Ordinal");
        to.Choices("ExtraValues", "List", "Error", "Ignore");
        to.Choices("LimitClauseKind", "None", "Top", "LimitOffset", "Limit", "AnsiSql2008");
        to.Choices("AccessControlKind", "Deny", "Allow");
        to.Choices("SapHanaDistribution", "Off", "Connection", "Statement", "All");
        to.Choices("SapHanaRangeOperator", "GreaterThan", "LessThan", "GreaterThanOrEquals", "LessThanOrEquals", "Equals", "NotEquals");
        to.Choices("SapBusinessWarehouseExecutionMode", ("BasXml", 64), ("BasXmlGzip", 65), ("DataStream", 66));
        foreach (var method in (string[])["Get", "Post", "Put", "Patch", "Delete", "Head"])
            to.Value("WebMethod." + method, MText.Of(method.ToUpperInvariant()));
        to.Value("WebMethod.Type", MType.Text);
        to.Value("ODataOmitValues.Nulls", MText.Of("nulls"));
        to.Value("ODataOmitValues.Type", MType.Text);
        to.Value("Certificate.Type", MType.Text);
        to.Value("AccessControlEntry.Type", LibraryBuilder.Type("[AccessControlKind = number, Action = function, Condition = function (context as [IdentityProvider = function () as any, User = [IdentityProvider = function () as any, Token = any], ActionArguments = list]) as logical]"));
        to.Value("AccessControlEntry.ConditionContextType", LibraryBuilder.Type("[IdentityProvider = function () as any, User = [IdentityProvider = function () as any, Token = any], ActionArguments = list]"));
        to.Value("Identity.Type", LibraryBuilder.Type("[IdentityProvider = function () as any, Token = any]"));
        to.Value("IdentityProvider.Type", LibraryBuilder.Type("function () as any"));
        // Excel has these names too, and nothing behind them.
        foreach (var name in (string[])["Excel.RichDocument", "Office.InferChartPropertiesGenerator", "PowerPoint.Presentation"])
            to.Value(name, MNull.Value);
    }

    const string Signatures = """
        Access.Database(database as binary, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function]) as table
        AccessControlEntry.ConditionToIdentities(identityProvider as function () as any, condition as function (context as [IdentityProvider = function () as any, User = [IdentityProvider = function () as any, Token = any], ActionArguments = list]) as logical) as {[IdentityProvider = function () as any, Token = any]}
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
        Csv.Document(source as any, optional columns as any, optional delimiter as any, optional extraValues as nullable number, optional encoding as nullable number) as table
        Cube.AddAndExpandDimensionColumn(cube as table, dimensionSelector as any, attributeNames as {text}, optional newColumnNames as any) as table
        Cube.AddMeasureColumn(cube as table, column as text, measureSelector as any) as table
        Cube.ApplyParameter(cube as table, parameter as any, optional arguments as nullable list) as table
        Cube.AttributeMemberId(attribute as any) as any
        Cube.AttributeMemberProperty(attribute as any, propertyName as text) as any
        Cube.CollapseAndRemoveColumns(cube as table, columnNames as {text}) as table
        Cube.Dimensions(cube as table) as table
        Cube.DisplayFolders(cube as table) as table
        Cube.MeasureProperties(cube as table) as table
        Cube.MeasureProperty(measure as any, propertyName as text) as any
        Cube.Measures(cube as any) as table
        Cube.Parameters(cube as table) as table
        Cube.Properties(cube as table) as table
        Cube.PropertyKey(property as any) as any
        Cube.ReplaceDimensions(cube as table, dimensions as any) as table
        Cube.Transform(cube as table, transforms as list) as table
        DB2.Database(server as text, database as text, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional HierarchicalNavigation = nullable logical, optional Implementation = nullable text, optional BinaryCodePage = nullable Int32.Type, optional PackageCollection = nullable text, optional UseDb2ConnectGateway = nullable logical]) as table
        DataLake.Contents(url as text, optional options as nullable [optional PageSize = number]) as table
        DataLake.Files(url as text, optional options as nullable record) as table
        DirectQueryCapabilities.From(value as any) as table [Name = any, Value = any]
        Excel.CurrentWorkbook() as table
        Excel.ShapeTable(table as table, optional options as nullable [optional MaxDepth = nullable Int32.Type, optional AllowedTypeNames = nullable {text}, optional ApiVersion = nullable text]) as any
        Excel.Workbook(workbook as binary, optional useHeaders as any, optional delayTypes as nullable logical) as table
        Exchange.Contents(optional mailboxAddress as nullable text) as table
        Fabric.Warehouse(optional options as nullable [optional HierarchicalNavigation = logical]) as table
        File.Contents(path as text, optional options as nullable [optional PreserveLastAccessTimes = nullable logical]) as binary
        Folder.Contents(path as text, optional options as nullable [optional PreserveLastAccessTimes = nullable logical]) as table [Content = any, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key Name
        Folder.Files(path as text, optional options as nullable [optional PreserveLastAccessTimes = nullable logical]) as table [Content = binary, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key #"Folder Path"+Name
        Graph.Nodes(graph as record) as list
        HdInsight.Containers(account as text) as table [Content = any, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key Name
        HdInsight.Contents(account as text) as table [Content = any, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key Name
        HdInsight.Files(account as text, containerName as text) as table [Content = any, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key Name
        Hdfs.Contents(url as text) as table [Content = any, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key Name
        Hdfs.Files(url as text) as table [Content = binary, Name = text, Extension = text, #"Date accessed" = nullable datetime, #"Date modified" = nullable datetime, #"Date created" = nullable datetime, Attributes = nullable record, #"Folder Path" = text] key #"Folder Path"+Name
        Html.Table(html as any, columnNameSelectorPairs as list, optional options as nullable [optional RowSelector = nullable text]) as table
        Identity.From(identityProvider as function () as any, value as any) as [IdentityProvider = function () as any, Token = any]
        Identity.IsMemberOf(identity as [IdentityProvider = function () as any, Token = any], collection as [IdentityProvider = function () as any, Token = any]) as logical
        IdentityProvider.Default() as any
        Informix.Database(server as text, database as text, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional HierarchicalNavigation = nullable logical]) as table
        Kusto.Contents(cluster as text, optional database as nullable text, optional tableOrQuery as nullable text, optional options as nullable [optional MaxRows = number, optional MaxSize = number, optional NoTruncate = logical, optional AdditionalSetStatements = text]) as table
        Kusto.Databases(cluster as text, optional options as nullable record) as list
        Lakehouse.Contents(optional options as nullable [optional HierarchicalNavigation = logical, optional EnableVorder = logical, optional OutputMetadataRefresh = logical]) as table
        MicrosoftGraphMail.Contents(optional options as nullable [optional HierarchicalNavigation = logical, optional ColumnView = text]) as table
        MySQL.Database(server as text, database as text, optional options as nullable [optional Encoding = nullable number, optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional TreatTinyAsBoolean = nullable logical, optional OldGuids = nullable logical, optional ReturnSingleDatabase = nullable logical, optional HierarchicalNavigation = nullable logical]) as table
        OData.Feed(serviceUri as text, optional headers as nullable record, optional options as any) as any
        Odbc.DataSource(connectionString as any, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional HierarchicalNavigation = nullable logical, optional ConnectionTimeout = nullable duration, optional CommandTimeout = nullable duration, optional SqlCompatibleWindowsAuth = nullable logical, optional TableTypes = any]) as table
        Odbc.InferOptions(connectionString as any) as record
        Odbc.Query(connectionString as any, query as text, optional options as nullable [optional ConnectionTimeout = nullable duration, optional CommandTimeout = nullable duration, optional SqlCompatibleWindowsAuth = nullable logical]) as table
        OleDb.DataSource(connectionString as any, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional HierarchicalNavigation = nullable logical, optional ConnectionTimeout = nullable duration, optional CommandTimeout = nullable duration, optional SqlCompatibleWindowsAuth = nullable logical]) as table
        OleDb.Query(connectionString as any, query as text, optional options as nullable [optional ConnectionTimeout = nullable duration, optional CommandTimeout = nullable duration, optional SqlCompatibleWindowsAuth = nullable logical]) as table
        OneLake.Contents(path as text, optional options as nullable record) as table
        OneLake.SqlAnalytics(workspace as text, database as text, artifactType as text, optional options as nullable record) as table
        Oracle.Database(server as text, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional HierarchicalNavigation = nullable logical]) as table
        Pdf.Tables(pdf as binary, optional options as nullable [optional Implementation = nullable text, optional StartPage = nullable Int32.Type, optional EndPage = nullable Int32.Type, optional MultiPageTables = nullable logical, optional EnforceBorderLines = nullable logical]) as table [Id = text, Name = text, Kind = text, Data = table] key Id
        PostgreSQL.Database(server as text, database as text, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional HierarchicalNavigation = nullable logical, optional EnableBulkInsert = nullable logical]) as table
        PowerPlatform.Dataflows(optional options as nullable record) as table
        Progress.DataSourceProgress() as any
        RData.FromBinary(stream as binary) as any
        Resource.Access(resource as any, optional nativeQuery as nullable text, optional options as nullable record) as any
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
        SqlExpression.SchemaFrom(schema as any) as any
        SqlExpression.ToExpression(sql as text, environment as record) as text
        Sybase.Database(server as text, database as text, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional HierarchicalNavigation = nullable logical]) as table
        Table.AddFuzzyClusterColumn(table as table, columnName as text, newColumnName as text, optional options as nullable [optional Culture = nullable text, optional IgnoreCase = nullable logical, optional IgnoreSpace = nullable logical, optional SimilarityColumnName = nullable text, optional Threshold = nullable number, optional TransformationTable = nullable table]) as table
        Table.AddIndexColumn(table as table, newColumnName as text, optional initialValue as nullable number, optional increment as nullable number, optional columnType as nullable type) as table
        Table.AddJoinColumn(table1 as table, key1 as any, table2 as any, key2 as any, newColumnName as text) as table
        Table.AddRankColumn(table as table, newColumnName as text, comparisonCriteria as any, optional options as nullable [optional RankKind = nullable number]) as table
        Table.AggregateTableColumn(table as table, column as text, aggregations as list) as table
        Table.AlternateRows(table as table, offset as number, skip as number, take as number) as table
        Table.ApproximateRowCount(table as table) as number
        Table.Buffer(table as table, optional options as nullable [optional BufferMode = nullable number]) as table
        Table.ClearDown(table as table, columns as list) as table
        Table.ColumnsOfType(table as table, listOfTypes as list) as list
        Table.Combine(tables as list, optional columns as any) as table
        Table.CombineColumns(table as table, sourceColumns as list, combiner as function, column as text) as table
        Table.CombineColumnsToRecord(table as table, newColumnName as text, sourceColumns as list, optional options as nullable record) as table
        Table.ConformToPageReader(table as table, shapingFunction as function) as table
        Table.Contains(table as table, row as record, optional equationCriteria as any) as logical
        Table.ContainsAll(table as table, rows as list, optional equationCriteria as any) as logical
        Table.ContainsAny(table as table, rows as list, optional equationCriteria as any) as logical
        Table.DemoteHeaders(table as table) as table
        Table.Distinct(table as table, optional equationCriteria as any) as table
        Table.DuplicateColumn(table as table, columnName as text, newColumnName as text, optional columnType as nullable type) as table
        Table.ExpandListColumn(table as table, column as text) as table
        Table.ExpandRecordColumn(table as table, column as text, fieldNames as list, optional newColumnNames as nullable list) as table
        Table.ExpandTableColumn(table as table, column as text, columnNames as list, optional newColumnNames as nullable list) as table
        Table.FillDown(table as table, columns as list) as table
        Table.FillUp(table as table, columns as list) as table
        Table.FilterWithDataTable(table as table, dataTableIdentifier as text) as any
        Table.FindText(table as table, text as text) as table
        Table.First(table as table, optional default as any) as any
        Table.FirstValue(table as table, optional default as any) as any
        Table.FromColumns(lists as list, optional columns as any) as table
        Table.FromList(list as list, optional splitter as nullable function, optional columns as any, optional default as any, optional extraValues as nullable number) as table
        Table.FromPartitions(partitionColumn as text, partitions as list, optional partitionColumnType as nullable type) as table
        Table.FromRecords(records as list, optional columns as any, optional missingField as nullable number) as table
        Table.FromRows(rows as list, optional columns as any) as table
        Table.FromValue(value as any, optional options as nullable record) as table
        Table.FuzzyGroup(table as table, key as any, aggregatedColumns as list, optional options as nullable [optional Culture = nullable text, optional IgnoreCase = nullable logical, optional IgnoreSpace = nullable logical, optional SimilarityColumnName = nullable text, optional Threshold = nullable number, optional TransformationTable = nullable table]) as table
        Table.FuzzyJoin(table1 as table, key1 as any, table2 as table, key2 as any, optional joinKind as nullable number, optional joinOptions as nullable [optional ConcurrentRequests = nullable number, optional Culture = nullable text, optional IgnoreCase = nullable logical, optional IgnoreSpace = nullable logical, optional NumberOfMatches = nullable number, optional SimilarityColumnName = nullable text, optional Threshold = nullable number, optional TransformationTable = nullable table]) as table
        Table.FuzzyNestedJoin(table1 as table, key1 as any, table2 as table, key2 as any, newColumnName as text, optional joinKind as nullable number, optional joinOptions as nullable [optional ConcurrentRequests = nullable number, optional Culture = nullable text, optional IgnoreCase = nullable logical, optional IgnoreSpace = nullable logical, optional NumberOfMatches = nullable number, optional SimilarityColumnName = nullable text, optional Threshold = nullable number, optional TransformationTable = nullable table]) as table
        Table.Group(table as table, key as any, aggregatedColumns as list, optional groupKind as nullable number, optional comparer as nullable function) as table
        Table.HasColumns(table as table, columns as any) as logical
        Table.InsertRows(table as table, offset as number, rows as list) as table
        Table.IsDistinct(table as table, optional comparisonCriteria as any) as logical
        Table.Join(table1 as table, key1 as any, table2 as table, key2 as any, optional joinKind as nullable number, optional joinAlgorithm as nullable number, optional keyEqualityComparers as nullable list) as table
        Table.Keys(table as table) as list
        Table.Last(table as table, optional default as any) as any
        Table.LastN(table as table, countOrCondition as any) as table
        Table.MatchesAllRows(table as table, condition as function) as logical
        Table.MatchesAnyRows(table as table, condition as function) as logical
        Table.Max(table as table, comparisonCriteria as any, optional default as any) as any
        Table.MaxN(table as table, comparisonCriteria as any, countOrCondition as any) as table
        Table.Min(table as table, comparisonCriteria as any, optional default as any) as any
        Table.MinN(table as table, comparisonCriteria as any, countOrCondition as any) as table
        Table.NestedJoin(table1 as table, key1 as any, table2 as any, key2 as any, newColumnName as text, optional joinKind as nullable number, optional keyEqualityComparers as nullable list) as table
        Table.Partition(table as table, column as text, groups as number, hash as function) as list
        Table.PartitionKey(table as table) as nullable list
        Table.PartitionValues(table as table) as table
        Table.Pivot(table as table, pivotValues as {text}, attributeColumn as text, valueColumn as text, optional aggregationFunction as nullable function) as table
        Table.PositionOf(table as table, row as record, optional occurrence as any, optional equationCriteria as any) as any
        Table.PositionOfAny(table as table, rows as list, optional occurrence as nullable number, optional equationCriteria as any) as any
        Table.PrefixColumns(table as table, prefix as text) as table
        Table.Profile(table as table, optional additionalAggregates as nullable list) as table
        Table.PromoteHeaders(table as table, optional options as nullable record) as table
        Table.Range(table as table, offset as number, optional count as nullable number) as table
        Table.RemoveColumns(table as table, columns as any, optional missingField as nullable number) as table
        Table.RemoveFirstN(table as table, optional countOrCondition as any) as table
        Table.RemoveLastN(table as table, optional countOrCondition as any) as table
        Table.RemoveMatchingRows(table as table, rows as list, optional equationCriteria as any) as table
        Table.RemoveRows(table as table, offset as number, optional count as nullable number) as table
        Table.RemoveRowsWithErrors(table as table, optional columns as nullable list) as table
        Table.RenameColumns(table as table, renames as list, optional missingField as nullable number) as table
        Table.ReorderColumns(table as table, columnOrder as list, optional missingField as nullable number) as table
        Table.Repeat(table as table, count as number) as table
        Table.ReplaceErrorValues(table as table, errorReplacement as list) as table
        Table.ReplaceKeys(table as table, keys as list) as table
        Table.ReplaceMatchingRows(table as table, replacements as list, optional equationCriteria as any) as table
        Table.ReplacePartitionKey(table as table, partitionKey as nullable list) as table
        Table.ReplaceRelationshipIdentity(value as any, identity as text) as any
        Table.ReplaceRows(table as table, offset as number, count as number, rows as list) as table
        Table.ReplaceValue(table as table, oldValue as any, newValue as any, replacer as function, columnsToSearch as list) as table
        Table.ReverseRows(table as table) as table
        Table.Schema(table as table) as table
        Table.SelectColumns(table as table, columns as any, optional missingField as nullable number) as table
        Table.SelectRowsWithErrors(table as table, optional columns as nullable list) as table
        Table.SingleRow(table as table) as record
        Table.Skip(table as table, optional countOrCondition as any) as table
        Table.Sort(table as table, comparisonCriteria as any) as table
        Table.Split(table as table, pageSize as Int32.Type) as list
        Table.SplitAt(table as table, count as Int64.Type) as list
        Table.SplitColumn(table as table, sourceColumn as text, splitter as function, optional columnNamesOrNumber as any, optional default as any, optional extraColumns as any) as table
        Table.StopFolding(table as table) as table
        Table.ToColumns(table as table) as list
        Table.ToList(table as table, optional combiner as nullable function) as list
        Table.ToRecords(table as table) as list
        Table.ToRows(table as table) as list
        Table.TransformColumnNames(table as table, nameGenerator as function, optional options as nullable record) as table
        Table.TransformColumnTypes(table as table, typeTransformations as list, optional culture as any) as table
        Table.TransformColumns(table as table, transformOperations as list, optional defaultTransformation as nullable function, optional missingField as nullable number) as table
        Table.TransformRows(table as table, transform as function) as list
        Table.Transpose(table as table, optional columns as any) as table
        Table.Unpivot(table as table, pivotColumns as {text}, attributeColumn as text, valueColumn as text) as table
        Table.UnpivotOtherColumns(table as table, pivotColumns as {text}, attributeColumn as text, valueColumn as text) as table
        Table.View(table as nullable table, handlers as record) as table
        Table.ViewError(errorRecord as record) as record
        Table.ViewFunction(function as function) as function
        Table.WithErrorContext(value as any, context as text) as any
        Tables.GetRelationships(tables as table, optional dataColumn as nullable text) as table
        Teradata.Database(server as text, optional options as nullable [optional CreateNavigationProperties = nullable logical, optional NavigationPropertyNameGenerator = nullable function, optional Query = nullable text, optional CommandTimeout = nullable duration, optional ConnectionTimeout = nullable duration, optional HierarchicalNavigation = nullable logical]) as table
        Value.Firewall(key as text) as any
        Web.BrowserContents(url as text, optional options as nullable [optional ApiKeyName = nullable text, optional WaitFor = nullable [optional Selector = nullable text, optional Timeout = nullable duration]]) as text
        Web.Contents(url as text, optional options as nullable [optional Query = nullable record, optional ApiKeyName = nullable text, optional Headers = nullable record, optional Timeout = nullable duration, optional ExcludedFromCacheKey = nullable list, optional IsRetry = nullable logical, optional ManualStatusHandling = nullable list, optional RelativePath = nullable text, optional Content = nullable binary]) as binary
        Web.Headers(url as text, optional options as nullable [optional Query = nullable record, optional ApiKeyName = nullable text, optional Headers = nullable record, optional Timeout = nullable duration, optional ExcludedFromCacheKey = nullable list, optional IsRetry = nullable logical, optional ManualStatusHandling = nullable list, optional RelativePath = nullable text]) as record
        Web.Page(html as any) as table
        WebAction.Request(method as text, url as text, optional options as nullable [optional Query = nullable record, optional ApiKeyName = nullable text, optional Headers = nullable record, optional Timeout = nullable duration, optional ExcludedFromCacheKey = nullable list, optional IsRetry = nullable logical, optional ManualStatusHandling = nullable list, optional RelativePath = nullable text, optional Content = nullable binary]) as anynonnull
        Xml.Document(contents as any, optional encoding as nullable number) as table
        Xml.Tables(contents as any, optional options as nullable record, optional encoding as nullable number) as table
        """;
}
