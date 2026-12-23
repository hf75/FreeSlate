using System.Globalization;

namespace FreeSlate.Xlsx.Model.Dax;

// What a model says about itself: INFO.TABLES and its kin, the names of things as texts, what is in columns. All of it is written from the
// documentation of newer engines; the one in Excel answers such questions in another language only ($SYSTEM.…).
static partial class DaxFunctions
{
    static void AddInfo(Dictionary<string, DaxFunction> all)
    {
        all.Special("NAMEOF", "a a table or column or measure, [a component], [a escaped]", NameOf, true);
        all.Table("TABLEOF", "a a column or measure", (b, call) => new ModelTableNode(b.Meant(call.Arguments[0]!, call).Table ?? throw Binder.Wrong("TABLEOF needs a column or a measure.", call)), true);
        all.Table("COLUMNSTATISTICS", "", (_, _) => new StatisticsNode(), true);

        // Names and types of the columns as the documentation gives them: i whole numbers, s texts, b true or false, t times.
        const string needs = "s DATABASE_NAME, s OBJECT_TYPE, s TABLE, s OBJECT, s EXPRESSION, s REFERENCED_OBJECT_TYPE, s REFERENCED_TABLE, s REFERENCED_OBJECT, "
            + "s REFERENCED_EXPRESSION, s QUERY";
        Info("MODEL", "i ID, s Name, s Description, i StorageLocation, i DefaultMode, i DefaultDataView, s Culture, s Collation, t ModifiedTime, "
            + "t StructureModifiedTime, i Version, s DataAccessOptions, i DefaultMeasureID, i DefaultPowerBIDataSourceVersion, b ForceUniqueNames, "
            + "b DiscourageImplicitMeasures, i DataSourceVariablesOverrideBehavior, i DataSourceDefaultMaxConnections, s SourceQueryCulture, "
            + "s MAttributes, b DiscourageCompositeModels, s AutomaticAggregationOptions, i DisableAutoExists, s VersionMarker",
            i => i.Model());
        Info("TABLES", "i ID, i ModelID, s Name, s DataCategory, s Description, b IsHidden, i TableStorageID, t ModifiedTime, t StructureModifiedTime, "
            + "i SystemFlags, b ShowAsVariationsOnly, b IsPrivate, i DefaultDetailRowsDefinitionID, i AlternateSourcePrecedence, i RefreshPolicyID, "
            + "i CalculationGroupID, b ExcludeFromModelRefresh, s LineageTag, s SourceLineageTag, b SystemManaged",
            i => i.Tables());
        Info("COLUMNS", "i ID, i TableID, s ExplicitName, s InferredName, i ExplicitDataType, i InferredDataType, s DataCategory, s Description, b IsHidden, "
            + "i State, b IsUnique, b IsKey, b IsNullable, i Alignment, i TableDetailPosition, b IsDefaultLabel, b IsDefaultImage, i SummarizeBy, "
            + "i ColumnStorageID, i Type, s SourceColumn, i ColumnOriginID, s Expression, s FormatString, b IsAvailableInMDX, i SortByColumnID, "
            + "i AttributeHierarchyID, t ModifiedTime, t StructureModifiedTime, t RefreshedTime, i SystemFlags, b KeepUniqueRows, i DisplayOrdinal, "
            + "s ErrorMessage, s SourceProviderType, s DisplayFolder, i EncodingHint, i RelatedColumnDetailsID, i AlternateOfID, s LineageTag, "
            + "s SourceLineageTag",
            i => i.Columns());
        Info("PARTITIONS", "i ID, i TableID, s Name, s Description, i DataSourceID, s QueryDefinition, i State, i Type, i PartitionStorageID, i Mode, i DataView, "
            + "t ModifiedTime, t RefreshedTime, i SystemFlags, s ErrorMessage, b RetainDataTillForceCalculate, s RangeStart, s RangeEnd, "
            + "i RangeGranularity, s RefreshBookmark, i QueryGroupID, i ExpressionSourceID, s MAttributes",
            i => i.Partitions());
        Info("MEASURES", "i ID, i TableID, s Name, s Description, i DataType, s Expression, s FormatString, b IsHidden, i State, t ModifiedTime, "
            + "t StructureModifiedTime, i KPIID, b IsSimpleMeasure, s ErrorMessage, s DisplayFolder, i DetailRowsDefinitionID, s DataCategory, "
            + "s LineageTag, s SourceLineageTag",
            i => i.Measures());
        Info("KPIS", "i ID, i MeasureID, s Description, s TargetDescription, s TargetExpression, s TargetFormatString, s StatusGraphic, "
            + "s StatusDescription, s StatusExpression, s TrendGraphic, s TrendDescription, s TrendExpression, t ModifiedTime",
            i => i.Kpis());
        Info("HIERARCHIES", "i ID, i TableID, s Name, s Description, b IsHidden, i State, i HierarchyStorageID, t ModifiedTime, t StructureModifiedTime, "
            + "t RefreshedTime, s DisplayFolder, i HideMembers, s LineageTag, s SourceLineageTag",
            i => i.Hierarchies());
        Info("LEVELS", "i ID, i HierarchyID, i Ordinal, s Name, s Description, i ColumnID, t ModifiedTime, s LineageTag, s SourceLineageTag",
            i => i.Levels());
        Info("RELATIONSHIPS", "i ID, i ModelID, s Name, b IsActive, i Type, i CrossFilteringBehavior, i JoinOnDateBehavior, b RelyOnReferentialIntegrity, "
            + "i FromTableID, i FromColumnID, i FromCardinality, i ToTableID, i ToColumnID, i ToCardinality, i State, i RelationshipStorageID, "
            + "i RelationshipStorage2ID, t ModifiedTime, t RefreshedTime, i SecurityFilteringBehavior",
            i => i.Relationships());
        Info("DATASOURCES", "i ID, i ModelID, s Name, s Description, i Type, s ConnectionString, i ImpersonationMode, s Account, s Password, i MaxConnections, "
            + "i Isolation, i Timeout, s Provider, t ModifiedTime, s ConnectionDetails, s Options, s Credential, s ContextExpression",
            i => i.Sources());
        Info("CULTURES", "i ID, i ModelID, s Name, i LinguisticMetadataID, t ModifiedTime, t StructureModifiedTime",
            i => i.Cultures());
        Info("FUNCTIONS", "s FUNCTION_NAME, s DESCRIPTION, s PARAMETER_LIST, s RETURN_TYPE, i ORIGIN, s INTERFACE_NAME, s LIBRARY_NAME, s DLL_NAME, s HELP_FILE, "
            + "s HELP_CONTEXT, s OBJECT, s CAPTION, s PARAMETERINFO, s DIRECTQUERY_PUSHABLE, s VISUAL_CALCULATIONS_INFO",
            i => ModelInfo.Functions());
        Info("CALCDEPENDENCY", needs, i => i.Needs());
        Info("DEPENDENCIES", needs, i => i.Needs());
        Info("VIEW.TABLES", "i ID, s Name, s Model, s DataCategory, s Description, b IsHidden, s StorageMode, s TableStorage, s Expression, b ShowAsVariationOnly, "
            + "b IsPrivate, s CalculationGroupPrecedence, s LineageTag, s ExtendedProperties",
            i => i.TableNames(), false);
        Info("VIEW.COLUMNS", "i ID, s Name, s Table, s DataType, s DataCategory, s Description, b IsHidden, b IsUnique, b IsKey, b IsNullable, s Alignment, "
            + "s SummarizeBy, s ColumnStorage, s Type, s SourceColumn, s Expression, s FormatString, b IsAvailableInMDX, s SortByColumn, "
            + "s GroupingBehavior, s SourceProviderType, s DisplayFolder, s AlternateOf, s LineageTag, s StringIndexingBehavior, "
            + "s FullTextIndexingBehavior, s ExtendedProperties, s GroupByColumns",
            i => i.ColumnNames(), false);
        Info("VIEW.MEASURES", "i ID, s Name, s Table, s Description, s DataType, s Expression, s FormatString, b IsHidden, s State, i KPIID, b IsSimpleMeasure, "
            + "s DisplayFolder, s DetailRowsDefinition, s DataCategory, s FormatStringDefinition, s LineageTag, s ExtendedProperties",
            i => i.MeasureNames(), false);
        Info("VIEW.RELATIONSHIPS", "i ID, s Name, s Relationship, s Model, b IsActive, s CrossFilteringBehavior, b RelyOnReferentialIntegrity, s FromTable, s FromColumn, "
            + "s FromCardinality, s ToTable, s ToColumn, s ToCardinality, s State, s SecurityFilteringBehavior, s ExtendedProperties",
            i => i.RelationshipNames(), false);

        // What such a model does not have: there the tables are empty.
        Info("ALTERNATEOFDEFINITIONS", "i ID, i ColumnID, i BaseColumnID, i BaseTableID, i Summarization");
        Info("ANNOTATIONS", "i ID, i ObjectID, i ObjectType, s Name, s Value, t ModifiedTime");
        Info("CALCULATIONGROUPS", "i ID, i TableID, s Description, t ModifiedTime, i Precedence");
        Info("CALCULATIONITEMS", "i ID, i CalculationGroupID, s FormatStringDefinition, s Name, s Description, t ModifiedTime, i State, s ErrorMessage, s Expression, "
            + "i Ordinal");
        Info("CALENDARCOLUMNGROUPS", "i ID, i CalendarID, i TimeUnit, t ModifiedTime");
        Info("CALENDARCOLUMNREFERENCES", "i ID, i CalendarColumnGroupID, i ColumnID, b IsPrimaryColumn, t ModifiedTime");
        Info("CALENDARS", "i ID, i TableID, s Name, s Description, s LineageTag, s SourceLineageTag, t ModifiedTime");
        Info("CHANGEDPROPERTIES", "i ID, i ObjectID, i ObjectType, s Property");
        Info("COLUMNPERMISSIONS", "i ID, i TablePermissionID, i ColumnID, t ModifiedTime, i MetadataPermission");
        Info("DATACOVERAGEDEFINITIONS", "i ID, i PartitionID, s Description, s Expression, t ModifiedTime, i State, s ErrorMessage");
        Info("DETAILROWSDEFINITIONS", "i ID, i ObjectID, i ObjectType, s Expression, t ModifiedTime, i State, s ErrorMessage");
        Info("EXPRESSIONS", "i ID, i ModelID, s Name, s Description, i Kind, s Expression, t ModifiedTime, i QueryGroupID, i ParameterValuesColumnID, "
            + "s MAttributes, s LineageTag, s SourceLineageTag");
        Info("EXTENDEDPROPERTIES", "i ID, i ObjectID, i ObjectType, s Name, i Type, s Value, t ModifiedTime");
        Info("FORMATSTRINGDEFINITIONS", "i ID, i ObjectID, i ObjectType, s Expression, t ModifiedTime, i State, s ErrorMessage");
        Info("GROUPBYCOLUMNS", "i ID, i RelatedColumnDetailsID, i GroupingColumnID, t ModifiedTime");
        Info("LINGUISTICMETADATA", "i ID, i CultureID, s Content, t ModifiedTime, i ContentType");
        Info("OBJECTTRANSLATIONS", "i ID, i CultureID, i ObjectID, i ObjectType, s Property, s Value, t ModifiedTime");
        Info("PERSPECTIVECOLUMNS", "i ID, i PerspectiveTableID, i ColumnID, t ModifiedTime");
        Info("PERSPECTIVEHIERARCHIES", "i ID, i PerspectiveTableID, i HierarchyID, t ModifiedTime");
        Info("PERSPECTIVEMEASURES", "i ID, i PerspectiveTableID, i MeasureID, t ModifiedTime");
        Info("PERSPECTIVES", "i ID, i ModelID, s Name, s Description, t ModifiedTime");
        Info("PERSPECTIVETABLES", "i ID, i PerspectiveID, i TableID, b IncludeAll, t ModifiedTime");
        Info("QUERYGROUPS", "i ID, i ModelID, s Folder, s Description");
        Info("REFRESHPOLICIES", "i ID, i TableID, i PolicyType, i RollingWindowGranularity, i RollingWindowPeriods, i IncrementalGranularity, i IncrementalPeriods, "
            + "i IncrementalPeriodsOffset, s PollingExpression, s SourceExpression, i Mode");
        Info("RELATEDCOLUMNDETAILS", "i ID, i ColumnID, t ModifiedTime");
        Info("ROLEMEMBERSHIPS", "i ID, i RoleID, s MemberName, s MemberID, s IdentityProvider, i MemberType, t ModifiedTime");
        Info("ROLES", "i ID, i ModelID, s Name, s Description, i ModelPermission, t ModifiedTime");
        Info("TABLEPERMISSIONS", "i ID, i RoleID, i TableID, s FilterExpression, t ModifiedTime, i State, s ErrorMessage, i MetadataPermission");
        Info("USERDEFINEDFUNCTIONS", "i ID, i ModelID, s Name, s Description, s Expression, b IsHidden, i State, s ErrorMessage, t ModifiedTime, t StructureModifiedTime, "
            + "s LineageTag, s SourceLineageTag");
        Info("VARIATIONS", "i ID, i ColumnID, s Name, s Description, i RelationshipID, i DefaultHierarchyID, i DefaultColumnID, b IsDefault");

        // How a server keeps a model in its memory and files, and what else it could tell about itself.
        foreach (var name in (string[])["ATTRIBUTEHIERARCHIES", "ATTRIBUTEHIERARCHYSTORAGES", "CATALOGS", "COLUMNPARTITIONSTORAGES", "COLUMNSTORAGES", "CSDLMETADATA",
                    "DELTATABLEMETADATASTORAGES", "DICTIONARYSTORAGES", "EXCLUDEDARTIFACTS", "GENERALSEGMENTMAPSEGMENTMETADATASTORAGES",
                    "HIERARCHYSTORAGES", "PARQUETFILESTORAGES", "PARTITIONSTORAGES", "PROPERTIES", "RELATIONSHIPINDEXSTORAGES", "RELATIONSHIPSTORAGES",
                    "SEGMENTMAPSTORAGES", "SEGMENTSTORAGES", "STORAGEFILES", "STORAGEFOLDERS", "STORAGETABLECOLUMNS", "STORAGETABLECOLUMNSEGMENTS",
                    "STORAGETABLES", "TABLESTORAGES"])
            Never("INFO." + name, "tells how a server keeps a model, and here is none.");

        // What asks for something that models of workbooks do not have.
        foreach (var name in (string[])["CLOSINGBALANCEWEEK", "DATESWTD", "ENDOFWEEK", "NEXTWEEK", "OPENINGBALANCEWEEK", "PREVIOUSWEEK", "STARTOFWEEK", "TOTALWTD"])
            Never(name, "needs a calendar, which says what a week is, and models of workbooks have none.");
        foreach (var name in (string[])["SELECTEDMEASURE", "SELECTEDMEASURENAME", "SELECTEDMEASUREFORMATSTRING", "ISSELECTEDMEASURE"])
            Never(name, "stands in the items of calculation groups only, and models of workbooks have none.");
        Never("EXTERNALMEASURE", "asks another model over a connection.");
        foreach (var name in (string[])["TEXTCONTAINS", "TEXTSIMILARITY"])
            Never(name, "needs an index of words and their stems, which this engine does not make.");

        void Info(string name, string columns, Func<ModelInfo, IEnumerable<(string, ModelValue)[]>>? rows = null, bool restricted = true)
        {
            name = "INFO." + name;
            all.Table(name, restricted ? "[a restriction], [a value], ...2" : "", (b, call) => InfoNode.Of(b, call, columns, rows), true);
        }

        void Never(string name, string why) =>
            all.Special(name, "[a argument], ...", (_, _) => throw new DaxException(DaxError.Missing, $"{name} {why}"), true, true);
    }

    /// <summary>NAMEOF: a name as a text. The parts and marks are those of the tables in its documentation.</summary>
    static ConstantNode NameOf(Binder b, CallSyntax call)
    {
        var (table, column, measure) = b.Meant(call.Arguments[0]!, call);
        var (part, marks) = (Word(1) ?? "FULL", Word(2) ?? "ESCAPED");
        var own = column ?? measure;
        var (first, second) = part switch
        {
            "FULL" => (table!.Name, own),
            "TABLE" => (table!.Name, null),
            "PARENT" when own != null => (table!.Name, null),
            "COLUMN" when column != null => (null, column),
            "MEASURE" when measure != null => (null, measure),
            "SELF" => own == null ? (table!.Name, null) : (null, own),
            "COLUMN" or "MEASURE" or "PARENT" or "CALENDAR" => throw Binder.Wrong($"{call.Arguments[0]} has no {part.ToLowerInvariant()}.", call.Arguments[1]!),
            _ => throw Binder.Wrong("NAMEOF gives TABLE, COLUMN, MEASURE, CALENDAR, FULL, SELF or PARENT.", call.Arguments[1]!),
        };
        var text = marks switch
        {
            "ESCAPED" => (first == null ? "" : $"'{first.Replace("'", "''", StringComparison.Ordinal)}'") + (second == null ? "" : DaxLexer.Bracket(second)),
            "UNESCAPED" when first != null && second != null => throw Binder.Wrong("A table and a column without marks could not be told apart.", call.Arguments[2]!),
            "UNESCAPED" => first ?? second!,
            "MINIMALLYESCAPED" => (first == null ? "" : DaxLexer.Table(first)) + (second == null ? "" : first == null && second.All(c => char.IsLetterOrDigit(c) || c == '_') ? second : DaxLexer.Bracket(second)),
            _ => throw Binder.Wrong("A name is ESCAPED, UNESCAPED or MINIMALLYESCAPED.", call.Arguments[2]!),
        };
        return new ConstantNode(ModelValue.Of(text));

        string? Word(int place) => call.Arguments.Length <= place ? null : b.Word(call.Arguments[place]) ?? throw Binder.Wrong("This is one of the words NAMEOF knows.", call.Arguments[place]!);
    }
}

sealed partial class Binder
{
    /// <summary>What a name stands for as such: its table, and which column or measure of it.</summary>
    public (TableStore? Table, string? Column, string? Measure) Meant(Syntax syntax, CallSyntax call)
    {
        if (syntax is not NameSyntax name)
            throw Wrong($"{call.Name} needs a name.", syntax);
        if (name.Column == null)
            return Table(name) is ModelTableNode table ? (table.Table, null, null) : throw Wrong($"{call.Name} needs a table of the model.", name);
        if (Find(name) is { } column)
            return Means<(TableStore?, string?, string?)>(name, column, (column.Table, column.Name, null));
        if (Program.Find(name.Column) is { } measure && (name.Table == null || DataModel.Same(measure.Home.Name, name.Table)))
            return Means<(TableStore?, string?, string?)>(name, measure, (measure.Home, null, measure.Name));
        throw Wrong($"There is no column or measure {name}.", name);
    }
}

/// <summary>A table with what the model says about itself.</summary>
sealed class InfoNode : TableNode
{
    readonly Func<ModelInfo, IEnumerable<(string, ModelValue)[]>>? rows;
    readonly (int Column, ScalarNode Value)[] sought;
    readonly ScalarNode? query;

    InfoNode(Schema schema, Func<ModelInfo, IEnumerable<(string, ModelValue)[]>>? rows, (int Column, ScalarNode Value)[] sought, ScalarNode? query) : base(schema)
    {
        (this.rows, this.sought, this.query) = (rows, sought, query);
        foreach (var (_, value) in sought)
            Uses(value);
        if (query != null)
            Uses(query);
    }

    /// <param name="columns">The columns, each with the letter of its type.</param>
    public static InfoNode Of(Binder b, CallSyntax call, string columns, Func<ModelInfo, IEnumerable<(string, ModelValue)[]>>? rows)
    {
        var schema = new Schema([.. columns.Split(", ").Select(c => new ColumnInfo(null, c[2..], c[0] switch
        {
            'i' => DaxType.Whole,
            'b' => DaxType.Logical,
            't' => DaxType.Date,
            _ => DaxType.Text,
        }))]);
        if (call.Arguments.Length % 2 != 0)
            throw Binder.Wrong($"{call.Name} needs a value for each name it looks for.", call);
        var sought = new List<(int, ScalarNode)>();
        ScalarNode? query = null;
        for (var i = 0; i < call.Arguments.Length; i += 2)
        {
            var name = DaxFunctions.Text(call.Arguments[i]!, "The name of a restriction");
            var place = Array.FindIndex(schema.Columns, c => DataModel.Same(c.Name, name));
            if (place < 0)
                throw Binder.Wrong($"{call.Name} has no column {name}.", call.Arguments[i]!);
            if (DataModel.Same(name, "QUERY"))
                query = b.Scalar(call.Arguments[i + 1]!, DaxType.Text);
            else
                sought.Add((place, b.Scalar(call.Arguments[i + 1]!, schema.Columns[place].Type)));
        }
        return new InfoNode(schema, rows, [.. sought], query);
    }

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var run = frame.Run;
        var values = Schema.Columns.Select(_ => new List<ModelValue>()).ToArray();
        var wanted = Array.ConvertAll(sought, s => (s.Column, Value: s.Value.Evaluate(frame, filters)));
        var made = new ModelValue[values.Length];
        foreach (var row in rows?.Invoke(new ModelInfo(run, query?.Evaluate(frame, filters).Text)) ?? [])
        {
            run.Step();
            Array.Clear(made);
            foreach (var (name, value) in row)
                made[Array.FindIndex(Schema.Columns, c => c.Name == name)] = value;
            if (Array.Exists(wanted, w => !run.Collation.Equals(made[w.Column], w.Value)))
                continue;
            for (var i = 0; i < made.Length; i++)
                values[i].Add(made[i]);
        }
        return new TableValue(run.Fits(values[0].Count), [.. values.Select(v => ValueVector.Of([.. v], run.Collation))], []);
    }
}

/// <summary>COLUMNSTATISTICS: what is in the columns of the model.</summary>
sealed class StatisticsNode : TableNode
{
    public StatisticsNode() : base(new Schema([new ColumnInfo(null, "Table Name", DaxType.Text), new ColumnInfo(null, "Column Name", DaxType.Text), new ColumnInfo(null, "Min", DaxType.Variant),
        new ColumnInfo(null, "Max", DaxType.Variant), new ColumnInfo(null, "Cardinality", DaxType.Whole), new ColumnInfo(null, "Max Length", DaxType.Whole)])) => See(new Sight(Everything, ColumnSet.None));

    public override TableValue Evaluate(Frame frame, FilterContext filters)
    {
        var run = frame.Run;
        if (filters.Filters.Length > 0)
            throw new DaxException(DaxError.Value, "COLUMNSTATISTICS tells about whole columns; nothing may be filtered.");
        var rows = new List<ModelValue[]>();
        foreach (var column in run.Store.Tables.Where(t => t.Table != null).SelectMany(t => t.Columns))
        {
            run.Step();
            var there = new bool[column.Values.Length];
            foreach (var code in column.Codes)
                there[code] = true;
            var (least, most, length, count) = (0, 0, 0, 0);
            var ranks = column.Type == DaxType.Binary ? null : column.Ranks;
            for (var code = 0; code < there.Length; code++)
            {
                if (!there[code])
                    continue;
                count++;
                // A blank counts, but is no least value.
                if (code == 0)
                    continue;
                if (column.Type == DaxType.Text)
                    length = Math.Max(length, column.Values[code].Text.Length);
                if (ranks == null)
                    continue;
                if (least == 0 || ranks[code] < ranks[least])
                    least = code;
                if (most == 0 || ranks[code] > ranks[most])
                    most = code;
            }
            rows.Add([column.Table.Name, column.Name, column.Values[least], column.Values[most], count, column.Type == DaxType.Text ? length : default(ModelValue)]);
        }
        return new TableValue(rows.Count, [.. Enumerable.Range(0, 6).Select(i => ValueVector.Of([.. rows.Select(r => r[i])], run.Collation))], []);
    }
}

/// <summary>The rows of the INFO functions. Things are numbered in the order of the model: itself, its tables, their columns and so on.</summary>
/// <param name="query">For what formulas need: a query that is asked about instead of the model's own formulas.</param>
sealed class ModelInfo(Run run, string? query)
{
    readonly DataModel model = run.Store.Model;
    readonly Program program = new(run.Store);
    readonly Dictionary<object, long> numbers = new(ReferenceEqualityComparer.Instance);

    // Numbers the object model for tables gives to kinds.
    const int Ready = 1, SemanticError = 5, SyntaxError = 9, Import = 0, OneDirection = 1, Automatic = 1;

    /// <summary>The number of a thing; blank for none.</summary>
    ModelValue Id(object? thing)
    {
        if (thing == null)
            return default;
        if (numbers.Count == 0)
        {
            object[] all = [model, .. model.Tables, .. model.Tables.SelectMany(t => t.Columns), .. model.Measures, .. model.Measures.Select(m => m.Kpi).OfType<ModelKpi>(),
                .. model.Tables.SelectMany(t => t.Hierarchies), .. model.Tables.SelectMany(t => t.Hierarchies).SelectMany(h => h.Levels), .. model.Relationships];
            foreach (var one in all)
                numbers.TryAdd(one, numbers.Count + 1);
        }
        return numbers.TryGetValue(thing, out var number) ? number : default(ModelValue);
    }

    static ModelValue Said(string? text) => string.IsNullOrEmpty(text) ? default : ModelValue.Of(text);

    public IEnumerable<(string, ModelValue)[]> Model() =>
        [[("ID", Id(model)), ("Name", "Model"), ("DefaultMode", Import), ("Culture", run.Culture.RegionName), ("ForceUniqueNames", false), ("DiscourageImplicitMeasures", false)]];

    public IEnumerable<(string, ModelValue)[]> Cultures() => [[("ID", Id(model)), ("ModelID", Id(model)), ("Name", run.Culture.RegionName)]];

    public IEnumerable<(string, ModelValue)[]> Tables() => model.Tables.Select(t => ((string, ModelValue)[])[("ID", Id(t)), ("ModelID", Id(model)), ("Name", t.Name), ("DataCategory", Said(t.DateColumn == null ? null : "Time")),
        ("Description", Said(t.Description)), ("IsHidden", t.Hidden), ("ShowAsVariationsOnly", false), ("IsPrivate", false), ("ExcludeFromModelRefresh", false), ("SystemManaged", false)]);

    public IEnumerable<(string, ModelValue)[]> Columns() => model.Tables.SelectMany(t => t.Columns).Select(c =>
    {
        var made = c.Formula == null && c.Table.Formula != null;
        return ((string, ModelValue)[])[("ID", Id(c)), ("TableID", Id(c.Table)), (made ? "InferredName" : "ExplicitName", c.Name), ("ExplicitDataType", c.Formula != null || made ? Automatic : Number(c.Type)),
            ("InferredDataType", Number(c.Type)), ("DataCategory", Said(c.Category)), ("Description", Said(c.Description)), ("IsHidden", c.Hidden), ("State", Ready), ("IsUnique", IsUnique(c)), ("IsKey", c.Table.DateColumn == c),
            ("IsNullable", true), ("Type", c.Formula != null ? 2 : made ? 4 : 1), ("SourceColumn", Said(c.Formula != null || c.Table.Connection == null ? null : c.Name)), ("Expression", Said(c.Formula)),
            ("FormatString", Said(c.Format)), ("IsAvailableInMDX", true), ("SortByColumnID", Id(c.SortBy))];
    });

    public IEnumerable<(string, ModelValue)[]> Partitions() => model.Tables.Select(t => ((string, ModelValue)[])[("ID", Id(t)), ("TableID", Id(t)), ("Name", t.Name), ("DataSourceID", Source(t)),
        ("QueryDefinition", Said(t.Formula ?? t.Source)), ("State", Ready), ("Type", t.Formula != null ? 2 : 1), ("Mode", Import)]);

    ModelValue Source(ModelTable table) => table.Connection == null ? default : ModelValue.Of(1L + Connections().ToList().FindIndex(c => DataModel.Same(c, table.Connection)));

    IEnumerable<string> Connections() => model.Tables.Select(t => t.Connection).OfType<string>().Distinct(StringComparer.OrdinalIgnoreCase);

    public IEnumerable<(string, ModelValue)[]> Sources() => Connections().Select((name, i) => ((string, ModelValue)[])[("ID", i + 1), ("ModelID", Id(model)), ("Name", name)]);

    public IEnumerable<(string, ModelValue)[]> Measures() => model.Measures.Select(m =>
    {
        var error = Error(m);
        return ((string, ModelValue)[])[("ID", Id(m)), ("TableID", Id(m.Table)), ("Name", m.Name), ("Description", Said(m.Description)), ("DataType", Number(Type(m))), ("Expression", m.Formula),
            ("FormatString", Said(m.Format)), ("IsHidden", m.Hidden), ("State", error == null ? Ready : error.Error == DaxError.Syntax ? SyntaxError : SemanticError), ("KPIID", Id(m.Kpi)), ("IsSimpleMeasure", m.Implicit),
            ("ErrorMessage", Said(error?.Message))];
    });

    public IEnumerable<(string, ModelValue)[]> Kpis() => model.Measures.Where(m => m.Kpi != null).Select(m => ((string, ModelValue)[])[("ID", Id(m.Kpi)), ("MeasureID", Id(m)), ("TargetExpression", Said(m.Kpi!.Target)),
        ("TargetFormatString", Said(m.Kpi.TargetFormat)), ("StatusGraphic", Said(m.Kpi.StatusPicture)), ("StatusExpression", Said(m.Kpi.Status)), ("TrendGraphic", Said(m.Kpi.TrendPicture)), ("TrendExpression", Said(m.Kpi.Trend))]);

    public IEnumerable<(string, ModelValue)[]> Hierarchies() => model.Tables.SelectMany(t => t.Hierarchies).Select(h => ((string, ModelValue)[])[("ID", Id(h)), ("TableID", Id(h.Table)), ("Name", h.Name),
        ("Description", Said(h.Description)), ("IsHidden", h.Hidden), ("State", Ready)]);

    public IEnumerable<(string, ModelValue)[]> Levels() => model.Tables.SelectMany(t => t.Hierarchies).SelectMany(h => h.Levels.Select((l, i) => ((string, ModelValue)[])[("ID", Id(l)), ("HierarchyID", Id(h)), ("Ordinal", i),
        ("Name", l.Name), ("ColumnID", Id(l.Column))]));

    public IEnumerable<(string, ModelValue)[]> Relationships() => model.Relationships.Select(r => ((string, ModelValue)[])[("ID", Id(r)), ("ModelID", Id(model)), ("Name", r.ToString()), ("IsActive", r.Active), ("Type", 1),
        ("CrossFilteringBehavior", OneDirection), ("RelyOnReferentialIntegrity", false), ("FromTableID", Id(r.From.Table)), ("FromColumnID", Id(r.From)), ("FromCardinality", 2), ("ToTableID", Id(r.To.Table)),
        ("ToColumnID", Id(r.To)), ("ToCardinality", 1), ("State", Ready), ("SecurityFilteringBehavior", OneDirection)]);

    /// <summary>The functions this engine calculates, with what they take: kind and name of each argument, those in brackets may be missing.</summary>
    public static IEnumerable<(string, ModelValue)[]> Functions() => DaxFunctions.Every.OrderBy(f => f.Name, StringComparer.Ordinal).Select(f => ((string, ModelValue)[])[("FUNCTION_NAME", f.Name),
        ("PARAMETER_LIST", string.Join(", ", f.Arguments.Select(a => a.Optional ? $"[{a.Name}]" : a.Name)) + (f.Repeats > 0 ? ", ..." : "")), ("ORIGIN", f.GivesTable ? 3 : 4),
        ("CAPTION", f.Name)]);

    /// <summary>
    /// What formulas need. Kinds have the names Excel's engine gives them in DISCOVER_CALC_DEPENDENCY, which goes further down: it also names what
    /// it keeps for a column (HIERARCHY) and for a relationship. For a query it says all that is needed, for a formula what stands in it.
    /// </summary>
    public IEnumerable<(string, ModelValue)[]> Needs()
    {
        foreach (var (owner, text, item) in model.Needs(query))
        {
            yield return [("DATABASE_NAME", "Model"), ("OBJECT_TYPE", owner == null ? "QUERY" : Kind(owner)), ("TABLE", owner == null ? default : Home(owner)), ("OBJECT", owner == null ? default : Name(owner)), ("EXPRESSION", text),
                ("REFERENCED_OBJECT_TYPE", Kind(item)), ("REFERENCED_TABLE", Home(item)), ("REFERENCED_OBJECT", Name(item)), ("REFERENCED_EXPRESSION", Said(Formula(item))), ("QUERY", Said(query))];
        }

        static ModelValue Kind(object item) => item switch
        {
            ModelMeasure => "MEASURE",
            ModelColumn { Formula: not null } => "CALC_COLUMN",
            ModelColumn => "COLUMN",
            ModelTable { Formula: not null } => "CALC_TABLE",
            _ => "TABLE",
        };

        static ModelValue Home(object item) => ((item as ModelMeasure)?.Table ?? (item as ModelColumn)?.Table ?? (ModelTable)item).Name;

        static ModelValue Name(object item) => (item as ModelMeasure)?.Name ?? (item as ModelColumn)?.Name ?? ((ModelTable)item).Name;

        static string? Formula(object item) => (item as ModelMeasure)?.Formula ?? (item as ModelColumn)?.Formula ?? (item as ModelTable)?.Formula;
    }

    // ---- The same with names in the place of numbers. Of the names of types only "Text" and "Variant" stand in the documentation.

    public IEnumerable<(string, ModelValue)[]> TableNames() => model.Tables.Select(t => ((string, ModelValue)[])[("ID", Id(t)), ("Name", t.Name), ("Model", "Model"), ("DataCategory", Said(t.DateColumn == null ? null : "Time")),
        ("Description", Said(t.Description)), ("IsHidden", t.Hidden), ("StorageMode", "Import"), ("Expression", Said(t.Formula)), ("ShowAsVariationOnly", false), ("IsPrivate", false)]);

    public IEnumerable<(string, ModelValue)[]> ColumnNames() => model.Tables.SelectMany(t => t.Columns).Select(c => ((string, ModelValue)[])[("ID", Id(c)), ("Name", c.Name), ("Table", c.Table.Name),
        ("DataType", Written(DaxTypes.Of(c.Type))), ("DataCategory", Said(c.Category)), ("Description", Said(c.Description)), ("IsHidden", c.Hidden), ("IsUnique", IsUnique(c)), ("IsKey", c.Table.DateColumn == c), ("IsNullable", true),
        ("Type", c.Formula != null ? "Calculated" : c.Table.Formula != null ? "CalculatedTableColumn" : "Data"), ("SourceColumn", Said(c.Formula != null || c.Table.Connection == null ? null : c.Name)), ("Expression", Said(c.Formula)),
        ("FormatString", Said(c.Format)), ("IsAvailableInMDX", true), ("SortByColumn", Said(c.SortBy?.Name))]);

    public IEnumerable<(string, ModelValue)[]> MeasureNames() => model.Measures.Select(m => ((string, ModelValue)[])[("ID", Id(m)), ("Name", m.Name), ("Table", m.Table.Name), ("Description", Said(m.Description)),
        ("DataType", Written(Type(m))), ("Expression", m.Formula), ("FormatString", Said(m.Format)), ("IsHidden", m.Hidden), ("State", Error(m) switch { null => "Ready", { Error: DaxError.Syntax } => "SyntaxError", _ => "SemanticError" }),
        ("KPIID", Id(m.Kpi)), ("IsSimpleMeasure", m.Implicit)]);

    public IEnumerable<(string, ModelValue)[]> RelationshipNames() => model.Relationships.Select(r => ((string, ModelValue)[])[("ID", Id(r)), ("Name", r.ToString()),
        ("Relationship", $"{DaxLexer.Table(r.From.Table.Name)}{DaxLexer.Bracket(r.From.Name)} *-->1 {DaxLexer.Table(r.To.Table.Name)}{DaxLexer.Bracket(r.To.Name)}"), ("Model", "Model"), ("IsActive", r.Active),
        ("CrossFilteringBehavior", "OneDirection"), ("RelyOnReferentialIntegrity", false), ("FromTable", r.From.Table.Name), ("FromColumn", r.From.Name), ("FromCardinality", "Many"), ("ToTable", r.To.Table.Name), ("ToColumn", r.To.Name),
        ("ToCardinality", "One"), ("State", "Ready"), ("SecurityFilteringBehavior", "OneDirection")]);

    bool IsUnique(ModelColumn column) => run.Store.Column(column).IsKey;

    DaxType Type(ModelMeasure measure)
    {
        try
        {
            return program.Find(measure.Name)!.Body(program).Scalar.Type;
        }
        catch (DaxException)
        {
            return DaxType.Variant;
        }
    }

    DaxException? Error(ModelMeasure measure)
    {
        try
        {
            program.Find(measure.Name)!.Body(program);
            return null;
        }
        catch (DaxException e)
        {
            return e;
        }
    }

    static ModelValue Number(ModelType type) => Number(DaxTypes.Of(type));

    static ModelValue Number(DaxType type) => type switch
    {
        DaxType.Text => 2,
        DaxType.Whole => 6,
        DaxType.Decimal => 8,
        DaxType.Date => 9,
        DaxType.Currency => 10,
        DaxType.Logical => 11,
        DaxType.Binary => 17,
        DaxType.Variant => 20,
        _ => 19,
    };

    static ModelValue Written(DaxType type) => type switch
    {
        DaxType.Text => "Text",
        DaxType.Whole => "Integer",
        DaxType.Decimal => "Number",
        DaxType.Date => "DateTime",
        DaxType.Currency => "Currency",
        DaxType.Logical => "Boolean",
        DaxType.Binary => "Binary",
        _ => "Variant",
    };
}
