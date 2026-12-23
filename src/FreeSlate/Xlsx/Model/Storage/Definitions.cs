using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Model.Storage;

/// <summary>
/// Makes the definitions of a model's objects as Excel's engine writes them for tables of the workbook ([MS-SSAS] 2.2.4.2.2 describes what may
/// stand in them): with all that is the same in every model. What a table of its own has to say is put into them by <see cref="ModelWriter"/>.
/// </summary>
static partial class Definitions
{
    const string Schemas = "http://schemas.microsoft.com/analysisservices/", Files = Schemas + "2003/ext", Schema = "http://www.w3.org/2001/XMLSchema", InstanceName = Schema + "-instance";

    static readonly XNamespace Engine = Schemas + "2003/engine", Instance = InstanceName;

    /// <summary>The later versions of the format: each has two namespaces of its own.</summary>
    static readonly Dictionary<string, XNamespace> Versions = new((
        from version in new (string Year, int Number)[] { ("2003", 2), ("2008", 100), ("2010", 200), ("2011", 300), ("2012", 400), ("2012", 410), ("2013", 500) }
        from twice in new[] { false, true }
        select KeyValuePair.Create(twice ? $"ddl{version.Number}_{version.Number}" : $"ddl{version.Number}",
            (XNamespace)$"{Schemas}{version.Year}/engine/{version.Number}{(twice ? "/" + version.Number.ToString(CultureInfo.InvariantCulture) : "")}")));

    /// <summary>What the engine calls the member that stands where a model has no measure.</summary>
    public const string NoMeasure = "__No measures defined";

    /// <summary>The statements every script begins with.</summary>
    const string FirstCommand =
        $"CALCULATE; \nCREATE MEMBER CURRENTCUBE.Measures.[{NoMeasure}] AS 1, VISIBLE = 0; \nALTER CUBE CURRENTCUBE UPDATE DIMENSION Measures, Default_Member = [{NoMeasure}]; ";

    /// <summary>A name with the version it came with: "ddl200:ProcessingState".</summary>
    public static XName Name(string name) => name.IndexOf(':') is > 0 and var colon ? Versions[name[..colon]] + name[(colon + 1)..] : Engine + name;

    public static XElement New(string name, params ReadOnlySpan<object> content)
    {
        var element = new XElement(Name(name));
        foreach (var part in content)
            element.Add(part);
        return element;
    }

    /// <summary>An element that says of which type it is: a binding, a dimension of a measure group.</summary>
    public static XElement Typed(string name, string type, params ReadOnlySpan<object> content)
    {
        var element = New(name, content);
        element.SetAttributeValue(Instance + "type", type);
        return element;
    }

    /// <summary>
    /// Adds elements told in a row: "Visible=true Collation" adds one with a value and one without; "StorageMode@ddl200_200=InMemory" one whose
    /// value is of a later version.
    /// </summary>
    public static XElement With(this XElement to, string elements)
    {
        foreach (var part in elements.Split(' '))
        {
            var equals = part.IndexOf('=');
            var name = equals < 0 ? part : part[..equals];
            var at = name.IndexOf('@');
            var element = new XElement(Name(at < 0 ? name : name[..at]));
            if (at >= 0)
                element.SetAttributeValue("valuens", name[(at + 1)..]);
            if (equals >= 0)
                element.Add(part[(equals + 1)..]);
            to.Add(element);
        }
        return to;
    }

    public static XElement And(this XElement to, params ReadOnlySpan<XElement> elements)
    {
        foreach (var element in elements)
            to.Add(element);
        return to;
    }

    /// <summary>The document of an object: the numbers of the objects it is in, from the database on, then the object.</summary>
    public static XElement Document(XElement defined, params ReadOnlySpan<string> parents)
    {
        var document = new XElement(Engine + "Load");
        foreach (var (prefix, address) in Versions)
            document.SetAttributeValue(XNamespace.Xmlns + prefix, address.NamespaceName);
        document.SetAttributeValue(XNamespace.Xmlns + "xsd", Schema);
        document.SetAttributeValue(XNamespace.Xmlns + "xsi", InstanceName);
        if (parents.Length > 0)
        {
            var parent = New("ParentObject");
            for (var i = 0; i < parents.Length; i++)
                parent.Add(New(i switch { 0 => "DatabaseID", 1 => "CubeID", _ => "MeasureGroupID" }, parents[i]));
            document.Add(parent);
        }
        document.Add(New("ObjectDefinition", defined));
        return document;
    }

    public static string Time(DateTime time) => time.ToString("yyyy-MM-ddTHH:mm:ss.ffffff", CultureInfo.InvariantCulture);

    /// <summary>What every object begins with.</summary>
    static XElement Object(string kind, string name, string id, int version, DateTime now, string files = "") =>
        New(kind, New("Name", name), New("ID", id)).With(string.Create(CultureInfo.InvariantCulture,
            $"CreatedTimestamp={Time(now)} LastSchemaUpdate={Time(now)} ObjectVersion={version} ObjectID={Backup.NewId()} Ordinal=0 PersistLocation=0 System=false")).And(files.Length > 0 ? New("DataFileList", files) : New("DataFileList"), New("Description"));

    /// <summary>
    /// The note with the formula of a table a formula gives. Excel has no such tables: it finds one with values whose rows come from nowhere, and
    /// leaves the note alone.
    /// </summary>
    public const string TableFormula = "FreeSlate.Formula";

    /// <summary>A note Excel makes about an object: a name with a text or an element.</summary>
    public static XElement Note(string name, object value) => New("Annotation", New("Name", name), New("Value", value));

    static XElement Errors() => New("ErrorConfiguration").With("KeyErrorLimit=0 KeyErrorLogFile KeyErrorAction=ConvertToUnknown KeyErrorLimitAction=StopProcessing " +
        "KeyDuplicate=ReportAndStop KeyNotFound=IgnoreError NullKeyConvertedToUnknown=IgnoreError NullKeyNotAllowed=ReportAndStop");

    static XElement Caching() => New("ProactiveCaching").With("SilenceInterval=-PT1S Latency=-PT1S SilenceOverrideInterval=-PT1S ForceRebuildInterval=-PT1S Enabled=false " +
        "AggregationStorage=Regular OnlineMode=Immediate").And(Typed("Source", "ProactiveCachingInheritedBinding").With("NotificationTechnique=Client"));

    public static XElement Database(string id, int language, DateTime now) =>
        Document(Object("Database", "Microsoft_SQLServer_AnalysisServices", id, 0, now, ModelKey.FileName)
            .And(New("Annotations", Note("ClientCompatibilityLevel", "300")))
            .With($"LastProcessed={Time(now)} AggregationPrefix Language={language} Collation ddl400:DefaultCollationVersion=100 Visible=true MasterDataSourceID ProcessingPriority=0 " +
                  "ddl200_200:StorageEngineUsed=InMemory ddl200:CompatibilityLevel=1103 Translations")
            .And(New("DataSourceImpersonationInfo").With("ImpersonationMode=Default Account")).With("DataVersion=0"));

    public static XElement Cube(string database, int language, DateTime now) =>
        Document(Object("Cube", "Model", "Model", 0, now)
            .And(New("Annotations", Note("DefaultMeasure", NoMeasure)))
            .With($"LastProcessed=1699-12-31T00:00:00 Language={language} Collation DefaultMeasure Visible=true AggregationPrefix StorageMode@ddl200_200=InMemory ProcessingMode=Regular " +
                  "ProcessingPriority=0 ScriptCacheProcessingMode=Regular ScriptErrorHandlingMode=IgnoreNone StorageLocation EstimatedRows=0")
            .And(Caching()).With("Translations Dimensions Kpis Actions StructureVersion=0 DataVersion=-1 CalcVersion=0 LastBindingChange=1601-01-01T00:00:00 " +
                  $"LastUpdate={Time(now)} MeasureGroupFileList PerspectiveFileList AssemblyFileList=MdxScript.0.scr.xml PermissionFileList"), database);

    /// <summary>How the cube shows a table; its columns are added to Attributes.</summary>
    public static XElement CubeDimension(string id, string name) =>
        New("Dimension", New("ID", id), New("Name", name), New("DimensionID", id))
            .With("Visible=true HierarchyUniqueNameStyle=IncludeDimensionName MemberUniqueNameStyle=Native AllMemberAggregationUsage=Default Translations Attributes Hierarchies");

    /// <summary>How the cube shows a column.</summary>
    public static XElement CubeAttribute(string id) =>
        New("Attribute", New("AttributeID", id)).With("AggregationUsage=Default AttributeHierarchyEnabled=true AttributeHierarchyVisible=true AttributeHierarchyOptimizedState=FullyOptimized");

    public static XElement CubeHierarchy(string id) =>
        New("Hierarchy", New("HierarchyID", id)).With("Enabled=true Visible=true OptimizedState=FullyOptimized");

    public static XElement Script(string database, DateTime now) =>
        Document(Object("MdxScript", "MdxScript", "MdxScript", 0, now).With("DefaultScript=true")
            .And(New("Commands", New("Command", New("Text", FirstCommand)))).With("CalculationProperties"), database, "Model");

    /// <summary>A table: the object that has its columns.</summary>
    public static XElement Dimension(string database, string id, string name, int language, DateTime now) =>
        Document(Object("Dimension", name, id, 1, now)
            .With($"LastProcessed={Time(now)} EstimatedSize=0 MiningModelID Type=Regular UnknownMember@ddl200_200=AutomaticNull MdxMissingMemberMode=Default ddl300:StringStoresCompatibilityLevel=1050 " +
                  "ddl300:InternalStringStoresCompatibilityLevel=1050 ddl300:CurrentStringStoresCompatibilityLevel=1050 ddl300:ProcessingState=Processed")
            .And(Errors()).With($"StorageMode@ddl200_200=InMemory CurrentStorageMode@ddl200_200=InMemory ProcessingPriority=0 WriteEnabled=false DependsOnDimensionID Language={language} " +
                  "Collation UnknownMemberName=Unknown ProcessingMode=Regular OrderByKey=false AttributeAllMemberName")
            .And(Caching()).With("UnknownMemberTranslations AttributeAllMemberTranslations Translations Attributes Hierarchies StructureVersion=0 DataIDVersion=1 IncDataIDVersion=1 " +
                  "CacheVersion=1 DataVersion=0 LastBindingChange=1601-01-01T00:00:00 PermissionFileList"), database);

    /// <summary>A column of a table.</summary>
    /// <param name="type">The engine's name of the type of its values; null for the column that numbers the rows.</param>
    /// <param name="from">For a table a query fills, the table and the column the query gives.</param>
    /// <param name="formula">For a calculated column the formula that gives its values.</param>
    public static XElement Attribute(string id, string name, string? type, (string Table, string Column)? from = null, string? formula = null)
    {
        var attribute = New("Attribute", New("Name", name), New("ID", id)).With("Description");
        attribute.With(type != null ? "Type=Regular Usage=Regular" : "Type@ddl200_200=RowNumber Usage=Key");
        attribute.With("EstimatedCount=0 DiscretizationMethod=None DiscretizationBucketCount=0 OrderBy=Key InstanceSelection=None DefaultMember OrderByAttributeID NamingTemplate " +
            $"MembersWithData=NonLeafDataVisible MembersWithDataCaption MemberNamesUnique=false KeyUniquenessGuarantee=false IsAggregatable=true AttributeHierarchyEnabled=true " +
            $"AttributeHierarchyVisible={(type != null ? "true" : "false")} AttributeHierarchyOrdered=true AttributeHierarchyOptimizedState=FullyOptimized AttributeHierarchyDisplayFolder " +
            "ddl300:AttributeHierarchyProcessingState=Processed GroupingBehavior=EncourageGrouping ddl200:ProcessingState=Processed");
        if (formula != null)
            attribute.Add(Inferred(type!));
        // The size of a value is told only where it is always the same or, for bytes, as a limit.
        XElement key = type == null ? RowNumberKey() : formula != null ? Calculated("KeyColumn", formula) : from is { } source ? Bound("KeyColumn", type, "Preserve", source) : Values("KeyColumn", type, type == "Binary" ? LongestBytes : 0, "Preserve"),
            caption = type == null ? Values("NameColumn", "WChar", 4, "ZeroOrBlank").And(Typed("Source", "ddl200_200:RowNumberBinding"))
                : formula != null ? Calculated("NameColumn", formula)
                : from is { } same ? Bound("NameColumn", type, "ZeroOrBlank", same) : type == "Binary" ? Values("NameColumn", type, LongestBytes, "ZeroOrBlank") : Values("NameColumn", "WChar", 0, "ZeroOrBlank");
        return attribute.And(New("KeyColumns", key), caption).With("Translations NamingTemplateTranslations AttributeRelationships");
    }

    /// <summary>The type of a calculated column, which the engine finds out by the formula and tells apart from the values.</summary>
    public static XElement Inferred(string type) => New("ddl200:InferredDatatype", type);

    /// <summary>What the values of a calculated column are ("KeyColumn") or the texts they are shown as ("NameColumn"): what its formula gives.</summary>
    static XElement Calculated(string name, string formula) =>
        Values(name, name == "NameColumn" ? "WChar" : "Empty", 0, "Automatic").And(Typed("Source", "ddl200_200:ExpressionBinding", New("Expression", formula)));

    /// <summary>The most bytes a value may have.</summary>
    const int LongestBytes = 67_108_864;

    /// <summary>What values are: those a column has ("KeyColumn") or the texts they are shown as ("NameColumn").</summary>
    static XElement Values(string name, string type, int size, string blanks) =>
        New(name).With(string.Create(CultureInfo.InvariantCulture, $"DataType={type} DataSize={size} NullProcessing={blanks} Collation Format"));

    static XElement RowNumberKey() => Values("KeyColumn", "Integer", 4, "Error").And(Typed("Source", "ddl200_200:RowNumberBinding"));

    /// <summary>That a column belongs to a row, as the column that numbers the rows says of every other.</summary>
    public static XElement AttributeRelationship(string id, string name) =>
        New("AttributeRelationship", New("AttributeID", id), New("Name", name)).With("RelationshipType=Flexible Cardinality=Many Optionality=Mandatory OverrideBehavior=None Translations");

    /// <summary>That a column is sorted by another, as the column says of the other.</summary>
    public static XElement SortedBy(string id, string name) =>
        New("AttributeRelationship", New("AttributeID", id), New("Name", $"[{name}]")).With("RelationshipType=Flexible Cardinality=Many Optionality=Mandatory OverrideBehavior=Strong Visible=false Translations");

    public static XElement Hierarchy(string id, string name) =>
        New("Hierarchy", New("Name", name), New("ID", id)).With("Description ddl300:ProcessingState=Processed ddl300:StructureType=Unnatural ddl300:RaggedHoleState=None DisplayFolder AllMemberName=All " +
            "MemberNamesUnique=false AllowDuplicateNames=true ddl2:MemberKeysUnique=NotUnique AllMemberTranslations Translations Levels");

    public static XElement Level(string id, string name, string column) =>
        New("Level", New("Name", name), New("ID", id)).With("Description").And(New("SourceAttributeID", column)).With("HideMemberIf=Never Translations");

    public static XElement Relationship(string id, (string Table, string Column) many, (string Table, string Column) one) =>
        New("ddl300_300:Relationship", New("ID", id)).With("Visible=true ddl300:ProcessingState=Processed").And(End("From", "Many", many), End("To", "One", one));

    static XElement End(string which, string multiplicity, (string Table, string Column) column) =>
        New($"ddl300_300:{which}RelationshipEnd").With($"Role ddl300_300:Multiplicity={multiplicity}")
            .And(New("DimensionID", column.Table), New("Attributes", New("Attribute", New("AttributeID", column.Column))));

    /// <summary>What counts the rows of a table and tells which tables it is related to.</summary>
    /// <param name="count">What the measure that counts them is called.</param>
    /// <param name="query">Whether a query fills the table.</param>
    public static XElement MeasureGroup(string database, string id, string name, string count, bool query, DateTime now) =>
        Document(Object("MeasureGroup", name, id, 0, now)
            .With($"LastProcessed={Time(now)} Type=Regular DataAggregation=DataAndCacheAggregatable AggregationPrefix StorageMode@ddl200_200=InMemory ProcessingPriority=0 StorageLocation " +
                  "IgnoreUnrelatedDimensions=true EstimatedRows=0")
            .And(Errors()).With("ProcessingMode=Regular")
            .And(Caching(), New("Measures", New("Measure", New("Name", count), New("ID", id))
                    .With("Description AggregateFunction=Count DataType=BigInt Visible=false MeasureExpression DisplayFolder FormatString BackColor ForeColor FontName FontSize FontFlags")
                    .And(Values("Source", "BigInt", 8, "Automatic").And(Typed("Source", "RowBinding", New("TableID", query ? XmlConvert.EncodeLocalName(id) : "TableID")))).With("Translations")),
                New("Dimensions", Typed("Dimension", "DegenerateMeasureGroupDimension", New("Attributes")).With("ddl200_200:ShareDimensionStorage=Shared").And(New("CubeDimensionID", id))))
            .With($"Translations StructureVersion=0 CacheVersion=1 DataVersion=0 LastBindingChange=1601-01-01T00:00:00 AggregationDesignFileList").And(New("PartitionFileList", id + ".1.prt.xml")),
            database, "Model");

    /// <summary>What the names of the measures begin with that count the rows of tables.</summary>
    public const string Count = "__XL_Count ";

    /// <summary>How a measure group shows a column of a table; null for the type stands for the column that numbers the rows.</summary>
    /// <param name="one">Whether rows of other tables look for its values, so that a blank is an error.</param>
    /// <param name="own">For the column that numbers the rows of the group's own table, what the group calls the table.</param>
    /// <param name="from">For a table a query fills, the table and the column the query gives.</param>
    /// <param name="formula">For a calculated column the formula that gives its values.</param>
    public static XElement GroupAttribute(string id, string? type, bool one, string? own = null, (string Table, string Column)? from = null, string? formula = null)
    {
        var blanks = one ? "Error" : "Preserve";
        var key = formula != null ? Calculated("KeyColumn", formula) : type != null ? from is { } source ? Bound("KeyColumn", type, blanks, source) : Values("KeyColumn", type, 0, blanks)
            : own != null ? Values("KeyColumn", "Integer", 0, "Automatic").And(From(own, id)) : RowNumberKey();
        return New("Attribute", New("AttributeID", id), New("Type", type == null && own != null ? "Granularity" : "Regular")).With("Enabled=true").And(New("KeyColumns", key));
    }

    /// <summary>How a measure group shows a table its own is related to.</summary>
    /// <param name="through">The table the relationship leads from, and its column.</param>
    /// <param name="relationship">The number of the relationship; null where it leads from another table than the group's own.</param>
    public static XElement Reference(string table, string through, string column, string? relationship)
    {
        var reference = Typed("Dimension", "ReferenceMeasureGroupDimension", New("Attributes"), New("IntermediateCubeDimensionID", through), New("IntermediateGranularityAttributeID", column))
            .With($"Materialization={(relationship != null ? "Regular" : "Indirect")} ddl200:ProcessingState=Processed");
        if (relationship != null)
            reference.Add(New("ddl300:RelationshipID", relationship));
        return reference.And(New("CubeDimensionID", table));
    }

    /// <summary>Where the rows of a table come from: for a table of the workbook this says nothing, Excel knows by the connection.</summary>
    public static XElement Partition(string database, string id, string name, DateTime now) =>
        Document(Object("Partition", name, id, 1, now)
            .With($"DataVersion=1 LastBindingChange=1601-01-01T00:00:00 LastProcessed={Time(now)} Type=Data AggregationPrefix StorageMode@ddl200_200=InMemory CurrentStorageMode@ddl200_200=InMemory " +
                  "ddl300:StringStoresCompatibilityLevel=1050 ddl300:InternalStringStoresCompatibilityLevel=1050 ddl300:CurrentStringStoresCompatibilityLevel=1050 ProcessingMode=Regular ProcessingPriority=0 " +
                  "StorageLocation RemoteDataSourceID Slice EstimatedRows=0 AggregationDesignID")
            .And(Caching()).With("EstimatedSize=0 CacheVersion=1"), database, "Model", id);

    /// <summary>The file info.*.xml of a partition: which versions of its data there are.</summary>
    public static byte[] PartitionInfo() => Info("Partition", "DataVersion=1 RigidAggVersion=-1 FlexAggVersion=-1 DataIndexVersion=-1 RigidIndexVersion=-1 FlexIndexVersion=-1", 0);

    /// <summary>
    /// The file info.*.xml of a table: which versions of its data there are, and for each column, that of the rows' numbers too, a place in an
    /// older kind of storage, which is empty.
    /// </summary>
    public static byte[] DimensionInfo(int columns) => Info("Dimension", "DataVersion=0 IndexVersion=0 DecodeStoreVersion=-1 LevelStoreVersion=-1", columns);

    static byte[] Info(string kind, string elements, int columns)
    {
        var text = new StringBuilder();
        text.Append($"<{kind} xmlns=\"{Files}\" xmlns:xsd=\"{Schema}\" xmlns:xsi=\"{InstanceName}\">");
        Add(elements);
        if (columns > 0)
        {
            text.Append("<Properties>");
            for (var column = 0; column < columns; column++)
            {
                text.Append("<Property>");
                Add("ParentChild=false");
                text.Append("<MapDataset>");
                Add("m_cbOffsetHeader=9223372036854775808 m_cbOffsetData=9223372036854775808 m_cRecord=0 m_cSegment=0 m_mskFormat=269484288 m_cbHeader=0 m_cPath=0 m_cData=0 m_cSegmentIndex=4294967295 MapDataIndices MinMaxValues");
                text.Append("</MapDataset>");
                Add("Depth=0 Balanced=false HasHoles=false");
                text.Append("</Property>");
            }
            text.Append("</Properties>");
        }
        return Encoding.UTF8.GetBytes(text.Append($"</{kind}>").ToString());

        void Add(string parts)
        {
            foreach (var part in parts.Split(' '))
            {
                if (part.IndexOf('=') is > 0 and var equals)
                    text.Append('<').Append(part, 0, equals).Append('>').Append(part, equals + 1, part.Length - equals - 1).Append("</").Append(part, 0, equals).Append('>');
                else
                    text.Append('<').Append(part).Append("/>");
            }
        }
    }
}
