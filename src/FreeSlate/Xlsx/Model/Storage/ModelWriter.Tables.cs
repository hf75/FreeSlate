using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Model.Storage;

sealed partial class ModelWriter
{
    /// <summary>What Power Pivot offers as kinds of values and the engine has names for; it keeps any other name too, in another place.</summary>
    static readonly HashSet<string> KnownCategories = ["Address", "City", "Company", "Continent", "Country", "County", "Date", "Image", "ImageUrl", "PostalCode", "Product", "StateOrProvince", "WebUrl"];

    /// <summary>What the engine calls the types.</summary>
    static string TypeName(ModelType type) => type switch
    {
        ModelType.WholeNumber => "BigInt",
        ModelType.DecimalNumber => "Double",
        ModelType.Currency => "Currency",
        ModelType.Date => "Date",
        ModelType.TrueFalse => "Boolean",
        ModelType.Binary => "Binary",
        _ => "WChar",
    };

    /// <summary>Puts what the model says of a table into its definitions.</summary>
    void Describe(WrittenTable table)
    {
        var was = table.Stored?.Table;
        var dimension = table.Dimension.Object;
        var name = table.Table.Name;
        if (was != null && was.Name != name)
        {
            dimension.Put("Name", name);
            table.MeasureGroup.Object.Put("Name", name);
            foreach (var measure in table.MeasureGroup.Object.Items("Measures"))
            {
                if (measure.Text("Name").StartsWith(Definitions.Count, StringComparison.Ordinal))
                    measure.Put("Name", CountName(name));
            }
            table.Partition.Object.Put("Name", name);
        }
        if ((was?.Description ?? "") != table.Table.Description)
            dimension.Put("Description", table.Table.Description);
        if (was?.Formula != table.Table.Formula)
            dimension.Note(Definitions.TableFormula, table.Table.Formula ?? "");
        if (was?.DateColumn != null != (table.Table.DateColumn != null))
            dimension.Put("Type", table.Table.DateColumn != null ? "Time" : "Regular");
        if (table.Renewed.Count > 0 && was != null)
        {
            foreach (var definition in (XElement[])[dimension, table.MeasureGroup.Object, table.Partition.Object])
                definition.Put("LastProcessed", Definitions.Time(now));
        }

        var attributes = dimension.Child("Attributes")!;
        var known = Known(attributes, "ID");
        var place = RowNumberPlace(table, attributes, "ID");
        var rowNumber = known.GetValueOrDefault(table.RowNumber) ?? Definitions.Attribute(table.RowNumber, table.RowNumber, null);
        var columns = table.Table.Columns.Select(c => DescribeColumn(table, c, known.GetValueOrDefault(table.Columns[c]))).ToList();
        columns.Insert(place, rowNumber);
        Arrange(attributes, columns);

        // The number of a row leads to all else in it but for what others are sorted by: to that those lead.
        var relations = rowNumber.Child("AttributeRelationships")!;
        known = Known(relations, "AttributeID");
        var sorting = table.Table.Columns.Select(c => c.SortBy).ToHashSet();
        var sorted = was?.Columns.Select(c => c.SortBy).ToHashSet() ?? [];
        var named = table.Table.Columns.Where(c => table.Before(table.Columns[c])?.Name == c.Name).Select(c => known.GetValueOrDefault(table.Columns[c]).Text("Name")).ToHashSet(StringComparer.OrdinalIgnoreCase);
        Arrange(relations, [.. table.Table.Columns.Where(IsReached).Select(column =>
        {
            var id = table.Columns[column];
            var relation = known.GetValueOrDefault(id) ?? Definitions.AttributeRelationship(id, RelationName(column.Name, named));
            if (table.Before(id) is { } before && before.Name != column.Name)
                relation.Put("Name", RelationName(column.Name, named));
            // Where rows of other tables look for a value, one row has it: Excel refuses a model that does not say so. A date of a table of dates
            // belongs to one row too: without this DATESYTD(Dates[Date]) keeps a filter on Dates[Month], as in a table that is none of dates.
            var one = Role(table, id) == ColumnRole.Sought || table.Table.DateColumn == column;
            if (one != (RoleBefore(table, id) == ColumnRole.Sought || table.Before(id) is { } dated && dated.Table.DateColumn == dated))
                relation.Put("Cardinality", one ? "One" : "Many");
            return relation;
        })]);
        DescribeHierarchies(table);
        DescribeRelationships(table);

        bool IsReached(ModelColumn column)
        {
            var id = table.Columns[column];
            return !sorting.Contains(column) || Role(table, id) == ColumnRole.Sought || table.Table.DateColumn == column || known.ContainsKey(id) && table.Before(id) is { } same && sorted.Contains(same);
        }
    }

    /// <summary>
    /// Where the column that numbers the rows stands among the others in a list: behind those it stands behind in the file, before those Excel added
    /// later; in a new list before the calculated ones, or first where a query fills the table.
    /// </summary>
    static int RowNumberPlace(WrittenTable table, XElement? list, string number)
    {
        var columns = table.Table.Columns;
        var isNew = list is not { HasElements: true };
        if (isNew && table.Query)
            return 0;
        var before = isNew ? [] : list!.Elements().Select(e => e.Text(number)).TakeWhile(id => id != table.RowNumber).ToHashSet(StringComparer.Ordinal);
        var place = columns.Count;
        while (place > 0 && (isNew ? columns[place - 1].Formula != null : !before.Contains(table.Columns[columns[place - 1]])))
            place--;
        return place;
    }

    /// <summary>
    /// The name of the relation between rows and a column: the column's, with a line below where that means something to the engine ("Name" becomes
    /// "Name_"), and with a number where another relation has it (then "Name_" becomes "Name_1").
    /// </summary>
    /// <param name="taken">The names of the table's other relations; the new one is added.</param>
    static string RelationName(string column, HashSet<string> taken)
    {
        var name = IsWord(column) ? column + "_" : column;
        var free = name;
        for (var i = 1; !taken.Add(free); i++)
            free = name + i;
        return free;
    }

    /// <summary>
    /// Whether a name is one of the engine's own for what a member has, which no relation may bear (measured: questions/model/words). Some of them,
    /// "Key2" or "LCID1033", Excel does not call otherwise but refuses the table; it takes and refreshes one in which they are.
    /// </summary>
    static bool IsWord(string name)
    {
        name = name.ToUpperInvariant();
        return name is "NAME" or "ID" or "CATALOG_NAME" or "CHILDREN_CARDINALITY" or "CUBE_NAME" or "CUSTOM_ROLLUP" or "CUSTOM_ROLLUP_PROPERTIES" or "DIMENSION_UNIQUE_NAME"
            or "HIERARCHY_UNIQUE_NAME" or "IS_DATAMEMBER" or "IS_PLACEHOLDERMEMBER" or "LEVEL_NUMBER" or "LEVEL_UNIQUE_NAME" or "MEMBER_CAPTION" or "MEMBER_KEY" or "MEMBER_NAME"
            or "MEMBER_TYPE" or "MEMBER_UNIQUE_NAME" or "MEMBER_VALUE" or "PARENT_COUNT" or "PARENT_LEVEL" or "PARENT_UNIQUE_NAME" or "SKIPPED_LEVELS" or "UNARY_OPERATOR" or "UNIQUE_NAME"
            || name.StartsWith("KEY", StringComparison.Ordinal) && name.AsSpan(3).IndexOfAnyExceptInRange('0', '9') < 0
            || name.StartsWith("LCID", StringComparison.Ordinal) && name.AsSpan(4).IndexOfAnyExceptInRange('0', '9') < 0;
    }

    /// <summary>What a column is to relationships: one whose values are sought by rows of other tables, one that holds such values, or neither.</summary>
    ColumnRole Role(WrittenTable table, string column) =>
        relationships.Exists(r => r.One == table && r.OneColumn == column) ? ColumnRole.Sought : relationships.Exists(r => r.Many == table && r.ManyColumn == column) ? ColumnRole.Seeking : ColumnRole.None;

    /// <summary>What it was in the file; that of a new column none.</summary>
    ColumnRole RoleBefore(WrittenTable table, string column)
    {
        if (table.Before(column) is not { } was)
            return ColumnRole.None;
        var known = was.Table.Model.Relationships;
        return known.Any(r => r.To == was) ? ColumnRole.Sought : known.Any(r => r.From == was) ? ColumnRole.Seeking : ColumnRole.None;
    }

    /// <summary>A blank among the values rows of other tables look for is an error; says so of a column that became one of these, or takes it back.</summary>
    void DescribeBlanks(WrittenTable table, string column, XElement attribute)
    {
        var error = Role(table, column) == ColumnRole.Sought;
        if (table.Before(column) != null && RoleBefore(table, column) == ColumnRole.Sought == error)
            return;
        foreach (var key in attribute.Items("KeyColumns"))
            key.Put("NullProcessing", error ? "Error" : key.Child("Source").TypeOf() == "ExpressionBinding" ? "Automatic" : "Preserve");
    }

    XElement DescribeColumn(WrittenTable table, ModelColumn column, XElement? attribute)
    {
        var id = table.Columns[column];
        var was = table.Before(id);
        if (attribute == null || was == null)
        {
            attribute = Definitions.Attribute(id, column.Name, TypeName(column.Type), Binding(table, column), column.Formula);
            was = null;
            // Excel names the columns of a table of the workbook like those of a sheet, by their places.
            if (column.Formula == null)
            {
                if (table.Query)
                    attribute.Note("Format", ModelFormats.Kept("", column.Type == ModelType.Text));
                else
                    attribute.Note("ShortColumnId", CellRef.ColumnName(table.Table.Columns.Where(c => c.Formula == null).ToList().IndexOf(column)));
            }
        }
        else
        {
            if (was.Name != column.Name)
                attribute.Put("Name", column.Name);
            if (was.Type != column.Type || was.Formula != column.Formula)
            {
                var other = Definitions.Attribute(id, column.Name, TypeName(column.Type), Binding(table, column, attribute), column.Formula);
                attribute.Child("InferredDatatype")?.Remove();
                if (other.Child("InferredDatatype") is { } inferred)
                    attribute.Child("KeyColumns")!.AddBeforeSelf(inferred);
                attribute.Child("KeyColumns")!.ReplaceWith(other.Child("KeyColumns"));
                attribute.Child("NameColumn")!.ReplaceWith(other.Child("NameColumn"));
            }
        }
        if ((was?.Description ?? "") != column.Description)
            attribute.Put("Description", column.Description);
        if ((was?.Format ?? "") != column.Format)
        {
            attribute.Put("ddl300_300:FormatString", column.Format, "AttributeRelationships");
            attribute.Note("Format", ModelFormats.Kept(column.Format, column.Type == ModelType.Text));
        }
        var dates = table.Table.DateColumn == column;
        if ((was?.Category ?? "") != column.Category || (was != null && was.Table.DateColumn == was) != dates)
        {
            var category = dates ? "Date" : column.Category;
            attribute.Put("Type", category.Length == 0 ? "Regular" : KnownCategories.Contains(category) ? category : "ExtendedType");
            attribute.Put("ddl400:ExtendedType", category.Length == 0 || KnownCategories.Contains(category) ? "" : category, "AttributeRelationships", "FormatString");
        }
        var order = column.SortBy == null ? null : table.Columns.GetValueOrDefault(column.SortBy) ?? throw new InvalidOperationException($"The column {column} is sorted by a column of another table.");
        var orderBefore = was?.SortBy == null ? null : NumberBefore(table, was.SortBy);
        if (orderBefore != order || was?.SortBy?.Name != column.SortBy?.Name)
        {
            attribute.Put("OrderBy", order == null ? "Key" : "AttributeKey");
            attribute.Put("OrderByAttributeID", order ?? "");
            var relations = attribute.Child("AttributeRelationships")!;
            relations.Elements().Where(r => r.Text("AttributeID") == orderBefore).Remove();
            if (order != null)
                relations.Add(Definitions.SortedBy(order, column.SortBy!.Name));
        }
        DescribeBlanks(table, id, attribute);
        return attribute;
    }

    /// <summary>The number in the file of a column of the stored table.</summary>
    static string? NumberBefore(WrittenTable table, ModelColumn column) => table.Stored?.Columns.FirstOrDefault(c => c.Value == column).Key;

    void DescribeHierarchies(WrittenTable table)
    {
        var list = table.Dimension.Object.Child("Hierarchies")!;
        var known = Known(list, "ID");
        var read = Read(table.Table)?.Hierarchies;
        var taken = new HashSet<string>(table.Columns.Values, StringComparer.OrdinalIgnoreCase) { table.RowNumber };
        taken.UnionWith(known.Keys);
        table.Hierarchies.Clear();
        var wanted = new List<XElement>();
        foreach (var hierarchy in table.Table.Hierarchies)
        {
            var id = read?.FirstOrDefault(h => h.Value == hierarchy).Key ?? ModelIds.For(hierarchy.Name, taken);
            table.Hierarchies.Add(hierarchy, id);
            var was = table.Stored?.Hierarchies.GetValueOrDefault(id);
            if (!known.TryGetValue(id, out var definition) || was == null)
            {
                definition = Definitions.Hierarchy(id, hierarchy.Name);
                was = null;
            }
            else if (was.Name != hierarchy.Name)
                definition.Put("Name", hierarchy.Name);
            if ((was?.Description ?? "") != hierarchy.Description)
                definition.Put("Description", hierarchy.Description);
            if (hierarchy.Levels.Count == 0)
                throw new InvalidOperationException($"The hierarchy {hierarchy} has no levels.");
            if (was == null || !SameLevels(table, was, hierarchy) || !was.Levels.Select(l => l.Name).SequenceEqual(hierarchy.Levels.Select(l => l.Name)))
            {
                var levels = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var level in hierarchy.Levels)
                {
                    if (!levels.Add(DataModel.Named(level.Name)))
                        throw new InvalidOperationException($"The hierarchy {hierarchy} has two levels {level.Name}.");
                }
                levels.Clear();
                Arrange(definition.Child("Levels")!, [.. hierarchy.Levels.Select(l => Definitions.Level(ModelIds.For(l.Name, levels), DataModel.Named(l.Name),
                    table.Columns.GetValueOrDefault(l.Column) ?? throw new InvalidOperationException($"The hierarchy {hierarchy} has a level of another table.")))]);
            }
            wanted.Add(definition);
        }
        // Hierarchies without a name the reader left out stay.
        wanted.AddRange(known.Where(h => table.Stored?.Hierarchies.ContainsKey(h.Key) == false).Select(h => h.Value));
        Arrange(list, wanted);
    }

    /// <summary>Whether a hierarchy still opens the same columns.</summary>
    static bool SameLevels(WrittenTable table, ModelHierarchy was, ModelHierarchy now) =>
        was.Levels.Select(l => NumberBefore(table, l.Column)).SequenceEqual(now.Levels.Select(l => table.Columns.GetValueOrDefault(l.Column)));

    void DescribeRelationships(WrittenTable table)
    {
        var dimension = table.Dimension.Object;
        var list = dimension.Child("Relationships");
        var wanted = list?.Elements().Where(r => IsUnknown(table, r)).ToList() ?? [];
        var known = list == null ? [] : Known(list, "ID");
        wanted.AddRange(relationships.Where(r => r.Many == table).Select(r => known.GetValueOrDefault(r.Id) ?? Definitions.Relationship(r.Id, (table.Id, r.ManyColumn), (r.One.Id, r.OneColumn))));
        if (wanted.Count == 0)
            list?.Remove();
        else
        {
            if (list == null)
                dimension.Child("Hierarchies")!.AddAfterSelf(list = Definitions.New("ddl300_300:Relationships"));
            Arrange(list, [.. wanted.OrderBy(r => known.ContainsKey(r.Text("ID")) ? list.Elements().TakeWhile(e => e != r).Count() : int.MaxValue)]);
        }
    }

    /// <summary>Whether a relationship of the file is one the reader left out, between columns the model still has.</summary>
    bool IsUnknown(WrittenTable table, XElement relationship)
    {
        return table.Stored != null && !table.Stored.Relationships.ContainsKey(relationship.Text("ID")) && Has("FromRelationshipEnd") && Has("ToRelationshipEnd");

        bool Has(string end) => relationship.Child(end) is { } side
            && tables.Exists(t => t.Id == side.Text("DimensionID") && t.Columns.ContainsValue(side.Items("Attributes").FirstOrDefault().Text("AttributeID")));
    }

    /// <summary>Puts into the object that counts a table's rows its columns and those of the tables filters reach it from.</summary>
    void Relate(WrittenTable table)
    {
        var dimensions = table.MeasureGroup.Object.Child("Dimensions")!;
        var wanted = new List<XElement>();
        foreach (var own in dimensions.Elements())
        {
            if (own.TypeOf() == "DegenerateMeasureGroupDimension")
            {
                Arrange(own.Child("Attributes")!, GroupAttributes(own, table, null, XmlConvert.EncodeLocalName(table.Table.Name)));
                wanted.Add(own);
            }
        }
        // Then the tables active relationships lead to, and those further away that others lead to from there: Excel refuses a script where one is missing.
        var known = dimensions.Elements().Where(d => d.TypeOf() == "ReferenceMeasureGroupDimension").GroupBy(d => d.Text("CubeDimensionID")).ToDictionary(d => d.Key, d => d.First(), StringComparer.Ordinal);
        var reached = new List<WrittenTable> { table };
        for (var next = 0; next < reached.Count; next++)
        {
            foreach (var relationship in relationships.Where(r => r.Many == reached[next] && r.Relationship.Active))
            {
                if (reached.Contains(relationship.One))
                    continue;
                reached.Add(relationship.One);
                var direct = next == 0;
                var reference = known.GetValueOrDefault(relationship.One.Id);
                if (reference == null || reference.Text("RelationshipID") != (direct ? relationship.Id : "") || reference.Text("IntermediateCubeDimensionID") != relationship.Many.Id
                    || reference.Text("IntermediateGranularityAttributeID") != relationship.ManyColumn)
                    reference = Definitions.Reference(relationship.One.Id, relationship.Many.Id, relationship.ManyColumn, direct ? relationship.Id : null);
                Arrange(reference.Child("Attributes")!, GroupAttributes(reference, relationship.One, relationship.OneColumn, null));
                wanted.Add(reference);
            }
        }
        Arrange(dimensions, wanted);
    }

    /// <summary>The columns of a table as a measure group has them.</summary>
    /// <param name="sought">Of a table the group's own is related to, the column its rows are found by.</param>
    /// <param name="own">What the group calls its own table; null for others.</param>
    List<XElement> GroupAttributes(XElement dimension, WrittenTable table, string? sought, string? own)
    {
        var attributes = dimension.Child("Attributes")!;
        var known = Known(attributes, "AttributeID");
        var place = RowNumberPlace(table, attributes, "AttributeID");
        var result = new List<XElement>();
        foreach (var column in table.Table.Columns)
        {
            var id = table.Columns[column];
            if (known.TryGetValue(id, out var attribute) && table.Before(id) is { } was && was.Type == column.Type && was.Formula == column.Formula)
                DescribeBlanks(table, id, attribute);
            else
            {
                attribute = Definitions.GroupAttribute(id, TypeName(column.Type), Role(table, id) == ColumnRole.Sought, null, Binding(table, column, attribute), column.Formula);
                if (id == sought)
                    attribute.Put("Type", "Granularity");
            }
            result.Add(attribute);
        }
        result.Insert(place, known.GetValueOrDefault(table.RowNumber) ?? Definitions.GroupAttribute(table.RowNumber, null, false, own));
        return result;
    }

    /// <summary>Puts into the cube what field lists show.</summary>
    void DescribeCube()
    {
        var list = cube.Object.Child("Dimensions")!;
        var known = Known(list, "DimensionID");
        var wanted = new List<XElement>();
        foreach (var table in tables)
        {
            var was = table.Stored?.Table;
            if (was == null || !known.TryGetValue(table.Id, out var shown))
                shown = Definitions.CubeDimension(table.Id, table.Table.Name);
            else if (was.Name != table.Table.Name)
                shown.Put("Name", table.Table.Name);
            if ((was?.Hidden ?? false) != table.Table.Hidden)
                shown.Put("Visible", table.Table.Hidden ? "false" : "true");

            var attributes = shown.Child("Attributes")!;
            var columns = Known(attributes, "AttributeID");
            var place = RowNumberPlace(table, attributes, "AttributeID");
            var described = table.Dimension.Object.Child("Attributes")!;
            var all = new List<XElement>();
            foreach (var column in table.Table.Columns)
            {
                var id = table.Columns[column];
                var attribute = columns.GetValueOrDefault(id) ?? Definitions.CubeAttribute(id);
                if ((table.Before(id)?.Hidden ?? false) != column.Hidden)
                {
                    foreach (var shows in (XElement?[])[attribute, described.Elements().FirstOrDefault(a => a.Text("ID") == id)])
                        shows?.Put("AttributeHierarchyVisible", column.Hidden ? "false" : "true", "AttributeHierarchyEnabled");
                }
                all.Add(attribute);
            }
            if (!columns.TryGetValue(table.RowNumber, out var rowNumber))
            {
                rowNumber = Definitions.CubeAttribute(table.RowNumber);
                rowNumber.Put("AttributeHierarchyVisible", "false");
            }
            all.Insert(place, rowNumber);
            Arrange(attributes, all);

            var hierarchies = shown.Child("Hierarchies")!;
            var opened = Known(hierarchies, "HierarchyID");
            all = [];
            foreach (var (hierarchy, id) in table.Hierarchies)
            {
                var wasHierarchy = table.Stored?.Hierarchies.GetValueOrDefault(id);
                if (!opened.TryGetValue(id, out var shownHierarchy))
                {
                    if (wasHierarchy != null)
                        continue;
                    shownHierarchy = Definitions.CubeHierarchy(id);
                }
                if ((wasHierarchy?.Hidden ?? false) != hierarchy.Hidden)
                    shownHierarchy.Put("Visible", hierarchy.Hidden ? "false" : "true", "Enabled");
                all.Add(shownHierarchy);
            }
            Arrange(hierarchies, all);
            wanted.Add(shown);
        }
        Arrange(list, wanted);

        var files = tables.Select(t => t.MeasureGroup.FileName).ToList();
        if (!cube.Object.Text("MeasureGroupFileList").Split(';').ToHashSet(StringComparer.Ordinal).SetEquals(files))
            cube.Object.Put("MeasureGroupFileList", string.Join(';', files));
    }

    /// <summary>The elements of a list by their numbers.</summary>
    static Dictionary<string, XElement> Known(XElement list, string number)
    {
        var known = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var element in list.Elements())
            known.TryAdd(element.Text(number), element);
        return known;
    }

    /// <summary>Makes a list hold these elements in this order; does nothing where it does.</summary>
    static void Arrange(XElement list, List<XElement> wanted)
    {
        if (list.Elements().SequenceEqual(wanted, ReferenceEqualityComparer.Instance))
            return;
        list.RemoveNodes();
        foreach (var element in wanted)
            list.Add(element);
    }
}
