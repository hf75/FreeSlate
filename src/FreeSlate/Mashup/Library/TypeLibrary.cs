namespace FreeSlate.Mashup;

/// <summary>The functions about types, as Excel's answers show them (questions/m/types.txt).</summary>
static class TypeLibrary
{
    public static void Add(LibraryBuilder to)
    {
        to.Function("Type.Is", "(type1 as type, type2 as type) as logical", c => MLogical.Of(c.Type(0).Is(c.Type(1))));
        to.Function("Type.IsNullable", "(type as type) as logical", c => MLogical.Of(c.Type(0).IsNullable));
        to.Function("Type.NonNullable", "(type as type) as type", c => c.Type(0).NonNullable);
        to.Function("Type.ListItem", "(type as type) as type", c => c.Type(0).NonNullable switch
        {
            MListType list => list.Item,
            { Base: MTypeBase.List } => MType.Any,
            _ => throw MException.NotOfType(c[0], MType.List),
        });

        to.Function("Type.ForRecord", "(fields as record, open as logical) as type", c =>
        {
            var fields = c.Record(0);
            return MRecordType.Of(fields.Names, [.. fields.Fields.ToArray().Select(f => Field(f.Value))], c.Logical(1));
        });
        to.Function("Type.RecordFields", "(type as type) as record", c =>
        {
            var row = Record(c[0]);
            return new MRecord(row.Names, [.. row.Fields.Select(f => (MReference)new MRecord(FieldKeys, f.Type, MLogical.Of(f.IsOptional)))]);
        });
        to.Function("Type.IsOpenRecord", "(type as type) as logical", c => MLogical.Of(Record(c[0]).IsOpen));
        to.Function("Type.OpenRecord", "(type as type) as type", c => Opened(c[0], true));
        to.Function("Type.ClosedRecord", "(type as type) as type", c => Opened(c[0], false));

        to.Function("Type.TableRow", "(table as type) as type", c => Table(c[0])?.Row ?? MType.Record);
        to.Function("Type.TableColumn", "(tableType as type, column as text) as type", c =>
        {
            var table = Table(c[0]);
            var column = table?.Columns.IndexOf(c.Text(1)) ?? -1;
            return column >= 0 ? table!.Row.Fields[column].Type : throw MException.NoColumn(c.Text(1));
        });
        to.Function("Type.TableKeys", "(tableType as type) as list", c => Keys(Table(c[0])?.Keys ?? []));
        to.Function("Type.AddTableKey", "(table as type, columns as {text}, isPrimary as logical) as type", c =>
        {
            var table = Table(c[0]) ?? throw MException.Expression("The type tells of no columns.", c[0]);
            return !c.Logical(2) || !table.Keys.Any(k => k.IsPrimary) ? table.WithKeys([.. table.Keys, Key(table, c.List(1), c.Logical(2))])
                : throw MException.Expression("The table has a primary key already.", table);
        });
        to.Function("Type.ReplaceTableKeys", "(tableType as type, keys as list) as type", c =>
        {
            var table = Table(c[0]) ?? throw MException.Expression("The type tells of no columns.", c[0]);
            MTableKey[] keys = [.. c.List(1).Values.Select(k => k is not MRecord key ? throw MException.NotOfType(k, MType.Record)
                : Key(table, key["Columns"] as MList ?? throw MException.NotOfType(key["Columns"], MType.List), key["Primary"] is MLogical primary ? primary.IsTrue : throw MException.NotOfType(key["Primary"], MType.Logical)))];
            return keys.Count(k => k.IsPrimary) > 1 ? throw MException.Expression("A table has one primary key at most.", c[1]) : table.WithKeys(keys);
        });
        to.Function("Type.TablePartitionKey", "(tableType as type) as nullable list", c => Table(c[0])?.PartitionKey ?? MNull.Value);
        to.Function("Type.ReplaceTablePartitionKey", "(tableType as type, partitionKey as nullable list) as type", c =>
        {
            var table = Table(c[0]) ?? throw MException.Expression("The type tells of no columns.", c[0]);
            return table.WithPartitionKey(c.Has(1) ? MList.OfTexts(Key(table, c.List(1), false).Columns) : null);
        });
        to.Function("Type.TableSchema", "(tableType as type) as table", c => Schema(Table(c[0])));

        to.Function("Type.ForFunction", "(signature as record, min as number) as type", c =>
        {
            var signature = c.Record(0);
            var parameters = signature["Parameters"] as MRecord ?? throw MException.NotOfType(signature["Parameters"], MType.Record);
            var required = c.Whole(1);
            return required < 0 ? throw MException.Expression("The number of parameters that have to be given is negative.", new MRecord(("Record", parameters), ("Index", c[1])))
                : new MFunctionType(parameters.Names, [.. parameters.Fields.ToArray().Select(p => Type(p.Value))], Math.Min(required, parameters.Count), Type(signature["ReturnType"]));
        });
        to.Function("Type.FunctionParameters", "(type as type) as record", c =>
            Function(c[0]) is var function ? new MRecord(function.Names, [.. function.Types]) : MRecord.Empty);
        to.Function("Type.FunctionRequiredParameters", "(type as type) as Int32.Type", c => MNumber.Of(Function(c[0]).Required));
        to.Function("Type.FunctionReturn", "(type as type) as type", c => Function(c[0]).Result);

        to.Function("Type.Union", "(types as list) as type", c => c.List(0).Values.Select(Type).Aggregate(MType.None, MType.Union));
        to.Function("Type.Facets", "(type as type) as [NumericPrecisionBase = nullable Int32.Type, NumericPrecision = nullable Int32.Type, NumericScale = nullable Int32.Type, IsSigned = nullable logical, DateTimePrecision = nullable Int32.Type, IsUtc = nullable logical, MaxLength = nullable Int64.Type, IsVariableLength = nullable logical, NativeTypeName = nullable text, NativeDefaultExpression = nullable text, NativeExpression = nullable text]", c => Facets(c.Type(0)));
        to.Function("Type.ReplaceFacets", "(type as type, facets as record) as type", c => c.Type(0).WithFacets(Facets(c.Record(1))));
    }

    static MType Type(MValue value) => value as MType ?? throw MException.NotOfType(value, MType.TypeType);

    // --- Records and tables ---------------------------------------------------------------------------------------

    static readonly MKeys FieldKeys = MKeys.Of("Type", "Optional");

    static MField Field(MValue value)
    {
        var optional = MOperators.Field(value, "Optional", false);
        return new MField(Type(MOperators.Field(value, "Type", false)), optional is MLogical logical ? logical.IsTrue : throw MException.NotOfType(optional, MType.Logical));
    }

    /// <summary>The fields a type of records tells; the plain type of all records tells none and is open.</summary>
    static MRecordType Record(MValue type) => ((MType)type).NonNullable switch
    {
        MRecordType record => record,
        { Base: MTypeBase.Record } => MRecordType.Exactly(MKeys.Empty, [], true),
        _ => throw MException.NotOfType(type, MType.Record),
    };

    static MType Opened(MValue type, bool open)
    {
        var record = Record(type);
        return record.IsOpen == open ? (MType)type : MRecordType.Of(record.Names, [.. record.Fields], open);
    }

    /// <summary>The columns a type of tables tells; null for the plain type of all tables.</summary>
    static MTableType? Table(MValue type) => ((MType)type).NonNullable switch
    {
        MTableType table => table,
        { Base: MTypeBase.Table } => null,
        _ => throw MException.NotOfType(type, MType.Table),
    };

    internal static MFunctionType Function(MValue type) => ((MType)type).NonNullable switch
    {
        MFunctionType function => function,
        { Base: MTypeBase.Function } => throw MException.Expression("The type tells of no parameters."),
        _ => throw MException.NotOfType(type, MType.Function),
    };

    static readonly MKeys KeyKeys = MKeys.Of("Columns", "Primary");

    static MList Keys(IReadOnlyList<MTableKey> keys) => MList.Of([.. keys.Select(k => new MRecord(KeyKeys, MList.OfTexts(k.Columns), MLogical.Of(k.IsPrimary)))]);

    static MTableKey Key(MTableType table, MList columns, bool primary)
    {
        var names = columns.Values.Select(c => c is MText text ? text.Text : throw MException.NotOfType(c, MType.Text)).ToArray();
        foreach (var name in names)
        {
            if (!table.Columns.Contains(name))
                throw MException.NoColumn(name);
        }
        return new MTableKey(names, primary);
    }

    // --- Facets ---------------------------------------------------------------------------------------------------

    static readonly MKeys FacetKeys = MKeys.Of("NumericPrecisionBase", "NumericPrecision", "NumericScale", "IsSigned", "DateTimePrecision", "IsUtc", "MaxLength", "IsVariableLength",
        "NativeTypeName", "NativeDefaultExpression", "NativeExpression");

    static readonly MMarks? FacetTypes = MMarks.Of(MRecordType.Of(FacetKeys,
    [
        Whole(32), Whole(32), Whole(32), MType.Logical.Nullable, Whole(32), MType.Logical.Nullable, Whole(64), MType.Logical.Nullable, MType.Text.Nullable, MType.Text.Nullable, MType.Text.Nullable,
    ]), null);

    static MType Whole(int bits) => MType.Named[bits == 32 ? "Int32.Type" : "Int64.Type"].Nullable;

    static MRecord NoFacets { get; } = new(FacetKeys, [.. Enumerable.Repeat(MNull.Value, FacetKeys.Count)], FacetTypes);

    static MRecord Facets(MType type) => type.NonNullable.Facets ?? NoFacets;

    /// <summary>
    /// Facets somebody gives: those left out are null; all null is none. How many digits a number has says nothing without
    /// the base they are of (measured: an error).
    /// </summary>
    static MRecord? Facets(MRecord given)
    {
        var values = new MReference[FacetKeys.Count];
        Array.Fill(values, MNull.Value);
        for (var i = 0; i < given.Count; i++)
        {
            var at = FacetKeys.IndexOf(given.Names[i]);
            if (at < 0)
                throw MException.Expression($"Types have no facet \"{given.Names[i]}\".", given);
            var value = given[i].Value;
            var type = ((MRecordType)FacetTypes!.Type!).Fields[at].Type;
            values[at] = type.Accepts(value) ? value : throw MException.NotOfType(value, MType.Plain(type.Base));
        }
        if (values[0].Value.IsNull && !(values[1].Value.IsNull && values[2].Value.IsNull))
            throw MException.Expression("The number of digits needs the base they are of (NumericPrecisionBase).", given);
        return values.All(v => v.Value.IsNull) ? null : new MRecord(FacetKeys, values, FacetTypes);
    }

    // --- What a table's type says, as a table ---------------------------------------------------------------------

    static readonly MTableType SchemaLayout = MTableType.Of(MRecordType.Of(
        MKeys.Of(["Name", "Position", "TypeName", "Kind", "IsNullable", .. FacetKeys, "Description", "IsWritable", "FieldCaption"]),
        [MType.Text, MType.Number, MType.Text, MType.Text, MType.Logical, .. ((MRecordType)FacetTypes!.Type!).Fields.Select(f => f.Type), MType.Text.Nullable, MType.Logical.Nullable, MType.Text.Nullable]));

    /// <summary>A row for each column: its name, place, type and what is known of its values (<c>Type.TableSchema</c>, <c>Table.Schema</c>).</summary>
    public static MTable Schema(MTableType? table)
    {
        var rows = new List<MRecord>();
        foreach (var (name, field) in (table?.Columns ?? MKeys.Empty).Zip(table?.Row.Fields ?? []))
        {
            var type = field.Type;
            var kind = type.Base switch
            {
                MTypeBase.None => type.IsNullable ? "Null" : "None",
                MTypeBase.AnyNonNull => "Any",
                var known => known.ToString(),
            };
            // Of the names of the library only those of numbers and of characters are told (measured: the TypeName of a column of Guid.Type is Text.Type, that of one of Day.Type Number.Type).
            var facets = Facets(type);
            var described = type.Metadata;
            rows.Add(new MRecord(SchemaLayout.Columns,
            [
                MText.Of(name), MNumber.Of(rows.Count), MText.Of(type.Name is { } word && (word == "Character.Type" || TableTypes.IsOfNumbers(word)) ? word : kind + ".Type"), MText.Of(kind.ToLowerInvariant()), MLogical.Of(type.IsNullable),
                .. facets.FieldArray, described.Find("Documentation.FieldDescription") ?? MNull.Value, described.Find("Documentation.IsWritable") ?? MNull.Value, described.Find("Documentation.FieldCaption") ?? MNull.Value,
            ]));
        }
        return MTable.Of(SchemaLayout, rows);
    }
}
