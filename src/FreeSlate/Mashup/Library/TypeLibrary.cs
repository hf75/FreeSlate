namespace FreeSlate.Mashup;

/// <summary>The functions about types.</summary>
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
            _ => throw NotOf(c[0], MTypeBase.List),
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

        to.Function("Type.TableRow", "(table as type) as type", c => Table(c[0]) is { } table ? table.Row : MType.Record);
        to.Function("Type.TableColumn", "(tableType as type, column as text) as type", c =>
        {
            var table = Table(c[0]);
            var column = table?.Columns.IndexOf(c.Text(1)) ?? -1;
            return column >= 0 ? table!.Row.Fields[column].Type : throw MException.NoColumn(c.Text(1));
        });
        to.Function("Type.TableKeys", "(tableType as type) as list", c => Keys(Table(c[0])?.Keys ?? []));
        to.Function("Type.AddTableKey", "(table as type, columns as list, isPrimary as logical) as type", c =>
        {
            var table = Table(c[0]) ?? throw NotOf(c[0], MTypeBase.Table);
            return table.WithKeys([.. table.Keys, Key(table, c.List(1), c.Logical(2))]);
        });
        to.Function("Type.ReplaceTableKeys", "(tableType as type, keys as list) as type", c =>
        {
            var table = Table(c[0]) ?? throw NotOf(c[0], MTypeBase.Table);
            return table.WithKeys([.. c.List(1).Values.Select(k => k is MRecord key ? Key(table, (MList)key["Columns"], ((MLogical)key["Primary"]).IsTrue) : throw MException.NotOfType(k, MType.Record))]);
        });
        to.Function("Type.TablePartitionKey", "(tableType as type) as nullable list", c => Table(c[0])?.PartitionKey ?? MNull.Value);
        to.Function("Type.ReplaceTablePartitionKey", "(tableType as type, partitionKey as nullable list) as type", c =>
            (Table(c[0]) ?? throw NotOf(c[0], MTypeBase.Table)).WithPartitionKey(c.Has(1) ? c[1] : null));

        to.Function("Type.ForFunction", "(signature as record, min as number) as type", c =>
        {
            var signature = c.Record(0);
            var parameters = signature["Parameters"] as MRecord ?? throw MException.NotOfType(signature["Parameters"], MType.Record);
            var required = c.Whole(1);
            return required < 0 || required > parameters.Count ? throw MException.Expression("The number of parameters that have to be given fits not to the parameters.", c[1])
                : new MFunctionType(parameters.Names, [.. parameters.Fields.ToArray().Select(p => Type(p.Value))], required, Type(signature["ReturnType"]));
        });
        to.Function("Type.FunctionParameters", "(type as type) as record", c =>
            Function(c[0]) is { } function ? new MRecord(function.Names, [.. function.Types]) : MRecord.Empty);
        to.Function("Type.FunctionRequiredParameters", "(type as type) as number", c => MNumber.Of(Function(c[0])?.Required ?? 0));
        to.Function("Type.FunctionReturn", "(type as type) as type", c => Function(c[0])?.Result ?? MType.Any);

        to.Function("Type.Union", "(types as list) as type", c => c.List(0).Values.Select(Type).Aggregate(MType.None, MType.Union));
        to.Function("Type.Facets", "(type as type) as record", c => Facets(c.Type(0)));
        to.Function("Type.ReplaceFacets", "(type as type, facets as record) as type", c => c.Type(0).WithFacets(Facets(c.Record(1))));
    }

    static MType Type(MValue value) => value as MType ?? throw MException.NotOfType(value, MType.TypeType);

    static MException NotOf(MValue type, MTypeBase kind) => MException.Expression($"The type is none of {kind.ToString().ToLowerInvariant()}s.", type);

    // --- Records and tables ---------------------------------------------------------------------------------------

    static readonly MKeys FieldKeys = MKeys.Of("Type", "Optional");

    static MField Field(MValue value)
    {
        var field = value as MRecord ?? throw MException.NotOfType(value, MType.Record);
        return new MField(Type(field["Type"]), field["Optional"] is MLogical { IsTrue: true });
    }

    /// <summary>The fields a type of records tells; the plain type of all records tells none and is open.</summary>
    static MRecordType Record(MValue type) => ((MType)type).NonNullable switch
    {
        MRecordType record => record,
        { Base: MTypeBase.Record } => MRecordType.Exactly(MKeys.Empty, [], true),
        _ => throw NotOf(type, MTypeBase.Record),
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
        _ => throw NotOf(type, MTypeBase.Table),
    };

    static MFunctionType? Function(MValue type) => ((MType)type).NonNullable switch
    {
        MFunctionType function => function,
        { Base: MTypeBase.Function } => null,
        _ => throw NotOf(type, MTypeBase.Function),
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

    /// <summary>Facets somebody gives: those left out are null; all null is none.</summary>
    static MRecord? Facets(MRecord given)
    {
        var values = new MReference[FacetKeys.Count];
        Array.Fill(values, MNull.Value);
        for (var i = 0; i < given.Count; i++)
        {
            var at = FacetKeys.IndexOf(given.Names[i]);
            if (at < 0)
                throw MException.Expression($"Types have no facet \"{given.Names[i]}\".", MText.Of(given.Names[i]));
            var value = given[i].Value;
            var type = ((MRecordType)FacetTypes!.Type!).Fields[at].Type;
            values[at] = type.Accepts(value) ? value : throw MException.NotOfType(value, type);
        }
        return values.All(v => v.Value.IsNull) ? null : new MRecord(FacetKeys, values, FacetTypes);
    }
}
