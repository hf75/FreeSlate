namespace FreeSlate.Mashup;

/// <summary>
/// Types as schemas of JSON (<c>Json.SchemaFromType</c>): records that say in the words of JSON Schema what a value may
/// be. Which words Excel uses for which type was measured (questions/m/evaluation.txt). The names and descriptions it
/// gives the library's own types (Int64.Type) are not here: such types have no documentation in this engine.
/// </summary>
static class JsonSchema
{
    /// <summary>The one version there is, by the name the option SchemaVersion has for it, and by its address.</summary>
    const string Version = "2020-12", Address = "https://json-schema.org/draft/2020-12/schema";

    /// <summary>A time of the day with up to seven places behind the seconds, which JSON Schema has no word for without a zone.</summary>
    const string TimePattern = @"(?:[01][0-9]|2[0-3]):[0-5][0-9]:[0-5][0-9](?:\.[0-9]{1,7})?$";

    const string DayPattern = @"^[0-9]{4}-(?:0[1-9]|1[0-2])-(?:0[1-9]|[12][0-9]|3[01])T";

    /// <summary>How deep types may lie in one another where nobody says (measured: six lists around a number are taken, seven are not), and where somebody asks for more (decided, not measured: 300 are taken).</summary>
    const int Usual = 5, Deepest = 1000;

    public static MRecord Of(MType type, MRecord? options)
    {
        var deepest = Usual;
        for (var i = 0; i < options?.Count; i++)
        {
            var value = options[i].Value;
            switch (options.Names[i])
            {
                case "SchemaVersion":
                    if (!value.IsNull && (value as MText)?.Text != Version)
                        throw MException.Expression("There is no such version of the schemas.", value);
                    break;
                case "MaxDepth":
                    if (!value.IsNull)
                        deepest = value is MNumber number && number.TryWhole(out var whole) && whole is >= 0 and <= int.MaxValue ? (int)whole : throw MException.Expression("The depth is a whole number, 0 or more.", value);
                    break;
                default:
                    throw MException.Expression($"There is no option \"{options.Names[i]}\" for schemas.");
            }
        }
        return Of(type, 0, Math.Min(deepest, Deepest), "$schema");
    }

    /// <summary>The schema of a type; lists, records and tables count as one step in, the rows of a table as none of their own (measured with MaxDepth).</summary>
    /// <param name="type">The type.</param>
    /// <param name="depth">How far in it lies.</param>
    /// <param name="deepest">How far it may.</param>
    /// <param name="place">What it is the type of: the outermost one, of a field, of items.</param>
    static MRecord Of(MType type, int depth, int deepest, string place)
    {
        if (depth > deepest && type.Base is MTypeBase.List or MTypeBase.Record or MTypeBase.Table)
            throw MException.Expression("The types lie in one another too deeply.", type);
        var fields = new List<(string Name, MValue Value)>();
        if (place == "$schema")
            fields.Add(("$schema", MText.Of(Address)));
        switch (type.Base)
        {
            case MTypeBase.None when type.IsNullable:
                fields.Add(("type", MText.Of("null")));
                break;
            case MTypeBase.None:
                fields.Add(("not", MRecord.Empty));
                break;
            case MTypeBase.AnyNonNull:
                if (!type.IsNullable)
                    fields.Add(("not", Typed([("type", MText.Of("null"))])));
                break;
            case MTypeBase.Logical:
                Kind("boolean");
                break;
            case MTypeBase.Number:
                Kind(type.Name is "Byte.Type" or "Int8.Type" or "Int16.Type" or "Int32.Type" or "Int64.Type" ? "integer" : "number");
                if (type.Name switch { "Byte.Type" => (0, 255), "Int8.Type" => (-128, 127), "Int16.Type" => (-32768, 32767), "Int32.Type" => (int.MinValue, int.MaxValue), _ => ((int, int)?)null } is var (least, most))
                    fields.AddRange([("minimum", MNumber.Of(least)), ("maximum", MNumber.Of(most))]);
                if (type.Name is "Single.Type" or "Double.Type")
                    fields.Add(("format", MText.Of(type.Name is "Single.Type" ? "float" : "double")));
                break;
            case MTypeBase.Text:
                Kind("string");
                if (type.Name is "Guid.Type" or "Uri.Type")
                    fields.Add(("format", MText.Of(type.Name is "Uri.Type" ? "uri" : "uuid")));
                if (type.Facets?.Find("MaxLength") is MNumber length)
                {
                    fields.Add(("maxLength", length));
                    if (type.Facets.Find("IsVariableLength") is MLogical { IsTrue: false })
                        fields.Add(("minLength", length));
                }
                break;
            case MTypeBase.Date:
                Kind("string", "format", "date");
                break;
            case MTypeBase.Time:
                Kind("string", "pattern", "^" + TimePattern);
                break;
            case MTypeBase.DateTime:
                Kind("string", "pattern", DayPattern + TimePattern);
                break;
            case MTypeBase.DateTimeZone:
                Kind("string", "format", "date-time");
                break;
            case MTypeBase.Duration:
                Kind("string", "format", "duration");
                break;
            case MTypeBase.Binary:
                Kind("string", "contentEncoding", "base64");
                break;
            case MTypeBase.List:
                Kind("array");
                fields.Add(("items", type is MListType list ? Of(list.Item, depth + 1, deepest, "items") : MRecord.Empty));
                break;
            case MTypeBase.Record:
                Kind("object");
                Members(type as MRecordType);
                break;
            case MTypeBase.Table:
                Kind("array");
                fields.Add(("items", Of(type is MTableType table ? table.Row : MType.Record, depth, deepest, "items")));
                break;
            default:
                throw MException.Expression("JSON has no values of the type.", type);
        }
        Notes(type.Metadata);
        return Typed(fields);

        void Kind(string word, string? more = null, string value = "")
        {
            fields.Add(("type", type.IsNullable ? MList.OfTexts([word, "null"]) : MText.Of(word)));
            if (more != null)
                fields.Add((more, MText.Of(value)));
        }

        void Members(MRecordType? record)
        {
            if (record?.Fields.Count > 0)
            {
                fields.Add(("properties", Typed([.. record.Fields.Select((f, i) => (record.Names[i], (MValue)Of(f.Type, depth + 1, deepest, "properties")))])));
                if (!record.Fields.All(f => f.IsOptional))
                    fields.Add(("required", MList.OfTexts([.. record.Names.Where((_, i) => !record.Fields[i].IsOptional)])));
            }
            fields.Add(("additionalProperties", MLogical.Of(record?.IsOpen ?? true)));
        }

        // What the documentation of the type says of its values, in the order it says it; for a field what is said of
        // fields stands in where nothing is said of the type.
        void Notes(MRecord notes)
        {
            for (var i = 0; i < notes.Count; i++)
            {
                var value = notes[i].Value;
                switch (notes.Names[i])
                {
                    case "Documentation.Name":
                        Say("title", Text(value));
                        break;
                    case "Documentation.Description":
                        Say("description", Text(value));
                        break;
                    case "Documentation.DefaultValue":
                        Say("default", value);
                        break;
                    case "Documentation.SampleValues":
                        Say("examples", List(value));
                        break;
                    case "Documentation.AllowedValues" when List(value).Items.Any():
                        Say("enum", value);
                        break;
                    case "Documentation.AllowedValues":
                        Say("not", MRecord.Empty);
                        break;
                }
            }
            foreach (var (name, word) in ((string, string)[])[("Documentation.FieldCaption", "title"), ("Documentation.FieldDescription", "description")])
            {
                if (place == "properties" && notes.Find(name) is { } text && !fields.Exists(f => f.Name == word))
                    Say(word, Text(text));
            }
        }

        void Say(string word, MValue value)
        {
            var at = fields.FindIndex(f => f.Name == word);
            if (at < 0)
                fields.Add((word, value));
            else
                fields[at] = (word, value);
        }

        static MText Text(MValue value) => value as MText ?? throw MException.NotOfType(value, MType.Text);
        static MList List(MValue value) => value as MList ?? throw MException.NotOfType(value, MType.List);
    }

    /// <summary>A record whose type tells those of its values.</summary>
    static MRecord Typed(List<(string Name, MValue Value)> fields)
    {
        var names = MKeys.Unique([.. fields.Select(f => f.Name)]);
        return (MRecord)new MRecord(names, [.. fields.Select(f => f.Value)]).WithType(MRecordType.Of(names, [.. fields.Select(f => f.Value.Type)]));
    }
}
