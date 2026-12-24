using System.Net;
using System.Text;
using System.Xml;

namespace FreeSlate.Mashup;

/// <summary>
/// Services of the protocol OData (<c>OData.Feed</c>), versions 3 and 4, that answer in JSON. What an address gives is told by
/// its answer: the root of a service a table with what it offers, a set of entities a table whose pages are asked for as
/// somebody goes through it, one entity a record, a property its value. Properties that lead to other entities are asked for
/// when somebody looks into them. Steps on such a table are worked out here, not by the service. Measured with a small
/// service on the same machine (questions/m/qe-odata.txt).
/// </summary>
sealed class ODataSource
{
    static readonly MRecordType Known = (MRecordType)LibraryBuilder.Type("[optional Query = nullable record, optional Headers = nullable record, optional ExcludedFromCacheKey = nullable list, optional ApiKeyName = nullable text, "
        + "optional Timeout = nullable duration, optional EnableBatch = nullable logical, optional MaxUriLength = nullable number, optional Concurrent = nullable logical, optional ODataVersion = nullable number, "
        + "optional FunctionOverloads = nullable logical, optional MoreColumns = nullable logical, optional IncludeAnnotations = nullable text, optional IncludeMetadataAnnotations = nullable text, "
        + "optional OmitValues = nullable text, optional Implementation = nullable text]");

    static readonly MType Whence = LibraryBuilder.Type("[DataSourceKind = text, DataSourcePath = text]"), Where = LibraryBuilder.Type("[DataSourceKind = text, DataSourcePath = text, Url = text]");

    public static void Add(LibraryBuilder to) =>
        to.Function("OData.Feed", "(serviceUri as text, optional headers as nullable record, optional options as any) as any", c => new ODataSource(c).Given());

    readonly Call call;
    readonly MRecord options;
    readonly string address;

    /// <summary>
    /// Whether formulas ask for the newer implementation, as Excel's own dialog does. The older one makes lists of what values
    /// with properties there are several of, and of a length of time loses the days (both measured).
    /// </summary>
    readonly bool isSecond;
    readonly List<KeyValuePair<string, string>> headers = [];
    readonly Dictionary<string, ODataModel> models = new(StringComparer.Ordinal);
    readonly Dictionary<(ODataModel, string), MRecordType> inner = [];
    readonly Dictionary<(ODataModel, string, string?), Shape> shapes = [];

    Shape ShapeOf(ODataModel model, string type, string? set) => shapes.TryGetValue((model, type, set), out var known) ? known : shapes[(model, type, set)] = new(this, model, type, set);

    ODataSource(Call call)
    {
        this.call = call;
        options = call[2] switch
        {
            MNull or MLogical => MRecord.Empty,
            MRecord given => given,
            var other => throw MException.Expression("The options are a record, or say whether several requests may be made at once.", other),
        };
        foreach (var name in options.Names)
        {
            var place = Known.Names.IndexOf(name);
            if (place < 0)
                throw MException.Expression($"\"{name}\" is no option of {call.Function}; these are: {string.Join(", ", Known.Names)}.");
            if (options.Option(name) is { } value && !Known.Fields[place].Type.Accepts(value))
                throw MException.NotOfType(value, Known.Fields[place].Type.NonNullable);
        }
        if (call.Has(1) && options.Option("Headers") != null)
            throw MException.Expression("The headers are given twice.");
        if (options.Option("ODataVersion") is MNumber { Double: not (3 or 4) })
            throw MException.Expression("The versions of the protocol that are read are 3 and 4.");
        var way = (options.Option("Implementation") as MText)?.Text;
        isSecond = way switch { null => false, "2.0" => true, _ => throw MException.Expression($"There is no implementation \"{way}\".") };
        // Both are refused by either implementation (measured).
        if (options.Option("OmitValues") != null)
            throw MException.Expression("The service cannot be asked to leave values out.");
        if ((options.Option("Query") as MRecord)?.Names.FirstOrDefault(n => n.StartsWith('$')) is { } own)
            throw MException.Expression($"\"{own}\" belongs to the protocol: it stands in the address.");
        var text = call.Text(0).Trim();
        if (text.Length > 0 && !text.Contains("://", StringComparison.Ordinal))
            text = "http://" + text;
        if (!Uri.TryCreate(text, UriKind.Absolute, out var found) || found.Scheme is not ("http" or "https"))
            throw MException.Format("The text is no address of a service.", call[0]);
        address = found.AbsoluteUri;
        if (options.Option("Query") is MRecord { Count: > 0 } query)
            address += (address.Contains('?') ? "&" : "?") + SurroundingsLibrary.Query(query);
        foreach (var said in new[] { call[1] as MRecord, options.Option("Headers") as MRecord })
        {
            for (var i = 0; i < (said?.Count ?? 0); i++)
                headers.Add(KeyValuePair.Create(said!.Names[i], said[i].Value is MText value ? value.Text : throw MException.NotOfType(said[i].Value, MType.Text)));
        }
        var number = (options.Option("ODataVersion") as MNumber)?.Double;
        if (number != 3)
            Header("OData-MaxVersion", "4.0");
        if (number != 4)
            Header("MaxDataServiceVersion", "3.0");

        void Header(string name, string value)
        {
            if (!headers.Exists(h => h.Key.Equals(name, StringComparison.OrdinalIgnoreCase)))
                headers.Add(KeyValuePair.Create(name, value));
        }
    }

    /// <summary>What errors, and who lets in, know the service by: its address without what is asked there.</summary>
    string Place => address.Split('?')[0];

    MRecord Detail => (MRecord)new MRecord(("DataSourceKind", MText.Of("OData")), ("DataSourcePath", MText.Of(Place))).WithType(Whence);

    bool HasMoreColumns => options.Option("MoreColumns") is MLogical { IsTrue: true };

    MValue Given() => Read(address, null);

    // --- Requests ------------------------------------------------------------------------------------------------------

    /// <summary>What an address answers; an error where that is none.</summary>
    MashupResponse Got(string url, string accept)
    {
        var request = new MashupRequest
        {
            Url = url, Source = Place, Method = "GET", Headers = [.. headers.Where(h => !h.Key.Equals("Accept", StringComparison.OrdinalIgnoreCase)), KeyValuePair.Create("Accept", accept)],
            Timeout = (options.Option("Timeout") as MDuration)?.Length ?? TimeSpan.FromSeconds(600), ApiKeyName = (options.Option("ApiKeyName") as MText)?.Text,
            NotInCacheKey = [.. (options.Option("ExcludedFromCacheKey") as MList)?.Values.OfType<MText>().Select(t => t.Text) ?? []],
        };
        var key = new StringBuilder("OData ").Append(accept).Append(' ').Append(url);
        foreach (var (name, value) in headers.Where(h => !request.NotInCacheKey.Contains(h.Key, StringComparer.OrdinalIgnoreCase)))
            key.Append('\n').Append(name).Append(':').Append(value);
        var answer = call.Ask(Detail, key.ToString(), (h, cancel) => h.Send(request, cancel), false,
            a => a.Status is >= 200 and < 300, a => a.Content.Length);
        if (answer.Status is >= 200 and < 300)
            return answer;
        // Of an error within the service the address is not named (measured).
        var detail = answer.Status == 500 ? Detail : new MRecord(("DataSourceKind", MText.Of("OData")), ("DataSourcePath", MText.Of(Place)), ("Url", MText.Of(url))).WithType(Where);
        var message = $"The service answers {answer.Status} ({(string.IsNullOrEmpty(answer.Reason) ? ((HttpStatusCode)answer.Status).ToString() : answer.Reason)}){(Said(answer) is { Length: > 0 } said ? ": " + said : "")}";
        throw answer.Status is 401 or 403 ? MException.NotLetIn(message, detail) : new MException(answer.Status == 404 ? "DataSource.NotFound" : "DataSource.Error", message, detail);

        // What the service says of its error.
        string? Said(MashupResponse answer)
        {
            try
            {
                var body = JsonReader.Read(Encoding.UTF8.GetString(answer.Content), call.Engine.Cancellation) as MRecord;
                var error = (body?.Option("error") ?? body?.Option("odata.error")) as MRecord;
                return error?.Option("message") switch { MText text => text.Text, MRecord record => (record.Option("value") as MText)?.Text, _ => null };
            }
            catch (MException)
            {
                return null;
            }
        }
    }

    MashupResponse Asked(string url) => Got(url, "application/json;odata.metadata=minimal;q=1.0,application/json;odata=minimalmetadata;q=0.9,text/plain;q=0.7");

    static string? Kind(MashupResponse answer) => answer.Headers.FirstOrDefault(h => h.Key.Equals("Content-Type", StringComparison.OrdinalIgnoreCase)).Value?.Split(';')[0].Trim().ToLowerInvariant();

    /// <summary>The JSON an address answers with; null for an answer with nothing in it.</summary>
    MRecord? Json(string url)
    {
        var answer = Asked(url);
        if (answer.Content.Length == 0)
            return null;
        // What says that it is something else is not read.
        if (Kind(answer) is { } kind && !kind.EndsWith("json", StringComparison.Ordinal))
            throw MException.Format("The service answers with something that is not JSON.", MText.Of(kind));
        try
        {
            if (JsonReader.Read(Encoding.UTF8.GetString(answer.Content).TrimStart('\uFEFF'), call.Engine.Cancellation) is MRecord body)
                return body;
        }
        catch (MException error) when (error.Reason == "DataFormat.Error")
        {
        }
        // Of something that does not even say what it is, only the source is named (measured).
        throw Kind(answer) == null ? new MException("DataSource.Error", NoFeed(url).Message, Detail) : NoFeed(url);
    }

    static MException NoFeed(string url) => MException.Format("The address gives no answer of the protocol OData in JSON.", MText.Of(new Uri(url).ToString()));

    /// <summary>The description of a service, read once.</summary>
    ODataModel Model(string url)
    {
        if (models.TryGetValue(url, out var known))
            return known;
        try
        {
            return models[url] = ODataModel.Read(Got(url, "application/xml").Content);
        }
        catch (XmlException error)
        {
            throw MException.Format("The description of the service cannot be read. " + error.Message, MText.Of(url));
        }
    }

    // --- Answers -------------------------------------------------------------------------------------------------------

    /// <summary>What an answer says beside its values: "@odata.nextLink", "odata.nextLink" in version 3, "@nextLink" from 4.01 on.</summary>
    static MValue? Note(MRecord body, string name, string of = "") =>
        body.Option($"{of}@odata.{name}") ?? (of.Length == 0 ? body.Option("odata." + name) : null) ?? body.Option($"{of}@{name}");

    static string Absolute(string url, string other) => Uri.TryCreate(new Uri(url), other, out var found) && found.Scheme is "http" or "https" ? found.AbsoluteUri : throw MException.Format("The service leads to something that is no address.", MText.Of(other));

    /// <summary>What an address gives.</summary>
    /// <param name="url">The address.</param>
    /// <param name="expected">What it is known to give, where the answer does not say it.</param>
    MValue Read(string url, (ODataProperty Value, string? Set, ODataModel Model)? expected)
    {
        // A value alone may come as a text (/$value).
        if (Asked(url) is { Content.Length: > 0 } answer && Kind(answer) == "text/plain")
            return MText.Of(Encoding.UTF8.GetString(answer.Content));
        if (Json(url) is not { } body)
            return expected is { Value.IsCollection: true } none ? Rows(new MRecord(("value", MList.Of([]))), none.Value, none.Set, none.Model, url) : MNull.Value;
        var context = ((Note(body, "context") ?? Note(body, "metadata")) as MText)?.Text;
        var model = ODataModel.Empty;
        if (context != null)
        {
            var parts = Absolute(url, context).Split('#', 2);
            model = Model(parts[0]);
            var fragment = parts.Length > 1 ? Uri.UnescapeDataString(parts[1]) : "";
            if (fragment.Length == 0 && body.Option("value") is MList offered)
                return Offered(offered, model, parts[0][..(parts[0].LastIndexOf('/') + 1)]);
            if (model.Context(fragment) is { } found)
                return Of(body, found.Value, found.Set, model, url);
        }
        if (expected is { } known)
            return Of(body, known.Value, known.Set, known.Model, url);
        // An answer that does not say what it is one of is none (measured).
        return context == null ? throw NoFeed(url) : body.Option("value") switch
        {
            MList list => Untyped(body, list, url),
            { } value => value,
            null => Plain(body),
        };
    }

    /// <summary>A record without what the service notes in it.</summary>
    static MRecord Plain(MRecord body)
    {
        var names = body.Names.Where(n => !n.Contains('@') && !n.StartsWith("odata.", StringComparison.Ordinal)).ToList();
        return names.Count == body.Count ? body : new MRecord(MKeys.Of([.. names]), [.. names.Select(n => (MReference)body[n])]);
    }

    MValue Untyped(MRecord body, MList list, string url)
    {
        var rows = list.Values.ToList();
        if (rows.Count == 0 || !rows.TrueForAll(r => r is MRecord))
            return MList.Of([.. rows]);
        var names = MKeys.Of([.. rows.SelectMany(r => Plain((MRecord)r).Names).Distinct()]);
        return MTable.Stream(MTableType.OfAny(names), () => Pages(body, url).Select(r => new MRecord(names, [.. names.Select(n => r.Option(n) ?? MNull.Value)])));
    }

    /// <summary>The value an answer has, of the type it says.</summary>
    MValue Of(MRecord body, ODataProperty type, string? set, ODataModel model, string url)
    {
        if (type.IsCollection)
        {
            // A list that is the whole answer says nothing of the types in it (measured).
            var list = body.Option("value") as MList ?? throw NoFeed(url);
            return (model.HasProperties(type.Type) ? Several(body, list, type, set, model, url) : Values(list, type)) is MList values ? MList.Of([.. values.Items]) : Rows(body, type, set, model, url);
        }
        if (model.HasProperties(type.Type))
        {
            // Some services wrap a value with properties as they do a simple one.
            if (body.Option("value") is MRecord inner && model.Property(type.Type, "value") == null)
                body = inner;
            return ShapeOf(model, type.Type, set).Row(body, url);
        }
        return Simple(type.Type, body.Option("value") ?? MNull.Value);
    }

    /// <summary>Entities are a table; values with properties a list of records or a table.</summary>
    MValue Several(MRecord body, MList list, ODataProperty type, string? set, ODataModel model, string url)
    {
        if (isSecond || model.Key(type.Type).Count > 0 || type.IsLink)
            return Rows(body, type, set, model, url);
        var shape = ShapeOf(model, type.Type, null);
        return MList.Of([.. list.Values.Select(v => (MReference)(v is MRecord row ? shape.Row(row, null) : throw MException.NotOfType(v, MType.Record)))]).WithType(MListType.Of(shape.Layout.Row));
    }

    /// <summary>A value with properties as the newer implementation gives it: with what a service may note beside it.</summary>
    MRecord Noted(MRecord value, string type) => !isSecond ? value : (MRecord)value.WithMetadata(new(("@odata.etag", MNull.Value), ("@odata.id", MNull.Value), ("@odata.editLink", MNull.Value), ("@odata.readLink", MNull.Value), ("@odata.type", MText.Of(type))));

    /// <summary>A value of a simple type.</summary>
    MValue Simple(string type, MValue value) =>
        ODataModel.Value(type, value) switch
        {
            MDuration length when !isSecond => new MTime(TimeSpan.FromTicks((length.Length.Ticks % TimeSpan.TicksPerDay + TimeSpan.TicksPerDay) % TimeSpan.TicksPerDay)),
            var made => made,
        };

    MList Values(MList list, ODataProperty type) => (MList)MList.Of([.. list.Items.Select(v => MDelayed.Of(() => Simple(type.Type, v.Value)))]).WithType(MListType.Of(Items(type)));

    MType Items(ODataProperty type) => isSecond ? ODataModel.TypeOf(type.Type).Nullable : ODataModel.TypeOf(type.Type);

    MTable Rows(MRecord body, ODataProperty type, string? set, ODataModel model, string url)
    {
        var shape = ShapeOf(model, type.Type, set);
        return MTable.Stream(shape.Layout, () => Pages(body, url).Select(row => shape.Row(row, set == null && !type.IsLink ? null : url, isOfMany: true)));
    }

    /// <summary>The records of an answer and of the pages that follow it.</summary>
    IEnumerable<MRecord> Pages(MRecord body, string url)
    {
        var seen = new HashSet<string>(StringComparer.Ordinal) { url };
        while (true)
        {
            call.Engine.Cancellation.ThrowIfCancellationRequested();
            foreach (var row in (body.Option("value") as MList ?? throw NoFeed(url)).Values)
                yield return row as MRecord ?? throw NoFeed(url);
            if ((Note(body, "nextLink") as MText)?.Text is not { Length: > 0 } next)
                yield break;
            url = Absolute(url, next);
            if (!seen.Add(url))
                throw MException.Format("The pages of the service lead back to one that was read.", MText.Of(url));
            if (Json(url) is not { } more)
                yield break;
            body = more;
        }
    }

    // --- What a service offers --------------------------------------------------------------------------------------------

    static readonly MTableType Service = MTableType.OfAny(MKeys.Of("Name", "Data", "Signature")).WithKeys([new MTableKey(["Name", "Signature"], true)]);

    MTable Offered(MList list, ODataModel model, string root)
    {
        var rows = new List<MRecord>();
        foreach (var one in list.Values.OfType<MRecord>())
        {
            var (name, kind) = ((one.Option("name") as MText)?.Text ?? "", (one.Option("kind") as MText)?.Text ?? "EntitySet");
            var url = Absolute(root, (one.Option("url") as MText)?.Text ?? name);
            if (kind == "FunctionImport")
            {
                foreach (var function in model.Functions(name))
                    rows.Add(new(Service.Columns, MText.Of(name), Offer(function, model, root, out var signature), MText.Of(signature)));
            }
            else if (kind is "EntitySet" or "Singleton")
            {
                var known = model.Source(name) is { } source ? (new ODataProperty("", source.Type, source.IsSet, false, true), source.IsSet ? name : null, model) : ((ODataProperty, string?, ODataModel)?)null;
                // What there is one of is a table of one row.
                rows.Add(new(Service.Columns, MText.Of(name), MDelayed.Of(() => kind == "EntitySet" ? Read(url, known) : Alone(url, name, model)), MText.Of(kind == "EntitySet" ? "table" : "singleton")));
            }
        }
        return MTable.Of(Service, [.. rows.OrderBy(r => ((MText)r[0].Value).Text, StringComparer.Ordinal)]);
    }

    MTable Alone(string url, string name, ODataModel model)
    {
        var shape = ShapeOf(model, model.Source(name)?.Type ?? "", null);
        return MTable.Stream(shape.Layout, () => Json(url) is { } body ? [shape.Row(body, url)] : []);
    }

    MFunction Offer(ODataFunction function, ODataModel model, string root, out string signature)
    {
        var types = function.Parameters.Select(p => (MType)Described(p, model).WithMetadata(new(("EdmParameterType", MText.Of(p.IsCollection ? $"Collection({p.Type})" : p.Type)), ("Documentation.Caption", MText.Of(p.Name))))).ToList();
        var result = function.Result is { } given ? Described(given, model) : MType.Any;
        if (!isSecond)
            result = result.NonNullable;
        var type = new MFunctionType(MKeys.Of([.. function.Parameters.Select(p => p.Name)]), types, types.Count, result);
        signature = MWriter.TypeText(new MFunctionType(type.Names, [.. types.Select(Word)], types.Count, Word(result)));
        return MFunction.Of(type, arguments =>
        {
            var said = string.Join(',', function.Parameters.Select((p, i) => $"{p.Name}={ODataModel.Literal(p.Type, arguments[i])}"));
            return Read(root + function.Name + (types.Count > 0 || function.Result != null ? $"({said})" : ""), function.Result is { } value ? (value, null, model) : null);
        });
    }

    /// <summary>The kind of a type alone, as a signature names it.</summary>
    static MType Word(MType type) => type.IsNullable ? MType.Plain(type.Base).Nullable : MType.Plain(type.Base);

    /// <summary>The type of a property. What has properties itself is described with them, and those among them that have some by their kind alone: entities lead to each other.</summary>
    MType Described(ODataProperty property, ODataModel model, bool isWithin = false)
    {
        if (model.IsEnum(property.Type) && !property.IsCollection)
            return MType.Any;
        var type = (model.HasProperties(property.Type), property.IsCollection) switch
        {
            (false, true) => MListType.Of(Items(property)),
            (false, false) => ODataModel.TypeOf(property.Type),
            (true, false) => isWithin ? MType.Record : Inner(),
            _ when !isSecond && !property.IsLink && model.Key(property.Type).Count == 0 => isWithin ? MType.List : MListType.Of(Inner()),
            _ => isWithin ? MType.Table : MTableType.Of(Inner()),
        };
        return property.IsNullable && !property.IsCollection ? type.Nullable : type;

        MRecordType Inner()
        {
            if (inner.TryGetValue((model, property.Type), out var known))
                return known;
            List<ODataProperty> properties = [.. model.Properties(property.Type).DistinctBy(p => p.Name)];
            return inner[(model, property.Type)] = MRecordType.Of(MKeys.Of([.. properties.Select(p => p.Name)]), [.. properties.Select(p => Described(p, model, isWithin: true))]);
        }
    }

    // --- Entities -----------------------------------------------------------------------------------------------------------

    /// <summary>The columns the entities of a type have, and how their records are made.</summary>
    sealed class Shape
    {
        readonly ODataSource source;
        readonly ODataModel model;
        readonly string type;
        readonly string? set;
        readonly List<ODataProperty> properties;
        readonly IReadOnlyList<string> key;
        readonly bool hasMore;

        public Shape(ODataSource source, ODataModel model, string type, string? set)
        {
            (this.source, this.model, this.type, this.set) = (source, model, type, set);
            properties = [.. model.Properties(type).DistinctBy(p => p.Name)];
            key = model.Key(type);
            hasMore = source.HasMoreColumns;
            List<string> names = [.. properties.Select(p => p.Name)];
            List<MType> types = [.. properties.Select(p => source.Described(p, model))];
            if (hasMore)
            {
                names.Add("More Columns");
                types.Add(MType.Record);
            }
            var row = MRecordType.Of(MKeys.Of([.. names]), [.. types]);
            Layout = key.Count > 0 && key.All(names.Contains) ? MTableType.Of(row, new MTableKey(key, true)) : MTableType.Of(row);
        }

        public MTableType Layout { get; }

        /// <summary>The record of an entity, or of a value with properties.</summary>
        /// <param name="body">What the service says of it.</param>
        /// <param name="url">The address it, or the set it is in, was asked by; null for a value, which has none.</param>
        /// <param name="isOfMany">Whether it is that of a set.</param>
        public MRecord Row(MRecord body, string? url, bool isOfMany = false)
        {
            var self = new Lazy<string?>(() => url == null ? null : Itself(body, url, isOfMany), LazyThreadSafetyMode.None);
            var cells = new MReference[Layout.Columns.Count];
            for (var i = 0; i < properties.Count; i++)
                cells[i] = Cell(body, properties[i], self);
            if (hasMore)
                cells[^1] = MDelayed.Of(() => More(body));
            var row = new MRecord(Layout.Columns, cells);
            // A value with properties, unlike an entity, says nothing of their types (measured).
            return key.Count > 0 || isOfMany ? (MRecord)row.WithType(Layout.Row) : source.Noted(row, type);
        }

        /// <summary>
        /// An entity another one leads to. Whether there is one is not known before somebody looks into it: until then it is a
        /// record, and where there is none all its values are null (measured).
        /// </summary>
        public MRecord Later(Func<MValue> read)
        {
            var whole = MDelayed.Of(read);
            return (MRecord)new MRecord(Layout.Columns, [.. Layout.Columns.Select(n => MDelayed.Of(() => (whole.Value as MRecord)?.Option(n) ?? MNull.Value))]).WithType(Layout.Row);
        }

        /// <summary>The properties nobody described, and those of a type made of this one.</summary>
        MRecord More(MRecord body)
        {
            var others = body.Names.Where(n => !n.Contains('@') && !n.StartsWith("odata.", StringComparison.Ordinal) && !properties.Exists(p => p.Name == n)).ToList();
            var actual = (Note(body, "type") as MText)?.Text.TrimStart('#') ?? type;
            return new MRecord(MKeys.Of([.. others]), [.. others.Select(n => MDelayed.Of(() =>
            {
                var said = model.Property(actual, n)?.Type ?? (Note(body, "type", n) as MText)?.Text.TrimStart('#');
                if (said?.Contains('.') == false)
                    said = "Edm." + said;
                return said == null || !said.StartsWith("Edm.", StringComparison.Ordinal) ? body[n] is MRecord record ? source.Noted(Plain(record), "Edm.Untyped") : body[n] : ODataModel.Value(said, body[n]);
            }))]);
        }

        MReference Cell(MRecord body, ODataProperty property, Lazy<string?> self)
        {
            var value = body.Option(property.Name);
            var isRecord = model.HasProperties(property.Type);
            if (property.IsLink && value == null && !body.Names.Contains(property.Name))
            {
                MValue Read()
                {
                    var url = (Note(body, "navigationLink", property.Name) ?? Note(body, "navigationLinkUrl", property.Name)) is MText link ? Absolute(self.Value ?? source.address, link.Text) : self.Value is { } own ? $"{own}/{property.Name}" : null;
                    try
                    {
                        return url == null ? MNull.Value : source.Read(url, (property, null, model));
                    }
                    catch (MException error) when (error.Reason == "DataSource.NotFound" && !property.IsCollection)
                    {
                        // That there is none is said so by services of version 3.
                        return MNull.Value;
                    }
                }
                return MDelayed.Of(() => source.ShapeOf(model, property.Type, null) is var shape && property.IsCollection ? MTable.Stream(shape.Layout, () => (Read() as MTable)?.Rows ?? []) : shape.Later(Read));
            }
            if (property.IsCollection)
            {
                var list = value as MList ?? MList.Of([]);
                if (!isRecord)
                    return MDelayed.Of(() => source.Values(list, property));
                // Entities that came along may be the first of more.
                var page = Note(body, "nextLink", property.Name) is { } next ? new MRecord(("value", list), ("@odata.nextLink", next)) : new MRecord(("value", list));
                return MDelayed.Of(() => source.Several(page, list, property, null, model, self.Value ?? source.address));
            }
            if (value == null)
                return MNull.Value;
            return isRecord ? MDelayed.Of(() => value is MRecord inner ? source.ShapeOf(model, property.Type, null).Row(inner, property.IsLink ? $"{self.Value}/{property.Name}" : null) : throw MException.NotOfType(value, MType.Record))
                : MDelayed.Of(() => source.Simple(property.Type, value));
        }

        /// <summary>The address of an entity: what the service says, else the set with the key in brackets.</summary>
        string? Itself(MRecord body, string url, bool isOfMany)
        {
            if ((Note(body, "editLink") ?? Note(body, "readLink") ?? Note(body, "id")) is MText said && Uri.TryCreate(new Uri(url), said.Text, out var link) && link.Scheme is "http" or "https")
                return link.AbsoluteUri;
            var path = url.Split('?')[0].TrimEnd('/');
            if (!isOfMany && (set == null || key.Count == 0))
                return path;
            if (key.Count == 0)
                return null;
            var values = key.Select(k => ODataModel.Literal(model.Property(type, k)?.Type ?? "", ODataModel.Value(model.Property(type, k)?.Type ?? "", body.Option(k) ?? MNull.Value))).ToList();
            var root = set == null || path.EndsWith("/" + set, StringComparison.Ordinal) ? path : Root(url) + set;
            return $"{root}({(key.Count == 1 ? values[0] : string.Join(',', key.Zip(values, (k, v) => $"{k}={v}")))})";
        }

        /// <summary>The root of the service, which its description lies in.</summary>
        string Root(string url)
        {
            foreach (var (described, known) in source.models)
            {
                if (ReferenceEquals(known, model))
                    return described[..(described.LastIndexOf('/') + 1)];
            }
            return url[..(url.LastIndexOf('/') + 1)];
        }
    }
}
