using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Queries;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Model: the workbook's data model, its tables, relationships and measures. Measured: questions/vba/vbaexcel3/16-rest and 17-model.</summary>
sealed class ModelObject(Workbook book) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<ModelObject>("Model", t =>
    {
        t.Get("Name As String", _ => ModelParts.ModelConnection);
        t.Get("ModelTables As ModelTables", o => new ModelTablesObject(o, null));
        t.Get("ModelRelationships As ModelRelationships", o => new ModelRelationshipsObject(o));
        t.Get("ModelMeasures As ModelMeasures", o => new ModelMeasuresObject(o));
        // A workbook gets the connection with its first table.
        t.Get("DataModelConnection As WorkbookConnection", o => o.Book.Connections[ModelParts.ModelConnection] is { } connection ? new ConnectionObject(connection) : throw ExcelErrors.CannotGet("DataModelConnection", "Model"));
        t.Method("Refresh", (o, _) => o.RefreshAsync(null));
        t.Method("Initialize", _ => { });
        t.Harmless("Initialize");
        t.Method("CreateModelWorkbookConnection(ModelTable) As WorkbookConnection", (o, a) =>
            (a[0].AsObject is ModelTableObject given ? given.Table : o.Book.Model[a[0].ToText()] ?? throw ExcelErrors.OutOfRange()) is var table && table.Connection is { } name && o.Book.Connections[name] is { } connection
                ? new ConnectionObject(connection) : throw ExcelErrors.MethodFailed("CreateModelWorkbookConnection", "Model"));
        // The model gets a connection of its own, and the one given stays as it is (measured).
        t.Method("AddConnection(ConnectionToDataSource As WorkbookConnection) As WorkbookConnection", async (o, a) => a[0].AsObject is ConnectionObject { Connection: { } given } && given.Workbook == o.Book
            ? new ConnectionObject(await o.LoadAsync(() => given.Query is { } query ? query.LoadAsync(LoadPlace.Model) : ModelLoading.Load(given, isRelated: false, isCopied: true, null, default))) : throw ExcelErrors.Failed());
        foreach (var kind in ModelFormatObject.Kinds)
            t.Get(kind.Signature, (o, a) => ModelFormatObject.Make(o, kind.Name, a));
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    /// <summary>Reads the tables of the model anew, or one of them, from where they come.</summary>
    public async ValueTask RefreshAsync(ModelTable? table)
    {
        var through = Book.Connections[table?.Connection ?? ModelParts.ModelConnection];
        if (through == null || table is { SourceKind: ModelSourceKind.Worksheet })
        {
            Excel.Settle(Book);
            Book.Model.Refresh();
            Excel.Pend(Book);
        }
        else
            await HostSource.RefreshAsync(Excel, Book, () => through.RefreshAsync());
    }

    /// <summary>Loads what a connection gives into the model, and gives the connection that fills it from then on.</summary>
    public async ValueTask<WorkbookConnection> LoadAsync(Func<Task<RefreshResult>> load)
    {
        RefreshResult? made = null;
        await HostSource.RefreshAsync(Excel, Book, async () =>
        {
            try
            {
                return [made = await load()];
            }
            catch (Exception e) when (e is InvalidOperationException or NotSupportedException)
            {
                throw ExcelErrors.Failed(e.Message);
            }
        });
        return made!.Connection!;
    }
}

/// <summary>ModelTables: the tables of the model, or those a connection fills.</summary>
sealed class ModelTablesObject(ModelObject model, WorkbookConnection? of) : BookPart(model.Book)
{
    public static readonly VbaType Described = VbaType.Of<ModelTablesObject>("ModelTables", t =>
    {
        t.Collection("ModelTable", o => o.All.Count, (o, index) =>
        {
            var all = o.All;
            return ArgumentReading.Place(index, all.Count, i => all[i].Name) is >= 0 and var at ? new ModelTableObject(o.Model, all[at]) : throw ExcelErrors.OutOfRange();
        });
        t.Inherits(Shared);
    });

    ModelObject Model => model;

    IReadOnlyList<ModelTable> All => of == null ? Book.Model.Tables : [.. Book.Model.Tables.Where(t => string.Equals(t.Connection, of.Name, StringComparison.OrdinalIgnoreCase) || of.Kind == ConnectionKind.Model)];

    public override VbaType Type => Described;

    public override VbaObject? Parent => of == null ? model : new ConnectionObject(of);
}

/// <summary>What is one of the model's: gone with its table, relationship or measure.</summary>
abstract class ModelPart(ModelObject model) : BookPart(model.Book)
{
    protected ModelObject Model => model;

    public override VbaObject? Parent => model;

    /// <summary>Has the model change; what it refuses is raised as the number Excel gives for it.</summary>
    protected void Do(Action change, Func<VbaException> refused)
    {
        Try(change, refused);
        Excel.Pend(Book);
    }

    public static void Try(Action change, Func<VbaException> refused)
    {
        try
        {
            change();
        }
        catch (Exception e) when (e is ArgumentException or FormatException or InvalidOperationException)
        {
            throw refused();
        }
    }
}

sealed class ModelTableObject(ModelObject model, ModelTable table) : ModelPart(model)
{
    public static readonly VbaType Described = VbaType.Of<ModelTableObject>("ModelTable", t =>
    {
        t.Get("Name As String", o => o.Table.Name);
        // What a database calls it, for the rows of a statement the table's own name; a table of a sheet has none (measured).
        t.Get("SourceName As String", o => o.Table.SourceKind == ModelSourceKind.Worksheet ? "" : o.Table.IsOutside && o.Table.InSource == null ? o.Table.Name : o.Table.Source ?? "");
        t.Get("RecordCount As Long", o => o.Table.Rows);
        t.Get("ModelTableColumns As ModelTableColumns", o => new ModelColumnsObject(o));
        t.Get("SourceWorkbookConnection As WorkbookConnection", o => o.Table.Connection is { } name && o.Book.Connections[name] is { } connection ? new ConnectionObject(connection) : VbaValue.Nothing);
        t.Method("Refresh", (o, _) => o.Model.RefreshAsync(o.Table));
        t.Method("Dummy1(NewName As String)", _ => { });
        t.Hide("Dummy1");
        t.Harmless("Dummy1");
        t.Inherits(Shared);
    });

    public ModelTable Table => Book.Model.Tables.Contains(table) ? table : throw ExcelErrors.Deleted();

    public override VbaType Type => Described;

    public override object Identity => table;
}

sealed class ModelColumnsObject(ModelTableObject table) : ModelPart(new ModelObject(table.Book))
{
    public static readonly VbaType Described = VbaType.Of<ModelColumnsObject>("ModelTableColumns", t =>
    {
        t.Collection("ModelTableColumn", o => o.Owner.Table.Columns.Count, (o, index) =>
        {
            var all = o.Owner.Table.Columns;
            return ArgumentReading.Place(index, all.Count, i => all[i].Name) is >= 0 and var at ? new ModelColumnObject(o.Owner, all[at]) : throw ExcelErrors.OutOfRange();
        });
        t.Inherits(Shared);
    });

    ModelTableObject Owner => table;

    public override VbaType Type => Described;

    public override VbaObject? Parent => table;
}

sealed class ModelColumnObject(ModelTableObject table, ModelColumn column) : ModelPart(new ModelObject(table.Book))
{
    public static readonly VbaType Described = VbaType.Of<ModelColumnObject>("ModelTableColumn", t =>
    {
        t.Get("Name As String", o => o.Column.Name);
        // The numbers OLE DB has for types ([MS-OLEDB], DBTYPE): WSTR, I8 and R8 are measured, the others of the same list.
        t.Get("DataType As Long", o => o.Column.Type switch
        {
            ModelType.WholeNumber => 20, ModelType.DecimalNumber => 5, ModelType.Currency => 6, ModelType.Date => 7, ModelType.TrueFalse => 11, ModelType.Binary => 128, _ => 130,
        });
        t.Method("Dummy1(NewName As String)", _ => { });
        t.Hide("Dummy1");
        t.Harmless("Dummy1");
        t.Inherits(Shared);
    });

    public ModelColumn Column => table.Table.Columns.Contains(column) ? column : throw ExcelErrors.Deleted();

    public override VbaType Type => Described;

    public override object Identity => column;

    public override VbaObject? Parent => table;
}

sealed class ModelRelationshipsObject(ModelObject model) : ModelPart(model)
{
    public static readonly VbaType Described = VbaType.Of<ModelRelationshipsObject>("ModelRelationships", t =>
    {
        t.Collection("ModelRelationship", o => o.Book.Model.Relationships.Count, (o, index) =>
            ArgumentReading.Place(index, o.Book.Model.Relationships.Count) is >= 0 and var at ? new ModelRelationshipObject(o.Model, o.Book.Model.Relationships[at]) : throw ExcelErrors.OutOfRange());
        t.Method("Add(ForeignKeyColumn As ModelTableColumn, PrimaryKeyColumn As ModelTableColumn) As ModelRelationship", (o, a) =>
        {
            var (from, to) = (a.Object<ModelColumnObject>(0) ?? throw ExcelErrors.Mismatch(), a.Object<ModelColumnObject>(1) ?? throw ExcelErrors.Mismatch());
            ModelRelationship? made = null;
            var between = o.Book.Model.Relationships.Any(r => r.Active && (r.From.Table, r.To.Table) == (from.Column.Table, to.Column.Table));
            o.Do(() => made = o.Book.Model.Relate(from.Column, to.Column, !between), () => ExcelErrors.Invalid());
            return new ModelRelationshipObject(o.Model, made!);
        });
        t.Method("DetectRelationships(PivotTable As PivotTable)", async (o, a) =>
        {
            var table = (a.Object<PivotTableObject>(0) ?? throw ExcelErrors.Invalid()).Table;
            var made = 0;
            o.Do(() => made = o.Book.Model.DetectRelationships(table).Count, () => ExcelErrors.Invalid());
            if (made > 0)
                await o.Excel.Affected(o.Book);
        });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

sealed class ModelRelationshipObject(ModelObject model, ModelRelationship relationship) : ModelPart(model)
{
    public static readonly VbaType Described = VbaType.Of<ModelRelationshipObject>("ModelRelationship", t =>
    {
        t.Property("Active As Boolean", o => o.Own.Active, (o, value) => o.Do(() => o.Own.Active = value.ToBoolean(), () => ExcelErrors.Failed()));
        t.Get("ForeignKeyColumn As ModelTableColumn", o => o.Side(o.Own.From));
        t.Get("ForeignKeyTable As ModelTable", o => new ModelTableObject(o.Model, o.Own.From.Table));
        t.Get("PrimaryKeyColumn As ModelTableColumn", o => o.Side(o.Own.To));
        t.Get("PrimaryKeyTable As ModelTable", o => new ModelTableObject(o.Model, o.Own.To.Table));
        t.Method("Delete", (o, _) => { o.Do(() => o.Book.Model.Remove(o.Own), () => ExcelErrors.Failed()); });
        t.Inherits(Shared);
    });

    ModelRelationship Own => Book.Model.Relationships.Contains(relationship) ? relationship : throw ExcelErrors.Deleted();

    ModelColumnObject Side(ModelColumn column) => new(new ModelTableObject(Model, column.Table), column);

    public override VbaType Type => Described;

    public override object Identity => relationship;
}

/// <summary>ModelMeasures: the measures somebody made; those Excel makes itself for the values of a column are not among them.</summary>
sealed class ModelMeasuresObject(ModelObject model) : ModelPart(model)
{
    public static readonly VbaType Described = VbaType.Of<ModelMeasuresObject>("ModelMeasures", t =>
    {
        // A name it does not know is another error than a number (measured).
        t.Collection("ModelMeasure", o => o.All.Count, (o, index) =>
        {
            var all = o.All;
            return ArgumentReading.Place(index, all.Count, i => all[i].Name) is >= 0 and var at ? new ModelMeasureObject(o.Model, all[at]) : throw (index.IsText ? Unknown() : ExcelErrors.Failed());
        });
        t.Method("Add(MeasureName As String, AssociatedTable As ModelTable, Formula As String, FormatInformation, [Description]) As ModelMeasure", (o, a) =>
        {
            var table = (a.Object<ModelTableObject>(1) ?? throw ExcelErrors.Mismatch()).Table;
            var format = a[3].AsObject as ModelFormatObject ?? throw ExcelErrors.Failed();
            ModelMeasure? made = null;
            o.Do(() =>
            {
                made = table.AddMeasure(a[0].ToText(), ModelMeasureObject.Formula(a[2].ToText()));
                made.Format = format.Format;
                made.Description = a.Text(4) ?? "";
            }, () => ExcelErrors.Failed());
            return new ModelMeasureObject(o.Model, made!);
        });
        t.Inherits(Shared);
    });

    /// <summary>E_UNEXPECTED.</summary>
    public static VbaException Unknown() => new(-2147418113, "Catastrophic failure");

    IReadOnlyList<ModelMeasure> All => [.. Book.Model.Measures.Where(m => !m.Implicit)];

    public override VbaType Type => Described;
}

sealed class ModelMeasureObject(ModelObject model, ModelMeasure measure) : ModelPart(model)
{
    public static readonly VbaType Described = VbaType.Of<ModelMeasureObject>("ModelMeasure", t =>
    {
        t.Property("Name As String", o => o.Own.Name, (o, value) => o.Do(() => o.Own.Name = value.ToText(), () => ExcelErrors.Failed()));
        t.Property("Formula As String", o => o.Own.Formula, (o, value) => o.Do(() => o.Own.Formula = Formula(value.ToText()), () => ExcelErrors.Failed()));
        t.Property("Description As String", o => o.Own.Description, (o, value) => o.Do(() => o.Own.Description = value.ToText(), () => ExcelErrors.Failed()));
        t.Get("AssociatedTable As ModelTable", o => new ModelTableObject(o.Model, o.Own.Table));
        // An object that is given with "=", not with "Set" (measured).
        t.Property("FormatInformation", o => ModelFormatObject.Of(o, o.Own.Format), (o, value) => o.Do(() => o.Own.Format = (value.AsObject as ModelFormatObject ?? throw ExcelErrors.Failed()).Format, () => ExcelErrors.Failed()));
        t.TakesObjects("FormatInformation");
        t.Set("FormatInformation", (_, _) => throw ExcelErrors.NoSuchMember());
        t.Method("Delete", (o, _) => { o.Do(() => o.Own.Table.Remove(o.Own), () => ExcelErrors.Failed()); });
        t.Inherits(Shared);
    });

    /// <summary>A formula has no equals sign before it (measured: 1004).</summary>
    public static string Formula(string text) => text.TrimStart().StartsWith('=') ? throw ExcelErrors.Failed() : text;

    ModelMeasure Own => Book.Model.Measures.Contains(measure) ? measure : throw ExcelErrors.Deleted();

    public override VbaObject? Parent => new ModelMeasuresObject(Model);

    public override VbaType Type => Described;

    public override object Identity => measure;
}

/// <summary>ModelFormatGeneral, ModelFormatDate and their like: how the results of a measure are shown, put together from a few choices.</summary>
sealed class ModelFormatObject : BookPart
{
    public static readonly (string Name, string Signature)[] Kinds =
    [
        ("General", "ModelFormatGeneral As ModelFormatGeneral"), ("Date", "ModelFormatDate([FormatString]) As ModelFormatDate"),
        ("DecimalNumber", "ModelFormatDecimalNumber([UseThousandSeparator], [DecimalPlaces]) As ModelFormatDecimalNumber"), ("WholeNumber", "ModelFormatWholeNumber([UseThousandSeparator]) As ModelFormatWholeNumber"),
        ("PercentageNumber", "ModelFormatPercentageNumber([UseThousandSeparator], [DecimalPlaces]) As ModelFormatPercentageNumber"),
        ("ScientificNumber", "ModelFormatScientificNumber([DecimalPlaces]) As ModelFormatScientificNumber"), ("Currency", "ModelFormatCurrency([Symbol], [DecimalPlaces]) As ModelFormatCurrency"),
        ("Boolean", "ModelFormatBoolean As ModelFormatBoolean"),
    ];

    const string Money = "Default";

    readonly VbaObject owner;
    readonly string kind;
    bool thousands;
    int places;

    /// <summary>The format of a date, or the sign of the money.</summary>
    string text = "";

    ModelFormatObject(BookPart owner, string kind) : base(owner.Book) => (this.owner, this.kind) = (owner, kind);

    public static readonly Dictionary<string, VbaType> Described = Kinds.ToDictionary(k => k.Name, k => VbaType.Of<ModelFormatObject>("ModelFormat" + k.Name, t =>
    {
        if (k.Name is "DecimalNumber" or "WholeNumber" or "PercentageNumber")
            t.Property("UseThousandSeparator As Boolean", o => o.thousands, (o, value) => o.thousands = value.ToBoolean());
        if (k.Name is "DecimalNumber" or "PercentageNumber" or "ScientificNumber" or "Currency")
            t.Property("DecimalPlaces As Long", o => o.places, (o, value) => o.places = Places(value.ToInt32()));
        if (k.Name is "Currency")
            t.Property("Symbol As String", o => o.text, (o, value) => o.text = Sign(value.ToText()));
        if (k.Name is "Date")
            t.Property("FormatString As String", o => o.text, (o, value) => o.text = value.ToText());
        t.Inherits(Shared);
    }));

    static int Places(int places) => places is >= 0 and <= 30 ? places : throw ExcelErrors.Failed();

    /// <summary>"Default" is the money of the workbook's language; other signs and codes are taken as they are, but for the dollar's, which Excel refused (measured in German: 1004).</summary>
    static string Sign(string sign) => sign.Length == 0 || string.Equals(sign, Money, StringComparison.OrdinalIgnoreCase) ? Money : sign == "$" && Money != sign ? throw ExcelErrors.Failed() : sign;

    public static ModelFormatObject Make(BookPart owner, string kind, VbaArguments a)
    {
        var made = new ModelFormatObject(owner, kind);
        switch (kind)
        {
            case "Date":
                made.text = a.Text(0) ?? "General";
                break;
            case "DecimalNumber" or "PercentageNumber":
                (made.thousands, made.places) = (a.Flag(0, false), Places(a.Whole(1, 0)));
                break;
            case "WholeNumber":
                made.thousands = a.Flag(0, false);
                break;
            case "ScientificNumber":
                made.places = Places(a.Whole(0, 0));
                break;
            case "Currency":
                (made.text, made.places) = (Sign(a.Text(0) ?? Money), Places(a.Whole(1, 0)));
                break;
        }
        return made;
    }

    /// <summary>The format as the model writes it (measured by what cells of pivot tables take from it, questions/vba/vbaexcel3/17-model).</summary>
    public string Format
    {
        get
        {
            var number = (thousands ? "#,0" : "0") + (places > 0 ? "." + new string('0', places) : "");
            // German has a space before the sign (measured), English none.
            var percent = number + (Book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? " %" : "%");
            switch (kind)
            {
                case "Date":
                    return text is "" or "General" ? "General Date" : text;
                case "DecimalNumber" or "WholeNumber":
                    return number;
                case "PercentageNumber":
                    return $"{percent};-{percent};{percent}";
                case "ScientificNumber":
                    return number + "E+000";
                case "Boolean":
                    return "\"TRUE\";\"TRUE\";\"FALSE\"";
                case "Currency":
                    // The sign stands where the language of the workbook has it.
                    var usual = Formats.NumberFormat.BuiltInLocal(5, Book.Culture);
                    var (sign, amount) = ($"\"{(text == Money ? Book.Culture.CurrencySymbol : text)}\"", "#,0" + (places > 0 ? "." + new string('0', places) : ""));
                    var money = usual.IndexOf(Book.Culture.CurrencySymbol, StringComparison.Ordinal) > usual.IndexOf('0') ? $"{amount} {sign}" : sign + amount;
                    return $"{money};-{money};{money}";
                default:
                    return "";
            }
        }
    }

    /// <summary>What a format of the model is among these.</summary>
    public static ModelFormatObject Of(BookPart owner, string format)
    {
        // The part for positive numbers says it; what stands between quotes is a sign.
        var first = format.Split(';')[0];
        var digits = string.Concat(first.Where((c, i) => c is '0' or '#' or '.' or ',' && first.AsSpan(0, i).Count('"') % 2 == 0));
        var plain = digits.Length > 0 && digits.Contains('0');
        var places = digits.IndexOf('.') is >= 0 and var point ? digits.Length - point - 1 : 0;
        var made = new ModelFormatObject(owner, format.Length == 0 || format.Equals("General", StringComparison.OrdinalIgnoreCase) ? "General"
            : first.Contains("TRUE", StringComparison.OrdinalIgnoreCase) ? "Boolean" : !plain ? "Date" : first.Contains("E+", StringComparison.OrdinalIgnoreCase) || first.Contains("E-", StringComparison.OrdinalIgnoreCase) ? "ScientificNumber"
            : first.Contains('%') ? "PercentageNumber" : first.Any(c => c is not ('0' or '#' or '.' or ',')) ? "Currency" : places > 0 ? "DecimalNumber" : "WholeNumber")
        {
            thousands = digits.Contains(','), places = places,
        };
        if (made.kind == "ScientificNumber")
            made.places = first.IndexOf('.') is >= 0 and var dot ? first.AsSpan(dot + 1).IndexOfAnyExcept('0', '#') is >= 0 and var end ? end : 0 : 0;
        made.text = made.kind switch
        {
            "Date" => format == "General Date" ? "General" : format,
            "Currency" => first.Split('"').ElementAtOrDefault(1) is { Length: > 0 } sign && sign != owner.Book.Culture.CurrencySymbol ? sign : Money,
            _ => "",
        };
        return made;
    }

    public override VbaType Type => Described[kind];

    public override VbaObject? Parent => owner;
}
