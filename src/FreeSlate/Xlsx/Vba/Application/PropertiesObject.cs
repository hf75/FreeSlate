using System.Globalization;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What a workbook says about itself: the properties all documents of Office have, or those of its own.</summary>
sealed class DocumentPropertiesObject(Workbook book, bool isBuiltIn) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<DocumentPropertiesObject>("DocumentProperties", t =>
    {
        t.Get("Count As Long", o => o.Names.Count);
        t.Get("Item(Index) As DocumentProperty", (o, a) => o.Find(a[0]));
        t.Default("Item");
        t.Each(o => o.Names.Select(o.Of));
        t.Method("Add(Name As String, LinkToContent As Boolean, [Type], [Value], [LinkSource]) As DocumentProperty", (o, a) => o.Add(a));
        t.Inherits(Shared);
    });

    /// <summary>-2147467259: what the object cannot give or do, without a reason.</summary>
    public static VbaException Unspecified() => new(-2147467259, "Automation error: unspecified error.");

    public override VbaType Type => Described;

    public override object Identity => (Origin, isBuiltIn);

    IReadOnlyList<string> Names => isBuiltIn ? BuiltInProperty.Names : [.. Book.CustomProperties.Keys];

    VbaObject Of(string name) => isBuiltIn ? new DocumentPropertyObject(Book, BuiltInProperty.Find(name)!, name) : new DocumentPropertyObject(Book, null, name);

    VbaObject Find(VbaValue index)
    {
        var names = Names;
        // An index out of range and an unknown name are both error 5 (measured).
        return Of(names[ArgumentReading.Place(index, names.Count, i => names[i]) is >= 0 and var place ? place : throw ExcelErrors.Invalid()]);
    }

    VbaValue Add(VbaArguments a)
    {
        var name = a[0].ToText();
        if (isBuiltIn || name.Length is 0 or > 255 || Book.CustomProperties.ContainsKey(name))
            throw Unspecified();
        var link = a[1].ToBoolean() ? a.Text(4) ?? throw Unspecified() : null;
        if (link == null && !a.Has(3))
            throw Unspecified();
        var value = link != null ? Linked(link) : a[3];
        Book.SetCustomProperty(name, DocumentPropertyObject.Typed(value, a.Whole(2, DocumentPropertyObject.TypeOf(value))));
        if (link != null)
            Book.LinkCustomProperty(name, link);
        return new DocumentPropertyObject(Book, null, name);
    }

    /// <summary>The value of the cell a name of the workbook stands for: what a property tied to the name is worth.</summary>
    VbaValue Linked(string link) => Book.Names[link] is { } name && new NameObject(name).Cells is { } cells ? CellValues.Of(cells.Sheet[cells.Area.Row, cells.Area.Column]) is { IsEmpty: false } value ? value : "" : throw Unspecified();
}

/// <summary>One of the properties all documents of Office have, with where a workbook keeps it.</summary>
/// <param name="Name">Its name.</param>
/// <param name="Type">MsoDocProperties: 1 a number, 3 a date, 4 a text.</param>
/// <param name="IsCore">In which of the parts it is kept.</param>
/// <param name="Element">Its name there; null for one workbooks do not have (how many slides).</param>
sealed record BuiltInProperty(string Name, int Type, bool IsCore, string? Element)
{
    const int Number = 1, Date = 3, Text = 4;

    /// <summary>All of them in Excel's order.</summary>
    static readonly BuiltInProperty[] All =
    [
        new("Title", Text, true, "title"), new("Subject", Text, true, "subject"), new("Author", Text, true, "creator"), new("Keywords", Text, true, "keywords"), new("Comments", Text, true, "description"), new("Template", Text, false, "Template"),
        new("Last author", Text, true, "lastModifiedBy"), new("Revision number", Text, true, "revision"), new("Application name", Text, false, "Application"), new("Last print date", Date, true, "lastPrinted"),
        new("Creation date", Date, true, "created"), new("Last save time", Date, true, "modified"), new("Total editing time", Number, false, "TotalTime"), new("Number of pages", Number, false, null), new("Number of words", Number, false, null),
        new("Number of characters", Number, false, null), new("Security", Number, false, null), new("Category", Text, true, "category"), new("Format", Text, false, "PresentationFormat"), new("Manager", Text, false, "Manager"),
        new("Company", Text, false, "Company"), new("Number of bytes", Number, false, null), new("Number of lines", Number, false, null), new("Number of paragraphs", Number, false, null), new("Number of slides", Number, false, null),
        new("Number of notes", Number, false, null), new("Number of hidden Slides", Number, false, null), new("Number of multimedia clips", Number, false, null), new("Hyperlink base", Text, false, "HyperlinkBase"),
        new("Number of characters (with spaces)", Number, false, null), new("Content type", Text, true, "contentType"), new("Content status", Text, true, "contentStatus"), new("Language", Text, true, "language"),
        new("Document version", Text, true, "version"),
    ];

    public static IReadOnlyList<string> Names { get; } = [.. All.Select(p => p.Name)];

    public static BuiltInProperty? Find(string name) => All.FirstOrDefault(p => string.Equals(p.Name, name, StringComparison.OrdinalIgnoreCase));
}

/// <summary>A property of a workbook.</summary>
/// <param name="book">The workbook.</param>
/// <param name="builtIn">What it is, for one all documents have.</param>
/// <param name="name">Its name.</param>
sealed class DocumentPropertyObject(Workbook book, BuiltInProperty? builtIn, string name) : BookPart(book)
{
    const int Number = 1, Logical = 2, Date = 3, Text = 4, Float = 5;

    public static readonly VbaType Described = VbaType.Of<DocumentPropertyObject>("DocumentProperty", t =>
    {
        t.Property("Name As String", o => o.Name, (o, value) => o.Rename(value.ToText()));
        t.Property("Value", o => o.Value, (o, value) => o.Value = value);
        t.Default("Value");
        t.Property("Type As MsoDocProperties", o => o.Kind, (o, value) => o.SetKind(value.ToInt32()));
        t.Property("LinkToContent As Boolean", o => o.Link != null, (o, value) =>
        {
            if (!value.ToBoolean() && o.Link != null)
                o.Book.LinkCustomProperty(o.Name, null);
            else if (value.ToBoolean() && o.Link == null)
                throw DocumentPropertiesObject.Unspecified();
        });
        t.Property("LinkSource As String", o => o.Link ?? throw DocumentPropertiesObject.Unspecified(), (o, value) =>
        {
            if (o.BuiltIn != null)
                throw DocumentPropertiesObject.Unspecified();
            o.Book.LinkCustomProperty(o.Name, value.ToText());
        });
        t.Method("Delete As Long", o =>
        {
            if (o.BuiltIn != null)
                throw DocumentPropertiesObject.Unspecified();
            o.Book.SetCustomProperty(o.Name, null);
            return 0;
        });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => new DocumentPropertiesObject(Book, builtIn != null);

    BuiltInProperty? BuiltIn => builtIn;

    string called = name;

    string Name => builtIn?.Name ?? (Book.CustomProperties.ContainsKey(called) ? Book.CustomProperties.Keys.First(k => string.Equals(k, called, StringComparison.OrdinalIgnoreCase)) : throw DocumentPropertiesObject.Unspecified());

    string? Link => builtIn == null ? Book.CustomPropertyLink(Name) : null;

    int Kind => builtIn?.Type ?? Book.CustomProperties[Name] switch { int => Number, double => Float, bool => Logical, DateTime => Date, _ => Text };

    void Rename(string to)
    {
        if (builtIn != null || to.Length is 0 or > 255 || !string.Equals(to, called, StringComparison.OrdinalIgnoreCase) && Book.CustomProperties.ContainsKey(to))
            throw DocumentPropertiesObject.Unspecified();
        Book.RenameCustomProperty(Name, to);
        called = to;
    }

    VbaValue Value
    {
        get
        {
            if (builtIn == null)
            {
                return Book.CustomProperties[Name] switch
                {
                    int whole => whole,
                    double number => number,
                    bool logical => logical,
                    DateTime time => VbaValue.Date(time.ToLocalTime()),
                    var other => other.ToString() ?? "",
                };
            }
            var text = builtIn.Element is { } element ? Book.PropertyText(builtIn.IsCore, element) : null;
            // What a workbook does not have is an error, but for texts (measured).
            return builtIn switch
            {
                { Name: "Application name" } => text ?? "Microsoft Excel",
                { Name: "Revision number" } => text != null ? text : default(VbaValue),
                { Name: "Creation date" } when text == null => VbaValue.Date(Excel.Host.Now),
                { Type: Date } => Workbook.PropertyTime(text) is { } time ? VbaValue.Date(time) : throw DocumentPropertiesObject.Unspecified(),
                { Type: Number } => int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) ? number : throw DocumentPropertiesObject.Unspecified(),
                _ => text ?? "",
            };
        }
        set
        {
            if (builtIn == null)
            {
                Book.SetCustomProperty(Name, Typed(value, Kind));
                return;
            }
            if (builtIn is not { Element: { } element })
                throw DocumentPropertiesObject.Unspecified();
            Book.SetPropertyText(builtIn.IsCore, element, builtIn.Type switch
            {
                Date => DateTime.SpecifyKind(value.ToDateTime(), DateTimeKind.Local).ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture),
                Number => value.ToInt32().ToString(CultureInfo.InvariantCulture),
                _ => value.ToText(),
            });
        }
    }

    void SetKind(int kind)
    {
        if (builtIn != null || kind is < Number or > Float)
            throw DocumentPropertiesObject.Unspecified();
        Book.SetCustomProperty(Name, Typed(Value, kind));
    }

    /// <summary>A value as a property of a type holds it.</summary>
    /// <exception cref="VbaException">Error 13: it cannot be one.</exception>
    public static object Typed(VbaValue value, int type) => type switch
    {
        Number => value.ToInt32(),
        Logical => value.ToBoolean(),
        Date => DateTime.SpecifyKind(value.ToDateTime(), DateTimeKind.Local),
        Float => value.ToDouble(),
        Text => value.ToText(),
        _ => throw DocumentPropertiesObject.Unspecified(),
    };

    /// <summary>The type a value has by itself.</summary>
    public static int TypeOf(VbaValue value) => value.Kind switch { VbaKind.Boolean => Logical, VbaKind.Date => Date, VbaKind.Integer or VbaKind.Long or VbaKind.Byte => Number, VbaKind.String or VbaKind.Empty => Text, _ => Float };
}
