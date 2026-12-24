using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// A named style: one of the workbook's, or one of Excel's own that a workbook has once it is used or changed.
/// </summary>
sealed class StyleObject(Workbook book, StyleName name) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<StyleObject>("Style", t =>
    {
        t.Get("Name As String", o => o.name.Name(o.Book.Culture));
        t.Get("NameLocal As String", o => o.name.Local(o.Book.Culture));
        t.Get("Value As String", o => o.name.Name(o.Book.Culture));
        t.Get("_Default As String", o => o.name.Name(o.Book.Culture));
        t.Hide("_Default");
        t.Default("_Default");
        t.Get("BuiltIn As Boolean", o => o.name.IsBuiltIn);
        t.Get("Font As Font", o => new FontObject(o.Look));
        t.Get("Interior As Interior", o => new InteriorObject(o.Look));
        t.Get("Borders As Borders", o => new BordersObject(o.Look));
        Included(t, "IncludeNumber", FormatParts.Number);
        Included(t, "IncludeFont", FormatParts.Font);
        Included(t, "IncludeAlignment", FormatParts.Alignment);
        Included(t, "IncludeBorder", FormatParts.Border);
        Included(t, "IncludePatterns", FormatParts.Fill);
        Included(t, "IncludeProtection", FormatParts.Protection);
        LookProperties.Describe(t, o => o.Look, typed: true);
        // No style merges cells: reading it fails in Excel, too.
        t.Property("MergeCells", _ => throw ExcelErrors.CannotGet("MergeCells", "Style"), (_, _) => throw ExcelErrors.CannotSet("MergeCells", "Style"));
        t.Method("Delete As Variant", o =>
        {
            var name = o.name;
            if (name.IsNormal)
                throw ExcelErrors.MethodFailed("Delete", "Style");
            if (name.Find(o.Book) != null)
                o.Book.DeleteNamedStyle(name.Filed);
            // One of Excel's own is not among the styles any more until it is added again; files know nothing of that.
            if (name.IsBuiltIn)
                o.Excel.StylesTaken(o.Book).Add(name.BuiltinId);
            return true;
        });
        t.Inherits(Shared);
    });

    readonly StyleName given = name;

    /// <summary>The style's name, as long as there is the style.</summary>
    /// <exception cref="VbaException">Error 424: it was deleted.</exception>
    StyleName name => given.IsBuiltIn ? given : given.Find(Book) != null ? given : throw new VbaException(424);

    /// <summary>The style's name as the engine takes it.</summary>
    public string Filed => name.Filed;

    StyleLook Look => new(this, name);

    public override VbaType Type => Described;

    public override object Identity => (Book, given);

    static void Included(VbaTypeBuilder<StyleObject> t, string signature, FormatParts part) => t.Property(signature + " As Boolean",
        o => (o.name.Parts(o.Book) & part) != 0, (o, value) => o.Book.IncludeInStyle(o.name.Filed, part, value.ToBoolean()));
}

/// <summary>The look of a named style.</summary>
sealed class StyleLook(StyleObject owner, StyleName name) : LookTarget(owner.Book, owner)
{
    public override IEnumerable<Formatting> Looks
    {
        get
        {
            var styles = Book.Styles;
            if (name.Find(Book) is { Format: { } format })
                return [new Formatting(format)];
            // One of Excel's own that the workbook does not have: Normal with what it says otherwise.
            var normal = StyleName.Normal.Find(Book)?.Format ?? new CellFormat(styles) { Font = styles.DefaultFont };
            return name.IsNormal ? [new Formatting(normal)] : name.Own is { } own ? [new Formatting(normal, own.Look)] : throw ExcelErrors.Failed();
        }
    }

    /// <summary>Changes the style. A part it does not include it takes on for itself, and gives it no cell (measured).</summary>
    public override void Change(Func<Formatting, FormatChange> change) => Book.ChangeNamedStyle(name.Filed, change(Looks.First()), false);

    // The sides of ranges are none of a style's: no line where it includes borders, else Null (measured); changed, they are those of its cells.
    public override IEnumerable<BorderEdge?> Lines(BorderPlace place) => place is not (BorderPlace.Left or BorderPlace.Right or BorderPlace.Top or BorderPlace.Bottom) ? base.Lines(place)
        : [(name.Parts(Book) & FormatParts.Border) != 0 ? default(BorderEdge) : null];

    public override IEnumerable<BorderPlace> Places(IEnumerable<BorderPlace> places) =>
        [BorderPlace.EachLeft, BorderPlace.EachRight, BorderPlace.EachTop, BorderPlace.EachBottom, BorderPlace.DiagonalDown, BorderPlace.DiagonalUp];
}

/// <summary>The name of a style: for one of Excel's own its number among them, whatever language the workbook was made in.</summary>
readonly record struct StyleName(int BuiltinId, int Level, string? Given)
{
    public static readonly StyleName Normal = new(0, 0, null);

    public static StyleName Of(NamedStyle style) => style.BuiltinId >= 0 ? new(style.BuiltinId, style.OutlineLevel, null) : new(-1, 0, style.Name);

    public bool IsBuiltIn => BuiltinId >= 0;

    public bool IsNormal => BuiltinId == 0;

    /// <summary>What the engine knows of one of Excel's own.</summary>
    public BuiltinStyles.Style? Own
    {
        get
        {
            var id = BuiltinId;
            return id > 0 ? BuiltinStyles.Names.Select(BuiltinStyles.Find).FirstOrDefault(s => s!.Id == id) : null;
        }
    }

    /// <summary>The name files give it: that of Excel's own in English.</summary>
    public string Filed => Given ?? (BuiltinId switch
    {
        0 => "Normal",
        1 => "RowLevel_" + (Level + 1),
        2 => "ColLevel_" + (Level + 1),
        _ => Own?.Name ?? "",
    });

    /// <summary>The style of the workbook; null where it has it not, or no longer.</summary>
    public NamedStyle? Find(Workbook book)
    {
        foreach (var style in book.Styles.NamedStyles)
        {
            if (IsBuiltIn ? style.BuiltinId == BuiltinId && style.OutlineLevel == Level : style.BuiltinId < 0 && string.Equals(style.Name, Given, StringComparison.OrdinalIgnoreCase))
                return style;
        }
        return null;
    }

    /// <summary>The parts of a format the style gives cells.</summary>
    public FormatParts Parts(Workbook book)
    {
        if (Find(book) is not { } style)
            return IsNormal ? FormatParts.All : Own?.Parts ?? FormatParts.None;
        return Enum.GetValues<FormatParts>().Where(p => p is not (FormatParts.None or FormatParts.All) && book.Styles.Includes(style, p)).Aggregate(FormatParts.None, (all, p) => all | p);
    }

    /// <summary>
    /// The name a macro sees: of the oldest of Excel's own the English one, which macros of every language have for them, of the later ones the user's language's
    /// (measured in German).
    /// </summary>
    public string Name(Culture culture) => Given ?? (BuiltinId <= 9 ? Filed : Local(culture));

    /// <summary>The name in the user's language.</summary>
    public string Local(Culture culture) => Given ?? StyleWords.Local(Filed, culture);

    /// <summary>The styles of a workbook with all of Excel's own, in the order of their names.</summary>
    public static StyleName[] All(Workbook book)
    {
        var names = new HashSet<StyleName> { Normal };
        foreach (var style in book.Styles.NamedStyles)
        {
            if (!style.Hidden)
                names.Add(Of(style));
        }
        foreach (var name in BuiltinStyles.Names)
        {
            // Those of links a workbook has only once it has links (measured).
            if (BuiltinStyles.Find(name) is { Id: not (8 or 9) and var id })
                names.Add(new StyleName(id, 0, null));
        }
        var culture = book.Culture;
        var gone = ExcelApplication.Of(book).StylesTaken(book);
        return [.. names.Where(n => !gone.Contains(n.BuiltinId) || n.Find(book) != null).OrderBy(n => n.Local(culture), Comparer<string>.Create((a, b) => culture.Compare(a, b)))];
    }

    /// <summary>
    /// The style a name means, in the user's language or in English; null where there is none. Excel knows the later ones of its own only by the names of the
    /// user's language; here a macro from elsewhere finds them, too.
    /// </summary>
    public static StyleName? Find(Workbook book, string text)
    {
        foreach (var name in All(book))
        {
            if (name.Is(text, book.Culture))
                return name;
        }
        return null;
    }

    /// <summary>The one of Excel's own a name means; null for none.</summary>
    public static StyleName? OwnBy(string text, Culture culture)
    {
        foreach (var name in BuiltinStyles.Names)
        {
            if (new StyleName(BuiltinStyles.Find(name)!.Id, 0, null) is var own && own.Is(text, culture))
                return own;
        }
        return null;
    }

    bool Is(string text, Culture culture) => Same(Name(culture), text) || Same(Local(culture), text) || Same(Filed, text);

    static bool Same(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
}

/// <summary>The styles of a workbook.</summary>
sealed class StylesObject(Workbook book) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<StylesObject>("Styles", t =>
    {
        t.Collection("Style", o => StyleName.All(o.Book).Length, (o, index) => new StyleObject(o.Book, o.Find(index)), o => StyleName.All(o.Book).Select(n => (VbaValue)new StyleObject(o.Book, n)).ToArray());
        t.Method("Add(Name As String, [BasedOn]) As Style", (o, a) =>
        {
            var name = a[0].ToText();
            if (name.Trim().Length == 0 || StyleName.Find(o.Book, name) != null)
                throw ExcelErrors.MethodFailed("Add", "Styles");
            // One of Excel's own that was deleted comes back by its name.
            if (StyleName.OwnBy(name, o.Book.Culture) is { } own)
            {
                o.Excel.StylesTaken(o.Book).Remove(own.BuiltinId);
                return new StyleObject(o.Book, own);
            }
            // Based on a cell it is like the style the cell has, not like the cell itself (measured).
            var like = a.RangeOrNull(1) is { } cells ? cells.Sheet.Style(cells.Area.Row, cells.Area.Column).NamedStyle : null;
            o.Book.AddNamedStyle(name, like?.Format is { } format ? new Formatting(format).AsChange() : new FormatChange(), like == null ? FormatParts.All : StyleName.Of(like).Parts(o.Book));
            return new StyleObject(o.Book, new StyleName(-1, 0, name));
        });
        t.Method("Merge(Workbook) As Variant", (o, a) =>
        {
            var from = a.Object<WorkbookObject>(0)?.Book ?? throw ExcelErrors.Mismatch();
            foreach (var style in from.Styles.NamedStyles.Where(s => s.Format != null).ToArray())
            {
                var (name, look) = (StyleName.Of(style), new Formatting(style.Format!).AsChange());
                // What both have takes over the other's look.
                if (name.Find(o.Book) != null || name.IsBuiltIn)
                    o.Book.ChangeNamedStyle(name.Filed, look);
                else
                    o.Book.AddNamedStyle(name.Filed, look, name.Parts(from));
            }
            return true;
        });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override object Identity => (Book, typeof(StylesObject));

    StyleName Find(VbaValue index)
    {
        if (index.AsObject is { } held)
            index = held.GetDefault();
        if (index.IsText)
            return StyleName.Find(Book, index.ToText()) ?? throw ExcelErrors.OutOfRange();
        var all = StyleName.All(Book);
        return index.ToInt32() is >= 1 and var place && place <= all.Length ? all[place - 1] : throw ExcelErrors.OutOfRange();
    }
}

/// <summary>What Excel calls its own styles in the user's language, as far as it was asked (German); English for the others.</summary>
static class StyleWords
{
    public static string Local(string name, Culture culture) => culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) && German.TryGetValue(name, out var word) ? word : name;

    static readonly Dictionary<string, string> German = Words(
        ("Normal", "Standard"), ("Comma", "Komma"), ("Comma [0]", "Dezimal [0]"), ("Currency", "Währung"), ("Currency [0]", "Währung [0]"), ("Percent", "Prozent"),
        ("Good", "Gut"), ("Bad", "Schlecht"), ("Neutral", "Neutral"), ("Input", "Eingabe"), ("Output", "Ausgabe"), ("Calculation", "Berechnung"), ("Check Cell", "Zelle überprüfen"),
        ("Linked Cell", "Verknüpfte Zelle"), ("Note", "Notiz"), ("Warning Text", "Warnender Text"), ("Explanatory Text", "Erklärender Text"), ("Total", "Ergebnis"),
        ("Title", "Überschrift"), ("Heading 1", "Überschrift 1"), ("Heading 2", "Überschrift 2"), ("Heading 3", "Überschrift 3"), ("Heading 4", "Überschrift 4"));

    static Dictionary<string, string> Words(params (string Name, string Word)[] pairs)
    {
        var words = pairs.ToDictionary(p => p.Name, p => p.Word, StringComparer.OrdinalIgnoreCase);
        for (var i = 1; i <= 6; i++)
        {
            words[$"Accent{i}"] = $"Akzent{i}";
            foreach (var share in new[] { 20, 40, 60 })
                words[$"{share}% - Accent{i}"] = $"{share} % - Akzent{i}";
        }
        return words;
    }
}
