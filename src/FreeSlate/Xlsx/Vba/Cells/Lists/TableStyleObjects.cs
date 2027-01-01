using FreeSlate.Vba;
using FreeSlate.Xlsx.Slicers;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The styles for tables and pivot tables, for slicers and for timelines: Excel's own first, in this order (measured), then the workbook's.</summary>
sealed class TableStylesObject(Workbook book) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<TableStylesObject>("TableStyles", t =>
    {
        t.Collection("TableStyle", o => o.Names.Count, (o, index) => o.Find(index));
        t.Method("Item(Index) As TableStyle", (o, a) => o.Find(a[0]));
        // A new one is offered for nothing yet (measured).
        t.Method("Add(TableStyleName As String) As TableStyle", (o, a) =>
        {
            var made = o.Book.AddTableStyle(a[0].ToText());
            (made.ForTables, made.ForPivotTables) = (false, false);
            return new TableStyleObject(o.Book, made.Name);
        });
        t.Inherits(Shared);
    });

    IReadOnlyList<string> Names =>
    [
        .. TableStyle.Names, .. SlicerStyle.Names.OrderBy(Tone), .. SlicerStyle.TimelineNames,
        // One of slicers stands in the file among those of tables too.
        .. Book.Styles.TableStyles.Select(s => s.Name).Union(Book.Styles.SlicerStyles.Select(s => s.Name), StringComparer.OrdinalIgnoreCase)
            .Union(Book.Styles.TimelineStyles.Select(s => s.Name), StringComparer.OrdinalIgnoreCase),
    ];

    /// <summary>The light ones come first, the dark ones last.</summary>
    static int Tone(string name) => name.Contains("Light", StringComparison.Ordinal) ? 0 : name.Contains("Dark", StringComparison.Ordinal) ? 2 : 1;

    VbaObject Find(VbaValue index)
    {
        // Those of slicers and timelines are found by their names (measured).
        if (index.IsText)
            return (Book.Styles.TableStyle(index.ToText())?.Name ?? TableStyleObject.PanelOf(Book, index.ToText())?.Name) is { } known ? new TableStyleObject(Book, known) : throw ExcelErrors.OutOfRange();
        return index.ToInt32() is >= 1 and var number && Names is var names && number <= names.Count ? new TableStyleObject(Book, names[number - 1]) : throw ExcelErrors.OutOfRange();
    }

    public override VbaType Type => Described;
}

/// <summary>A style for tables, pivot tables, slicers or timelines.</summary>
sealed class TableStyleObject(Workbook book, string name) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<TableStyleObject>("TableStyle", t =>
    {
        t.Get("Name As String", o => o.Called);
        t.Get("_Default As String", o => o.Called);
        t.Default("_Default");
        t.Get("NameLocal As String", o => o.IsBuiltin ? Local(o.Called, o.Book.Culture) : o.Called);
        t.Get("BuiltIn As Boolean", o => o.IsBuiltin);
        t.Property("ShowAsAvailableTableStyle As Boolean", o => o.Side == null && o.Own.ForTables, (o, value) => o.OfTables(value).ForTables = value.ToBoolean());
        t.Property("ShowAsAvailablePivotTableStyle As Boolean", o => o.Side == null && o.Own.ForPivotTables, (o, value) => o.OfTables(value).ForPivotTables = value.ToBoolean());
        t.Property("ShowAsAvailableSlicerStyle As Boolean", o => o.Side is { ForTimelines: false, Offered: true }, (o, value) => o.Offer(false, value.ToBoolean()));
        t.Property("ShowAsAvailableTimelineStyle As Boolean", o => o.Side is { ForTimelines: true, Offered: true }, (o, value) => o.Offer(true, value.ToBoolean()));
        t.Get("TableStyleElements As TableStyleElements", o => new TableStyleElementsObject(o));
        // Tables and slicers that have it get the one new ones have (measured).
        t.Method("Delete", o =>
        {
            if (o.IsBuiltin)
                throw ExcelErrors.Failed();
            if (o.Side is { } side)
                o.Book.DeleteSlicerStyle(side);
            else
                o.Book.DeleteTableStyle(o.Own);
        });
        // Without a name Excel makes a style nobody can ask for; here it is numbered.
        t.Method("Duplicate([NewTableStyleName]) As TableStyle", (o, a) =>
        {
            var name = a.Text(0, "");
            for (var n = 2; name.Length == 0; n++)
            {
                var numbered = o.Called + " " + n.ToString(System.Globalization.CultureInfo.InvariantCulture);
                if (o.Book.Styles.TableStyle(numbered) == null && PanelOf(o.Book, numbered) == null)
                    name = numbered;
            }
            return new TableStyleObject(o.Book, o.Side is not { } side ? o.Book.AddTableStyle(name, o.Own).Name : side.ForTimelines ? o.Book.AddTimelineStyle(name, side).Name : o.Book.AddSlicerStyle(name, side).Name);
        });
        t.Inherits(Shared);
    });

    // ---- Slicers and timelines

    /// <summary>The style of slicers or of timelines of a name; null where there is none.</summary>
    public static SlicerStyle? PanelOf(Workbook book, string name) => book.Styles.SlicerStyle(name) ?? book.Styles.TimelineStyle(name);

    /// <summary>The style a macro names for new slicers, or new timelines.</summary>
    /// <exception cref="VbaException">Error 5: there is no such style.</exception>
    public static string Panel(Workbook book, VbaValue value, bool timelines) =>
        (value.AsObject is TableStyleObject given ? given.Side : PanelOf(book, value.ToText())) is { } style && style.ForTimelines == timelines ? style.Name : throw ExcelErrors.Invalid();

    /// <summary>The style as one of slicers or timelines; null where it is one of tables, or of nothing yet.</summary>
    public SlicerStyle? Side => PanelOf(Book, name);

    string Called => Side?.Name ?? Own.Name;

    bool IsBuiltin => Side?.Builtin ?? Own.Builtin;

    /// <summary>The style as one of tables. A style is offered for one kind of objects: for another it is error 5 (measured).</summary>
    TableStyle OfTables(VbaValue value) => !value.ToBoolean() || Side is not { } side ? Own : side.Builtin || side.Offered ? throw ExcelErrors.Invalid() : Book.Styles.TurnSlicerStyle(side);

    void Offer(bool timelines, bool on)
    {
        if (IsBuiltin)
            throw ExcelErrors.Invalid();
        if (Side is { } side)
        {
            if (side.ForTimelines == timelines)
                side.Offered = on;
            else if (on && side.Offered)
                throw ExcelErrors.Invalid();
            else if (on)
                Book.Styles.TurnTableStyle(Book.Styles.TurnSlicerStyle(side), timelines);
        }
        else if (on)
        {
            Turned(timelines);
        }
    }

    /// <summary>The style as one of slicers or of timelines: one that is offered for nothing becomes one.</summary>
    /// <exception cref="VbaException">Error 5: it is one of tables.</exception>
    public SlicerStyle Turned(bool timelines) => Side is { } side ? side.ForTimelines == timelines ? side : throw ExcelErrors.Invalid()
        : Own is { Builtin: false, ForTables: false, ForPivotTables: false } own ? Book.Styles.TurnTableStyle(own, timelines) : throw ExcelErrors.Invalid();

    /// <summary>The style new tables, or new pivot tables, get, as the workbook has it: a style, or where they get none the user's word for that (measured: "Keine").</summary>
    public static VbaValue Usual(Workbook book, string? name) => name != null ? new TableStyleObject(book, name) : book.Culture.Name.StartsWith("de", StringComparison.Ordinal) ? "Keine" : "None";

    /// <summary>The name of the style that is to be the one of new tables; what is none leaves them without one (measured).</summary>
    public static string Chosen(Workbook book, VbaValue value) => value.AsObject is TableStyleObject style ? style.Own.Name : book.Styles.TableStyle(value.ToText())?.Name ?? "";

    static readonly (string Kind, string English, string German)[] kinds =
    [
        ("TableStyle", "Table Style ", "Tabellenformat - "), ("PivotStyle", "Pivot Style ", "Pivotformat - "), ("TimeSlicerStyle", "Timeline Style ", "Zeitachsen-Formatvorlage "),
        ("SlicerStyleOther", "Slicer Style Other ", "Datenschnittformat Sonstige "), ("SlicerStyle", "Slicer Style ", "Datenschnittformat - "),
    ];

    static readonly (string English, string German)[] tones = [("Light", "Hell"), ("Medium", "Mittel"), ("Dark", "Dunkel")];

    /// <summary>The name the user sees of a style of Excel's own: "Table Style Medium 2", in German as measured ("Tabellenformat - Mittel 2"); in other languages as in English, which nobody measured.</summary>
    internal static string Local(string name, Culture culture)
    {
        var german = culture.Name.StartsWith("de", StringComparison.Ordinal);
        foreach (var (kind, english, local) in kinds)
        {
            if (!name.StartsWith(kind, StringComparison.Ordinal))
                continue;
            var rest = name[kind.Length..];
            foreach (var (tone, word) in tones)
            {
                if (rest.StartsWith(tone, StringComparison.Ordinal))
                    rest = (german ? word : tone) + " " + rest[tone.Length..];
            }
            return (german ? local : english) + rest;
        }
        return name;
    }

    /// <summary>The name of the style a macro gives for a table: null for none, an empty text.</summary>
    /// <exception cref="VbaException">Error 450: there is no such style (measured).</exception>
    public static string? Named(Workbook book, VbaValue style)
    {
        if (style.AsObject is TableStyleObject given)
            return given.Own.Name;
        if (style.IsEmpty || style.IsText && style.ToText().Trim('\0').Length == 0)
            return null;
        return style.IsText && book.Styles.TableStyle(style.ToText()) is { } found ? found.Name : throw new VbaException(450);
    }

    /// <exception cref="VbaException">Error 424: the style was deleted.</exception>
    public TableStyle Own => Book.Styles.TableStyle(name) ?? throw ExcelErrors.Deleted();

    public override VbaType Type => Described;

    public override object Identity => (Origin, name.ToUpperInvariant());
}

/// <summary>What a style makes of the parts of tables, by their numbers (XlTableStyleElementType).</summary>
sealed class TableStyleElementsObject(TableStyleObject style) : BookPart(style.Book)
{
    /// <summary>How many parts there are: those of tables and pivot tables, then those of slicers and timelines.</summary>
    const int All = 43;

    public static readonly VbaType Described = VbaType.Of<TableStyleElementsObject>("TableStyleElements", t =>
    {
        t.Get("Count As Long", _ => All);
        t.Method("Item(Index As XlTableStyleElementType) As TableStyleElement", (o, a) => o.Element(a[0].ToInt32()));
        t.Get("_Default(Index As XlTableStyleElementType) As TableStyleElement", (o, a) => o.Element(a[0].ToInt32()));
        t.Default("_Default");
        t.Each(o => Enumerable.Range(0, All).Select(i => (VbaValue)o.Element(i)));
        t.Inherits(Shared);
    });

    TableStyleElementObject Element(int number) => number is >= 0 and < All ? new(style, number) : throw ExcelErrors.OutOfRange();

    public override VbaType Type => Described;

    public override VbaObject? Parent => style;
}

/// <summary>What a style makes of one part of a table.</summary>
sealed class TableStyleElementObject(TableStyleObject style, int number) : BookPart(style.Book)
{
    public static readonly VbaType Described = VbaType.Of<TableStyleElementObject>("TableStyleElement", t =>
    {
        t.Get("HasFormat As Boolean", o => o.Format != null);
        t.Get("Interior As Interior", o => new InteriorObject(o.Look));
        t.Get("Font As Font", o => new FontObject(o.Look));
        t.Get("Borders As Borders", o => new BordersObject(o.Look));
        // Only stripes have a size, and none is told before they have a format or a size of their own (measured).
        t.Property("StripeSize As Long", o => o.Stripe is { } stripe && o.Style.Own.StripeSize(stripe) is var size && (size > 1 || o.Format != null) ? size : throw ExcelErrors.NoSuchMember(),
            (o, value) => o.Style.Own.SetStripeSize(o.Stripe ?? throw ExcelErrors.NoSuchMember(), value.ToInt32() is >= 1 and <= 9 and var size ? size : throw ExcelErrors.CannotSet("StripeSize", "TableStyleElement")));
        t.Method("Clear", o => o.Give(new FormatChange()));
        t.Inherits(Shared);
    });

    TableStyleObject Style => style;

    TableStylePart? Part => number < TableStyle.PartCount ? (TableStylePart)number : null;

    /// <summary>The parts of slicers and timelines in the order of their numbers for macros, from 28 on.</summary>
    static readonly SlicerStylePart[] Panels =
    [
        SlicerStylePart.UnselectedItemWithData, SlicerStylePart.UnselectedItemWithNoData, SlicerStylePart.SelectedItemWithData, SlicerStylePart.SelectedItemWithNoData, SlicerStylePart.HoveredUnselectedItemWithData,
        SlicerStylePart.HoveredSelectedItemWithData, SlicerStylePart.HoveredUnselectedItemWithNoData, SlicerStylePart.HoveredSelectedItemWithNoData, SlicerStylePart.SelectionLabel, SlicerStylePart.TimeLevel,
        SlicerStylePart.PeriodLabel1, SlicerStylePart.PeriodLabel2, SlicerStylePart.SelectedTimeBlock, SlicerStylePart.UnselectedTimeBlock, SlicerStylePart.SelectedTimeBlockSpace,
    ];

    /// <summary>The part of slicers and timelines: the whole and the header are parts of tables as well.</summary>
    SlicerStylePart? Panel => number is 0 or 1 ? (SlicerStylePart)number : number >= TableStyle.PartCount && number - TableStyle.PartCount < Panels.Length ? Panels[number - TableStyle.PartCount] : null;

    TableStylePart? Stripe => Part is >= TableStylePart.FirstRowStripe and <= TableStylePart.SecondColumnStripe and var part ? part : null;

    DifferentialFormat? Format => style.Side is { } side && Panel is { } panel ? side[panel] : Part is { } part && style.Side is not { Builtin: true } ? style.Own[part] : null;

    ChangeLook Look => new(Book, this, () => Format is { } format ? Stylesheet.Changes(format, Book.Styles) : new FormatChange(), Give);

    /// <summary>Has the part look so and no otherwise.</summary>
    void Give(FormatChange look)
    {
        if (Panel is { } panel && (style.Side != null || Part == null))
        {
            var side = style.Side ?? style.Turned(panel >= SlicerStylePart.SelectionLabel);
            if (side.Builtin)
                throw ExcelErrors.Invalid();
            side.Format(panel, null);
            if (look.Parts != FormatParts.None)
                side.Format(panel, look);
            return;
        }
        if (Part is not { } part)
            throw ExcelErrors.Failed();
        if ((look.Parts & ~(FormatParts.Font | FormatParts.Fill | FormatParts.Border)) != 0 || look.FontName != null || look.FontSize != null || look.FontScheme != null || look.VerticalAlign != null)
            throw ExcelErrors.Failed("A table style does not change this.");
        style.Own.Format(part, null);
        if (look.Parts != FormatParts.None)
            style.Own.Format(part, look);
    }

    public override VbaType Type => Described;

    public override object Identity => (style.Identity, number);

    public override VbaObject? Parent => style;
}
