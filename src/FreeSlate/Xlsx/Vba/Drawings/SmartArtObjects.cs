using System.Text;
using System.Xml.Linq;
using FreeSlate.Pptx.SmartArt;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

// SmartArt as macros see it, all measured: questions/vba/vbaexcel3/40-smartart.

/// <summary>SmartArt: the diagram a shape of a sheet is.</summary>
sealed class SmartArtObject(SheetDrawing drawing) : SheetPart(drawing.Home)
{
    public static readonly VbaType Described = VbaType.Of<SmartArtObject>("SmartArt", t =>
    {
        t.Get("AllNodes As SmartArtNodes", o => new SmartArtNodesObject(o, all: true));
        t.Get("Nodes As SmartArtNodes", o => new SmartArtNodesObject(o));
        // The layout it has already changes nothing; another one makes strangers of the points macros hold.
        t.Property("Layout As SmartArtLayout", o => new SmartArtDefinitionObject(o, SmartArtKind.Layout, o.Diagram.Held.Layout), (o, value) =>
        {
            var (diagram, layout) = (o.Diagram, SmartArtDefinitionObject.Given(value, SmartArtKind.Layout));
            if (SmartArtDefinitionObject.Of(SmartArtKind.Layout, diagram.Held.Layout).OfficeId == layout.OfficeId)
                return;
            Try(() => diagram.Change(d => d.SetLayout(layout)));
            o.Excel.KeptOf(o.Identity)[nameof(Era)] = o.Era + 1;
        });
        t.Property("QuickStyle As SmartArtQuickStyle", o => new SmartArtDefinitionObject(o, SmartArtKind.QuickStyle, o.Diagram.Held.Style), (o, value) =>
            o.Change(SmartArtDefinitionObject.Given(value, SmartArtKind.QuickStyle), (d, style) => d.SetStyle(style)));
        t.Property("Color As SmartArtColor", o => new SmartArtDefinitionObject(o, SmartArtKind.Color, o.Diagram.Held.Colors), (o, value) =>
            o.Change(SmartArtDefinitionObject.Given(value, SmartArtKind.Color), (d, colors) => d.SetColors(colors)));
        t.TakesObjects("Layout, QuickStyle, Color");
        foreach (var kind in Enum.GetNames<SmartArtKind>())
            t.Set($"{kind} As SmartArt{kind}", (_, _) => throw ExcelErrors.NoSuchMember());
        t.Property("Reverse As MsoTriState", o => o.Diagram.IsReversed ? -1 : 0, (o, value) =>
        {
            var (diagram, state) = (o.Diagram, value.Kind == VbaKind.Boolean ? value.ToBoolean() ? -1 : 0 : value.ToInt32());
            Try(() => diagram.Change(d => d.IsReversed = state == -3 ? d.IsReversed == false : state != 0));
        });
        t.Method("Reset", o =>
        {
            var diagram = o.Diagram;
            Try(diagram.Reset);
        });
        t.Inherits(Shared);
    });

    /// <summary>The sheet, whether it is still there or not.</summary>
    public Worksheet Home => OriginSheet;

    readonly int number = drawing.Number;

    /// <summary>Whether it was not deleted.</summary>
    public bool IsThere => ShapeObject.IsAlive(drawing);

    /// <summary>The object on the sheet.</summary>
    /// <exception cref="VbaException">Error -2147467259: it was deleted.</exception>
    public SheetDrawing Drawing => IsThere ? drawing : throw DrawingErrors.Failed();

    /// <exception cref="VbaException">Error -2147467259: it was deleted.</exception>
    public SmartArtDiagram Diagram => Drawing.SmartArt ?? throw DrawingErrors.Failed();

    /// <summary>How many times a macro gave it another layout: points are held for one of them only.</summary>
    public int Era => Excel.KeptOf(Identity).TryGetValue(nameof(Era), out var era) ? era.ToInt32() : 0;

    void Change(Library.Definition given, Action<Diagram, Library.Definition> change)
    {
        var diagram = Diagram;
        Try(() => diagram.Change(d => change(d, given)));
    }

    /// <summary>Does something to a diagram. What cannot be done, as there is no room for it or the sheet is protected, is one error to macros.</summary>
    /// <exception cref="VbaException">Error -2147024809.</exception>
    public static T Try<T>(Func<T> change)
    {
        try
        {
            return change();
        }
        catch (InvalidOperationException)
        {
            throw DrawingErrors.Bad();
        }
    }

    public static void Try(Action change) => Try(() =>
    {
        change();
        return true;
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => new ShapeObject(Drawing);

    /// <summary>"s.SmartArt Is s.SmartArt" is True.</summary>
    public override object Identity => (OriginSheet, number, nameof(SmartArtObject));
}

/// <summary>SmartArtNodes: all points of a diagram, those at its top, or those right below one.</summary>
/// <param name="smart">The diagram.</param>
/// <param name="above">The point they are below; null for the top or for all.</param>
/// <param name="all">Whether they are all points, each before those below it.</param>
sealed class SmartArtNodesObject(SmartArtObject smart, SmartArtNodeObject? above = null, bool all = false) : SheetPart(smart.Home)
{
    public static readonly VbaType Described = VbaType.Of<SmartArtNodesObject>("SmartArtNodes", t =>
    {
        t.Get("Count As Long", o => o.Points.Count);
        t.Method("Item(Index) As SmartArtNode", (o, a) =>
        {
            var points = o.Points;
            return ArgumentReading.Place(a[0], points.Count) is >= 0 and var at ? o.Node(points[at]) : throw DrawingErrors.Bad();
        });
        t.Default("Item");
        t.Each(o => o.Points.Select(o.Node));
        t.Method("Add As SmartArtNode", o => o.Add());
        t.Inherits(Shared);
    });

    IReadOnlyList<SmartArtPoint> Points => above != null ? above.Point.Children : all ? smart.Diagram.AllPoints : smart.Diagram.Points;

    SmartArtNodeObject Node(SmartArtPoint point) => new(this, smart, point);

    /// <summary>A new point where Excel puts one by default: seen from the diagram, or from the point these are below.</summary>
    SmartArtNodeObject Add()
    {
        var (diagram, point) = (smart.Diagram, above?.Point);
        return Node(point != null ? SmartArtNodeObject.Beside(point) : SmartArtObject.Try(() => diagram.Add()));
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => above ?? (VbaObject)smart;
}

/// <summary>SmartArtNode: a point of a diagram.</summary>
/// <param name="parent">What it was asked for from: some points, or the point it was made beside.</param>
/// <param name="smart">The diagram.</param>
/// <param name="point">The point.</param>
sealed class SmartArtNodeObject(VbaObject parent, SmartArtObject smart, SmartArtPoint point) : SheetPart(smart.Home), IDrawsText
{
    public static readonly VbaType Described = VbaType.Of<SmartArtNodeObject>("SmartArtNode", t =>
    {
        t.Method("AddNode([Position As MsoSmartArtNodePosition = 1], [Type As MsoSmartArtNodeType = 1]) As SmartArtNode", (o, a) =>
        {
            var point = o.Point;
            var (position, kind) = (a.Whole(0, 1), a.Whole(1, 1));
            if (position is < 1 or > 5 || kind is not (1 or 2))
                throw DrawingErrors.Bad();
            return o.Node(Beside(point, (PointPosition)position, kind == 2));
        });
        t.Method("Delete", o =>
        {
            var point = o.Point;
            SmartArtObject.Try(point.Delete);
        });
        t.Method("Promote", o => o.Move(p => p.Promote()));
        t.Method("Demote", o => o.Move(p => p.Demote()));
        t.Method("ReorderUp", o => o.Move(p => p.Move(true)));
        t.Method("ReorderDown", o => o.Move(p => p.Move(false)));
        t.Method("Larger", o => o.Scale(true));
        t.Method("Smaller", o => o.Scale(false));
        t.Property("OrgChartLayout As MsoOrgChartLayoutType", o => o.Point is var point ? point.Diagram.Held.Branches(point.Now) ?? throw DrawingErrors.Failed() : 0, (o, value) =>
        {
            var (point, way) = (o.Point, value.ToInt32());
            if (!SmartArtObject.Try(() => point.Diagram.Change(d => d.SetBranches(point.Now, way))))
                throw DrawingErrors.Bad();
        });
        t.Get("Level As Long", o => o.Point.Level);
        t.Get("Hidden As MsoTriState", o => o.Point.IsHidden ? -1 : 0);
        t.Get("Type As MsoSmartArtNodeType", o => o.Point.IsAssistant ? 2 : 1);
        t.Get("Nodes As SmartArtNodes", o => new SmartArtNodesObject(o.Smart, o));
        t.Get("ParentNode As SmartArtNode", o => o.Point.Parent is { } above ? o.Node(above) : throw DrawingErrors.Failed());
        t.Get("Shapes As ShapeRange", o => o.Point is var point && point.Diagram.Held.Shapes(point.Now) is { Count: > 0 } shapes ? new DiagramShapeObject(o, o.Smart, shapes, true) : throw DrawingErrors.Failed());
        t.Get("TextFrame2 As TextFrame2", o => new TextFrame2Object(o, o.Book, () => [o.Point.WordsBy(SmartArtObject.Try)]));
        t.Inherits(Shared);
    });

    readonly int era = smart.Era;

    SmartArtObject Smart => smart;

    /// <summary>The point as it is now.</summary>
    /// <exception cref="VbaException">Error 424: it was deleted, or its diagram got another layout; -2147467259: the diagram was deleted.</exception>
    public SmartArtPoint Point => smart.Diagram is var diagram && smart.Era == era && diagram.Held.Points.Find(point.Id) is { } now ? diagram.Of(now) : throw ExcelErrors.Deleted();

    SmartArtNodeObject Node(SmartArtPoint other) => new(this, smart, other);

    /// <summary>A new point beside or below another one; one that the layout does not show takes none.</summary>
    public static SmartArtPoint Beside(SmartArtPoint point, PointPosition position = PointPosition.Default, bool assistant = false) =>
        point.IsHidden ? throw DrawingErrors.Bad() : SmartArtObject.Try(() => point.Add("", position, assistant));

    /// <summary>Moves it among the others; where it cannot go that way the error is another one than for other changes.</summary>
    void Move(Func<SmartArtPoint, bool> move)
    {
        var (point, moved) = (Point, false);
        try
        {
            moved = move(point);
        }
        catch (InvalidOperationException)
        {
        }
        if (!moved)
            throw DrawingErrors.Failed();
    }

    void Scale(bool larger)
    {
        var point = Point;
        if (!SmartArtObject.Try(() => point.Scale(larger)))
            throw DrawingErrors.Failed();
    }

    public (Func<DrawnLetters> Letters, int Before)? Drawn => Point.Letters is var (letters, before) ? (() => letters, before) : null;

    public override VbaType Type => Described;

    public override VbaObject? Parent => parent;
}

/// <summary>What a diagram is made by beside its points.</summary>
enum SmartArtKind { Layout, QuickStyle, Color }

/// <summary>
/// SmartArtLayout, SmartArtQuickStyle, SmartArtColor: a definition of one of the three kinds. It tells the id Office's of the same meaning has, by which macros find one; its name and what it is good for
/// are those of the engine's own definitions.
/// </summary>
sealed class SmartArtDefinitionObject(ExcelObject parent, SmartArtKind kind, Library.Definition definition) : ExcelObject
{
    static readonly VbaType[] types = [.. Enum.GetNames<SmartArtKind>().Select(name => VbaType.Of<SmartArtDefinitionObject>("SmartArt" + name, t =>
    {
        t.Get("Id As String", o => o.Definition.OfficeId);
        t.Get("Name As String", o => o.Definition.Title(o.Excel.Culture.Name));
        t.Get("Description As String", o => o.Definition.Description(o.Excel.Culture.Name));
        t.Get("Category As String", o => o.Definition.Category);
        t.Inherits(Shared);
    }))];

    /// <summary>The three types.</summary>
    public static IReadOnlyList<VbaType> Described => types;

    /// <param name="parent">The diagram.</param>
    /// <param name="kind">Its kind.</param>
    /// <param name="element">The definition as the diagram has it; null for the one new diagrams have.</param>
    public SmartArtDefinitionObject(ExcelObject parent, SmartArtKind kind, XElement? element) : this(parent, kind, Of(kind, element))
    {
    }

    Library.Definition Definition => definition;

    /// <summary>The one of the lists with the id a diagram's definition has; one that is in none is what the file says of it.</summary>
    public static Library.Definition Of(SmartArtKind kind, XElement? element)
    {
        if (element == null)
            return Find(kind, kind == SmartArtKind.Color ? "accent1_2" : "simple1")!;
        var id = (string?)element.Attribute("uniqueId") ?? "";
        return Find(kind, id) ?? new Library.Definition(id, id, id, (string?)element.Element(element.Name.Namespace + "catLst")?.Elements().FirstOrDefault()?.Attribute("type") ?? "",
            Encoding.UTF8.GetBytes(element.ToString(SaveOptions.DisableFormatting)));
    }

    public static Library.Definition? Find(SmartArtKind kind, string id) => kind switch { SmartArtKind.Layout => Library.Layout(id), SmartArtKind.QuickStyle => Library.Style(id), _ => Library.Colors(id) };

    /// <summary>The definition a macro gives something.</summary>
    /// <exception cref="VbaException">Error 13: it is something else; -2147417848: Nothing.</exception>
    public static Library.Definition Given(VbaValue value, SmartArtKind kind) => value.IsNothing ? throw Disconnected()
        : value.AsObject is SmartArtDefinitionObject given && given.Type == types[(int)kind] ? given.Definition : throw ExcelErrors.Mismatch();

    /// <summary>What Excel says of Nothing here.</summary>
    public static VbaException Disconnected() => new(-2147417848, "Automation error: the object is connected to nothing.");

    public override ExcelApplication Excel => parent.Excel;

    public override VbaType Type => types[(int)kind];

    public override VbaObject? Parent => parent;
}

/// <summary>SmartArtLayouts, SmartArtQuickStyles, SmartArtColors: all definitions of a kind, in the order Excel's lists have them.</summary>
sealed class SmartArtDefinitionsObject(ExcelApplication excel, SmartArtKind kind) : ApplicationPart(excel)
{
    static readonly VbaType[] types = [.. Enum.GetNames<SmartArtKind>().Select(name => VbaType.Of<SmartArtDefinitionsObject>($"SmartArt{name}s", t =>
    {
        t.Get("Count As Long", o => o.Names.Count);
        t.Method($"Item(Index) As SmartArt{name}", (o, a) => o.Find(a[0]));
        t.Default("Item");
        t.Each(o => o.Names.Select(o.Named));
        t.Inherits(Shared);
    }))];

    /// <summary>The three types.</summary>
    public static IReadOnlyList<VbaType> Described => types;

    IReadOnlyList<string> Names => kind switch { SmartArtKind.Layout => Library.LayoutNames, SmartArtKind.QuickStyle => Library.StyleNames, _ => Library.ColorNames };

    SmartArtDefinitionObject Named(string name) => new(this, kind, SmartArtDefinitionObject.Find(kind, name)!);

    /// <summary>One by its place, a number in a text, too, or by its id exactly as it is written; there is none by its name.</summary>
    SmartArtDefinitionObject Find(VbaValue index)
    {
        if (index.Kind == VbaKind.Null || index.IsObject)
            throw kind == SmartArtKind.Layout ? SmartArtDefinitionObject.Disconnected() : DrawingErrors.Failed();
        if (index.IsText && index.ToText() is var id && SmartArtDefinitionObject.Find(kind, id) is { } known && (known.OfficeId == id || known.UniqueId == id))
            return new SmartArtDefinitionObject(this, kind, known);
        int place;
        try
        {
            place = index.ToInt32();
        }
        catch (VbaException)
        {
            throw DrawingErrors.Bad();
        }
        return place >= 1 && place <= Names.Count ? Named(Names[place - 1]) : throw DrawingErrors.Bad();
    }

    public override VbaType Type => types[(int)kind];

    /// <summary>"Application.SmartArtLayouts Is Application.SmartArtLayouts" is True, unlike that of the definitions in it.</summary>
    public override object Identity => (Excel, kind);
}
