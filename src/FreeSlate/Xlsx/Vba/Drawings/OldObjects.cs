using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// One or several of the drawing objects of old: Rectangle, Button, DrawingObjects and so on. Macros of all ages use them ("ActiveSheet.Buttons.Add"), and Selection is one where a shape is selected. All
/// are the shapes of today under other names, with fewer and other members; each of the 37 types has a description of its own over the same classes.
/// </summary>
abstract class OldSet(Worksheet sheet, string kind) : SheetPart(sheet), IDrawn
{
    /// <summary>The name of the type.</summary>
    public string Kind => kind;

    public abstract IReadOnlyList<SheetDrawing> Drawings { get; }

    public override VbaObject? Parent => Excel.ObjectOf(Sheet);

    protected static readonly string[] Worded = ["Rectangle", "Oval", "Arc", "TextBox", "Drawing", "Button", "CheckBox", "OptionButton", "DropDown", "Label", "GroupBox", "EditBox"];

    /// <summary>The types that have a border, a fill, a font and an alignment of their own.</summary>
    protected static readonly string[] Bordered = ["Rectangle", "Oval", "Arc", "Line", "TextBox", "Picture", "GroupObject", "Drawing", "CheckBox", "OptionButton"], Styled = ["Rectangle", "Oval", "Arc", "TextBox", "GroupObject", "Drawing", "Button"];

    VbaValue Told(Func<SheetDrawing, VbaValue> read) => Drawings is [var first, ..] ? read(first) : throw ExcelErrors.Failed();

    void Each(Action<SheetDrawing> change)
    {
        foreach (var drawing in Drawings)
            change(drawing);
    }

    /// <summary>The texts of the objects that have one, and where the looks of the objects and of their letters are said.</summary>
    public IReadOnlyList<DrawingText> Texts => [.. Drawings.Where(d => d.HasWords).Select(d => d.Words)];

    public LookPlaces Looks => new(Book, _ => [.. Drawings.Select(ShapeObject.PlaceOf)]);

    public LookPlaces Letters => new(Book, changes => [.. Texts.SelectMany(t => t.Places(0, t.Length, changes))]);

    /// <summary>Describes what the types have alike.</summary>
    /// <param name="t">The description.</param>
    /// <param name="kind">The name of the type for one object: "Rectangle" for Rectangles, too, and "" for DrawingObjects, which have what any of them has.</param>
    protected static void Describe<T>(VbaTypeBuilder<T> t, string kind) where T : OldSet
    {
        t.Get("ShapeRange As ShapeRange", o => new ShapeRangeObject(o.Sheet, o.Drawings));
        t.Get("ZOrder As Long", o => o.Told(d => ShapeObject.PlaceInOrder(d)));
        t.Property("Left As Double", o => o.Told(d => d.Left), (o, value) => o.Each(d => ShapeObject.Put(d, value.ToDouble(), d.Top, d.Width, d.Height)));
        t.Property("Top As Double", o => o.Told(d => d.Top), (o, value) => o.Each(d => ShapeObject.Put(d, d.Left, value.ToDouble(), d.Width, d.Height)));
        t.Property("Width As Double", o => o.Told(d => d.Width), (o, value) => o.Each(d => ShapeObject.Widen(d, Math.Max(0, value.ToDouble()))));
        t.Property("Height As Double", o => o.Told(d => d.Height), (o, value) => o.Each(d => ShapeObject.Raise(d, Math.Max(0, value.ToDouble()))));
        t.Property("Locked As Boolean", o => o.Told(d => d.Locked), (o, value) => o.Each(d => d.Locked = value.ToBoolean()));
        t.Property("Placement", o => o.Told(d => (int)d.Placement + 1), (o, value) =>
        {
            var placement = value.ToInt32() is >= 1 and <= 3 and var number ? (DrawingPlacement)(number - 1) : throw ExcelErrors.CannotSet("Placement", kind);
            o.Each(d => d.Placement = placement);
        });
        t.Property("PrintObject As Boolean", o => o.Told(d => d.Prints), (o, value) => o.Each(d => d.Prints = value.ToBoolean()));
        t.Property("Visible As Boolean", o => o.Told(d => !d.Hidden), (o, value) => o.Each(d => d.Hidden = !value.ToBoolean()));
        t.Method("BringToFront", o => o.Each(d => d.BringToFront()));
        t.Method("SendToBack", o =>
        {
            foreach (var drawing in o.Drawings.Reverse())
                drawing.SendToBack();
        });
        t.Method("Delete", o =>
        {
            foreach (var drawing in o.Drawings.ToList())
                ShapeObject.Delete(o.Excel, drawing);
        });
        t.Method("Select([Replace])", async (o, a) => await o.Excel.SelectDrawingsAsync(o.Sheet, o.Drawings, a.Flag(0, true)));
        t.Method("Duplicate As Object", o => o.Drawings is [var one] ? OldObject.Of(ShapeObject.Doubled(one)) : new OldObjects(o.Sheet, [.. o.Drawings.Select(ShapeObject.Doubled)]));
        if (kind.Length == 0 || Worded.Contains(kind))
        {
            t.Property("Text As String", o => o.Text, (o, value) => o.Text = value.ToText());
            t.Property("Caption As String", o => o.Text, (o, value) => o.Text = value.ToText());
            t.Method("CheckSpelling([CustomDictionary], [IgnoreUppercase], [AlwaysSuggest], [SpellLang])", _ => { });
            t.Harmless("CheckSpelling");
            if (kind != "DropDown")
                t.Property("LockedText As Boolean", o => o.Told(d => (string?)d.Markup.Attribute("fLocksText") is not ("0" or "false")), (o, value) =>
                    o.Each(d => d.Edit(e => e.SetAttributeValue("fLocksText", value.ToBoolean() ? null : "0"))));
        }
        if (kind == "GroupObject")
            t.Fails("CheckSpelling", () => ExcelErrors.Failed());
        if (kind.Length == 0 || Styled.Contains(kind))
        {
            foreach (var name in new[] { "HorizontalAlignment", "VerticalAlignment", "ReadingOrder As Long", "AutoSize As Boolean" })
            {
                var member = name.Split(' ')[0];
                t.Property(name, o => o.Frame.Call(member), (o, value) => o.Frame.Let(member, value));
            }
            t.Property("Orientation", o => o.Frame.Call("Orientation").ToInt32() switch { 2 => -4171, 3 => -4170, 1 => -4128, _ => -4166 }, (o, value) =>
                o.Frame.Let("Orientation", value.ToInt32() switch { -4171 => 2, -4170 => 3, -4128 => 1, -4166 => 6, _ => throw ExcelErrors.CannotSet("Orientation", kind) }));
            t.Kept("AddIndent As Boolean", false);
        }
        if (kind is "" or "Rectangle" or "Oval" or "TextBox" or "Picture" or "GroupObject" or "Drawing")
        {
            t.Property("Shadow As Boolean", o => new ShapeRangeObject(o.Sheet, o.Drawings).Call("Shadow").AsObject!.Call("Visible").ToInt32() != 0, (o, value) =>
                new ShapeRangeObject(o.Sheet, o.Drawings).Call("Shadow").AsObject!.Let("Visible", value.ToBoolean() ? -1 : 0));
        }
        if (kind is "" or "Rectangle" or "TextBox" or "GroupObject")
            t.Property("RoundedCorners As Boolean", o => o.Told(d => d.Preset == "roundRect"), (o, value) => o.Each(d => ShapeObject.Reshape(d, value.ToBoolean() ? "roundRect" : "rect")));
        if (kind is "" or "Line" or "GroupObject")
        {
            t.Property("ArrowHeadStyle", o => o.End("EndArrowheadStyle").ToInt32() switch { 1 => -4142, 2 => 3, 3 => 2, _ => 4 }, (o, value) =>
                o.SetEnd("EndArrowheadStyle", value.ToInt32() switch { -4142 => 1, 2 => 3, 3 => 2, 4 or 5 => 4, _ => throw ExcelErrors.CannotSet("ArrowHeadStyle", kind) }));
            t.Property("ArrowHeadLength", o => o.End("EndArrowheadLength").ToInt32() switch { 1 => 1, 3 => 3, _ => -4138 }, (o, value) => o.SetEnd("EndArrowheadLength", value.ToInt32() switch { 1 => 1, 3 => 3, _ => 2 }));
            t.Property("ArrowHeadWidth", o => o.End("EndArrowheadWidth").ToInt32() switch { 1 => 1, 3 => 3, _ => -4138 }, (o, value) => o.SetEnd("EndArrowheadWidth", value.ToInt32() switch { 1 => 1, 3 => 3, _ => 2 }));
        }
        // Letters never grow with an object since Excel 2007 (measured).
        if (kind is "Rectangle" or "Oval" or "Arc" or "TextBox" or "Drawing" or "Button")
        {
            t.Property("AutoScaleFont As Boolean", _ => false, (_, _) => { });
            t.Harmless("AutoScaleFont");
        }
        if (kind is "" or "Drawing")
        {
            t.Property("Vertices", o => ShapeObject.VerticesOf(o.Outlined()), (o, value) => throw ExcelErrors.CannotSet("Vertices", kind));
            t.Method("Reshape(Vertex, Insert As Boolean, [Left], [Top])", (o, a) => o.Reshape(a));
        }
        if (kind == "Drawing")
            t.Method("AddVertex(Left As Double, Top As Double)", (o, a) => o.Redraw(nodes => nodes.Add(new OutlineNode(a[0].ToDouble(), a[1].ToDouble(), false, true))));
        if (kind is "" or "GroupObject")
            t.Method("Ungroup As Object", o => new OldObjects(o.Sheet, new ShapeRangeObject(o.Sheet, o.Drawings).Call("Ungroup").AsObject is ShapeRangeObject range ? range.Drawings : []));
        OldMembers.DescribeLooks(t, kind);
        OldMembers.DescribeControls(t, kind);
    }

    /// <summary>The only object, which has an outline drawn by hand.</summary>
    /// <exception cref="VbaException">Error 1004: it is of another kind, or there are several.</exception>
    SheetDrawing Outlined() => Drawings is [{ Kind: DrawingKind.Shape, Preset: null } only] ? only : throw ExcelErrors.Failed();

    void Redraw(Action<List<OutlineNode>> change)
    {
        var drawing = Outlined();
        var nodes = drawing.DrawnNodes(out var closed);
        change(nodes);
        drawing.Reshape(nodes, closed);
    }

    /// <summary>Puts a point in behind one of an outline, or moves that one (measured).</summary>
    void Reshape(VbaArguments a)
    {
        var (left, top) = a.Has(2) && a.Has(3) ? (a[2].ToDouble(), a[3].ToDouble()) : throw ExcelErrors.Failed();
        Redraw(nodes =>
        {
            var place = a[0].ToInt32() is >= 1 and var given && given <= nodes.Count ? given : throw ExcelErrors.Failed();
            if (a.Flag(1, false))
                nodes.Insert(place, new OutlineNode(left, top, false, true));
            else
                nodes[place - 1] = nodes[place - 1] with { X = left, Y = top };
        });
    }

    VbaObject Frame => new TextFrameObject(this, Book, () => Texts);

    VbaObject Line => new LineObject(this, new LookPlaces(Book, _ => [.. Drawings.Select(d => d.Formats)]), true);

    VbaValue End(string name) => Line.Call(name);

    void SetEnd(string name, int value) => Line.Let(name, value);

    /// <summary>The text of the objects.</summary>
    public string Text
    {
        get => Drawings is [var first, ..] ? OldMembers.TextOf(first) : "";
        set => Each(d => OldMembers.SetText(d, value));
    }
}

/// <summary>What the old drawing objects have of cells' looks, of links and of controls, each described where those are.</summary>
static partial class OldMembers
{
    /// <summary>Font, Interior, Border, Characters.</summary>
    public static void DescribeLooks<T>(VbaTypeBuilder<T> t, string kind) where T : OldSet
    {
        if (kind is not ("Button" or "DropDown" or "ListBox" or "ScrollBar" or "Spinner" or "Label" or "GroupBox" or "EditBox"))
        {
            t.Get("Border As Border", o => new DrawnBorderObject(o, o.Looks));
            if (kind != "Line")
                t.Get("Interior As Interior", o => new DrawnInteriorObject(o, o.Looks));
        }
        if (kind is "" or "Rectangle" or "Oval" or "Arc" or "TextBox" or "GroupObject" or "Drawing" or "Button")
            t.Get("Font As Font", o => new DrawnFontObject(o, o.Letters));
        if (kind is not ("Line" or "Picture" or "GroupObject" or "ListBox" or "ScrollBar" or "Spinner"))
            t.Get("Characters([Start], [Length]) As Characters", (o, a) => DrawnCharactersObject.Of(o, o.Book, o.Texts, a));
    }

    public static string TextOf(SheetDrawing drawing) => drawing.HasWords ? drawing.Words.Text : drawing.Control is { Kind: FreeSlate.Xlsx.ControlKind.DropDown } list ? ListText(list) : drawing.Control?.Text ?? "";

    public static void SetText(SheetDrawing drawing, string text)
    {
        if (drawing.HasWords)
            drawing.Words.Replace(0, drawing.Words.Length, text);
        else if (drawing.Control is { Kind: FreeSlate.Xlsx.ControlKind.DropDown } list)
            SetListText(list, text);
        else
            drawing.Control?.Text = text;
    }
}

/// <summary>One of the drawing objects of old.</summary>
sealed class OldObject : OldSet
{
    readonly SheetDrawing drawing;
    readonly int number;

    OldObject(SheetDrawing drawing, string kind) : base(drawing.Home, kind) => (this.drawing, number) = (drawing, drawing.Number);

    /// <summary>The types of single objects, each with the name of what holds several.</summary>
    public static readonly (string Single, string Plural)[] Kinds =
    [
        ("Rectangle", "Rectangles"), ("Oval", "Ovals"), ("Arc", "Arcs"), ("Line", "Lines"), ("TextBox", "TextBoxes"), ("Picture", "Pictures"), ("GroupObject", "GroupObjects"), ("Drawing", "Drawings"), ("Button", "Buttons"),
        ("CheckBox", "CheckBoxes"), ("OptionButton", "OptionButtons"), ("DropDown", "DropDowns"), ("ListBox", "ListBoxes"), ("ScrollBar", "ScrollBars"), ("Spinner", "Spinners"), ("Label", "Labels"), ("GroupBox", "GroupBoxes"),
        ("EditBox", "EditBoxes"),
    ];

    public static readonly Dictionary<string, VbaType> Described = Kinds.ToDictionary(k => k.Single, k => VbaType.Of<OldObject>(k.Single, t =>
    {
        Describe(t, k.Single);
        t.Property("Name As String", o => ShapeNames.Told(o.Drawing), (o, value) => ShapeObject.Rename(o.Excel, o.Drawing, value.ToText() is { Length: > 0 } name ? name : throw ExcelErrors.CannotSet("Name", k.Single)));
        t.Get("Index As Long", o => OldObjects.All(o.Sheet, k.Plural).TakeWhile(d => d.Number != o.number).Count() + 1);
        t.Get("TopLeftCell As Range", o => new RangeObject(o.OnCells, new RangeRef(o.Drawing.Corners.First)));
        t.Get("BottomRightCell As Range", o => new RangeObject(o.OnCells, new RangeRef(o.Drawing.Corners.Last)));
        t.Inherits(Shared);
    }));

    SheetDrawing Drawing
    {
        get
        {
            try
            {
                _ = drawing.Index;
                return drawing;
            }
            catch (InvalidOperationException)
            {
                throw ExcelErrors.Deleted();
            }
        }
    }

    public override IReadOnlyList<SheetDrawing> Drawings => [Drawing];

    /// <summary>The sheet over whose cells the object lies.</summary>
    /// <exception cref="VbaException">Error 1004: it is one in a chart.</exception>
    Worksheet OnCells => Sheet.Canvas == null ? Sheet : throw ExcelErrors.Failed();

    public override VbaType Type => Described[Kind];

    public override object Identity => (OriginSheet, number, nameof(OldObject));

    /// <summary>What an object on a sheet is among the types of old (measured: a freeform is a Drawing, an elbow connector a Rectangle).</summary>
    public static string KindOf(SheetDrawing drawing) => drawing.Kind switch
    {
        DrawingKind.Picture => "Picture",
        DrawingKind.Group or DrawingKind.SmartArt => "GroupObject",
        DrawingKind.Connector => drawing.Preset is "line" or "straightConnector1" ? "Line" : "Rectangle",
        DrawingKind.Shape when drawing.IsTextBox => "TextBox",
        DrawingKind.Shape => drawing.Preset switch { null => "Drawing", "ellipse" => "Oval", "arc" or "blockArc" => "Arc", _ => "Rectangle" },
        _ => OldMembers.ControlKind(drawing) ?? "Rectangle",
    };

    /// <summary>An object on a sheet as the one of old it is.</summary>
    public static VbaObject Of(SheetDrawing drawing)
    {
        VbaObject? other = null;
        OldMembers.FindOther(drawing, ref other);
        return other ?? new OldObject(drawing, KindOf(drawing));
    }

    /// <summary>What Selection is where an object is selected: the area of a chart, else the object itself (measured).</summary>
    public static VbaObject Selected(SheetDrawing drawing)
    {
        VbaObject? other = null;
        OldMembers.FindSelected(drawing, ref other);
        return other ?? Of(drawing);
    }
}

static partial class OldMembers
{
    /// <summary>The objects that are none of the shapes of old: charts and embedded files.</summary>
    public static void FindOther(SheetDrawing drawing, ref VbaObject? other)
    {
        if (drawing.Kind == DrawingKind.Chart)
            other = new ChartFrameObject(drawing);
        else if (EmbeddedObjects.Fits(drawing))
            other = new OleObject(drawing);
        else if (drawing.Control?.Kind == FreeSlate.Xlsx.ControlKind.Dialog)
            other = new DialogFrameObject(drawing);
    }

    public static void FindSelected(SheetDrawing drawing, ref VbaObject? other)
    {
        if (drawing.Kind == DrawingKind.Chart)
            other = new ChartAreaObject(ChartObject.Of(drawing));
    }
}

/// <summary>Several drawing objects of old: all of a kind on a sheet, or some that are selected together.</summary>
sealed class OldObjects(Worksheet sheet, IReadOnlyList<SheetDrawing>? some, string kind = "DrawingObjects") : OldSet(sheet, kind)
{
    const string Box = "Left As Double, Top As Double, Width As Double, Height As Double", Ends = "X1 As Double, Y1 As Double, X2 As Double, Y2 As Double";

    public static readonly Dictionary<string, VbaType> Described = OldObject.Kinds.Append(("", "DrawingObjects")).ToDictionary(k => k.Item2, k => VbaType.Of<OldObjects>(k.Item2, t =>
    {
        var (single, plural) = k;
        Describe(t, single);
        t.Get("Count As Long", o => o.Drawings.Count + o.Notes.Count);
        t.Method("Item(Index) As Object", (o, a) => o.Find(a[0]));
        t.Default("Item");
        t.Each(o => [.. o.Drawings.Select(d => (VbaValue)OldObject.Of(d)), .. o.Notes.Select(n => (VbaValue)new NoteTextBoxObject(n))]);
        t.Method("Group As GroupObject", o => OldObject.Of(o.Sheet.Group([.. o.Drawings])));
        switch (single)
        {
            case "Rectangle" or "Oval" or "TextBox":
                t.Method($"Add({Box}) As {single}", (o, a) => o.Add(single switch { "Oval" => 9, "TextBox" => 0, _ => 1 }, a));
                break;
            case "Line":
                t.Method($"Add({Ends}) As Line", (o, a) => OldObject.Of(o.Sheet.AddConnector(0, Math.Max(0, a[0].ToDouble()), Math.Max(0, a[1].ToDouble()), Math.Max(0, a[2].ToDouble()), Math.Max(0, a[3].ToDouble()))));
                break;
            case "Arc":
                // Whatever the names say, the numbers are a corner and a size, the corner never left of the width (measured: Left is the greater of X1 and X2).
                t.Method($"Add({Ends}) As Arc", (o, a) => OldObject.Of(((ShapeObject)new ShapesObject(o.Sheet).Call("AddShape", 25, Math.Max(a[0].ToDouble(), a[2].ToDouble()), a[1], a[2], a[3]).AsObject!).Drawing));
                break;
            case "Drawing":
                t.Method($"Add({Ends}, Closed As Boolean) As Drawing", (o, a) =>
                {
                    var made = o.Sheet.AddOutline([new OutlineNode(a[0].ToDouble(), a[1].ToDouble(), false, true), new OutlineNode(a[2].ToDouble(), a[3].ToDouble(), false, true)], a[4].ToBoolean());
                    return OldObject.Of(made);
                });
                break;
            case "Picture":
                t.Method("Insert(Filename As String, [Converter]) As Picture", (o, a) => o.Insert(a));
                t.Method("Paste([Link]) As Picture", async (o, a) => (VbaValue)OldObject.Of(
                    await (o.Excel.Clipping ?? throw ExcelErrors.MethodFailed("Paste", "Pictures")).PastePictureAsync(o.Sheet, a.Flag(0, false))));
                break;
        }
        OldMembers.DescribeAdding(t, single);
        t.Inherits(Shared);
    }));

    /// <summary>The objects of a kind on a sheet. Of the shapes only rectangles, ovals and arcs are counted as such (measured: an arrow is a Rectangle, but none of the Rectangles).</summary>
    public static IEnumerable<SheetDrawing> All(Worksheet sheet, string kind) => sheet.DrawingsLeft.Where(d => kind switch
    {
        // The frame of a dialog is none of them (measured).
        "DrawingObjects" => d.Control?.Kind != ControlKind.Dialog,
        "Rectangles" => d.Kind == DrawingKind.Shape && !d.IsTextBox && d.Preset is "rect" or "roundRect",
        _ => OldObject.KindOf(d) == Array.Find(OldObject.Kinds, k => k.Plural == kind).Single && d.Kind != DrawingKind.Chart,
    });

    public override IReadOnlyList<SheetDrawing> Drawings => some ?? [.. All(Sheet, Kind)];

    public override VbaType Type => Described[Kind];

    /// <summary>One of them by its place or its name, or several by an array.</summary>
    /// <summary>The boxes of a sheet's notes: they count as its text boxes, behind the others, though not as its drawing objects (measured).</summary>
    List<NoteShapeObject> Notes => Kind == "TextBoxes" && some == null && Sheet.Canvas == null ? [.. NoteShapeObject.All(Sheet).Select(n => new NoteShapeObject(n, true))] : [];

    VbaValue Find(VbaValue index)
    {
        var all = Drawings;
        if (!index.IsArray && Notes is { Count: > 0 } notes)
        {
            var noted = index.IsText
                ? all.Any(d => ShapeNames.Told(d).Equals(index.ToText(), StringComparison.OrdinalIgnoreCase)) ? null : notes.Find(n => n.Box.Name.Equals(index.ToText(), StringComparison.OrdinalIgnoreCase))
                : index.ToInt32() - all.Count is >= 1 and var place && place <= notes.Count ? notes[place - 1] : null;
            if (noted != null)
                return new NoteTextBoxObject(noted);
        }
        try
        {
            return index.IsArray ? new OldObjects(Sheet, ShapesObject.Several(index, i => ShapesObject.Find(Excel, all, i))) : OldObject.Of(ShapesObject.Find(Excel, all, index));
        }
        catch (VbaException e) when (e.Number == DrawingErrors.Bad().Number)
        {
            throw ExcelErrors.CannotGet(Kind, Sheet.Canvas == null ? "Worksheet" : "Chart");
        }
    }

    /// <summary>What a sheet or a chart gives for "Rectangles" and "Rectangles(1)".</summary>
    public static VbaValue Of(Worksheet sheet, string kind, VbaArguments a) => new OldObjects(sheet, null, kind) is var all && a.Has(0) ? all.Find(a[0]) : all;

    VbaObject Add(int shape, VbaArguments a)
    {
        var shapes = new ShapesObject(Sheet);
        var made = shape == 0 ? shapes.Call("AddTextbox", 1, a[0], a[1], a[2], a[3]) : shapes.Call("AddShape", shape, a[0], a[1], a[2], a[3]);
        return OldObject.Of(((ShapeObject)made.AsObject!).Drawing);
    }

    /// <summary>
    /// A picture from a file, in its own size, with its corner at that of the cell that takes what is typed, or in a chart at the chart's (measured). It keeps the relation of its sides and the way to its file.
    /// </summary>
    VbaObject Insert(VbaArguments a)
    {
        var picture = ShapesObject.Read(Excel, a, a[0].ToText());
        var corner = -ChartCanvas.Told / 12700.0;
        var (left, top, _, _) = Sheet.Canvas == null ? Sheet.BoxOf(new RangeRef(Sheet.ActiveCell)) : (corner, corner, 0, 0);
        var made = Sheet.AddPicture(picture, left, top);
        made.LinkTo(ExcelApplication.PathOf(a, a[0].ToText()));
        return OldObject.Of(Sheet.Renumber(made));
    }
}
