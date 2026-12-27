using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// The box of a note as a Shape: Comment.Shape, and what Shapes counts behind the other objects of a sheet (measured: questions/vba/vbaexcel3/15-joined, 30-noteboxes). Its fill, its line and its shadow
/// are read and changed as those of other shapes are. It stands in the old drawing of the sheet, and what shapes have got since 2007 it has not.
/// </summary>
/// <param name="ofSheet">Whether it was asked for from the sheet, not from the note.</param>
/// <param name="isRange">Whether it is the ShapeRange of this box alone.</param>
sealed class NoteShapeObject(CommentObject comment, bool ofSheet = false, bool isRange = false) : SheetPart(comment.Cell.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<NoteShapeObject>("Shape", t => Describe(t)), Ranged = VbaType.Of<NoteShapeObject>("ShapeRange", t =>
    {
        Describe(t);
        t.Get("Count As Long", _ => 1);
        t.Method("Item(Index) As Shape", (o, a) => a[0].IsText || a[0].ToInt32() == 1 ? new NoteShapeObject(o.comment, true) : throw DrawingErrors.Bad());
        t.Default("Item");
        t.Each(o => [new NoteShapeObject(o.comment, true)]);
    });

    static void Describe(VbaTypeBuilder<NoteShapeObject> t)
    {
        t.Property("Name As String", o => o.Box.Name, (o, value) => o.Box.Name = value.ToText() is { Length: > 0 } given ? given : throw DrawingErrors.Bad());
        t.Get("ID As Long", o => o.Box.Number);
        t.Get("Type As MsoShapeType", o => o.Box is var _ ? 4 : 0);
        t.Property("AutoShapeType As MsoAutoShapeType", o => o.Box.Kind?.Number ?? ShapeKinds.NotPrimitive, (o, value) => o.Box.SetKind(LegacyKinds.Of(value.ToInt32()) ?? throw DrawingErrors.Bad()));
        t.Get("Adjustments As Adjustments", o => new NoteAdjustmentsObject(o));
        foreach (var name in new[] { "Connector", "Child", "HorizontalFlip", "VerticalFlip", "HasChart", "HasDiagram", "HasDiagramNode" })
            t.Get(name + " As MsoTriState", _ => 0);
        t.Get("ConnectionSiteCount As Long", _ => 0);
        t.Property("AlternativeText As String", o => o.Box.Description ?? (o.Book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Textfeld: " : "Text Box: ") + o.comment.Note.Text,
            (o, value) => o.Box.Description = value.ToText());

        t.Property("Left As Single", o => (float)o.Box.Left, (o, value) => o.Box.Left = value.ToDouble());
        t.Property("Top As Single", o => (float)o.Box.Top, (o, value) => o.Box.Top = value.ToDouble());
        t.Property("Width As Single", o => (float)o.Box.Width, (o, value) => o.Resize(value.ToDouble(), true));
        t.Property("Height As Single", o => (float)o.Box.Height, (o, value) => o.Resize(value.ToDouble(), false));
        t.Method("IncrementLeft(Increment As Single)", (o, a) => { o.Box.Left += a[0].ToDouble(); });
        t.Method("IncrementTop(Increment As Single)", (o, a) => { o.Box.Top += a[0].ToDouble(); });
        t.Method("ScaleWidth(Factor As Single, RelativeToOriginalSize As MsoTriState, [Scale])", (o, a) => o.Scale(a, true));
        t.Method("ScaleHeight(Factor As Single, RelativeToOriginalSize As MsoTriState, [Scale])", (o, a) => o.Scale(a, false));
        t.Property("LockAspectRatio As MsoTriState", o => o.Said.TryGetValue("LockAspectRatio", out var on) ? on : 0, (o, value) => o.Said["LockAspectRatio"] = LookPart.Flag(value) ? -1 : 0);
        t.Property("Rotation As Single", _ => 0f, (_, _) => throw new VbaException(VbaErrors.PermissionDenied));
        t.Property("Placement As XlPlacement", o => (int)o.Box.Placement + 1, (o, value) =>
            o.Box.Placement = value.ToInt32() is >= 1 and <= 3 and var number ? (DrawingPlacement)(number - 1) : throw ExcelErrors.Failed());
        t.Property("Locked As Boolean", o => o.Box.Locked, (o, value) => o.Box.Locked = value.ToBoolean());
        t.Property("Visible As MsoTriState", o => o.Box.Drawn ? -1 : 0, (o, value) => o.Box.Drawn = LookPart.Flag(value));
        t.Property("BlackWhiteMode As MsoBlackWhiteMode", o => o.Box.BlackWhiteMode, (o, value) => o.Box.BlackWhiteMode = value.ToInt32() is >= 1 and <= 10 and var mode ? mode : throw DrawingErrors.Bad());
        t.Get("TopLeftCell As Range", o => new RangeObject(o.Sheet, new RangeRef(o.Box.Covered.First)));
        t.Get("BottomRightCell As Range", o => new RangeObject(o.Sheet, new RangeRef(o.Box.Covered.Last)));
        // Notes lie over all other objects, and are moved among each other alone (measured).
        t.Get("ZOrderPosition As Long", o => o.Sheet.Drawings.Count + o.Place);
        t.Method("ZOrder(ZOrderCmd As MsoZOrderCmd)", (o, a) =>
        {
            switch (a[0].ToInt32())
            {
                case 0:
                    o.Box.BringToFront();
                    break;
                case 1:
                    o.Box.SendToBack();
                    break;
                case 2:
                    o.Box.Order(1);
                    break;
                case 3:
                    o.Box.Order(-1);
                    break;
                case 4 or 5:
                    break;
                default:
                    throw DrawingErrors.Bad();
            }
        });

        t.Get("Fill As FillFormat", o => new FillObject(o, o.Looks));
        t.Get("Line As LineFormat", o => new LineObject(o, o.Looks, false));
        t.Get("Shadow As ShadowFormat", o => new ShadowObject(o, o.Looks));
        t.Get("ThreeD As ThreeDFormat", o => new DepthObject(o, o.Looks));
        t.Get("TextFrame As TextFrame", o => new NoteFrameObject(o));
        t.Get("DrawingObject As Object", o => new NoteTextBoxObject(o));
        t.Property("OnAction As String", _ => "", (_, _) => throw ExcelErrors.Failed());
        t.Get("OLEFormat As OLEFormat", _ => throw ExcelErrors.Failed());
        t.Get("Script As Script", _ => VbaValue.Nothing);
        t.Method("Select([Replace])", async (o, _) => await o.SelectAsync());
        t.Method("Delete", o =>
        {
            o.Sheet.RemoveNote(o.comment.Note.Cell.Row, o.comment.Note.Cell.Column);
            o.Excel.Forget(o.Sheet);
        });
        // These do nothing here, as in Excel.
        t.Method("IncrementRotation(Increment As Single)", (_, _) => { });
        t.Method("Flip(FlipCmd As MsoFlipCmd)", (_, _) => { });
        t.Method("RerouteConnections", _ => { });
        t.Method("SetShapesDefaultProperties", _ => { });
        t.Harmless("IncrementRotation, Flip, RerouteConnections, SetShapesDefaultProperties");
        // What other shapes have, but not these (all measured).
        t.Fails("Callout, Nodes, PictureFormat, Vertices", DrawingErrors.Denied);
        t.Fails("Ungroup, PickUp, Apply, Duplicate", () => new VbaException(VbaErrors.PermissionDenied));
        t.Fails("ConnectorFormat, GroupItems, FormControlType, CanvasItems, Hyperlink", () => ExcelErrors.Failed());
        t.Fails("TextEffect, ParentGroup", DrawingErrors.Bad);
        t.Fails("HasSmartArt, SmartArt, TextFrame2, Title, Decorative, Chart, ShapeStyle, BackgroundStyle, GraphicStyle, SoftEdge, Glow, Reflection, Diagram, DiagramNode", () => ExcelErrors.NotDone("what came with Excel 2007 for the box of a note"));
        t.Inherits(Shared);
    }

    readonly CommentObject comment = comment;

    /// <summary>Sets one of the two sides, and the other with it where they are to keep their proportion.</summary>
    void Resize(double points, bool isWidth)
    {
        var (width, height) = (Box.Width, Box.Height);
        if (isWidth)
            Box.Width = points;
        else
            Box.Height = points;
        if (!Said.TryGetValue("LockAspectRatio", out var locked) || locked == 0 || width <= 0 || height <= 0)
            return;
        if (isWidth)
            Box.Height = height * points / width;
        else
            Box.Width = width * points / height;
    }

    /// <summary>The boxes of a sheet's notes, from the one furthest behind on.</summary>
    public static List<CommentObject> All(Worksheet sheet)
    {
        if (sheet.Notes.Count == 0)
            return [];
        var places = NoteBox.Ordered(sheet).Select((s, i) => (At: (s.Field("Row"), s.Field("Column")), Place: i)).GroupBy(s => s.At).ToDictionary(g => g.Key, g => g.First().Place);
        return [.. Of(sheet).NotesOf(sheet).OrderBy(n => places.GetValueOrDefault((Text(n.Cell.Row), Text(n.Cell.Column)), int.MaxValue)).Select(n => CommentObject.Of(sheet, n))];
        static string Text(int number) => number.ToString(CultureInfo.InvariantCulture);
    }

    static ExcelApplication Of(Worksheet sheet) => ExcelApplication.Of(sheet.Workbook);

    public RangeObject Cell => comment.Cell;

    /// <summary>The place among the boxes of the sheet's notes, from 1 on.</summary>
    public int Place => All(Sheet).FindIndex(n => n.Cell.Area == comment.Cell.Area) + 1;

    /// <exception cref="VbaException">Error 424: the note was deleted.</exception>
    public NoteBox Box => comment.Note is { Cell: var at } ? Sheet.NoteBox(at.Row, at.Column) ?? throw ExcelErrors.Deleted() : throw ExcelErrors.Deleted();

    /// <summary>Whether the note is still there.</summary>
    public bool IsAlive => Excel.NotesOf(Sheet).Any(n => n.Cell == comment.Cell.Area.First);

    IDictionary<string, VbaValue> Said => Excel.KeptOf((OriginSheet, comment.Note.Cell, nameof(NoteShapeObject)));

    public override VbaType Type => isRange ? Ranged : Described;

    public override VbaObject? Parent => ofSheet || isRange ? Excel.ObjectOf(Sheet) : comment;

    /// <summary>Each time it is asked for it is another one (measured: c.Shape Is c.Shape is False).</summary>
    public override object Identity => this;

    /// <summary>The ShapeRange of it alone.</summary>
    public NoteShapeObject Range => new(comment, isRange: true);

    /// <summary>Selects the box, which is a TextBox to Selection then.</summary>
    /// <exception cref="VbaException">The box is not shown, or stands on another sheet than the one in front (measured).</exception>
    public async ValueTask SelectAsync()
    {
        if (!Box.Drawn)
            throw DrawingErrors.Failed();
        if (Sheet != Excel.ActiveSheet)
            throw ExcelErrors.Failed("Select method of Shape class failed");
        await Excel.LeaveObjectAsync();
        Excel.SelectedObject = new NoteTextBoxObject(new NoteShapeObject(comment, true));
    }

    void Scale(VbaArguments a, bool across)
    {
        var factor = a[0].ToDouble();
        if (LookPart.Flag(a[1]))
            throw DrawingErrors.Denied();
        if (factor < 0)
            throw DrawingErrors.Bad();
        if (across)
            Box.Width *= factor;
        else
            Box.Height *= factor;
    }

    /// <summary>Where its fill, its line and its shadow are said.</summary>
    public LookPlaces Looks => new(Book, _ => [new NotePlace(Box)]);
}

/// <summary>The proportions of the outline of a note's box: there are always eight places for them (measured).</summary>
sealed class NoteAdjustmentsObject(NoteShapeObject shape) : BookPart(shape.Book)
{
    const int Places = 8;

    public static readonly VbaType Described = VbaType.Of<NoteAdjustmentsObject>("Adjustments", t =>
    {
        t.Get("Count As Long", _ => Places);
        t.Property("Item(Index As Long) As Single", (o, a) => o.shape.Box.Adjustments is var numbers && o.Place(a[0], numbers.Count) is var place ? (float)numbers[place] : 0f,
            (o, a, value) => o.shape.Box.Adjust(o.Place(a[0], o.shape.Box.Adjustments.Count), value.ToDouble()));
        t.Default("Item");
        t.Inherits(Shared);
    });

    readonly NoteShapeObject shape = shape;

    int Place(VbaValue index, int count) => index.ToInt32() is >= 1 and <= Places and var place ? place <= count ? place - 1 : throw new VbaException(VbaErrors.PermissionDenied) : throw DrawingErrors.Bad();

    public override VbaType Type => Described;

    public override VbaObject? Parent => shape;
}

/// <summary>The text frame of a note's box: its characters are those of the note.</summary>
sealed class NoteFrameObject(NoteShapeObject shape) : BookPart(shape.Book)
{
    public static readonly VbaType Described = VbaType.Of<NoteFrameObject>("TextFrame", t =>
    {
        t.Method("Characters([Start], [Length]) As Characters", (o, a) => o.Letters(a));
        t.Property("AutoSize As Boolean", o => o.Box.FitsText, (o, value) => o.Box.FitsText = value.ToBoolean());
        // What cells have beyond the five ways a box knows is taken for one of them, or not at all (measured: vbaexcel3/30, Margins).
        t.Property("HorizontalAlignment As XlHAlign", o => LookProperties.Across.Of(o.Box.HorizontalAlignment), (o, value) =>
            o.Box.HorizontalAlignment = !LookProperties.Across.TryGet(value, out var way) || way == HorizontalAlignment.CenterContinuous ? throw ExcelErrors.CannotSet("HorizontalAlignment", "TextFrame")
                : way switch { HorizontalAlignment.Fill => HorizontalAlignment.Distributed, HorizontalAlignment.General => HorizontalAlignment.Left, _ => way });
        t.Property("VerticalAlignment As XlVAlign", o => LookProperties.Down.Of(o.Box.VerticalAlignment), (o, value) =>
            o.Box.VerticalAlignment = LookProperties.Down.TryGet(value, out var way) ? way : throw ExcelErrors.CannotSet("VerticalAlignment", "TextFrame"));
        // They are told as they are set, also where Excel does not go by them (measured).
        t.Property("MarginLeft As Single", o => (float)o.Box.MarginsKept.Left, (o, value) => o.Box.MarginsKept = o.Box.MarginsKept with { Left = Margin(value) });
        t.Property("MarginTop As Single", o => (float)o.Box.MarginsKept.Top, (o, value) => o.Box.MarginsKept = o.Box.MarginsKept with { Top = Margin(value) });
        t.Property("MarginRight As Single", o => (float)o.Box.MarginsKept.Right, (o, value) => o.Box.MarginsKept = o.Box.MarginsKept with { Right = Margin(value) });
        t.Property("MarginBottom As Single", o => (float)o.Box.MarginsKept.Bottom, (o, value) => o.Box.MarginsKept = o.Box.MarginsKept with { Bottom = Margin(value) });
        t.Property("AutoMargins As Boolean", o => o.Box.UsualMargins, (o, value) => o.Box.UsualMargins = value.ToBoolean());
        t.Property("Orientation As MsoTextOrientation", o => (int)o.Box.Direction + 1, (o, value) =>
            o.Box.Direction = value.ToInt32() is >= 1 and <= 6 and var way ? (NoteDirection)(way - 1) : throw DrawingErrors.Bad());
        // It takes any and stays as it is; the overflows are of newer frames (all measured).
        t.Property("ReadingOrder As Long", _ => 27, (_, _) => { });
        t.Harmless("ReadingOrder");
        foreach (var name in new[] { "HorizontalOverflow As XlOartHorizontalOverflow", "VerticalOverflow As XlOartVerticalOverflow" })
            t.Property(name, _ => throw DrawingErrors.Failed(), (_, _) => throw DrawingErrors.Failed());
        t.Inherits(Shared);
    });

    static double Margin(VbaValue value) => value.ToDouble() is >= 0 and <= 169056 and var points ? points : throw DrawingErrors.Bad();

    readonly NoteShapeObject shape = shape;

    CharactersObject Letters(VbaArguments a) => new(new NoteCharacters(this, shape.Cell), a.Whole(0, 1), a.Whole(1, 0) is > 0 and var length ? length : null);

    NoteBox Box => shape.Box;

    public override VbaType Type => Described;

    public override VbaObject? Parent => shape;
}

/// <summary>The box of a note as the TextBox of old that Selection gives where the box is selected (measured), so recorded macros change it.</summary>
sealed class NoteTextBoxObject(NoteShapeObject shape) : SheetPart(shape.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<NoteTextBoxObject>("TextBox", t =>
    {
        t.Property("Name As String", o => o.Box.Name, (o, value) => o.Box.Name = value.ToText() is { Length: > 0 } given ? given : throw ExcelErrors.CannotSet("Name", "TextBox"));
        t.Get("ShapeRange As ShapeRange", o => o.shape.Range);
        t.Get("Index As Long", o => o.shape.Place);
        t.Get("ZOrder As Long", o => o.shape.Place);
        // Whole pixels are cut off here, not rounded.
        t.Property("Left As Double", o => o.Box.Left, (o, value) => o.Box.Left = Whole(value));
        t.Property("Top As Double", o => o.Box.Top, (o, value) => o.Box.Top = Whole(value));
        t.Property("Width As Double", o => o.Box.Width, (o, value) => o.Box.Width = Whole(value));
        t.Property("Height As Double", o => o.Box.Height, (o, value) => o.Box.Height = Whole(value));
        t.Property("Locked As Boolean", o => o.Box.Locked, (o, value) => o.Box.Locked = value.ToBoolean());
        t.Property("Placement", o => (int)o.Box.Placement + 1, (o, value) =>
            o.Box.Placement = value.ToInt32() is >= 1 and <= 3 and var number ? (DrawingPlacement)(number - 1) : throw ExcelErrors.CannotSet("Placement", "TextBox"));
        t.Property("PrintObject As Boolean", o => o.Box.Prints, (o, value) => o.Box.Prints = value.ToBoolean());
        // Unlike the Visible of its shape this one has the note show always, or only under the pointer (measured).
        t.Property("Visible As Boolean", o => o.Box.Drawn, (o, value) =>
        {
            var cell = o.shape.Cell.Area.First;
            o.Sheet.ShowNote(cell.Row, cell.Column, value.ToBoolean());
            o.Box.Drawn = value.ToBoolean();
        });
        t.Get("TopLeftCell As Range", o => new RangeObject(o.Sheet, new RangeRef(o.Box.Covered.First)));
        t.Get("BottomRightCell As Range", o => new RangeObject(o.Sheet, new RangeRef(o.Box.Covered.Last)));
        t.Method("BringToFront", o => o.Box.BringToFront());
        t.Method("SendToBack", o => o.Box.SendToBack());
        t.Method("Select([Replace])", async (o, _) => await o.shape.SelectAsync());
        t.Method("Delete", o => { o.shape.Call("Delete"); });

        t.Property("Text As String", o => o.Letters().Call("Text"), (o, value) => o.Letters().Let("Text", value));
        t.Property("Caption As String", o => o.Letters().Call("Text"), (o, value) => o.Letters().Let("Text", value));
        t.Get("Characters([Start], [Length]) As Characters", (o, a) => new CharactersObject(new NoteCharacters(o, o.shape.Cell), a.Whole(0, 1), a.Whole(1, 0) is > 0 and var length ? length : null));
        t.Get("Font As Font", o => o.Letters().Call("Font"));
        t.Get("Interior As Interior", o => new DrawnInteriorObject(o, o.shape.Looks));
        t.Get("Border As Border", o => new DrawnBorderObject(o, o.shape.Looks));
        t.Property("Shadow As Boolean", o => o.Box.HasShadow, (o, value) => o.Box.HasShadow = value.ToBoolean());
        t.Property("RoundedCorners As Boolean", o => o.Box.Kind?.Number == 5, (o, value) => o.Box.SetKind(LegacyKinds.Of(value.ToBoolean() ? 5 : 1)!));
        foreach (var name in new[] { "HorizontalAlignment", "VerticalAlignment", "ReadingOrder As Long", "AutoSize As Boolean" })
        {
            var member = name.Split(' ')[0];
            t.Property(name, o => o.Frame.Call(member), (o, value) => o.Frame.Let(member, value));
        }
        t.Property("Orientation", o => o.Box.Direction switch { NoteDirection.Upward => -4171, NoteDirection.Downward => -4170, NoteDirection.Across or NoteDirection.AcrossEastAsian => -4128, _ => -4166 }, (o, value) =>
            o.Box.Direction = value.ToInt32() switch
            {
                -4171 => NoteDirection.Upward,
                -4170 => NoteDirection.Downward,
                -4128 => NoteDirection.Across,
                -4166 => NoteDirection.Stacked,
                _ => throw ExcelErrors.CannotSet("Orientation", "TextBox"),
            });
        t.Kept("AddIndent As Boolean", false);
        t.Kept("Enabled As Boolean", true);
        t.Kept("LockedText As Boolean", true);
        t.Property("AutoScaleFont As Boolean", _ => false, (_, _) => { });
        t.Method("CheckSpelling([CustomDictionary], [IgnoreUppercase], [AlwaysSuggest], [SpellLang])", (_, _) => { });
        t.Harmless("AutoScaleFont, CheckSpelling");
        t.Property("OnAction As String", _ => "", (_, _) => throw ExcelErrors.Failed());
        t.Fails("Formula", () => ExcelErrors.Failed());
        t.Inherits(Shared);
    });

    readonly NoteShapeObject shape = shape;

    /// <summary>Whether the note is still there.</summary>
    public bool IsAlive => shape.IsAlive;

    NoteBox Box => shape.Box;

    NoteFrameObject Frame => new(shape);

    CharactersObject Letters() => new(new NoteCharacters(this, shape.Cell), 1, null);

    static double Whole(VbaValue points) => Math.Floor(points.ToDouble() / 0.75) * 0.75;

    public override VbaType Type => Described;

    public override VbaObject? Parent => Excel.ObjectOf(Sheet);

    public override object Identity => (nameof(NoteTextBoxObject), OriginSheet, shape.Cell.Area.First);
}
