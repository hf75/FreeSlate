using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// The box of a note as a Shape: Comment.Shape, and what Shapes counts behind the other objects of a sheet (measured: questions/vba/vbaexcel3/15-joined). Its fill, its line and its shadow are read and
/// changed as those of other shapes are; what the box cannot keep of them, as a gradient, is left out. An outline other than the rectangle is remembered while the workbook is open, and not drawn.
/// </summary>
sealed class NoteShapeObject(CommentObject comment, bool ofSheet = false) : SheetPart(comment.Cell.Sheet)
{
    static readonly XNamespace A = Dml.A;

    public static readonly VbaType Described = VbaType.Of<NoteShapeObject>("Shape", t =>
    {
        t.Property("Name As String", o => o.Box.Name, (o, value) => o.Box.Name = value.ToText() is { Length: > 0 } given ? given : throw DrawingErrors.Bad());
        t.Get("ID As Long", o => o.Box.Number);
        t.Get("Type As MsoShapeType", o => o.Box is var _ ? 4 : 0);
        t.Property("AutoShapeType As MsoAutoShapeType", o => o.Kept.TryGetValue("AutoShapeType", out var kind) ? kind : 1, (o, value) =>
            o.Kept["AutoShapeType"] = ShapeKinds.Of(value.ToInt32())?.Number ?? throw DrawingErrors.Bad());
        foreach (var name in new[] { "Connector", "Child", "HorizontalFlip", "VerticalFlip", "HasChart", "HasSmartArt" })
            t.Get(name + " As MsoTriState", _ => 0);
        t.Property("AlternativeText As String", o => o.Box.Description ?? (o.Book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Textfeld: " : "Text Box: ") + o.comment.Note.Text,
            (o, value) => o.Box.Description = value.ToText());
        t.Property("Title As String", _ => throw ExcelErrors.NotDone("the title of a note's box"), (_, _) => throw ExcelErrors.NotDone("the title of a note's box"));

        t.Property("Left As Single", o => (float)o.Box.Left, (o, value) => o.Box.Left = value.ToDouble());
        t.Property("Top As Single", o => (float)o.Box.Top, (o, value) => o.Box.Top = value.ToDouble());
        t.Property("Width As Single", o => (float)o.Box.Width, (o, value) => o.Box.Width = value.ToDouble());
        t.Property("Height As Single", o => (float)o.Box.Height, (o, value) => o.Box.Height = value.ToDouble());
        t.Method("IncrementLeft(Increment As Single)", (o, a) => { o.Box.Left += a[0].ToDouble(); });
        t.Method("IncrementTop(Increment As Single)", (o, a) => { o.Box.Top += a[0].ToDouble(); });
        t.Method("ScaleWidth(Factor As Single, RelativeToOriginalSize As MsoTriState, [Scale])", (o, a) => o.Scale(a, true));
        t.Method("ScaleHeight(Factor As Single, RelativeToOriginalSize As MsoTriState, [Scale])", (o, a) => o.Scale(a, false));
        t.Property("LockAspectRatio As MsoTriState", o => o.Kept.TryGetValue("LockAspectRatio", out var on) ? on : 0, (o, value) => o.Kept["LockAspectRatio"] = LookPart.Flag(value) ? -1 : 0);
        t.Property("Rotation As Single", _ => 0f, (_, _) => throw DrawingErrors.Denied());
        t.Property("Placement As XlPlacement", o => (int)o.Box.Placement + 1, (o, value) =>
            o.Box.Placement = value.ToInt32() is >= 1 and <= 3 and var number ? (DrawingPlacement)(number - 1) : throw ExcelErrors.Failed());
        t.Property("Locked As Boolean", o => o.Box.Locked, (o, value) => o.Box.Locked = value.ToBoolean());
        t.Property("Visible As MsoTriState", o => o.Box.Drawn ? -1 : 0, (o, value) => o.Box.Drawn = LookPart.Flag(value));
        t.Get("TopLeftCell As Range", o => new RangeObject(o.Sheet, new RangeRef(o.Box.Covered.First)));
        t.Get("BottomRightCell As Range", o => new RangeObject(o.Sheet, new RangeRef(o.Box.Covered.Last)));
        t.Get("ZOrderPosition As Long", o => o.Sheet.Drawings.Count + All(o.Sheet).FindIndex(n => n.Cell.Area == o.comment.Cell.Area) + 1);

        t.Get("Fill As FillFormat", o => new FillObject(o, o.Looks));
        t.Get("Line As LineFormat", o => new LineObject(o, o.Looks, false));
        t.Get("Shadow As ShadowFormat", o => new ShadowObject(o, o.Looks));
        t.Get("TextFrame As TextFrame", o => new NoteFrameObject(o));
        t.Get("TextFrame2 As TextFrame2", _ => throw ExcelErrors.NotDone("the text of a note's box in the new way"));
        t.Property("OnAction As String", _ => "", (_, _) => throw ExcelErrors.Failed());
        t.Get("Hyperlink As Hyperlink", _ => throw ExcelErrors.Failed());
        t.Get("OLEFormat As OLEFormat", _ => throw ExcelErrors.Failed());
        t.Get("Script As Script", _ => VbaValue.Nothing);
        t.Method("Delete", o => { o.Sheet.RemoveNote(o.comment.Note.Cell.Row, o.comment.Note.Cell.Column); });
        t.Inherits(Shared);
    });

    readonly CommentObject comment = comment;

    /// <summary>The boxes of a sheet's notes, in the order of the cells the notes are at.</summary>
    public static List<CommentObject> All(Worksheet sheet) => sheet.Notes.Count == 0 ? [] : [.. Of(sheet).NotesOf(sheet).Select(n => CommentObject.Of(sheet, n))];

    static ExcelApplication Of(Worksheet sheet) => ExcelApplication.Of(sheet.Workbook);

    public RangeObject Cell => comment.Cell;

    /// <exception cref="VbaException">Error 424: the note was deleted.</exception>
    public NoteBox Box => comment.Note is { Cell: var at } ? Sheet.NoteBox(at.Row, at.Column) ?? throw ExcelErrors.Deleted() : throw ExcelErrors.Deleted();

    IDictionary<string, VbaValue> Kept => Excel.KeptOf((OriginSheet, comment.Note.Cell, nameof(NoteShapeObject)));

    public override VbaType Type => Described;

    public override VbaObject? Parent => ofSheet ? Excel.ObjectOf(Sheet) : comment;

    /// <summary>Each time it is asked for it is another one (measured: c.Shape Is c.Shape is False).</summary>
    public override object Identity => this;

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

    // ---- The look, as the markup of other shapes says it

    LookPlaces Looks
    {
        get
        {
            XElement? held = null;
            XElement Now() => held ?? Told(Box);
            return new LookPlaces(new FormatPlace(Book, Now, Now, action =>
            {
                if (held != null)
                {
                    action();
                    return;
                }
                var before = Told(Box);
                held = new XElement(before);
                try
                {
                    action();
                    Take(before, held);
                }
                finally
                {
                    held = null;
                }
            }, Dml.ShapeOrder));
        }
    }

    static XElement Told(NoteBox box)
    {
        static XElement Solid(RgbColor? color, double transparency) => color is { } own ? new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", own.ToHex().TrimStart('#')[..6]),
            transparency > 0 ? new XElement(A + "alpha", new XAttribute("val", (long)Math.Round((1 - transparency) * 100000))) : null)) : new XElement(A + "noFill");
        return new XElement(A + "spPr", Solid(box.Fill, box.FillTransparency),
            new XElement(A + "ln", new XAttribute("w", (long)Math.Round(box.LineWidth * 12700)), Solid(box.Line, 0), box.LineDash is { } dash ? new XElement(A + "prstDash", new XAttribute("val", dash)) : null),
            // Two points to the right and down, as Excel tells it of a new note (measured).
            box.HasShadow ? new XElement(A + "effectLst", new XElement(A + "outerShdw", new XAttribute("dist", 35921), new XAttribute("dir", 2700000), new XAttribute("algn", "ctr"), new XAttribute("rotWithShape", 0),
                new XElement(A + "srgbClr", new XAttribute("val", "000000")))) : null);
    }

    /// <summary>Gives the box what was changed in its markup.</summary>
    void Take(XElement before, XElement now)
    {
        var box = Box;
        var context = Book.DrawingColors;
        RgbColor? ColorOf(XElement? parent) => parent == null || Dml.Fill(parent) is not { } fill || fill.Name.LocalName == "noFill" ? null
            : (Dml.Color(fill) ?? fill.Descendants().FirstOrDefault(Dml.IsColor)) is { } color && DrawingColors.Value(context, color) is var value ? new RgbColor((value & 255) / 255.0, (value >> 8 & 255) / 255.0, (value >> 16 & 255) / 255.0) : null;
        static double Alpha(XElement parent) => Dml.Fill(parent) is { } fill && Dml.Color(fill) is { } color ? DrawingColors.Alpha(color) : 1;
        if (!XNode.DeepEquals(Dml.Fill(before), Dml.Fill(now)))
        {
            box.Fill = ColorOf(now);
            if (box.Fill != null)
                box.FillTransparency = 1 - Math.Clamp(Alpha(now), 0, 1);
        }
        var (oldLine, line) = (before.Element(A + "ln"), now.Element(A + "ln"));
        if (!XNode.DeepEquals(oldLine, line))
        {
            var color = ColorOf(line);
            if (color != box.Line)
                box.Line = color;
            if (Dml.Number(line, "w") is { } width && Math.Abs(width / 12700 - box.LineWidth) > 0.001)
                box.LineWidth = width / 12700;
            var dash = (string?)line?.Element(A + "prstDash")?.Attribute("val") is { } name and not "solid" ? name : null;
            if (dash != box.LineDash)
                box.LineDash = dash;
        }
        var shadow = now.Element(A + "effectLst")?.Elements().Any(e => e.Name.LocalName is "outerShdw" or "prstShdw" or "innerShdw") == true;
        if (shadow != box.HasShadow)
            box.HasShadow = shadow;
    }
}

/// <summary>The text frame of a note's box: its characters are those of the note.</summary>
sealed class NoteFrameObject(NoteShapeObject shape) : BookPart(shape.Book)
{
    public static readonly VbaType Described = VbaType.Of<NoteFrameObject>("TextFrame", t =>
    {
        t.Method("Characters([Start], [Length]) As Characters", (o, a) => new CharactersObject(new NoteCharacters(o, o.shape.Cell), a.Whole(0, 1), a.Has(1) ? a.Whole(1, 0) : null));
        t.Property("AutoSize As Boolean", o => o.Box.FitsText, (o, value) => o.Box.FitsText = value.ToBoolean());
        t.Property("HorizontalAlignment As XlHAlign", o => LookProperties.Across.Of(o.Box.HorizontalAlignment), (o, value) =>
            o.Box.HorizontalAlignment = LookProperties.Across.TryGet(value, out var way) ? way : throw ExcelErrors.CannotSet("HorizontalAlignment", "TextFrame"));
        t.Property("VerticalAlignment As XlVAlign", o => LookProperties.Down.Of(o.Box.VerticalAlignment), (o, value) =>
            o.Box.VerticalAlignment = LookProperties.Down.TryGet(value, out var way) ? way : throw ExcelErrors.CannotSet("VerticalAlignment", "TextFrame"));
        // The box has the usual distances from its text, and lines that run across.
        foreach (var (name, points) in new[] { ("MarginLeft", 7.2f), ("MarginTop", 3.6f), ("MarginRight", 7.2f), ("MarginBottom", 3.6f) })
            t.Property(name + " As Single", _ => points, (_, _) => throw ExcelErrors.NotDone("other distances between a note's box and its text"));
        t.Property("AutoMargins As Boolean", _ => true, (_, _) => { });
        t.Harmless("AutoMargins");
        t.Property("Orientation As MsoTextOrientation", _ => 1, (_, value) =>
        {
            if (value.ToInt32() != 1)
                throw ExcelErrors.NotDone("turned text in a note's box");
        });
        // What frames of other shapes have, but not these (all measured).
        t.Property("ReadingOrder As Long", _ => 27, (_, _) => throw ExcelErrors.NotDone("the reading order of a note's box"));
        foreach (var name in new[] { "HorizontalOverflow As XlOartHorizontalOverflow", "VerticalOverflow As XlOartVerticalOverflow" })
            t.Property(name, _ => throw DrawingErrors.Failed(), (_, _) => throw DrawingErrors.Failed());
        t.Inherits(Shared);
    });

    readonly NoteShapeObject shape = shape;

    NoteBox Box => shape.Box;

    public override VbaType Type => Described;

    public override VbaObject? Parent => shape;
}
