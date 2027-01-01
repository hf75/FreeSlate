using System.Security;
using System.Xml.Linq;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Shapes: all objects on a sheet or in a chart, and the making of new ones.</summary>
sealed partial class ShapesObject(Worksheet sheet) : SheetPart(sheet)
{
    const string Box = "Left As Single, Top As Single, Width As Single, Height As Single", PictureFile = "Filename As String, LinkToFile As MsoTriState, SaveWithDocument As MsoTriState, " + Box;

    public static readonly VbaType Described = VbaType.Of<ShapesObject>("Shapes", t =>
    {
        // The boxes of notes stand behind all other objects (measured).
        t.Collection("Shape", o => o.Sheet.DrawingsLeft.Count + o.Notes.Count, (o, index) => o.NoteAt(index) ?? new ShapeObject(Find(o.Excel, o.Sheet.DrawingsLeft, index)));
        t.Get("Range(Index) As ShapeRange", (o, a) => o.Range(a[0]));
        t.Method("SelectAll", async (o, _) => await o.Excel.SelectDrawingsAsync(o.Sheet, o.Sheet.DrawingsLeft, true));
        t.Method($"AddShape(Type As MsoAutoShapeType, {Box}) As Shape", (o, a) =>
        {
            var kind = ShapeKinds.Of(a[0].ToInt32()) ?? throw ExcelErrors.Failed();
            var (left, top, width, height) = Boxed(a, 1);
            var made = o.Sheet.AddShape(kind.Preset, left, top, width, height);
            return o.Named(made);
        });
        t.Method($"AddTextbox(Orientation As MsoTextOrientation, {Box}) As Shape", (o, a) => o.AddText(a, (left, top, width, height) => o.Sheet.AddTextBox("", left, top, width, height)));
        t.Method($"AddLabel(Orientation As MsoTextOrientation, {Box}) As Shape", (o, a) => o.AddText(a, o.Sheet.AddLabel));
        t.Method("AddLine(BeginX As Single, BeginY As Single, EndX As Single, EndY As Single) As Shape", (o, a) => new ShapeObject(o.Sheet.AddConnector(0, Placed(a[0]), Placed(a[1]), Placed(a[2]), Placed(a[3]))));
        t.Method("AddConnector(Type As MsoConnectorType, BeginX As Single, BeginY As Single, EndX As Single, EndY As Single) As Shape", (o, a) =>
            new ShapeObject(o.Sheet.AddConnector(a[0].ToInt32() is >= 1 and <= 3 and var kind ? kind : throw ExcelErrors.Failed(), Placed(a[1]), Placed(a[2]), Placed(a[3]), Placed(a[4]))));
        t.Method($"AddCallout(Type As MsoCalloutType, {Box}) As Shape", (o, a) =>
        {
            var preset = a[0].ToInt32() switch { 1 or 2 => "callout1", 3 => "callout2", 4 => "callout3", _ => throw ExcelErrors.Failed() };
            var (left, top, width, height) = Boxed(a, 1);
            return o.Named(o.Sheet.AddShape(preset, left, top, width, height));
        });
        t.Method("BuildFreeform(EditingType As MsoEditingType, X1 As Single, Y1 As Single) As FreeformBuilder", (o, a) => new FreeformBuilderObject(o.Sheet, ShapeNodesObject.Corner(a[0]), Placed(a[1]), Placed(a[2])));
        t.Method("AddPolyline(SafeArrayOfPoints) As Shape", (o, a) => o.AddPoints(a[0], false));
        t.Method("AddCurve(SafeArrayOfPoints) As Shape", (o, a) => o.AddPoints(a[0], true));
        t.Method("AddTextEffect(PresetTextEffect As MsoPresetTextEffect, Text As String, FontName As String, FontSize As Single, FontBold As MsoTriState, FontItalic As MsoTriState, Left As Single, Top As Single) As Shape", (o, a) => o.AddEffect(a));

        // Pictures from files.
        t.Method($"AddPicture({PictureFile}) As Shape", (o, a) => new ShapeObject(o.AddPicture(a)));
        t.Method($"AddPicture2({PictureFile}, Compress As MsoPictureCompress) As Shape", (o, a) => new ShapeObject(o.AddPicture(a)));
        t.Refused("AddDiagram, AddCanvas", "is of diagrams and canvases of old, which Excel has no longer");
        t.Method($"Add3DModel(Filename As String, [LinkToFile As MsoTriState = 0], [SaveWithDocument As MsoTriState = -1], [Left As Single = -1], [Top As Single = -1], [Width As Single = -1], [Height As Single = -1]) As Shape", (o, a) => new ShapeObject(o.AddModel(a)));
        // A diagram asked for in a chart stands on its sheet, and one with sides below zero has none (measured).
        t.Method("AddSmartArt(Layout As SmartArtLayout, [Left], [Top], [Width], [Height]) As Shape", (o, a) =>
        {
            var layout = SmartArtDefinitionObject.Given(a[0], SmartArtKind.Layout);
            var sheet = o.Sheet.Ground;
            try
            {
                return new ShapeObject(sheet.AddSmartArt(layout, Math.Max(0, a.Number(1, 0)), Math.Max(0, a.Number(2, 0)), Math.Max(0, a.Number(3, 360)), Math.Max(0, a.Number(4, 216))).Drawing);
            }
            catch (InvalidOperationException)
            {
                throw ExcelErrors.Failed();
            }
        });
        DescribeOthers(t);
        t.Inherits(Shared);
    });

    /// <summary>Charts, controls and embedded files among the shapes.</summary>
    static partial void DescribeOthers(VbaTypeBuilder<ShapesObject> t);

    // ---- Finding

    List<CommentObject> Notes => Sheet.HasCells ? NoteShapeObject.All(Sheet) : [];

    /// <summary>The box of a note an index means: a place behind the other objects, or a name none of them has; null for another object.</summary>
    VbaObject? NoteAt(VbaValue index)
    {
        if (index.AsObject is { } holder)
            index = holder.GetDefault();
        var before = Sheet.DrawingsLeft;
        if (!index.IsText && index.ToInt32() <= before.Count || Notes is not { Count: > 0 } notes)
            return null;
        if (!index.IsText)
            return index.ToInt32() - before.Count is var place && place <= notes.Count ? new NoteShapeObject(notes[place - 1], true) : null;
        var name = index.ToText();
        if (before.Any(d => string.Equals(ShapeNames.Told(d), name, StringComparison.OrdinalIgnoreCase)))
            return null;
        return notes.Select(n => new NoteShapeObject(n, true)).FirstOrDefault(n => string.Equals(n.Box.Name, name, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>The object an index means: by its place from 1 on, or by its name.</summary>
    /// <exception cref="VbaException">There is none (measured: -2147024809 for a place and for a name).</exception>
    public static SheetDrawing Find(ExcelApplication excel, IReadOnlyList<SheetDrawing> drawings, VbaValue index)
    {
        if (index.AsObject is { } holder)
            index = holder.GetDefault();
        if (!index.IsText)
            return index.ToInt32() is >= 1 and var place && place <= drawings.Count ? drawings[place - 1] : throw DrawingErrors.Bad();
        // The members of groups are found by their names, too, behind the groups themselves (measured).
        var all = drawings.Any(d => d.Kind == DrawingKind.Group) ? [.. drawings, .. drawings.Where(d => d.Kind == DrawingKind.Group).SelectMany(d => d.AllMembers)] : drawings;
        return ShapeNames.Find(all, index.ToText(), d => ShapeObject.IsGiven(excel, d)) is >= 0 and var at ? all[at] : throw DrawingErrors.Bad();
    }

    /// <summary>The objects an array of indexes means, or a single one.</summary>
    public static List<SheetDrawing> Several(VbaValue indexes, Func<VbaValue, SheetDrawing> find)
    {
        if (!indexes.IsArray)
            return [find(indexes)];
        var found = new List<SheetDrawing>();
        var all = indexes.AsArray!;
        for (var i = 0; i < all.Length; i++)
        {
            var one = find(all.ElementAt(i));
            if (!found.Exists(d => d.Number == one.Number))
                found.Add(one);
        }
        return found;
    }

    VbaObject Range(VbaValue indexes)
    {
        // The box of a note has a range of its own alone.
        if (indexes is not { IsArray: true, AsArray.Length: not 1 } && NoteAt(indexes.IsArray ? indexes.AsArray!.ElementAt(0) : indexes) is NoteShapeObject note)
            return note.Range;
        try
        {
            return new ShapeRangeObject(Sheet, Several(indexes, index => Find(Excel, Sheet.DrawingsLeft, index)));
        }
        catch (VbaException e) when (e.Number == DrawingErrors.Bad().Number)
        {
            // One of several that is not there is told otherwise than one alone (measured).
            throw ExcelErrors.Failed("The item with the specified name wasn't found.");
        }
    }

    // ---- Making

    /// <summary>A place on the sheet: what lies before it begins with it (measured).</summary>
    static double Placed(VbaValue value) => Math.Max(0, value.ToDouble());

    static (double Left, double Top, double Width, double Height) Boxed(VbaArguments a, int first)
    {
        var (width, height) = (a[first + 2].ToDouble(), a[first + 3].ToDouble());
        return width >= 0 && height >= 0 ? (Placed(a[first]), Placed(a[first + 1]), width, height) : throw ExcelErrors.Failed();
    }

    /// <summary>A new shape under the name Excel gives one of its kind.</summary>
    ShapeObject Named(SheetDrawing made)
    {
        if (ShapeNames.Made(made) is { } name && made.Name != name)
            made.Name = name;
        return new ShapeObject(made);
    }

    ShapeObject AddText(VbaArguments a, Func<double, double, double, double, SheetDrawing> make)
    {
        var way = a[0].ToInt32() is >= 1 and <= 6 and var number ? number : throw ExcelErrors.Failed();
        var (left, top, width, height) = Boxed(a, 1);
        var made = make(left, top, width, height);
        if (way != 1)
            made.Words.AlterFrame(frame => frame.SetAttributeValue("vert", TextFrame2Object.Ways[way - 1]));
        return new ShapeObject(made);
    }

    ShapeObject AddPoints(VbaValue points, bool curves)
    {
        var found = new List<OutlineNode>();
        if (points.AsArray is not { Rank: 2 } array)
            throw ExcelErrors.Failed();
        var (first, last, across) = (array.Lower(0), array.Upper(0), array.Lower(1));
        if (last - first is < 1 or > 100_000 || array.Upper(1) != across + 1)
            throw ExcelErrors.Failed();
        for (var i = first; i <= last; i++)
            found.Add(new OutlineNode(array[i, across].ToDouble(), array[i, across + 1].ToDouble(), curves && i > first, !curves));
        // The points of a curve go by threes, behind the first one.
        if (curves && (found.Count - 1) % 3 != 0)
            throw ExcelErrors.Failed();
        var closed = OutlineEdits.Closes(found);
        return new ShapeObject(Sheet.AddOutline(found, closed, curves));
    }

    /// <summary>
    /// A text as WordArt: a shape without a fill and a line that is as large as its letters. The looks of the presets are Excel's; here each has the letters of the theme's darkest color with a thin line
    /// (decided so).
    /// </summary>
    ShapeObject AddEffect(VbaArguments a)
    {
        var text = a[1].ToText();
        var size = a[3].ToDouble() is >= 1 and <= 4000 and var points ? points : throw ExcelErrors.Failed();
        var made = Sheet.AddShape("rect", Placed(a[6]), Placed(a[7]), Math.Max(10, text.Length * size * 0.55 + 14.4), size * 1.2 + 7.2);
        made.Edit(shape =>
        {
            shape.Elements().FirstOrDefault(e => e.Name.LocalName == "style")?.Remove();
            shape.Elements().First(e => e.Name.LocalName == "spPr").Add(new XElement(Dml.A + "noFill"));
        });
        var words = made.Words;
        words.Replace(0, 0, text);
        words.AlterFrame(frame =>
        {
            frame.ReplaceAttributes(new XAttribute("wrap", "none"), new XAttribute("lIns", "91440"), new XAttribute("tIns", "45720"), new XAttribute("rIns", "91440"), new XAttribute("bIns", "45720"));
            Dml.Put(frame, new XElement(Dml.A + "spAutoFit"), Dml.BodyOrder);
        });
        var range = new TextRange2Object(new ShapeObject(made), Book, [new TextSpan(words)]);
        range.Call("ParagraphFormat").AsObject!.Let("Alignment", 2);
        var font = range.Call("Font").AsObject!;
        font.Let("Name", a[2].ToText());
        font.Let("Size", size);
        font.Let("Bold", LookPart.Flag(a[4]) ? -1 : 0);
        font.Let("Italic", LookPart.Flag(a[5]) ? -1 : 0);
        return Named(made);
    }

    // ---- Pictures

    /// <summary>A picture from a file, in the size that is given or, where a side is -1, in its own.</summary>
    SheetDrawing AddPicture(VbaArguments a)
    {
        var picture = Read(Excel, a, a[0].ToText());
        var own = Worksheet.PictureSize(picture);
        var (width, height) = (a[5].ToDouble(), a[6].ToDouble());
        if (width < 0 && width != -1 || height < 0 && height != -1)
            throw ExcelErrors.Failed();
        var made = Sheet.AddPicture(picture, Placed(a[3]), Placed(a[4]), width == -1 ? own.Width : width, height == -1 ? own.Height : height);
        made.KeepsRatio = false;
        if (LookPart.Flag(a[1]))
            made.LinkTo(ExcelApplication.PathOf(a, a[0].ToText()));
        return Sheet.Renumber(made);
    }

    SheetDrawing AddModel(VbaArguments a)
    {
        byte[] file;
        try
        {
            file = Excel.ReadFile(ExcelApplication.PathOf(a, a[0].ToText()));
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or SecurityException or ArgumentException)
        {
            throw ExcelErrors.Failed("The specified file wasn't found.");
        }
        if (a.Has(2) && !LookPart.Flag(a[2]))
            throw ExcelErrors.Failed();
        double Number(int argument) => a.Has(argument) ? a[argument].ToDouble() : -1;
        try
        {
            var stands = Models.StandingModel.New(file, Models.ModelMarkup.ExcelRoom);
            var (own, sized) = (stands.View.Frame, Number(5) >= 0 || Number(6) >= 0);
            // Where one side is given only the other stays as it would be, and the frame is not tied to its proportions (measured).
            if (sized)
                stands.Size(Math.Max(1, Number(5) >= 0 ? Number(5) * 12700 : own.Width), Math.Max(1, Number(6) >= 0 ? Number(6) * 12700 : own.Height));
            var (left, top) = Number(3) >= 0 && Number(4) >= 0 ? (Number(3), Number(4)) : ChartMaking.Middle(Excel, Sheet, stands.View.Frame.Width / 12700, stands.View.Frame.Height / 12700);
            var made = Sheet.AddModel(file, stands, left, top);
            if (sized)
                made.KeepsRatio = false;
            if (LookPart.Flag(a[1]))
                made.LinkTo(ExcelApplication.PathOf(a, a[0].ToText()));
            made = Sheet.Renumber(made);
            Excel.UnseenModels.Add((Sheet, made.Number));
            return made;
        }
        catch (ArgumentException)
        {
            throw ExcelErrors.Failed("The specified file wasn't found.");
        }
    }

    /// <summary>The bytes of a picture's file.</summary>
    /// <exception cref="VbaException">Error 1004: there is none, or it holds no picture a sheet can take.</exception>
    public static byte[] Read(ExcelApplication excel, VbaArguments a, string path)
    {
        try
        {
            var bytes = excel.ReadFile(ExcelApplication.PathOf(a, path));
            _ = Worksheet.PictureSize(bytes);
            return bytes;
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or SecurityException or ArgumentException)
        {
            throw ExcelErrors.Failed("The specified file wasn't found.");
        }
    }

    public override VbaType Type => Described;

    /// <summary>"ws.Shapes Is ws.Shapes" is False in Excel, too.</summary>
    public override VbaObject? Parent => Excel.ObjectOf(Sheet);
}
