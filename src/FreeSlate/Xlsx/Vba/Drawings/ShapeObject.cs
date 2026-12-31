using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Shape: an object on a sheet or in a chart.</summary>
sealed partial class ShapeObject(SheetDrawing drawing) : ShapeSet(drawing.Home)
{
    public static readonly VbaType Described = VbaType.Of<ShapeObject>("Shape", t =>
    {
        Describe(t);
        t.Method("Duplicate As Shape", o => new ShapeObject(Doubled(o.Drawing)));
        t.Property("Placement As XlPlacement", o => (int)o.Drawing.Placement + 1, (o, value) =>
            o.Drawing.Placement = value.ToInt32() is >= 1 and <= 3 and var number ? (DrawingPlacement)(number - 1) : throw ExcelErrors.Failed());
        t.Property("Locked As Boolean", o => o.Drawing.Locked, (o, value) => o.Drawing.Locked = value.ToBoolean());
        t.Get("TopLeftCell As Range", o => new RangeObject(o.OnCells, new RangeRef(o.Drawing.Corners.First)));
        t.Get("BottomRightCell As Range", o => new RangeObject(o.OnCells, new RangeRef(o.Drawing.Corners.Last)));
        t.Get("DrawingObject As Object", o => OldObject.Of(o.Drawing));
        t.Hide("DrawingObject");
        t.Get("HasSmartArt As MsoTriState", o => o.Drawing.IsSmartArt ? -1 : 0);
        t.Get("SmartArt As SmartArt", o => o.Drawing.SmartArt != null ? new SmartArtObject(o.Drawing) : throw DrawingErrors.Bad());
        t.Refused("Script", "belongs to web pages of old, which are not written here");
        // The Excel that was asked, whose windows nobody sees, refused pictures too (questions/vba/vbaexcel3/16-rest); this follows the documentation.
        t.Method("PlacePictureInCell", async (o, _) =>
        {
            var (sheet, excel) = (o.OnCells, o.Excel);
            var cell = sheet.PlacePictureInCell(o.Drawing) ?? throw ExcelErrors.MethodFailed("PlacePictureInCell", "Shape");
            await excel.Changed(sheet, new RangeRef(cell));
        });
        DescribeKinds(t);
        t.Inherits(Shared);
    });

    /// <summary>What a control, an embedded file, a link and the clipboard have to do with shapes.</summary>
    static partial void DescribeKinds(VbaTypeBuilder<ShapeObject> t);

    readonly int number = drawing.Number;

    public SheetDrawing Drawing => Living(drawing);

    public override IReadOnlyList<SheetDrawing> Drawings => [Drawing];

    /// <summary>The sheet over whose cells the object lies.</summary>
    /// <exception cref="VbaException">Error 1004: it is one in a chart (measured).</exception>
    Worksheet OnCells => Sheet.Canvas == null ? Sheet : throw ExcelErrors.Failed();

    public override VbaType Type => Described;

    /// <summary>A shape asked for twice is the same object (measured: "ws.Shapes(1) Is ws.Shapes(1)" is True).</summary>
    public override object Identity => (OriginSheet, number, nameof(ShapeObject));

    // ---- What macros ask of an object on a sheet

    /// <summary>Its kind, as MsoShapeType numbers them.</summary>
    public static int TypeOf(SheetDrawing drawing) => drawing.Kind switch
    {
        DrawingKind.Chart => 3,
        DrawingKind.Group => 6,
        DrawingKind.Picture => drawing.IsLinked ? 11 : 13,
        DrawingKind.Connector => drawing.Preset is "line" or "lineInv" ? 9 : 1,
        DrawingKind.Shape when drawing.IsTextBox => 17,
        DrawingKind.Shape when drawing.Preset == null => 5,
        DrawingKind.Shape => KindOf(drawing) switch { >= 109 and <= 124 => 2, _ => 1 },
        DrawingKind.Control => 8,
        DrawingKind.ActiveX => 12,
        DrawingKind.Embedded => drawing.Embedded?.IsLinked == true ? 10 : 7,
        DrawingKind.Ink => 22,
        DrawingKind.Model3D => drawing.IsLinked ? 31 : 30,
        DrawingKind.SmartArt => 24,
        _ => drawing.IsSlicer ? 25 : 1,
    };

    /// <summary>Its preset outline, as MsoAutoShapeType numbers them.</summary>
    public static int KindOf(SheetDrawing drawing) => drawing.Kind switch
    {
        DrawingKind.Shape => drawing.Preset is { } preset ? ShapeKinds.Of(preset)?.Number ?? ShapeKinds.Mixed : ShapeKinds.NotPrimitive,
        DrawingKind.Picture => drawing.Preset is { } frame ? ShapeKinds.Of(frame)?.Number ?? 1 : 1,
        _ => ShapeKinds.Mixed,
    };

    /// <summary>How many places connectors dock at: lines have two, connectors none (measured).</summary>
    public static int SitesOf(SheetDrawing drawing) => drawing.Kind switch
    {
        DrawingKind.Connector => drawing.Preset is "line" or "lineInv" ? 2 : 0,
        DrawingKind.Shape => ShapeKinds.Of(drawing.Preset) is { } kind ? kind.Sites : drawing.Sites().Count,
        DrawingKind.Group => 0,
        _ => 4,
    };

    /// <summary>The points of an outline of its own; nothing for a preset shape, and no answer for what has no outline (measured).</summary>
    public static VbaValue VerticesOf(SheetDrawing drawing)
    {
        if (drawing.Kind != DrawingKind.Shape)
            throw DrawingErrors.Failed();
        var nodes = drawing.Nodes(out _);
        if (nodes.Count == 0)
            return default;
        var points = new VbaArray(VbaKind.Single, (1, nodes.Count), (1, 2));
        for (var i = 0; i < nodes.Count; i++)
        {
            points[i + 1, 1] = (float)nodes[i].X;
            points[i + 1, 2] = (float)nodes[i].Y;
        }
        return points;
    }

    /// <summary>The place among all objects, where a group counts beside its members.</summary>
    public static int PlaceInOrder(SheetDrawing drawing)
    {
        var place = 0;
        foreach (var other in drawing.Home.Drawings)
        {
            place++;
            if (other.Number == drawing.Number && drawing.Parent == null)
                return place;
            if (other.Kind != DrawingKind.Group)
                continue;
            foreach (var member in other.AllMembers)
            {
                place++;
                if (member.Number == drawing.Number && drawing.Parent != null)
                    return place;
            }
        }
        return place;
    }

    /// <summary>Where the looks of an object are said.</summary>
    public static FormatPlace PlaceOf(SheetDrawing drawing) => drawing.Kind == DrawingKind.Chart && AreaOf(drawing) is { } area ? area : drawing.SmartArt is { } diagram ? new DiagramGround(diagram) : drawing.Formats;

    static FormatPlace? AreaOf(SheetDrawing drawing)
    {
        FormatPlace? place = null;
        FindArea(drawing, ref place);
        return place;
    }

    /// <summary>Where the looks of a chart's area are said, which are those of its shape.</summary>
    static partial void FindArea(SheetDrawing drawing, ref FormatPlace? place);

    /// <summary>The chart of an object as macros see it; null for one that is none.</summary>
    public static VbaObject? ChartOf(SheetDrawing drawing)
    {
        VbaObject? chart = null;
        if (drawing.Kind == DrawingKind.Chart)
            MakeChart(drawing, ref chart);
        return chart;
    }

    static partial void MakeChart(SheetDrawing drawing, ref VbaObject? chart);

    // ---- What macros do with an object on a sheet

    /// <summary>The objects a macro gave a name: they are found by nothing else (<see cref="ShapeNames.Find"/>).</summary>
    static readonly object Named = new();

    /// <summary>An object that is still on its sheet, as it is there now.</summary>
    public static SheetDrawing Alive(SheetDrawing drawing) => Living(drawing);

    /// <summary>Whether an object is still on its sheet.</summary>
    public static bool IsAlive(SheetDrawing drawing)
    {
        try
        {
            _ = drawing.Index;
            return true;
        }
        catch (InvalidOperationException)
        {
            return false;
        }
    }

    /// <summary>Gives an object a name.</summary>
    public static void Rename(ExcelApplication excel, SheetDrawing drawing, string name)
    {
        drawing.Name = name;
        excel.KeptOf((drawing.Home, drawing.Number, Named))["Name"] = true;
    }

    public static bool IsGiven(ExcelApplication excel, SheetDrawing drawing) => excel.KeptOf((drawing.Home, drawing.Number, Named)).ContainsKey("Name");

    /// <summary>Gives a shape another outline; a name it got when it was made follows it (measured: "Rectangle 1" is "Oval 1" then).</summary>
    public static void Reshape(SheetDrawing drawing, string preset)
    {
        if (drawing.Kind is not (DrawingKind.Shape or DrawingKind.Picture))
            throw DrawingErrors.Bad();
        var automatic = ShapeNames.IsAutomatic(drawing);
        drawing.Reshape(preset);
        if (automatic && ShapeNames.Made(drawing) is { } name)
            drawing.Name = name;
    }

    /// <summary>
    /// Moves an object and gives it a size, never left of the sheet or above it, with the connectors that hang on it. In a chart one may lie before what macros count from, where a larger size took it: there
    /// it stays (measured: a shape at -4, which got as wide as the chart, is at -4 also when it is narrow again).
    /// </summary>
    public static void Put(SheetDrawing drawing, double left, double top, double width, double height)
    {
        var (x, y) = drawing.Home.Canvas == null ? (0, 0) : (Math.Min(0, drawing.Left), Math.Min(0, drawing.Top));
        drawing.Place(left == x ? x : Math.Max(0, left), top == y ? y : Math.Max(0, top), width, height);
        ConnectorObject.Follow(drawing);
    }

    public static void Widen(SheetDrawing drawing, double width) =>
        Put(drawing, drawing.Left, drawing.Top, width, drawing.KeepsRatio && drawing.Width > 0 ? drawing.Height * width / drawing.Width : drawing.Height);

    public static void Raise(SheetDrawing drawing, double height) =>
        Put(drawing, drawing.Left, drawing.Top, drawing.KeepsRatio && drawing.Height > 0 ? drawing.Width * height / drawing.Height : drawing.Width, height);

    /// <summary>An object that can be turned and turned over: a diagram cannot (measured).</summary>
    public static SheetDrawing Turnable(SheetDrawing drawing) => drawing.Kind != DrawingKind.SmartArt ? drawing : throw DrawingErrors.Bad();

    public static void Turn(SheetDrawing drawing, double degrees)
    {
        if (!double.IsFinite(degrees) || Math.Abs(degrees) > 1e6)
            throw DrawingErrors.Bad();
        Turnable(drawing).Rotation = (degrees % 360 + 360) % 360;
        ConnectorObject.Follow(drawing);
    }

    /// <summary>The size a picture has by its own number of pixels, in points; null for an object that is no picture.</summary>
    public static (double, double)? OriginalSize(SheetDrawing drawing) => drawing.Kind == DrawingKind.Picture && drawing.Picture is { } picture ? Worksheet.PictureSize(picture) : null;

    public static void Delete(ExcelApplication excel, SheetDrawing drawing)
    {
        var sheet = drawing.Home;
        drawing.Delete();
        excel.Forget(sheet);
    }

    /// <summary>A copy that lies 12 points further right and down; a name of its own is copied, too, the one it got when it was made is not (measured).</summary>
    public static SheetDrawing Doubled(SheetDrawing drawing)
    {
        const double Aside = 12;
        var automatic = ShapeNames.IsAutomatic(drawing);
        var name = drawing.Name;
        // A control goes along as macros have changed it by now.
        if (drawing.Kind == DrawingKind.ActiveX)
            drawing.Sheet.Workbook.Application?.KeepControls();
        var made = drawing.CopyTo(drawing.Home, drawing.Left + Aside, drawing.Top + Aside);
        // Two controls of a sheet cannot have one name: a copy has got its own.
        var wanted = drawing.Kind == DrawingKind.ActiveX ? made.Name : automatic ? ShapeNames.Made(made) ?? made.Name : name;
        if (made.Name != wanted)
            made.Name = wanted;
        return made;
    }
}

/// <summary>ShapeRange: some shapes of a sheet or in a chart, to be changed together.</summary>
sealed class ShapeRangeObject(Worksheet sheet, IReadOnlyList<SheetDrawing> drawings) : ShapeSet(sheet)
{
    public static readonly VbaType Described = VbaType.Of<ShapeRangeObject>("ShapeRange", t =>
    {
        t.Collection("Shape", o => o.Count, (o, index) => new ShapeObject(o.Find(index)));
        Describe(t);
        t.Method("Duplicate As ShapeRange", o => new ShapeRangeObject(o.Sheet, [.. o.Drawings.Select(ShapeObject.Doubled)]));
        t.Method("Group As Shape", o =>
        {
            if (o.Count < 2)
                throw ExcelErrors.Failed();
            var group = o.Sheet.Group([.. o.Drawings]);
            o.Excel.Forget(o.Sheet);
            return new ShapeObject(group);
        });
        // What was ungrouped is not kept in mind here, as it is not by Excel once the sheet was changed (measured: 1004).
        t.Method("Regroup As Shape", _ => throw ExcelErrors.Failed());
        t.Method("Align(AlignCmd As MsoAlignCmd, RelativeTo As MsoTriState)", (o, a) => o.Align(a[0].ToInt32(), LookPart.Flag(a[1])));
        t.Method("Distribute(DistributeCmd As MsoDistributeCmd, RelativeTo As MsoTriState)", (o, a) => o.Distribute(a[0].ToInt32(), LookPart.Flag(a[1])));
        t.Inherits(Shared);
    });

    /// <summary>The sheet, also for shapes in a chart (measured).</summary>
    public override VbaObject? Parent => Excel.ObjectOf(Sheet.Ground);

    int Count => drawings.Count;

    public override IReadOnlyList<SheetDrawing> Drawings
    {
        get
        {
            foreach (var drawing in drawings)
                Living(drawing);
            return drawings;
        }
    }

    public override VbaType Type => Described;

    SheetDrawing Find(VbaValue index)
    {
        if (index.AsObject is { } holder)
            index = holder.GetDefault();
        var place = index.IsText ? ShapeNames.Find(drawings, index.ToText(), d => ShapeObject.IsGiven(Excel, d)) : index.ToInt32() - 1;
        return (uint)place < (uint)drawings.Count ? Living(drawings[place]) : throw (index.IsText ? DrawingErrors.Bad() : new VbaException(-2147352565, "Invalid index."));
    }

    /// <summary>Lines the shapes up by their sides or middles: with the outermost of them, or with the sheet, which Excel refuses (measured).</summary>
    void Align(int command, bool sheet)
    {
        if (sheet || command is < 0 or > 5)
            throw DrawingErrors.Bad();
        var all = Drawings;
        if (all.Count < 2)
            return;
        var (left, right) = (all.Min(d => d.Left), all.Max(d => d.Left + d.Width));
        var (top, bottom) = (all.Min(d => d.Top), all.Max(d => d.Top + d.Height));
        foreach (var d in all)
        {
            d.Place(command switch { 0 => left, 1 => (left + right - d.Width) / 2, 2 => right - d.Width, _ => d.Left },
                command switch { 3 => top, 4 => (top + bottom - d.Height) / 2, 5 => bottom - d.Height, _ => d.Top }, d.Width, d.Height);
        }
    }

    /// <summary>Leaves the same room between the shapes that lie between the outermost two (measured).</summary>
    void Distribute(int command, bool sheet)
    {
        if (sheet || command is not (0 or 1))
            throw DrawingErrors.Bad();
        var all = (command == 0 ? Drawings.OrderBy(d => d.Left) : Drawings.OrderBy(d => d.Top)).ToList();
        if (all.Count < 3)
            return;
        double Start(SheetDrawing d) => command == 0 ? d.Left : d.Top;
        double Size(SheetDrawing d) => command == 0 ? d.Width : d.Height;
        var room = (Start(all[^1]) + Size(all[^1]) - Start(all[0]) - all.Sum(Size)) / (all.Count - 1);
        var at = Start(all[0]) + Size(all[0]) + room;
        foreach (var d in all.Skip(1).SkipLast(1))
        {
            d.Place(command == 0 ? at : d.Left, command == 0 ? d.Top : at, d.Width, d.Height);
            at += Size(d) + room;
        }
    }
}

/// <summary>GroupShapes: the members of a group.</summary>
sealed class GroupShapesObject(SheetDrawing group) : SheetPart(group.Home)
{
    public static readonly VbaType Described = VbaType.Of<GroupShapesObject>("GroupShapes", t =>
    {
        t.Collection("Shape", o => o.Members.Count, (o, index) => new ShapeObject(o.Find(index)));
        t.Get("Range(Index) As ShapeRange", (o, a) => new ShapeRangeObject(o.Sheet, ShapesObject.Several(a[0], o.Find)));
        t.Inherits(Shared);
    });

    IReadOnlyList<SheetDrawing> Members
    {
        get
        {
            try
            {
                return [.. group.AllMembers];
            }
            catch (InvalidOperationException)
            {
                throw ExcelErrors.Deleted();
            }
        }
    }

    SheetDrawing Find(VbaValue index) => ShapesObject.Find(Excel, Members, index);

    public override VbaType Type => Described;

    public override VbaObject? Parent => new ShapeObject(group);
}
