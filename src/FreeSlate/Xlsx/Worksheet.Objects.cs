using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.IO;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

// Form controls, and what else a sheet keeps in several places at once: see Objects/SheetObjects.
public sealed partial class Worksheet
{
    SheetObjects? kept;
    ObjectPlaces? places;
    bool placing;

    /// <summary>Whether cells move beneath the objects just now, which go with them by rules of their own (see DrawingEdits).</summary>
    internal bool Moving { get; set; }

    /// <summary>Remembers how large the objects are, before columns and rows change for the first time (see ObjectPlaces).</summary>
    internal void Hold()
    {
        // While many objects are put on the sheet nothing beneath them moves.
        if (places != null && places.Writes == Workbook.Parts.Writes || Moving || Measured != null)
            return;
        var first = places == null;
        Place();
        if (first)
            Workbook.HoldPictures();
    }

    /// <summary>Brings the objects in step with the columns and rows as they are now, before somebody reads them.</summary>
    internal void Settle()
    {
        if (places != null && !Moving && Measured == null && (places.Writes != Workbook.Parts.Writes || places.Revision != Workbook.Revision))
            Place();
    }

    void Place()
    {
        if (placing)
            return;
        placing = true;
        try
        {
            places = ObjectPlaces.InStep(this, places);
        }
        finally
        {
            placing = false;
        }
    }

    /// <summary>The controls and embedded objects of the sheet with their copies in its parts.</summary>
    internal SheetObjects Objects => kept = SheetObjects.Of(this, kept);

    /// <summary>The form controls on the sheet, in the order they were made.</summary>
    public IReadOnlyList<SheetControl> Controls => [.. Objects.All.Where(k => k.Kind == KeptKind.Control && k.ControlKind != null).Select(k => new SheetControl(this, k.Id))];

    /// <summary>
    /// Puts a form control on the sheet over all other objects (Shapes.AddFormControl), at a place and in a size given in
    /// points. Its edges come to lie on whole pixels; a check box, an option button and a group box are at least 31 by 22
    /// pixels, a list box is as high as whole entries are. The control is named by its kind and a number
    /// (Check Box 2), and shows that in the culture's language; what it shows and is linked to is set on it. An edit box
    /// stands on a dialog sheet only.
    /// </summary>
    public SheetControl AddControl(ControlKind kind, double left, double top, double width, double height)
    {
        if (kind is < ControlKind.Button or > ControlKind.EditBox)
            throw new ArgumentOutOfRangeException(nameof(kind));
        if (kind == ControlKind.EditBox && Kind != SheetKind.Dialog)
            throw new InvalidOperationException("An edit box stands on a dialog sheet only.");
        var box = Points(left, top, width, height);
        return new SheetControl(this, AddControl(kind, ControlSizes.Of(kind, box), null));
    }

    /// <summary>
    /// Makes a group of objects of the sheet, controls and embedded files among them (ShapeRange.Group), which moves, grows
    /// and turns as one: in the place of the uppermost of them, moving and growing with its cells. What is in it is changed by its
    /// members (<see cref="SheetDrawing.Members"/>).
    /// </summary>
    /// <exception cref="InvalidOperationException">Fewer than two objects, one of another sheet or of another group, or one that cannot be in a group.</exception>
    public SheetDrawing Group(params SheetDrawing[] objects)
    {
        ArgumentNullException.ThrowIfNull(objects);
        Drawable();
        if (objects.Any(o => o.Parent != null || !ReferenceEquals(o.Home, this)))
            throw new InvalidOperationException(Canvas == null ? "The objects of a group stand on the sheet itself." : "The shapes of a group stand in the chart itself.");
        var held = Drawings.Where(d => objects.Any(o => o.IsSame(d))).ToList();
        if (held.Count < 2)
            throw new InvalidOperationException("A group has at least two objects.");
        // Of a control or an embedded file the oldest files have only the VML: there is no shape to put into the group.
        // Nor can a slicer or a timeline be drawn and worked in one here, as it can in Excel.
        if (held.Exists(d => d.Kept is { } kept ? kept.Kind == KeptKind.Picture || kept.Drawn == null : d.Kind is DrawingKind.Slicer or DrawingKind.Timeline))
            throw new InvalidOperationException("This object cannot be in a group.");
        return SheetDrawing.Join(this, DrawingPart!, held);
    }

    /// <summary>The number of the last of the sheet's controls and of the shapes that count with them (0 without any).</summary>
    int LastOfControls() => Drawings.Where(d => d.Number > LegacyDrawing.Block).Select(d => d.Number % LegacyDrawing.Block).DefaultIfEmpty(0).Max();

    /// <summary>
    /// Counts a new shape with the sheet's controls: Line 1, Line 2 and Button 3 are what commands of macro sheets make one after the other, where shapes made in
    /// another way count on their own (measured). Gives the shape anew.
    /// </summary>
    internal SheetDrawing CountWithControls(SheetDrawing drawing)
    {
        var block = LegacyDrawing.Of(this) is { } legacy ? legacy.NextId() / LegacyDrawing.Block : LegacyDrawing.FreeBlock(Workbook);
        var (number, place) = (block * LegacyDrawing.Block + LastOfControls() + 1, drawing.Index);
        drawing.Edit(shape => shape.Descendants().First(e => e.Name.LocalName == "cNvPr").SetAttributeValue("id", number));
        return Drawings[place];
    }

    /// <summary>Makes a control in a box in EMU; its number.</summary>
    internal int AddControl(ControlKind kind, (long X, long Y, long Width, long Height) box, KeptObject? like)
    {
        Drawable();
        var geometry = DrawingEdits.Geometry.Of(this);
        var (from, to) = (new Corner(geometry.Marker(box.X, box.Y)), new Corner(geometry.Marker(box.X + box.Width, box.Y + box.Height)));
        if (Kind == SheetKind.Dialog)
        {
            var made = DialogMarkup.Add(this, kind, from, to, geometry, kind == ControlKind.ScrollBar && box.Width > box.Height);
            MarkGroups(kind);
            return made;
        }
        var package = Workbook.Package;
        // The parts first: a drawing of its own takes the block of ids the control is numbered in.
        var drawing = MadeDrawing();
        var legacy = LegacyDrawing.Make(this);
        // Its number goes on behind those of shapes too that commands of macro sheets made, but not behind those of others.
        var id = legacy.NextId();
        id = Math.Max(id, id / LegacyDrawing.Block * LegacyDrawing.Block + LastOfControls() + 1);
        var number = id % 1024;
        var draft = new ObjectDraft(id, $"{ObjectNames.Control(kind)} {number.ToString(CultureInfo.InvariantCulture)}", from, to, kind is ControlKind.Button or ControlKind.Spinner or ControlKind.Label ? DrawingPlacement.MoveAndSize : DrawingPlacement.Move)
        {
            Kind = kind,
            Horizontal = kind == ControlKind.ScrollBar && box.Width > box.Height,
            Prints = kind != ControlKind.Button,
        };
        if (ObjectNames.HasText(kind))
            draft = draft with { Text = [new RichTextRun($"{ObjectNames.ControlText(Workbook.Culture, kind)} {number.ToString(CultureInfo.InvariantCulture)}", ControlText.Font(Workbook, kind))] };
        var settings = SheetParts.Add(package, Part!, SheetParts.Free(package, "/xl/ctrlProps/ctrlProp", ".xml"), PackageParts.Bytes(ControlMarkup.Settings(kind, draft.Horizontal)),
            OfficeRelationships + "/ctrlProp", "application/vnd.ms-excel.controlproperties+xml");
        var document = Workbook.Parts.Read(drawing);
        document.Root!.Add(ControlMarkup.Place(draft, Workbook));
        Workbook.Parts.Write(drawing, document);
        legacy.Add(ControlMarkup.Legacy(draft, geometry, legacy.Shapes.Count + 1), ControlMarkup.LegacyType, ControlMarkup.LegacyTypeMarkup);
        legacy.Write();
        ControlMarkup.Enter(this, "controls", ControlMarkup.Entry(draft, settings, MainNamespace));
        Workbook.Parts.Renewed();
        MarkupChanged();
        Touch();
        MarkGroups(kind);
        return id;
    }

    /// <summary>
    /// Has the first option button of each group say that it is the first, and no other (firstButton, x:FirstButton), as
    /// Excel writes it, after an option button or a group box came, went or moved.
    /// </summary>
    internal void MarkGroups(ControlKind? changed)
    {
        if (changed is not (ControlKind.OptionButton or ControlKind.GroupBox))
            return;
        var objects = Objects;
        var marked = new List<KeptObject>();
        foreach (var button in objects.All.Where(k => k.ControlKind == ControlKind.OptionButton))
        {
            var first = objects.Group(button.Id)[0] == button.Id;
            if (ControlProperties.Flag(button, ControlKind.OptionButton, "firstButton") == first)
                continue;
            ControlProperties.Set(button, ControlKind.OptionButton, "firstButton", first ? "1" : null);
            marked.Add(button);
        }
        SheetObjects.Save(this, marked);
    }

    /// <summary>Takes an object off the sheet out of every part that has a copy of it, with the parts it alone has.</summary>
    internal void RemoveKept(KeptObject kept)
    {
        var package = Workbook.Package;
        var kind = kept.ControlKind;
        if (kept.Kind == KeptKind.ActiveX && (string?)kept.Entry?.Attribute("name") is { } called)
            ControlNames.Went(this, called);
        if (kept.Drawn is { } drawn)
            RemoveDrawing(DrawingPart!, drawn);
        if (kept.Entry is { } entry)
        {
            // The picture of an embedded object is named by its entry too.
            var named = entry.DescendantsAndSelf().Attributes().Where(a => a.Name.NamespaceName == OfficeRelationships).Select(a => a.Value).Distinct().ToList();
            var whole = entry.Parent is { } branch && branch.Name.LocalName is "Choice" or "Fallback" && branch.Parent is { } alternate && alternate.Parent != null ? alternate : entry;
            var root = entry.AncestorsAndSelf().Last();
            whole.Remove();
            SheetObjects.Write(this, kept.Kind == KeptKind.Embedded ? "oleObjects" : "controls", root);
            var left = Sections.Where(s => s.Markup != null).Select(s => s.Markup!).ToList();
            foreach (var id in named.Where(i => !left.Exists(m => m.Contains($"\"{i}\"", StringComparison.Ordinal))))
            {
                if (package.Relationship(Part!, id) is not { } relationship)
                    continue;
                if (relationship.External)
                    RangeEditor.Unrelate(package, Part!, id);
                else
                    SheetParts.Remove(package, Part!, relationship);
            }
        }
        if (kept.Shape is { } shape)
            RemoveShape(shape);
        Touch();
        MarkGroups(kind);
    }

    /// <summary>Takes a shape out of the sheet's VML drawing, and with the last one the drawing.</summary>
    internal void RemoveShape(LegacyShape shape)
    {
        var drawing = shape.Drawing;
        drawing.Remove(shape);
        if (drawing.Shapes.Count > 0)
        {
            drawing.Write();
            // Its picture goes with it, unless another shape shows the same one.
            foreach (var picture in Workbook.Package.Relationships(drawing.Part).Where(r => shape.Markup.Contains($"\"{r.Id}\"", StringComparison.Ordinal) && !drawing.Shapes.Any(s => s.Markup.Contains($"\"{r.Id}\"", StringComparison.Ordinal))).ToList())
                SheetParts.Remove(Workbook.Package, drawing.Part, picture);
            return;
        }
        if (LegacyDrawing.Relationship(this) is not { } relationship)
            return;
        SheetParts.Remove(Workbook.Package, Part!, relationship);
        Workbook.Parts.Renewed();
        foreach (var section in Sections.Where(s => s.Name == "legacyDrawing").ToList())
            Sections.Remove(section);
        MarkupChanged();
        Touch();
    }
}
