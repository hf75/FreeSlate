using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.IO;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// Copies of objects, with the cells they lie over or alone (measured with Excel 16). A copy gets the next number of its
/// sheet; a name that is its kind with the number before (Rectangle 1, with the number 2) goes on with the new one, one
/// somebody gave it stays, though two objects have it then. Its links, its macro and the cells it names are those of the
/// object, an unnamed sheet being the copy's own; a chart is copied with it, a picture's file is shared.
/// </summary>
static partial class ObjectCopies
{
    static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /// <summary>An object to copy as it is now: its sheet, its anchor, the part that is in, its copies in other parts where it has some, and where it lies.</summary>
    public sealed record Taken(Worksheet Sheet, XElement Anchor, string Part, KeptObject? Kept, Corner From, Corner To, DrawingPlacement Placement, long Width, long Height)
    {
        /// <summary>Where the object lies in its chart, or is to lie in another; null for one that goes from cells to cells.</summary>
        public (long X, long Y, long Width, long Height)? Charted { get; init; }
    }

    /// <summary>
    /// Whether an object goes along with a block of cells that is copied or moved: it lies in the block, or reaches out of
    /// it by at most a column and a row on each side (measured with 38 shapes: with C3:C12 go one from B into D, one of the
    /// rows 2 to 13, not one from C into E, one from A into C, one in B alone). One that keeps its place on the sheet never
    /// does.
    /// </summary>
    public static bool Along(RangeRef block, DrawingPlacement placement, Corner from, Corner to)
    {
        if (placement == DrawingPlacement.Fixed)
            return false;
        var (row, column) = (Math.Max(from.Row, to.RowOffset == 0 ? to.Row - 1 : to.Row), Math.Max(from.Column, to.ColumnOffset == 0 ? to.Column - 1 : to.Column));
        return from.Row >= block.Row - 1 && row <= block.LastRow + 1 && from.Column >= block.Column - 1 && column <= block.LastColumn + 1
            && from.Row <= block.LastRow && row >= block.Row && from.Column <= block.LastColumn && column >= block.Column;
    }

    /// <summary>The objects that go along with a block of cells, in the order they lie.</summary>
    public static List<Taken> Of(Worksheet sheet, RangeRef block) => Of(sheet, (placement, from, to) => Along(block, placement, from, to));

    static List<Taken> Of(Worksheet sheet, Func<DrawingPlacement, Corner, Corner, bool> wanted)
    {
        var list = new List<Taken>();
        if (sheet.Part == null || sheet.DrawingPart == null && LegacyDrawing.PartOf(sheet) == null)
            return list;
        DrawingEdits.Geometry? geometry = null;
        void Take(XElement anchor, string part, KeptObject? kept, Corner from, Corner to, DrawingPlacement placement)
        {
            geometry ??= new DrawingEdits.Geometry(sheet);
            var ((x1, y1), (x2, y2)) = (geometry.Place(from.Marker), geometry.Place(to.Marker));
            list.Add(new Taken(sheet, anchor, part, kept, from, to, placement, x2 - x1, y2 - y1));
        }
        if (sheet.DrawingPart is { } part && sheet.Workbook.Parts.Find(part)?.Root is { } root)
        {
            foreach (var anchor in DrawingAnchors.Of(root))
            {
                if (SheetObjects.Stands(anchor) is > 0 and var id && sheet.Objects.Find(id) is { } kept)
                {
                    if (kept.Corners() is var (first, last, how) && wanted(how, first, last))
                        Take(anchor, part, kept, first, last, how);
                    continue;
                }
                if (Corners(anchor, () => geometry ??= new DrawingEdits.Geometry(sheet)) is var (from, to, placement) && wanted(placement, from, to))
                    Take(anchor, part, null, from, to, placement);
            }
        }
        foreach (var kept in sheet.Objects.Undrawn)
        {
            if (kept.Corners() is var (from, to, placement) && wanted(placement, from, to))
                Take(kept.Anchor, "", kept, from, to, placement);
        }
        return list;
    }

    /// <summary>The corners of an object of the drawing alone; one anchored by one cell ends where its size does. Null for one no cells hold.</summary>
    static (Corner From, Corner To, DrawingPlacement Placement)? Corners(XElement anchor, Func<DrawingEdits.Geometry> geometry)
    {
        if (anchor.Name.LocalName is not ("twoCellAnchor" or "oneCellAnchor") || DrawingEdits.Marker(anchor, "from") is not { } from)
            return null;
        if (anchor.Name.LocalName == "twoCellAnchor")
        {
            return DrawingEdits.Marker(anchor, "to") is { } to
                ? (new Corner(from), new Corner(to), (string?)anchor.Attribute("editAs") switch { "oneCell" => DrawingPlacement.Move, "absolute" => DrawingPlacement.Fixed, _ => DrawingPlacement.MoveAndSize }) : null;
        }
        var ext = anchor.Elements().FirstOrDefault(e => e.Name.LocalName == "ext");
        var (x, y) = geometry().Place(from);
        return (new Corner(from), new Corner(geometry().Marker(x + (long)(SheetSections.Number(ext, "cx") ?? 0), y + (long)(SheetSections.Number(ext, "cy") ?? 0))), DrawingPlacement.Move);
    }

    /// <summary>
    /// Moves the objects that lie in a block of cells with it to another place on its sheet: one that takes its size from
    /// its cells takes that of the cells it comes to lie over, another keeps its own.
    /// </summary>
    public static void Move(Worksheet sheet, RangeRef block, int down, int right)
    {
        var objects = Of(sheet, block);
        if (objects.Count == 0)
            return;
        var geometry = new DrawingEdits.Geometry(sheet);
        var (kept, plain) = (new List<KeptObject>(), false);
        foreach (var one in objects)
        {
            var (from, to) = Shifted(one, geometry, down, right);
            if (one.Kept is { } control)
            {
                control.Seat(from, to, one.Placement, geometry);
                kept.Add(control);
                continue;
            }
            foreach (var anchor in DrawingAnchors.Others(one.Anchor).Prepend(one.Anchor))
                Seat(anchor, from, to);
            plain = true;
        }
        if (plain && sheet.DrawingPart is { } part)
            sheet.Workbook.Parts.Write(part, sheet.Workbook.Parts.Read(part));
        SheetObjects.Save(sheet, kept);
    }

    /// <summary>Moves the objects that lie in a block of cells to another sheet with it: they are copied there and taken off theirs.</summary>
    public static void Move(Worksheet sheet, RangeRef block, Worksheet target, int down, int right)
    {
        var objects = Of(sheet, block);
        if (objects.Count == 0)
            return;
        Put(target, objects, down, right, moved: true);
        foreach (var one in objects)
        {
            if (one.Kept is { } kept)
            {
                sheet.RemoveKept(kept);
                continue;
            }
            var (held, filters) = (Held(sheet, one.Anchor).Select(h => h.Kept).ToList(), Filters(one.Anchor).ToList());
            sheet.RemoveDrawing(one.Part, one.Anchor);
            held.ForEach(sheet.RemoveKept);
            // Another sheet has the slicer now: its filter stays.
            foreach (var (_, name, timeline) in filters)
            {
                if (timeline)
                    sheet.Timeline(name)?.Take();
                else
                    sheet.Slicer(name)?.Take();
            }
        }
    }

    /// <summary>The controls and embedded objects in the groups of some markup, which stand in other parts of their sheet too: the shape that stands for each, and what is kept of it.</summary>
    internal static IEnumerable<(XElement Shape, KeptObject Kept)> Held(Worksheet sheet, XElement markup)
    {
        foreach (var shape in markup.Descendants().Where(e => e.Name.LocalName is "sp" or "pic"))
        {
            if (SheetObjects.StandsFor(shape) is > 0 and var id && sheet.Objects.Find(id) is { } kept)
                yield return (shape, kept);
        }
    }

    /// <summary>The slicers and timelines among the objects of some markup: the element that names each, and its name.</summary>
    internal static IEnumerable<(XElement Named, string Name, bool Timeline)> Filters(XElement markup)
    {
        foreach (var data in markup.Descendants(A + "graphicData"))
        {
            var timeline = (string?)data.Attribute("uri") == SlicerMarkup.TimelineFrame;
            if ((timeline || (string?)data.Attribute("uri") == SlicerMarkup.SlicerFrame) && data.Child(timeline ? "timeslicer" : "slicer") is { } named && SlicerMarkup.Text(named, "name") is { } name)
                yield return (named, name, timeline);
        }
    }

    /// <summary>
    /// Enters the slicers and timelines of a copy on the sheet it is put on. A copy shows the same filter under another
    /// name (measured: cells with the slicer Region copied beside it gave Region 1, copied to another sheet Region 2, each
    /// of the one filter), one that is moved with its cells keeps its name.
    /// </summary>
    static void Enter(Worksheet sheet, Worksheet target, XElement copy, bool moved)
    {
        foreach (var (named, name, timeline) in Filters(copy).ToList())
        {
            var slicer = timeline ? null : sheet.Slicer(name);
            var line = timeline ? sheet.Timeline(name) : null;
            if ((slicer?.Element ?? line?.Element) is not { } entry)
                continue;
            var now = moved ? name : SlicerParts.CopyName(target.Workbook, name);
            entry = new XElement(entry);
            SlicerParts.Become(entry, now, slicer?.CacheName ?? line!.CacheName);
            SlicerParts.AddEntry(target, timeline ? FilterKind.Timeline : slicer!.CacheOrNull?.OfTable != false ? FilterKind.TableSlicer : FilterKind.PivotSlicer, entry);
            named.SetAttributeValue("name", PivotMarkup.Encode(now));
            if (named.Ancestors().FirstOrDefault(e => e.Name.LocalName == "graphicFrame")?.Descendants().FirstOrDefault(e => e.Name.LocalName == "cNvPr") is not { } own)
                continue;
            own.SetAttributeValue("name", now);
            if (own.Descendants().FirstOrDefault(e => e.Name.LocalName == "creationId") is { } creation)
                creation.SetAttributeValue("id", SlicerParts.NewUid());
        }
    }

    /// <summary>Where the corners of an object lie that goes along with its cells.</summary>
    static (Corner From, Corner To) Shifted(Taken one, DrawingEdits.Geometry geometry, int down, int right)
    {
        var from = new Corner((one.From.Column + right, one.From.ColumnOffset, one.From.Row + down, one.From.RowOffset));
        if (one.Placement == DrawingPlacement.MoveAndSize)
            return (from, new Corner((one.To.Column + right, one.To.ColumnOffset, one.To.Row + down, one.To.RowOffset)));
        var (x, y) = geometry.Place(from.Marker);
        return (from, new Corner(geometry.Marker(x + one.Width, y + one.Height)));
    }

    /// <summary>
    /// Puts copies of objects on a sheet over all others, as many rows down and columns right of where they are. One that
    /// takes its size from its cells takes that of the cells it comes to lie over, another keeps its own.
    /// </summary>
    public static void Put(Worksheet target, List<Taken> objects, int down, int right, bool moved = false)
    {
        if (objects.Count == 0)
            return;
        var geometry = new DrawingEdits.Geometry(target);
        Put(target, objects, [.. objects.Select(o => Shifted(o, geometry, down, right))], geometry, moved);
    }

    /// <summary>Puts a copy of one object on a sheet or in a chart, as large as it is and as far from the corner.</summary>
    /// <param name="box">Where the object lies now, as the box around it.</param>
    public static void Put(Worksheet target, Worksheet sheet, string part, XElement anchor, KeptObject? kept, (long X, long Y, long Width, long Height) box, DrawingPlacement how)
    {
        if (target.Canvas != null || sheet.Canvas != null)
        {
            var corner = new Corner((0, 0, 0, 0));
            Put(target, [new Taken(sheet, anchor, part, null, corner, corner, how, box.Width, box.Height) { Charted = box }], [(corner, corner)], new DrawingEdits.Geometry(target.Ground));
            return;
        }
        var geometry = new DrawingEdits.Geometry(sheet);
        var (from, to, placement) = (kept != null ? kept.Corners() : Corners(anchor, () => geometry)) ?? (new Corner((0, 0, 0, 0)), new Corner((0, 0, 0, 0)), DrawingPlacement.Fixed);
        var ((x1, y1), (x2, y2)) = (geometry.Place(from.Marker), geometry.Place(to.Marker));
        var over = ReferenceEquals(sheet, target) ? geometry : new DrawingEdits.Geometry(target);
        Put(target, [new Taken(sheet, anchor, part, kept, from, to, placement, x2 - x1, y2 - y1)], [(new Corner(over.Marker(x1, y1)), new Corner(over.Marker(x2, y2)))], over);
    }

    /// <summary>Puts copies of objects at places of their own.</summary>
    static void Put(Worksheet target, List<Taken> objects, List<(Corner From, Corner To)> places, DrawingEdits.Geometry geometry, bool moved = false)
    {
        var book = target.Workbook;
        // The controls of a dialog stand in its VML alone.
        var drawing = objects.TrueForAll(o => o.Kept is { Drawn: null }) ? null : target.MadeDrawing();
        var root = drawing == null ? null : book.Parts.Read(drawing).Root!;
        var (numbers, known, made) = (new Dictionary<string, string>(StringComparer.Ordinal), new Dictionary<string, string?>(StringComparer.Ordinal), new List<XElement>());
        var seats = new List<(int Id, Corner From, Corner To, DrawingPlacement Placement)>();
        var next = root == null ? null : target.Numbering(root);
        for (var i = 0; i < objects.Count; i++)
        {
            var one = objects[i];
            XElement whole;
            if (one.Kept is { } kept)
            {
                var id = Keep(kept, target, out var name);
                seats.Add((id, places[i].From, places[i].To, one.Placement));
                if (kept.Drawn == null || drawing == null)
                    continue;
                whole = new XElement(DrawingAnchors.Whole(one.Anchor));
                Stand(whole, kept, id, name);
            }
            else
            {
                whole = new XElement(DrawingAnchors.Whole(one.Anchor));
                var given = new Dictionary<string, string>(StringComparer.Ordinal);
                var held = Held(one.Sheet, whole).ToList();
                foreach (var (shape, control) in held)
                {
                    var number = Keep(control, target, out var called);
                    Stand(shape, control, number, called);
                }
                foreach (var named in whole.DescendantsAndSelf().Where(e => e.Name.LocalName == "cNvPr" && !held.Exists(h => e.Ancestors().Contains(h.Shape))))
                {
                    var old = (string?)named.Attribute("id") ?? "";
                    if (!given.TryGetValue(old, out var number))
                    {
                        // What stands for the object in older versions of Excel has the number 0 or that of the object.
                        given[old] = number = old == "0" && given.Count > 0 ? old : next!().ToString(CultureInfo.InvariantCulture);
                        numbers.TryAdd(old, number);
                    }
                    named.SetAttributeValue("id", number);
                    if (Automatic((string?)named.Attribute("name"), old) is { } stem)
                        named.SetAttributeValue("name", stem + (int.Parse(number, CultureInfo.InvariantCulture) - 1).ToString(CultureInfo.InvariantCulture));
                }
                Enter(one.Sheet, target, whole, moved);
                if (one.Charted is { } box)
                    whole = Stood(whole, target, box, one.Placement, geometry);
                else
                {
                    foreach (var anchor in Anchors(whole))
                        Seat(anchor, places[i].From, places[i].To);
                }
            }
            Relate(book.Package, one.Part, drawing!, whole, known);
            DiagramParts.Separate(book.Package, one.Part, drawing!, whole);
            // A picture of cells may come to look otherwise than the one it is a copy of. It has no copy in the VML drawing.
            LinkedPictures.Separate(book.Package, drawing!, whole);
            whole.Descendants(Painting.LivePictures.A14 + "cameraTool").Attributes("spid").Remove();
            made.Add(whole);
        }
        // A connector stays connected to what is copied with it.
        foreach (var end in made.SelectMany(m => m.Descendants()).Where(e => e.Name == A + "stCxn" || e.Name == A + "endCxn").ToList())
        {
            if (numbers.TryGetValue((string?)end.Attribute("id") ?? "", out var number))
                end.SetAttributeValue("id", number);
            else
                end.Remove();
        }
        if (drawing != null)
        {
            root = book.Parts.Read(drawing).Root!;
            root.Add(made);
            book.Parts.Write(drawing, root.Document!);
            // The copy of a chart of a newer kind has names of its own for its cells.
            Charts.ExtendedNames.Copy(book, known.Values.OfType<string>().Distinct().Select(id => book.Package.Relationship(drawing, id)).Where(l => l is { External: false }).Select(l => l!.Target).Where(book.Package.Exists), _ => null);
        }
        target.MarkupChanged();
        target.Touch();
        var changed = new List<KeptObject>();
        foreach (var (id, from, to, placement) in seats)
        {
            if (target.Objects.Find(id) is not { } copy)
                continue;
            copy.Seat(from, to, placement, geometry);
            changed.Add(copy);
        }
        SheetObjects.Save(target, changed);
    }

    static IEnumerable<XElement> Anchors(XElement whole) => whole.DescendantsAndSelf().Where(DrawingAnchors.Is);

    /// <summary>A copy that comes from a chart or goes into one, with an anchor as that place has them.</summary>
    static XElement Stood(XElement whole, Worksheet target, (long X, long Y, long Width, long Height) box, DrawingPlacement placement, DrawingEdits.Geometry geometry)
    {
        XElement Made(XElement anchor)
        {
            var held = ChartCanvas.Held(anchor).ToArray();
            return SheetDrawing.Anchored(target, held, target.Canvas?.Held(box) ?? box, geometry, placement);
        }
        if (DrawingAnchors.Is(whole))
            return Made(whole);
        foreach (var anchor in Anchors(whole).ToList())
            anchor.ReplaceWith(Made(anchor));
        return whole;
    }

    static void Seat(XElement anchor, Corner from, Corner to)
    {
        foreach (var (name, corner) in new[] { ("from", from), ("to", to) })
        {
            if (anchor.Elements().FirstOrDefault(e => e.Name.LocalName == name) is { } marker)
                marker.ReplaceNodes(corner.Elements());
        }
    }

    /// <summary>What stands before the number of a name that is an object's kind and number, as Excel names a new one; null for a name somebody gave.</summary>
    static string? Automatic(string? name, string id)
    {
        if (name == null || !int.TryParse(id, NumberStyles.None, CultureInfo.InvariantCulture, out var number))
            return null;
        var ending = " " + (number - 1).ToString(CultureInfo.InvariantCulture);
        return name.Length > ending.Length && name.EndsWith(ending, StringComparison.Ordinal) ? name[..^(ending.Length - 1)] : null;
    }

    /// <summary>
    /// Has a part name what a copied element names by the relationships of the part it comes from: a picture, an embedded
    /// file and what lies outside are shared, a chart and what else is the object's own is copied with all it names.
    /// </summary>
    static void Relate(OpcPackage package, string source, string part, XElement copy, Dictionary<string, string?> known)
    {
        foreach (var attribute in copy.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == R && a.Value.Length > 0).ToList())
        {
            if (!known.TryGetValue(attribute.Value, out var id))
                known[attribute.Value] = id = Related(package, source, part, attribute.Value);
            if (id != null)
                attribute.Value = id;
            else
                attribute.Remove();
        }
    }

    /// <summary>A part's relationship to what another part names by one of its own; null where that names nothing.</summary>
    internal static string? Related(OpcPackage package, string source, string part, string id)
    {
        if (package.Relationship(source, id) is not { } link)
            return null;
        if (string.Equals(source, part, StringComparison.OrdinalIgnoreCase) && (SheetParts.Shared(link) || link.Is("hyperlink")))
            return id;
        if (link.External)
            return RangeEditor.AddRelationship(package, part, link.Type, link.Target, true);
        if (link.Target.IndexOf('#') is >= 0 and var place)
            return RangeEditor.AddRelationship(package, part, link.Type, link.Target[place..], false);
        if (!package.Exists(link.Target))
            return null;
        if (SheetParts.Shared(link))
            return package.Relationships(part).FirstOrDefault(r => r.Type == link.Type && string.Equals(r.Target, link.Target, StringComparison.OrdinalIgnoreCase))?.Id ?? SheetParts.Relate(package, part, link.Target, link.Type);
        return SheetParts.Copy(package, part, link);
    }

    // ---------------------------------------------------------------- controls and embedded objects

    /// <summary>Copies what a sheet keeps of an object beside its drawing; the number of the copy and the name it has.</summary>
    static int Keep(KeptObject kept, Worksheet target, out string name)
    {
        var package = target.Workbook.Package;
        var legacy = LegacyDrawing.Make(target);
        var id = legacy.NextId();
        static string Text(int number) => number.ToString(CultureInfo.InvariantCulture);
        name = (string?)kept.Anchor.Descendants().FirstOrDefault(e => e.Name.LocalName == "cNvPr")?.Attribute("name") ?? "";
        var ending = " " + Text(kept.Id % LegacyDrawing.Block);
        if (name.Length > ending.Length && name.EndsWith(ending, StringComparison.Ordinal))
            name = name[..^(ending.Length - 1)] + Text(id % LegacyDrawing.Block);
        if (kept.Kind == KeptKind.ActiveX)
        {
            var kind = kept.Link is { External: false } link && package.Exists(link.Target) ? ActiveXControl.KindOf(package, link.Target) : VbaControlKind.Other;
            name = ControlNames.OfCopy(target, name, kind);
            ControlNames.Came(target, name, id, kind);
        }
        if (kept.Shape is { } shape)
        {
            var markup = ShapeId().Replace(shape.Markup, m => m.Value[..^m.Groups[1].Length] + Text(id));
            // The type the shape names stands in the drawing it comes from.
            var type = TypeName().Match(markup) is { Success: true } named ? named.Groups[1].Value : ControlMarkup.LegacyType;
            var copy = legacy.Add(markup, type, shape.Drawing.TypeMarkup(type) ?? (type == ControlMarkup.LegacyType ? ControlMarkup.LegacyTypeMarkup : ""));
            if (copy.Element is { } element)
            {
                foreach (var attribute in element.DescendantsAndSelf().Attributes().Where(a => a.Name == LegacyDrawing.O + "relid" || a.Name.Namespace == R).ToList())
                    attribute.Value = Related(package, shape.Drawing.Part, legacy.Part, attribute.Value) ?? "";
                if ((string?)element.Attribute("id") is { } said && !said.StartsWith("_x0000_", StringComparison.Ordinal))
                    copy.Put("id", System.Xml.XmlConvert.EncodeLocalName(name));
                copy.Style("z-index", Text(legacy.Shapes.Count));
                copy.Changed();
            }
            legacy.Write();
        }
        if (kept.Entry is { } entry)
        {
            var whole = entry.Parent is { } branch && branch.Name.LocalName is "Choice" or "Fallback" && branch.Parent is { } alternate && alternate.Parent != null ? alternate : entry;
            var copy = new XElement(whole);
            foreach (var one in copy.DescendantsAndSelf().Where(e => e.Name.LocalName is "control" or "oleObject"))
            {
                one.SetAttributeValue("shapeId", Text(id));
                if (one.Attribute("name") != null)
                    one.SetAttributeValue("name", name);
            }
            Relate(package, kept.Sheet.Part!, target.Part!, copy, new Dictionary<string, string?>(StringComparer.Ordinal));
            ControlMarkup.Enter(target, kept.Kind == KeptKind.Embedded ? "oleObjects" : "controls", copy);
        }
        target.Workbook.Parts.Renewed();
        return id;
    }

    /// <summary>Gives the hidden shape of an object the number and the name of its copy.</summary>
    static void Stand(XElement whole, KeptObject kept, int id, string name)
    {
        var number = id.ToString(CultureInfo.InvariantCulture);
        foreach (var named in whole.DescendantsAndSelf().Where(e => e.Name.LocalName == "cNvPr"))
        {
            if ((string?)named.Attribute("id") != "0")
                named.SetAttributeValue("id", number);
            if (named.Attribute("name") is { Value.Length: > 0 })
                named.SetAttributeValue("name", name);
        }
        foreach (var spid in whole.Descendants().Attributes("spid").ToList())
        {
            if (spid.Value.LastIndexOf('s') is >= 0 and var at && spid.Value[(at + 1)..] == kept.Id.ToString(CultureInfo.InvariantCulture))
                spid.Value = spid.Value[..(at + 1)] + number;
        }
    }

    [GeneratedRegex(@"\b_x0000_[si](\d{1,9})\b")]
    private static partial Regex ShapeId();

    [GeneratedRegex(@"\btype\s*=\s*[""']#([^""']+)[""']")]
    internal static partial Regex TypeName();
}
