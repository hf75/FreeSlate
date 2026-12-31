using System.Buffers.Binary;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.IO;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    const string OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const double EmuPerPoint = 12700;

    /// <summary>The part of the sheet's drawing, its objects where their cells have them now; null for a sheet without one.</summary>
    internal string? DrawingPart
    {
        get
        {
            if (Canvas is { } canvas)
                return canvas.Part;
            Settle();
            return Part != null && Workbook.Package.FirstRelationship(Part, "drawing") is { External: false } relationship && Workbook.Package.Exists(relationship.Target) ? relationship.Target : null;
        }
    }

    /// <summary>The objects on the sheet, in the order they lie: the later over the earlier.</summary>
    public IReadOnlyList<SheetDrawing> Drawings
    {
        get
        {
            var all = new List<SheetDrawing>();
            // A drawing that is no XML shows nothing, and is kept.
            if (DrawingPart is { } part && Workbook.Parts.Find(part)?.Root is { } root)
            {
                var seen = new Dictionary<string, int>(StringComparer.Ordinal);
                foreach (var anchor in DrawingAnchors.Of(root))
                {
                    var id = SheetDrawing.Id(anchor);
                    var nth = seen.GetValueOrDefault(id);
                    seen[id] = nth + 1;
                    all.Add(new SheetDrawing(this, part, anchor, nth));
                }
            }
            if (Canvas == null)
                all.AddRange(Objects.Undrawn.Select(k => new SheetDrawing(this, k)));
            return all;
        }
    }

    /// <summary>The charts on the sheet, those in groups among them (measured: Excel's ChartObjects count them).</summary>
    public IEnumerable<Chart> Charts => Drawings.SelectMany(d => d.Kind == DrawingKind.Group ? d.AllMembers : [d]).Select(d => d.Chart).OfType<Chart>();

    /// <summary>Reads the sheet for a change to its objects, which dialog sheets have too.</summary>
    internal void Reached()
    {
        if (Kind == SheetKind.Dialog)
            Load();
        else
            RangeEditor.Ready(this);
    }

    /// <summary>Refuses a change to an object where the sheet and its objects are protected.</summary>
    internal void Drawable()
    {
        Workbook.Host?.Check();
        if (Canvas is { } canvas)
        {
            canvas.Chart.Sheet.Drawable();
            return;
        }
        // The chart of a sheet of its own can be changed, too.
        if (Kind != SheetKind.Chart)
            Reached();
        Refusals.Unshared(Workbook);
        if (Refusals.Protection(this) is { } protection && SheetSections.Flag(protection, "objects", false))
            throw new InvalidOperationException(Refusals.Protected);
    }

    /// <summary>Where the sheet's rows and columns lie, while many objects are put on it; null at any other time.</summary>
    internal DrawingEdits.Geometry? Measured { get; set; }

    /// <summary>Where cells lie, from the corner of the first to that of the last, in EMU.</summary>
    internal (long X, long Y, long Width, long Height) Area(RangeRef range, DrawingEdits.Geometry geometry)
    {
        Checked(range);
        var (x, y) = geometry.Place((range.Column, 0, range.Row, 0));
        var (right, bottom) = geometry.Place((range.LastColumn + 1, 0, range.LastRow + 1, 0));
        return (x, y, right - x, bottom - y);
    }

    /// <summary>A box in EMU from one in points; in a chart it stays within the edges of that.</summary>
    (long, long, long, long) Points(double left, double top, double width, double height)
    {
        // Where places in a chart are not counted from its corner, that has numbers below 0.
        var first = -(Canvas?.Inset ?? 0) / EmuPerPoint;
        foreach (var (value, least) in new[] { (left, first), (top, first), (width, 0), (height, 0) })
        {
            if (!(value >= least && value < 1e7))
                throw new ArgumentOutOfRangeException(nameof(value), value, "A place on a sheet and a size are given in points, from 0 on.");
        }
        static long Emu(double value) => (long)Math.Round(value * EmuPerPoint);
        var box = (Emu(left), Emu(top), Emu(width), Emu(height));
        return Canvas is { } canvas ? canvas.Held((box.Item1 + canvas.Inset, box.Item2 + canvas.Inset, box.Item3, box.Item4)) : box;
    }

    /// <summary>Puts a picture on the sheet: the bytes of a PNG, JPEG, GIF, BMP, TIFF, EMF or WMF file, at a place in points.</summary>
    /// <param name="width">The width in points; without it that of the picture, or the one that goes with the height given.</param>
    /// <param name="height">The height in points; without it that of the picture, or the one that goes with the width given.</param>
    public SheetDrawing AddPicture(byte[] picture, double left, double top, double? width = null, double? height = null)
    {
        var (w, h) = PictureSize(picture);
        if (width is { } given && height == null)
            (w, h) = (given, h * given / w);
        else if (height is { } tall && width == null)
            (w, h) = (w * tall / h, tall);
        else if (width is { } wide && height is { } high)
            (w, h) = (wide, high);
        return AddPicture(picture, Points(left, top, w, h));
    }

    /// <summary>Puts a picture on the sheet at a cell in its own size (B2), or over cells as large as they are (B2:D9).</summary>
    public SheetDrawing AddPicture(byte[] picture, string at)
    {
        var (w, h) = PictureSize(picture);
        var range = RangeRef.Parse(at);
        var area = Area(range, DrawingEdits.Geometry.Of(this));
        return AddPicture(picture, range.IsSingleCell ? (area.X, area.Y, (long)Math.Round(w * EmuPerPoint), (long)Math.Round(h * EmuPerPoint)) : area);
    }

    /// <summary>
    /// Puts a 3D model on the sheet, at a place in points: <see cref="SheetDrawing.Model3D"/> tells how it stands, and turns it.
    /// </summary>
    /// <param name="model">A binary glTF 2.0 file (.glb).</param>
    /// <param name="width">The frame's width; without it as Excel makes it, or as goes with the height given.</param>
    /// <param name="pose">How it stands (see <see cref="ModelConverter.Pose"/>); without it seen from the front.</param>
    /// <exception cref="ArgumentException">The bytes are no model file, or have nothing to see.</exception>
    public SheetDrawing AddModel(byte[] model, double left, double top, double? width = null, double? height = null, ModelPose? pose = null)
    {
        // Excel's own size: the room a new model may fill is three inches.
        var stands = Models.StandingModel.New(model, Models.ModelMarkup.ExcelRoom);
        if (pose != null)
            stands.Set(pose);
        if (width != null || height != null)
            stands.Size(width * EmuPerPoint, height * EmuPerPoint);
        return AddModel(model, stands, left, top);
    }

    internal SheetDrawing AddModel(byte[] model, Models.StandingModel stands, double left, double top)
    {
        var (x, y, w, h) = Points(left, top, stands.View.Frame.Width / EmuPerPoint, stands.View.Frame.Height / EmuPerPoint);
        return AddObject((x, y, w, h), null, ObjectNames.Model(Workbook.Culture), (part, id, name) =>
        {
            var package = Workbook.Package;
            var link = SheetParts.Add(package, part, SheetParts.Free(package, "/xl/media/model3d", ".glb"), model, Models.ModelMarkup.Relationship, Models.ModelMarkup.ContentType);
            return Models.ModelMarkup.OnSheet(id, name, stands.View, link, DrawingMarkup.AddPicture(package, part, stands.Picture()), stands.Length, x, y);
        });
    }

    /// <summary>A picture's own size in points, at 96 pixels an inch.</summary>
    internal static (double Width, double Height) PictureSize(byte[] picture)
    {
        ArgumentNullException.ThrowIfNull(picture);
        if (DrawingMarkup.PictureType(picture) is not { } type)
            throw new ArgumentException("The bytes are no picture a workbook takes: PNG, JPEG, GIF, BMP, TIFF, EMF or WMF.", nameof(picture));
        // A metafile says how large its frame is: an EMF in hundredths of a millimeter, a WMF in units of which so many are an inch.
        short Short(int at) => BinaryPrimitives.ReadInt16LittleEndian(picture.AsSpan(at));
        int Long(int at) => BinaryPrimitives.ReadInt32LittleEndian(picture.AsSpan(at));
        var (w, h) = type.Extension switch
        {
            ".emf" => ((Long(32) - Long(24)) * 96 / 2540.0, (Long(36) - Long(28)) * 96 / 2540.0),
            ".wmf" when Short(14) > 0 => ((Short(10) - Short(6)) * 96.0 / Short(14), (Short(12) - Short(8)) * 96.0 / Short(14)),
            _ => Html.ImageInfo.Size(picture),
        };
        return w > 0 && h > 0 ? (w * 0.75, h * 0.75) : (72, 72);
    }

    SheetDrawing AddPicture(byte[] picture, (long X, long Y, long Width, long Height) box) =>
        AddObject(box, "oneCell", ObjectNames.Picture(Workbook.Culture), (part, id, name) => DrawingMarkup.Picture(id, name, DrawingMarkup.AddPicture(Workbook.Package, part, picture), box));

    /// <summary>
    /// Puts a picture of cells on the sheet (Paste Special, Linked Picture): it shows what they look like now and whenever,
    /// with the objects over them, as large as they are. The cells are named as in a formula: Data!A1:C5, or a defined name;
    /// which they are is the picture's <see cref="SheetDrawing.Formula"/>.
    /// </summary>
    /// <exception cref="InvalidOperationException">No cells of the workbook, more than a picture shows, or all hidden.</exception>
    public SheetDrawing AddLinkedPicture(string cells, double left, double top)
    {
        ArgumentNullException.ThrowIfNull(cells);
        var reference = cells.Trim().TrimStart('=').Trim();
        SheetDrawing.Refer(this, reference);
        if (ObjectPlaces.Size(this, reference) is not { Width: > 0, Height: > 0 } size || Painting.LivePictures.Image(this, reference) is not { } image)
            throw new InvalidOperationException($"'{reference}' names no cells a picture could show.");
        var (x, y, _, _) = Points(left, top, 0, 0);
        var box = (x, y, size.Width, size.Height);
        var picture = AddObject(box, "oneCell", ObjectNames.Picture(Workbook.Culture), (part, id, name) =>
        {
            var made = DrawingMarkup.Picture(id, name, DrawingMarkup.AddPicture(Workbook.Package, part, image, own: true), box);
            LinkedPictures.Mark(made, reference);
            return made;
        });
        picture.Edit(_ => picture.Newer());
        Hold();
        return picture;
    }

    /// <summary>
    /// Puts handwriting on the sheet at a place in points: strokes of pens and highlighters in InkML, as Windows and other
    /// systems give what was drawn on their screens. It is as large as it was written. Excel's ribbon draws it (Draw); its
    /// interface has no command for it.
    /// </summary>
    /// <exception cref="ArgumentException">The bytes are no ink, or have no stroke.</exception>
    /// <exception cref="InvalidOperationException">A protected sheet.</exception>
    public SheetDrawing AddInk(byte[] ink, double left, double top)
    {
        ArgumentNullException.ThrowIfNull(ink);
        XDocument read;
        try
        {
            using var reader = XmlReader.Create(new MemoryStream(ink), new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore });
            read = XDocument.Load(reader);
        }
        catch (XmlException e)
        {
            throw new ArgumentException("The bytes are no ink.", nameof(ink), e);
        }
        if (!Pptx.Ink.IsInk(read) || Pptx.Ink.Size(read) is not { Width: > 0, Height: > 0 } size)
            throw new ArgumentException("The bytes are no ink, or there is no stroke in them.", nameof(ink));
        var box = Points(left, top, size.Width * 0.75, size.Height * 0.75);
        return AddObject(box, "oneCell", ObjectNames.Ink(Workbook.Culture), (part, id, name) => DrawingInk.Make(Workbook, part, ink, read, size, id, name, box));
    }

    /// <summary>Puts a shape on the sheet, at a place and in a size given in points.</summary>
    /// <param name="preset">The shape by the name files give it (ECMA-376 Part 1, 20.1.10.56): rect, roundRect, ellipse, rightArrow, star5 and so on.</param>
    public SheetDrawing AddShape(string preset, double left, double top, double width, double height, string? text = null)
    {
        if (PresetGeometries.Get(preset) == null)
            throw new ArgumentException($"There is no shape '{preset}'.", nameof(preset));
        var box = Points(left, top, width, height);
        return AddObject(box, null, ObjectNames.Shape(Workbook.Culture, preset), (_, id, name) => Worded(SheetDrawing.Dressed(DrawingMarkup.Shape(id, name, preset, box, false), Workbook, DrawingMarkup.IsLine(preset)), text));
    }

    /// <summary>Puts a text box on the sheet, at a place and in a size given in points.</summary>
    public SheetDrawing AddTextBox(string text, double left, double top, double width, double height)
    {
        ArgumentNullException.ThrowIfNull(text);
        var box = Points(left, top, width, height);
        return AddObject(box, null, ObjectNames.TextBox(Workbook.Culture), (_, id, name) => Worded(SheetDrawing.Dressed(DrawingMarkup.Shape(id, name, "rect", box, true), Workbook), text));
    }

    static XElement Worded(XElement shape, string? text)
    {
        if (!string.IsNullOrEmpty(text))
            DrawingMarkup.Write(shape, text);
        return shape;
    }

    /// <summary>Draws a straight line from one place to another, in points.</summary>
    public SheetDrawing AddLine(double fromLeft, double fromTop, double toLeft, double toTop)
    {
        var box = Points(Math.Min(fromLeft, toLeft), Math.Min(fromTop, toTop), Math.Abs(toLeft - fromLeft), Math.Abs(toTop - fromTop));
        return AddObject(box, null, ObjectNames.Connector(Workbook.Culture), (_, id, name) => SheetDrawing.Dressed(DrawingMarkup.Line(id, name, box, toLeft < fromLeft, toTop < fromTop), Workbook));
    }

    /// <summary>Puts a chart of cells on the sheet over cells: sheet.AddChart(ChartKind.Column, "A1:C5", "E2:L17").</summary>
    /// <param name="data">
    /// The cells of the data with the names of its rows and columns, as Excel reads them: A1:C5, areas beside one another
    /// (A1:A5,C1:C5), those of another sheet (Data!A1:C5), or a table's name. An empty cell gives a chart without series, to
    /// which <see cref="Chart.AddSeries"/> adds some.
    /// </param>
    /// <param name="seriesInRows">Whether each row is a series, or each column; null for what Excel makes of the range: the longer side has the points.</param>
    public Chart AddChart(ChartKind kind, string data, string at, bool? seriesInRows = null)
    {
        var range = RangeRef.Parse(at);
        var box = Area(range, DrawingEdits.Geometry.Of(this));
        // At a single cell a chart begins in the size Excel gives a new one.
        return AddChart(kind, data, range.IsSingleCell ? (box.X, box.Y, 4572000, 2743200) : box, seriesInRows);
    }

    /// <summary>Puts a chart of cells on the sheet at a place and in a size given in points.</summary>
    public Chart AddChart(ChartKind kind, string data, double left, double top, double width = 360, double height = 216, bool? seriesInRows = null) =>
        AddChart(kind, data, Points(left, top, width, height), seriesInRows);

    Chart AddChart(ChartKind kind, string data, (long, long, long, long) box, bool? seriesInRows)
    {
        if (kind is < ChartKind.Column or >= ChartKind.Other)
            throw new ArgumentOutOfRangeException(nameof(kind), kind, "A new chart is of a kind the list names.");
        if (Pivot.PivotCharts.At(this, data) is { } table)
        {
            Pivot.ModelCharts.Check(kind);
            var chart = AddChart(kind, ChartSource.Of(this, []), box);
            Pivot.PivotCharts.Show(chart, table);
            chart.Legend = LegendPosition.Right;
            return chart;
        }
        return AddChart(kind, ChartSource.Read(this, data, kind, seriesInRows), box);
    }

    /// <summary>Puts a chart of series known already on the sheet, at a place and in a size in points.</summary>
    internal Chart AddChart(ChartKind kind, ChartSource source, (double Left, double Top, double Width, double Height) box) => AddChart(kind, source, Points(box.Left, box.Top, box.Width, box.Height));

    Chart AddChart(ChartKind kind, ChartSource source, (long X, long Y, long Width, long Height) box)
    {
        Drawable();
        ChartMarkup.Check(kind, source.Series.Count);
        if (ExtendedMarkup.Is(kind))
        {
            var made = ExtendedCharts.Make(this, kind, source);
            return AddObject(box, null, ObjectNames.Chart(Workbook.Culture), (part, id, name) => ExtendedMarkup.Frame(kind, id, name, ExtendedCharts.Add(Workbook, part, kind, made), box, Workbook.Culture)).Chart!;
        }
        var document = ChartMarkup.Chart(kind, source);
        ChartCaches.Renew(document, this);
        var chart = AddObject(box, null, ObjectNames.Chart(Workbook.Culture), (part, id, name) => DrawingMarkup.Chart(id, name, ChartMarkup.Add(Workbook, part, kind, document))).Chart!;
        chart.Remember(kind);
        return chart;
    }

    /// <summary>Puts a shape, a line, a picture or a group on the sheet that was made elsewhere, its box in points; its markup is asked for with the drawing's part, its number and a name.</summary>
    /// <param name="numbers">What gives the numbers of many that are added one after the other; null for one alone.</param>
    internal SheetDrawing AddMade(string kind, double left, double top, double width, double height, Func<string, int, string, XElement> make, Func<int>? numbers = null) =>
        AddObject(Points(left, top, width, height), null, kind, make, numbers);

    /// <summary>Puts an object on the sheet over all others: anchored to the cells it lies over, named by its kind and number.</summary>
    SheetDrawing AddObject((long X, long Y, long Width, long Height) box, string? editAs, string kind, Func<string, int, string, XElement> make, Func<int>? numbers = null)
    {
        Drawable();
        var part = MadeDrawing();
        var document = Workbook.Parts.Read(part);
        var root = document.Root!;
        var id = numbers?.Invoke() ?? NextShape(root);
        var geometry = DrawingEdits.Geometry.Of(this);
        var ns = root.Name.Namespace;
        // Adding a part of its own may give the drawing a relationship, but no other markup.
        var made = make(part, id, $"{kind} {(id - 1).ToString(System.Globalization.CultureInfo.InvariantCulture)}");
        if (Canvas is { } canvas)
        {
            var seat = canvas.Anchor([Shapes.ChartCanvas.Fresh(made)], box, DrawingPlacement.MoveAndSize);
            root.Add(seat);
            Workbook.Parts.Write(part, document);
            return new SheetDrawing(this, part, seat);
        }
        var anchor = new XElement(ns + "twoCellAnchor", editAs != null ? new XAttribute("editAs", editAs) : null, SheetDrawing.Corner("from", geometry.Marker(box.X, box.Y)),
            SheetDrawing.Corner("to", geometry.Marker(box.X + box.Width, box.Y + box.Height)), made, new XElement(ns + "clientData"));
        root.Add(anchor);
        Workbook.Parts.Write(part, document);
        return new SheetDrawing(this, part, anchor);
    }

    /// <summary>
    /// The number the next object gets: the first one from 2 on that none has and that was not given before, also where the object that got it is gone again (measured on sheets and in charts: behind 2 and 4
    /// come 3, 5 and 6). The shapes that stand for controls have numbers of their own (Button 1 has the id 1025, the shape made after it goes on from the shape before).
    /// </summary>
    internal int NextShape(XElement root) => Numbering(root)();

    /// <summary>Gives the numbers of new objects, one after the other.</summary>
    internal Func<int> Numbering(XElement root)
    {
        var taken = root.Descendants().Where(e => e.Name.LocalName == "cNvPr").Select(e => (int)(SheetSections.Number(e, "id") ?? 0)).ToHashSet();
        var place = Canvas is { } canvas ? (canvas.Chart.Sheet, canvas.Chart.Number) : (this, 0);
        return () =>
        {
            var next = Workbook.GivenNumbers.GetValueOrDefault(place, 1) + 1;
            while (taken.Contains(next))
                next++;
            return Workbook.GivenNumbers[place] = next;
        };
    }

    /// <summary>The sheet's drawing part, made where the sheet has none.</summary>
    internal string MadeDrawing()
    {
        if (DrawingPart is { } part)
            return part;
        if (Canvas is { } canvas)
            return canvas.Make();
        part = SheetParts.Free(Workbook.Package, "/xl/drawings/drawing", ".xml");
        var relationship = SheetParts.Add(Workbook.Package, Part!, part, PackageParts.Bytes(DrawingMarkup.Empty()), OfficeRelationships + "/drawing", "application/vnd.openxmlformats-officedocument.drawing+xml");
        SheetSections.Change(this, "drawing", element => element.SetAttributeValue(XName.Get("id", OfficeRelationships), relationship));
        return part;
    }

    /// <summary>Where an object stands among the sheet's (Drawings), by its element or the number of the VML shape it goes with.</summary>
    internal int IndexOf(XElement anchor, int shape)
    {
        var drawn = DrawingPart is { } part && Workbook.Parts.Find(part)?.Root is { } root ? DrawingAnchors.Of(root).ToList() : [];
        var at = drawn.IndexOf(anchor);
        return at >= 0 || Canvas != null ? at : drawn.Count + Objects.Undrawn.Select(k => k.Id).ToList().IndexOf(shape);
    }

    /// <summary>Takes an object off the sheet, with the parts it alone names; the last one takes the drawing with it.</summary>
    internal void RemoveDrawing(string part, XElement anchor) => RemoveMarkup(part, DrawingAnchors.Whole(anchor));

    /// <summary>Takes an element out of a drawing, an object's anchor or a member of a group, with the parts it alone names.</summary>
    internal void RemoveMarkup(string part, XElement anchor)
    {
        RemoveObject(part, anchor);
        // The hidden names by which a chart of a newer kind calls its cells go with it, and the table without a sheet one on the data model shows.
        ExtendedNames.Sweep(Workbook);
        Pivot.SheetlessCharts.Sweep(Workbook);
    }

    void RemoveObject(string part, XElement anchor)
    {
        var package = Workbook.Package;
        var root = anchor.AncestorsAndSelf().Last();
        static IEnumerable<string> Named(IEnumerable<XElement> elements) => elements.SelectMany(e => e.DescendantsAndSelf()).SelectMany(e => e.Attributes()).Where(a => a.Name.NamespaceName == OfficeRelationships).Select(a => a.Value);
        // The shapes of a SmartArt diagram are named by its data, not by its frame.
        var shown = DiagramParts.Drawings(Workbook, part, [anchor]).ToList();
        var own = Named([anchor]).Concat(shown).Distinct().ToList();
        LinkedPictures.RemoveCopies(this, [anchor]);
        anchor.Remove();
        if (!root.HasElements)
            Workbook.Parts.Forget(part);
        if (!root.HasElements && Canvas is { } canvas)
        {
            canvas.Remove();
            return;
        }
        if (!root.HasElements)
        {
            var relationship = package.FirstRelationship(Part!, "drawing")!;
            SheetParts.Remove(package, Part!, relationship);
            foreach (var section in Sections.Where(s => s.Name == "drawing").ToList())
                Sections.Remove(section);
            MarkupChanged();
            Touch();
            return;
        }
        var kept = Named(root.Elements()).Concat(shown.Count > 0 ? DiagramParts.Drawings(Workbook, part, root.Elements()) : []).ToHashSet();
        Workbook.Parts.Write(part, root.Document!);
        foreach (var id in own.Where(i => !kept.Contains(i)))
        {
            if (package.Relationship(part, id) is { } relationship)
            {
                if (relationship.External)
                    RangeEditor.Unrelate(package, part, id);
                else
                    SheetParts.Remove(package, part, relationship);
            }
        }
    }
}
