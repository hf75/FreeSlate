using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Odf;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.IO;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx.Ods;

// The shapes, lines, texts and groups on the sheets: what reads those of presentations reads them.
sealed partial class OdsReader
{
    static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", P = Ns.P;

    /// <summary>The part the shapes are made for before a sheet's drawing takes them.</summary>
    const string Drawn = "/xl/drawings/made.xml";

    /// <summary>The declarations and automatic styles of the content, and the root of the common ones.</summary>
    readonly List<XElement> looks = [];
    XElement? commonLooks;

    OdfPresentation? shapes;

    /// <summary>The styles it knows.</summary>
    OdfStyles? shapeStyles;
    readonly OfficeParts made = new("/xl");

    /// <summary>The workbook's parts that hold what the made ones do, by their names.</summary>
    readonly Dictionary<string, string> taken = new(StringComparer.Ordinal);

    /// <summary>The numbers the shapes have on their sheets, by those they were made with: lines name the shapes they hold on to.</summary>
    readonly Dictionary<string, string> numbers = new(StringComparer.Ordinal);

    /// <summary>What reads the shapes, once there are some.</summary>
    OdfPresentation Shapes(Workbook book)
    {
        if (shapes != null)
            return shapes;
        var all = sheets.SelectMany(s => s.Rows.SelectMany(r => r.Cells).SelectMany(c => c.Shapes ?? []).Concat(s.Shapes?.Elements() ?? []));
        var document = OdfDocument.Around(package, looks, commonLooks, package.Beside("meta.xml"), all.Concat(forms));
        if (!document.ByOffice && !document.Ours)
            document.Styles.Presume("graphic", OdfPresentation.Unsaid());
        shapeStyles = document.Styles;
        return shapes = OdfPresentation.Beside(document, made, "/xl", place => OdsReferences.ToExcel(Uri.UnescapeDataString(place.TrimStart('#')), renamed) is { } to ? "#" + to : null, marks != null, new ChartSheets(book, renamed));
    }

    /// <summary>Takes in what of the file the drawings are made of, where that is asked for.</summary>
    OdsMarks? marks;

    /// <summary>The place of the table that is being completed among all of the file.</summary>
    int table;

    /// <summary>An element with what is drawn, each shape with its place among all elements of the file where these are asked for.</summary>
    XElement Numbered(System.Xml.XmlReader reader)
    {
        var place = marks != null && reader is BoundedXml bounded ? bounded.Elements : 0;
        var element = (XElement)XNode.ReadFrom(reader);
        if (place > 0)
            OdsMarks.Number(element, place);
        return element;
    }

    /// <summary>Notes which shape of the file a drawing was made of.</summary>
    void Made(SheetDrawing drawing, XElement shape)
    {
        if ((string?)shape.Attribute(OdfMarks.Number) is { } number)
            marks?.Made(table, drawing.ShapeId, number);
    }

    /// <summary>What numbers the shapes of a sheet, as long as nothing else is put on it that has numbers of its own.</summary>
    (Worksheet Sheet, Func<int> Next)? numbering;

    Func<int> Numbers(Worksheet sheet)
    {
        if (numbering is not { } known || !ReferenceEquals(known.Sheet, sheet))
            numbering = (sheet, sheet.Numbering(sheet.Workbook.Parts.Read(sheet.MadeDrawing()).Root!));
        return numbering.Value.Next;
    }

    /// <summary>Puts on the sheet what an element of its drawing layer draws.</summary>
    void Shaped(Worksheet sheet, XElement element, double left, double top, bool fastened)
    {
        // A link stands round what it leads away from.
        var stands = element.Name == OdsNs.XDraw + "a" && element.Elements().FirstOrDefault() is { } linked ? linked : element;
        foreach (var (shape, _) in Shapes(sheet.Workbook).Loose(Drawn, [element]))
        {
            if (Embedded(sheet, shape, left, top) is { } embedded)
            {
                numbering = null;
                Made(embedded, stands);
                embedded.Placement = Placement(stands, fastened);
                continue;
            }
            if (Kept(shape) is not { } keeps)
                continue;
            var object_ = keeps.Name.LocalName == "AlternateContent" ? keeps.Elements().First().Elements().First() : keeps;
            var (frame, transform) = (ObjectFrame.Of(object_), ObjectFrame.Transform(object_));
            if (transform == null)
                continue;
            // Its box is anchored before it is turned.
            transform.SetAttributeValue("rot", null);
            var (x, y) = (left + frame.X / OdfUnits.EmuPerPoint, top + frame.Y / OdfUnits.EmuPerPoint);
            var (width, height) = (frame.Width / OdfUnits.EmuPerPoint, frame.Height / OdfUnits.EmuPerPoint);
            var placed = Placement(stands, fastened);
            var sized = placed == DrawingPlacement.MoveAndSize && frame.Turn == 0 && !ByExcel;
            if (sized && !Boxed(stands))
            {
                var (wide, high) = InHidden(sheet, x, y, width, height);
                (width, height) = (width - wide, height - high);
            }
            var put = sheet.AddMade(object_.Name.LocalName switch { "grpSp" => "Group", "cxnSp" => "Line", "pic" => "Picture", "graphicFrame" => ObjectNames.Chart(sheet.Workbook.Culture), _ => "Shape" }, Math.Max(0, x), Math.Max(0, y),
                width, height, (part, id, name) => Settled(sheet, keeps, (string?)stands.Attribute(OdsNs.XDraw + "name"), part, id, name), Numbers(sheet));
            put.Turn(x, y, frame.Turn);
            put.Placement = placed;
            if (sized && Boxed(stands))
                End(put, stands);
        }
    }

    /// <summary>Whether LibreOffice makes an object as large as its cells are; lines, outlines and groups keep the size they have (measured with 26.8).</summary>
    internal static bool Boxed(XElement element) => element.Name.LocalName is "rect" or "ellipse" or "circle" or "custom-shape" or "frame" or "caption" or "control";

    /// <summary>How much of an object that begins at a place on the sheet lies in hidden columns and rows, and is not shown.</summary>
    static (double Wide, double High) InHidden(Worksheet sheet, double x, double y, double width, double height)
    {
        var (column, across, row, down) = DrawingEdits.Geometry.Of(sheet).Marker((long)Math.Max(0, x * OdfUnits.EmuPerPoint), (long)Math.Max(0, y * OdfUnits.EmuPerPoint));
        static double Within(int at, int most, double size, Func<int, (double Size, bool Hidden)> of)
        {
            var hidden = 0.0;
            for (var rest = size - of(at).Size; rest > 0 && ++at < most;)
            {
                var (next, unseen) = of(at);
                hidden += unseen ? Math.Min(rest, next) : 0;
                rest -= next;
            }
            return hidden;
        }
        return (Within(column, Grid.Columns, width + across / OdfUnits.EmuPerPoint, c => (sheet.OwnPixels(c) * 0.75, sheet.IsColumnHidden(c))),
            Within(row, Grid.Rows, height + down / OdfUnits.EmuPerPoint, r => (OwnHeight(sheet, r), sheet.IsRowHidden(r))));
    }

    /// <summary>The height of a row in points, of a hidden one that it has when it is shown.</summary>
    internal static double OwnHeight(Worksheet sheet, int row) => sheet.Cells.Row(row) is { } line && !double.IsNaN(line.Height) ? line.Height : sheet.StandardHeight;

    /// <summary>
    /// An object that goes with its cells ends where the file says its last cell to be: over hidden rows and columns it is smaller
    /// than its size says, as LibreOffice shows it (measured with 26.8; Excel takes the size).
    /// </summary>
    void End(SheetDrawing put, XElement element)
    {
        if (EndOf(element) is { } end)
            put.EndAt(end);
    }

    /// <summary>The place in its last cell; null where the file says none, or none that counts.</summary>
    (int Column, long ColumnOffset, int Row, long RowOffset)? EndOf(XElement element) =>
        !ByExcel && !Ours && element.Attribute(OdsNs.XDraw + "transform") == null && Addresses((string?)element.Attribute(OdsNs.XTable + "end-cell-address")) is [var (_, last)]
            && OdsUnits.Points((string?)element.Attribute(OdsNs.XTable + "end-x")) is { } x && OdsUnits.Points((string?)element.Attribute(OdsNs.XTable + "end-y")) is { } y
            ? (last.Column, (long)Math.Round(Math.Max(0, x) * OdfUnits.EmuPerPoint), last.Row, (long)Math.Round(Math.Max(0, y) * OdfUnits.EmuPerPoint)) : null;

    /// <summary>A file of another program that lies in the workbook, with the picture that shows it; null for any other shape, and where it cannot be kept so.</summary>
    SheetDrawing? Embedded(Worksheet sheet, XElement shape, double left, double top)
    {
        if (shape.Name != P + "graphicFrame" || shape.Descendants(P + "oleObj").FirstOrDefault() is not { } entry || shape.Element(P + "xfrm") is not { } transform || (string?)transform.Attribute("rot") is not (null or "0")
            || sheet.Kind != SheetKind.Worksheet || Part(entry.Attribute(Ns.R + "id")) is not var (part, held) || Part(entry.Descendants(Ns.A + "blip").FirstOrDefault()?.Attribute(Ns.R + "embed")) is not var (_, picture))
            return null;
        var frame = ObjectFrame.Of(shape);
        var whole = part.EndsWith(".bin", StringComparison.OrdinalIgnoreCase);
        SheetDrawing? put = null;
        Try(() =>
        {
            Worksheet.PictureSize(picture);
            var (x, y) = ((long)Math.Max(0, left * OdfUnits.EmuPerPoint + frame.X), (long)Math.Max(0, top * OdfUnits.EmuPerPoint + frame.Y));
            put = EmbeddedMarkup.Add(sheet, held, Path.GetFileName(part), picture, false, (x, y, (long)frame.Width, (long)frame.Height), whole ? (string?)entry.Attribute("progId") ?? "Package" : null);
            var said = shape.Descendants(P + "cNvPr").First();
            if ((string?)said.Attribute("name") is { Length: > 0 } name && !name.StartsWith("Object ", StringComparison.Ordinal))
                put.Name = name;
            if ((string?)said.Attribute("descr") is { Length: > 0 } words)
                put.Description = words;
        });
        return put;
    }

    /// <summary>A part that was made for the shapes, by the id they name it with.</summary>
    (string Name, byte[] Bytes)? Part(XAttribute? id) =>
        id != null && made.Related(Drawn).FirstOrDefault(r => r.Id == id.Value) is { Id: not null, External: false } related ? (related.Target, made.Part(related.Target).Bytes) : null;

    /// <summary>What of a slide's shape a sheet can keep: of an object of another program its picture, nothing of a table.</summary>
    static XElement? Kept(XElement shape)
    {
        foreach (var frame in shape.DescendantsAndSelf(P + "graphicFrame").ToList())
        {
            if (frame.Descendants().Any(e => e.Name.LocalName is "chart" or "model3d"))
                continue;
            var picture = frame.Descendants(P + "pic").FirstOrDefault();
            if (picture != null && frame.Element(P + "xfrm") is { } place && picture.Element(P + "spPr") is { } look)
            {
                picture.Remove();
                look.Element(Ns.A + "xfrm")?.Remove();
                look.AddFirst(new XElement(Ns.A + "xfrm", place.Attributes(), place.Elements()));
            }
            if (frame == shape)
                return picture;
            if (picture != null)
                frame.ReplaceWith(picture);
            else
                frame.Remove();
        }
        return shape;
    }

    /// <summary>A slide's shape as one of a sheet's drawing: named and numbered as its own, the parts it names among the workbook's.</summary>
    XElement Settled(Worksheet sheet, XElement shape, string? called, string drawing, int id, string name)
    {
        var package = sheet.Workbook.Package;
        foreach (var element in shape.DescendantsAndSelf().Where(e => e.Name.Namespace == P).ToList())
            element.Name = Xdr + element.Name.LocalName;
        var first = true;
        foreach (var properties in shape.Descendants(Xdr + "cNvPr"))
        {
            var number = (first ? id : Numbers(sheet)()).ToString(CultureInfo.InvariantCulture);
            if ((string?)properties.Parent?.Parent?.Attribute(OdfMarks.Number) is { } of)
                marks?.Made(table, number, of);
            if ((string?)properties.Attribute("id") is { } old)
                numbers[old] = number;
            properties.SetAttributeValue("id", number);
            if (first && string.IsNullOrEmpty(called))
                properties.SetAttributeValue("name", name);
            // A step of a show leads nowhere from a sheet.
            properties.Elements(Ns.A + "hlinkClick").Where(l => l.Attribute("action") != null).Remove();
            first = false;
        }
        shape.Descendants(Xdr + "nvPr").Remove();
        // What this engine alone knows of a shape is not for the files of others, but for what there is a place for.
        Drawing.FillReader.Extend(shape);
        shape.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == Docx.Wml.Own).Remove();
        foreach (var element in shape.DescendantsAndSelf().Where(e => e.Name.Namespace == Xdr && e.Name.LocalName is "sp" or "cxnSp" or "graphicFrame"))
        {
            element.SetAttributeValue("macro", "");
            if (element.Name.LocalName == "sp")
                element.SetAttributeValue("textlink", "");
        }
        foreach (var named in shape.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == Ns.R).ToList())
        {
            var (at, type, target, external) = made.Related(Drawn).FirstOrDefault(r => r.Id == named.Value);
            if (at == null)
                continue;
            named.Value = external || type.EndsWith("/hyperlink", StringComparison.Ordinal) ? RangeEditor.AddRelationship(package, drawing, type, target, external) : SheetParts.Relate(package, drawing, Taken(package, target), type);
        }
        return shape;
    }

    /// <summary>The workbook's part for one that was made, with those it names in turn.</summary>
    string Taken(OpcPackage package, string part)
    {
        if (taken.TryGetValue(part, out var known))
            return known;
        var (type, bytes) = made.Part(part);
        var ending = Path.GetExtension(part);
        var name = taken[part] = SheetParts.Free(package, part[..^ending.Length].TrimEnd('0', '1', '2', '3', '4', '5', '6', '7', '8', '9'), ending);
        package.Replace(name, bytes);
        SheetParts.SetType(package, name, type);
        if (made.Related(part) is { Count: > 0 } related)
        {
            XNamespace space = "http://schemas.openxmlformats.org/package/2006/relationships";
            package.Replace(OpcPackage.RelationshipsPart(name), PackageParts.Bytes(new XDocument(new XElement(space + "Relationships", related.Select(r => new XElement(space + "Relationship",
                new XAttribute("Id", r.Id), new XAttribute("Type", r.Type), new XAttribute("Target", r.External ? r.Target : SheetParts.Relative(name, Taken(package, r.Target))),
                r.External ? new XAttribute("TargetMode", "External") : null))))));
        }
        return name;
    }

    /// <summary>Has the lines of a sheet hold on to the shapes by the numbers they have now.</summary>
    void Fasten(Worksheet sheet)
    {
        foreach (var drawing in sheet.Drawings)
        {
            if (drawing.Kind is not (DrawingKind.Connector or DrawingKind.Group))
                continue;
            drawing.Edit(shape =>
            {
                foreach (var end in shape.Descendants().Where(e => e.Name == Ns.A + "stCxn" || e.Name == Ns.A + "endCxn").ToList())
                {
                    if ((string?)end.Attribute("id") is { } id && numbers.TryGetValue(id, out var number))
                        end.SetAttributeValue("id", number);
                    else
                        end.Remove();
                }
            });
        }
    }
}
