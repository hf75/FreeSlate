using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The markup of an embedded file in the three places Excel 16 writes it (measured with files it embedded): an entry of the
/// sheet's oleObjects that names the file's part, the picture's and the cells the object lies over, with one for older
/// versions beside it; a picture of the VML drawing with a white ground and a black line; and a hidden shape of the
/// drawing that keeps its place among the other objects.
/// </summary>
static class EmbeddedMarkup
{
    const string Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006", Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static readonly XName Id = XName.Get("id", Relationships);

    public const string LegacyType = "_x0000_t75";

    /// <summary>
    /// The type the shapes of pictures name, whole as Excel writes it, with the frame that grows by the line drawn around
    /// it: of a file with a shorter one under that name Excel counts a shape more than there are (measured; one without the
    /// type is read well).
    /// </summary>
    public static readonly string LegacyTypeMarkup = "<v:shapetype id=\"_x0000_t75\" coordsize=\"21600,21600\" o:spt=\"75\"\r\n  o:preferrelative=\"t\" path=\"m@4@5l@4@11@9@11@9@5xe\" filled=\"f\" stroked=\"f\">\r\n  <v:stroke joinstyle=\"miter\"/>\r\n  <v:formulas>\r\n"
        + string.Concat(new[]
        {
            "if lineDrawn pixelLineWidth 0", "sum @0 1 0", "sum 0 0 @1", "prod @2 1 2", "prod @3 21600 pixelWidth", "prod @3 21600 pixelHeight",
            "sum @0 0 1", "prod @6 1 2", "prod @7 21600 pixelWidth", "sum @8 21600 0", "prod @7 21600 pixelHeight", "sum @10 21600 0",
        }.Select(formula => $"   <v:f eqn=\"{formula}\"/>\r\n"))
        + "  </v:formulas>\r\n  <v:path o:extrusionok=\"f\" gradientshapeok=\"t\" o:connecttype=\"rect\"/>\r\n  <o:lock v:ext=\"edit\" aspectratio=\"t\"/>\r\n </v:shapetype>";

    static string Int(long value) => value.ToString(CultureInfo.InvariantCulture);

    /// <summary>Embeds a file in a sheet, shown by a picture in a box in EMU.</summary>
    /// <param name="program">The program of an object that is kept as it is, for which <paramref name="file"/> is the compound file it lies in.</param>
    public static SheetDrawing Add(Worksheet sheet, byte[] file, string name, byte[] image, bool icon, (long X, long Y, long Width, long Height) box, string? program = null)
    {
        var book = sheet.Workbook;
        var package = book.Package;
        var geometry = DrawingEdits.Geometry.Of(sheet);
        var (from, to) = (new Corner(geometry.Marker(box.X, box.Y)), new Corner(geometry.Marker(box.X + box.Width, box.Y + box.Height)));
        // The parts first: a drawing of its own takes the block of ids the object is numbered in.
        var drawing = sheet.MadeDrawing();
        var legacy = LegacyDrawing.Make(sheet);
        var id = legacy.NextId();
        var draft = new ObjectDraft(id, $"Object {Int(id % LegacyDrawing.Block)}", from, to, DrawingPlacement.Move) { Framed = true };
        // A file of Office 2007 or later is a part itself, any other one stands in the packager's.
        var kind = OleContent.KindOf(file);
        var held = kind != null
            ? SheetParts.Add(package, sheet.Part!, SheetParts.Free(package, "/xl/embeddings/" + kind.Part, kind.Extension), file, Relationships + "/package", kind.ContentType)
            : SheetParts.Add(package, sheet.Part!, SheetParts.Free(package, "/xl/embeddings/oleObject", ".bin"), program != null ? file : OleContent.Pack(name, file), Relationships + "/oleObject", "application/vnd.openxmlformats-officedocument.oleObject");
        var shown = DrawingMarkup.AddPicture(package, sheet.Part!, image);
        var document = book.Parts.Read(drawing);
        document.Root!.Add(ControlMarkup.Place(draft, book));
        book.Parts.Write(drawing, document);
        legacy.Add(Legacy(draft, geometry, DrawingMarkup.AddPicture(package, legacy.Part, image), legacy.Shapes.Count + 1), LegacyType, LegacyTypeMarkup);
        legacy.Write();
        ControlMarkup.Enter(sheet, "oleObjects", Entry(draft, kind?.Program ?? program ?? "Package", icon, held, shown, sheet.MainNamespace));
        book.Parts.Renewed();
        sheet.MarkupChanged();
        sheet.Touch();
        return new SheetDrawing(sheet, drawing, DrawingAnchors.Of(book.Parts.Read(drawing).Root!).Last());
    }

    static XElement Entry(ObjectDraft draft, string program, bool icon, string held, string shown, string main)
    {
        static string Markers(string name, Corner corner) => $"<{name}><xdr:col>{Int(corner.Column)}</xdr:col><xdr:colOff>{Int(corner.ColumnOffset)}</xdr:colOff><xdr:row>{Int(corner.Row)}</xdr:row><xdr:rowOff>{Int(corner.RowOffset)}</xdr:rowOff></{name}>";
        var said = $"<oleObject progId=\"{System.Security.SecurityElement.Escape(program)}\"{(icon ? " dvAspect=\"DVASPECT_ICON\"" : "")} shapeId=\"{Int(draft.Id)}\" r:id=\"{held}\"";
        return XElement.Parse($"<mc:AlternateContent xmlns:mc=\"{Mc}\" xmlns=\"{main}\" xmlns:r=\"{Relationships}\" xmlns:xdr=\"{DrawingMarkup.DrawingNamespace}\"><mc:Choice Requires=\"x14\">{said}><objectPr defaultSize=\"0\" r:id=\"{shown}\">"
            + $"<anchor moveWithCells=\"1\">{Markers("from", draft.From)}{Markers("to", draft.To)}</anchor></objectPr></oleObject></mc:Choice><mc:Fallback>{said}/></mc:Fallback></mc:AlternateContent>");
    }

    static string Legacy(ObjectDraft draft, DrawingEdits.Geometry geometry, string shown, int order)
    {
        const long Pixel = 9525;
        static string Points(long emu) => (emu / 12700.0).ToString("0.##", CultureInfo.InvariantCulture);
        var ((left, top), (right, bottom)) = (geometry.Place(draft.From.Marker), geometry.Place(draft.To.Marker));
        var anchor = string.Join(", ", new[] { draft.From, draft.To }.SelectMany(c => new[] { c.Column, c.ColumnOffset / Pixel, c.Row, c.RowOffset / Pixel }).Select(Int));
        return $"<v:shape id=\"_x0000_s{Int(draft.Id)}\" type=\"#{LegacyType}\" style='position:absolute;margin-left:{Points(left)}pt;margin-top:{Points(top)}pt;width:{Points(right - left)}pt;height:{Points(bottom - top)}pt;z-index:{Int(order)}'"
            + " filled=\"t\" fillcolor=\"window [65]\" stroked=\"t\" strokecolor=\"windowText [64]\"\r\n  o:insetmode=\"auto\">\r\n  <v:fill color2=\"window [65]\"/>"
            + $"\r\n  <v:imagedata o:relid=\"{shown}\" o:title=\"\"/>\r\n  <x:ClientData ObjectType=\"Pict\">\r\n   <x:SizeWithCells/>\r\n   <x:Anchor>{anchor}</x:Anchor>\r\n   <x:CF>Pict</x:CF>\r\n   <x:AutoPict/>\r\n  </x:ClientData>\r\n </v:shape>";
    }

    /// <summary>Has an entry, and the one for older versions beside it, name another part.</summary>
    public static void Name(XElement entry, string id)
    {
        var alternate = entry.Ancestors(XName.Get("AlternateContent", Mc)).FirstOrDefault();
        foreach (var one in alternate != null ? alternate.Descendants().Where(e => e.Name.LocalName == "oleObject").ToList() : [entry])
            one.Attributes().First(a => a.Name.LocalName == "id" && a.Name.NamespaceName.EndsWith("/relationships", StringComparison.Ordinal)).Value = id;
    }

    /// <summary>Gives an object another picture, in the sheet's entry and in the VML; one that had none has it there from now on.</summary>
    public static void Show(KeptObject kept, byte[] image)
    {
        var sheet = kept.Sheet;
        var package = sheet.Workbook.Package;
        if (kept.Properties is { } entry)
        {
            entry.SetAttributeValue(Id, entry.Attribute(Id) is { } shown ? Instead(sheet.Part!, shown.Value) : DrawingMarkup.AddPicture(package, sheet.Part!, image));
            kept.Changed("entry");
        }
        if (kept.Shape is { Element: { } shape } legacy)
        {
            if (shape.Elements(LegacyDrawing.V + "imagedata").FirstOrDefault() is { } data && (data.Attribute(LegacyDrawing.O + "relid") ?? data.Attribute(Id)) is { } drawn)
                drawn.Value = Instead(legacy.Drawing.Part, drawn.Value);
            else
                shape.AddFirst(new XElement(LegacyDrawing.V + "imagedata", new XAttribute(LegacyDrawing.O + "relid", DrawingMarkup.AddPicture(package, legacy.Drawing.Part, image)), new XAttribute(LegacyDrawing.O + "title", "")));
            legacy.Changed();
            kept.Changed("legacy");
        }

        string Instead(string source, string old)
        {
            var made = DrawingMarkup.AddPicture(package, source, image, own: package.Relationship(source, old) == null);
            // The picture it had goes, unless another object of the part shows it.
            if (made != old && package.Relationship(source, old) is { External: false } link && Uses(source, old) <= 1)
                SheetParts.Remove(package, source, link);
            return made;
        }

        int Uses(string source, string id)
        {
            var quoted = "\"" + id + "\"";
            if (source != sheet.Part)
                return kept.Shape!.Drawing.Shapes.Count(s => s.Markup.Contains(quoted, StringComparison.Ordinal));
            return sheet.Sections.Sum(s => s.Markup is { } markup ? (markup.Length - markup.Replace(quoted, "", StringComparison.Ordinal).Length) / quoted.Length : 0);
        }
    }
}
