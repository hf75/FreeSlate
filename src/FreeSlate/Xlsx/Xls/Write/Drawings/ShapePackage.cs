using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Xls;

/// <summary>
/// The markup of a shape kept beside what the format can say of it ([MS-ODRAW] 2.3.18.20 metroBlob, [MS-OI29500] 3.1.4): a
/// package of its own with the shape as an .xlsx has it, the pictures it names, and a part that says where the shape
/// stood. Excel 2007 and later take the shape from there; earlier versions show the shape itself. That part may name a sum
/// over the shape, by which a program sees that an older one has changed it; without one the package always counts.
/// </summary>
static class ShapePackage
{
    const string Parts = "http://schemas.microsoft.com/office/2006/relationships/", Kinds = "application/vnd.ms-office.";
    const string Main = "http://schemas.openxmlformats.org/drawingml/2006/main", Sheet = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
        Chart = "http://schemas.openxmlformats.org/drawingml/2006/chart", OnChart = "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing";
    const string Relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n", PackageRelations = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>The largest package written, in bytes of what it holds.</summary>
    const long Largest = 64 << 20;

    /// <summary>A pixel in EMU: so much a size may be off by.</summary>
    const double Pixel = 9_525;

    /// <summary>The kinds of objects by their elements: the part that holds one, what it is called and its relationship.</summary>
    static (string Part, string Kind, string Relationship)? KindOf(string element) => element switch
    {
        "sp" => ("shapexml.xml", "DrsShape+xml", "shapeXml"),
        "pic" => ("picturexml.xml", "DrsPicture+xml", "pictureXml"),
        "cxnSp" => ("connectorxml.xml", "DrsConnector+xml", "connectorXml"),
        "grpSp" => ("groupshapexml.xml", "DrsGroupShape+xml", "groupShapeXml"),
        "graphicFrame" => ("e2oDoc.xml", "DrsE2oDoc+xml", "graphicFrameDoc"),
        _ => null,
    };

    /// <summary>The cells a shape's corners lie in, with the offsets into them in EMU.</summary>
    /// <param name="Moving">0 for a shape that moves and grows with its cells, 2 for one that only moves, 3 for one that stays.</param>
    public readonly record struct Place(int Column, long ColumnOffset, int Row, long RowOffset, int ToColumn, long ToColumnOffset, int ToRow, long ToRowOffset, int Moving = 0);

    /// <summary>The package of a shape; null for a kind that has none.</summary>
    /// <param name="shape">The shape's element.</param>
    /// <param name="alternatives">The alternatives the shape was chosen from, which are kept instead of it; null for none.</param>
    /// <param name="anchor">The anchor it stands in; null for a shape of a group.</param>
    /// <param name="place">Where it stands, which an anchor by one cell does not say itself.</param>
    /// <param name="room">How large the place of a group is, in EMU; null for one that says so itself.</param>
    /// <param name="more">The name of one relationship more that belongs to the shape: a diagram's data names the part of its shapes by it.</param>
    /// <param name="relationships">The relationships of the drawing's part by their names.</param>
    /// <param name="of">All relationships of a part.</param>
    /// <param name="read">The data of a part and what kind it is.</param>
    public static byte[]? Build(XElement shape, XElement? alternatives, XElement? anchor, Place place, (double Width, double Height)? room, string? more, Func<string, Relationship?> relationships, Func<string, IReadOnlyList<Relationship>> of,
        Func<string, (byte[] Data, string Type)?> read)
    {
        if (KindOf(shape.Name.LocalName) is not { } kind)
            return null;
        var copy = new XElement(alternatives ?? shape);
        // The shapes of a group have packages of their own.
        if (copy.Name.LocalName == "grpSp")
        {
            copy.Elements().Where(e => e.Name.LocalName is not ("nvGrpSpPr" or "grpSpPr")).Remove();
            // Excel stretches the shapes by the size said here. It says that of the place; what else a program wrote there it
            // does not heed in an .xlsx, but does here (measured).
            var said = copy.Elements().Elements().FirstOrDefault(e => e.Name.LocalName == "xfrm")?.Elements().FirstOrDefault(e => e.Name.LocalName == "ext");
            bool Other(string name, double value) => Math.Abs(value - (BookWriter.Number(said, name) ?? 0)) > Pixel;
            if (said != null && room is { Width: > 0, Height: > 0 } real && (Other("cx", real.Width) || Other("cy", real.Height)))
            {
                said.SetAttributeValue("cx", Math.Round(real.Width).ToString(CultureInfo.InvariantCulture));
                said.SetAttributeValue("cy", Math.Round(real.Height).ToString(CultureInfo.InvariantCulture));
            }
        }
        // What holds the shape is of the sheet's namespace, or of the chart's it lies on.
        var (outside, prefix) = shape.Name.NamespaceName == OnChart ? (Chart, "c") : (Sheet, "xdr");
        var root = new XElement(XName.Get(anchor == null ? "object" : "anchor", outside), new XAttribute(XNamespace.Xmlns + prefix, outside));
        // Alternatives name what they need by the prefixes declared around them.
        foreach (var declared in shape.AncestorsAndSelf().Attributes().Where(a => a.IsNamespaceDeclaration && a.Name.LocalName != "xmlns"))
        {
            if (root.Attribute(declared.Name) == null)
                root.Add(new XAttribute(declared));
        }
        root.Add(anchor == null ? copy : new XElement(anchor.Name, anchor.Attributes().Where(a => !a.IsNamespaceDeclaration), anchor.Elements().Select(e => ReferenceEquals(e, shape) ? copy : new XElement(e))));

        var files = new List<(string Name, byte[] Data)>();
        var types = new List<(string Part, string Type)> { ($"/drs/{kind.Part}", Kinds + kind.Kind) };
        var extensions = new SortedDictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var links = new StringBuilder();
        var names = new Dictionary<string, string>();
        long size = 0;

        // The parts in the package by those of the workbook.
        var copies = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var pictures = 0;
        string? Copy(string target)
        {
            if (copies.TryGetValue(target, out var there))
                return there;
            if (read(target) is not { } part || (size += part.Data.Length) > Largest)
                return null;
            var extension = Path.GetExtension(target).TrimStart('.').ToLowerInvariant();
            var picture = part.Type.StartsWith("image/", StringComparison.OrdinalIgnoreCase);
            there = picture ? $"media/image{++pictures}.{extension}" : target.Contains("/diagrams/", StringComparison.Ordinal) ? $"diagrams/{Path.GetFileName(target)}" : $"embeddings/{Path.GetFileName(target)}";
            if (picture)
                extensions[extension] = part.Type;
            else
                types.Add(($"/drs/{there}", part.Type));
            copies[target] = there;
            files.Add(($"drs/{there}", part.Data));
            // A diagram's parts name pictures of their own.
            if (!picture && there.StartsWith("diagrams/", StringComparison.Ordinal))
            {
                var own = new StringBuilder();
                foreach (var one in of(target))
                {
                    if (one.External)
                        Link(own, one, one.Id, one.Target);
                    else if (read(one.Target) is { } data && data.Type.StartsWith("image/", StringComparison.OrdinalIgnoreCase) && Copy(one.Target) is { } name)
                        Link(own, one, one.Id, $"../{name}");
                }
                if (own.Length > 0)
                    files.Add(($"drs/diagrams/_rels/{Path.GetFileName(target)}.rels", Encoding.UTF8.GetBytes(Relationships(own))));
            }
            return there;
        }
        static void Link(StringBuilder to, Relationship one, string id, string target) =>
            to.Append(CultureInfo.InvariantCulture, $"<Relationship Id=\"{Escape(id)}\" Type=\"{Escape(one.Type)}\" Target=\"{Escape(target)}\"{(one.External ? " TargetMode=\"External\"" : "")}/>");
        static string Relationships(StringBuilder all) => $"{Head}<Relationships xmlns=\"{PackageRelations}\">{all}</Relationships>";

        // Where a part of the workbook names one of them, all keep their names.
        var keeps = more != null;
        foreach (var attribute in root.DescendantsAndSelf().Attributes().Where(a => a.Name.NamespaceName == Relations).ToList())
        {
            if (attribute.Value.Length == 0)
                continue;
            if (!names.TryGetValue(attribute.Value, out var id))
            {
                if (relationships(attribute.Value) is not { } relationship)
                    continue;
                if ((relationship.External ? relationship.Target : Copy(relationship.Target)) is not { } target)
                    continue;
                id = keeps ? attribute.Value : $"rId{names.Count + 1}";
                names[attribute.Value] = id;
                Link(links, relationship, id, target);
            }
            attribute.Value = id;
        }
        if (more != null && !names.ContainsKey(more) && relationships(more) is { External: false } last && Copy(last.Target) is { } drawn)
            Link(links, last, more, drawn);

        var number = BookWriter.Text(shape.Elements().FirstOrDefault()?.Elements().FirstOrDefault(e => e.Name.LocalName == "cNvPr"), "id") ?? "0";
        var stood = anchor == null ? "" : string.Create(CultureInfo.InvariantCulture,
            $"<a:xlAnchor{((place.Moving & 1) != 0 ? " fMove=\"1\"" : "")}{((place.Moving & 2) != 0 ? " fResize=\"1\"" : "")}><a:from row=\"{place.Row}\" col=\"{place.Column}\" rowOffset=\"{place.RowOffset}\" colOffset=\"{place.ColumnOffset}\"/><a:to row=\"{place.ToRow}\" col=\"{place.ToColumn}\" rowOffset=\"{place.ToRowOffset}\" colOffset=\"{place.ToColumnOffset}\"/></a:xlAnchor>");
        var body = new StringBuilder(Head);
        body.Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>")
            .Append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
        foreach (var (extension, type) in extensions)
            body.Append(CultureInfo.InvariantCulture, $"<Default Extension=\"{Escape(extension)}\" ContentType=\"{Escape(type)}\"/>");
        types.Add(("/drs/downrev.xml", Kinds + "DrsDownRev+xml"));
        foreach (var (part, type) in types.DistinctBy(t => t.Part, StringComparer.OrdinalIgnoreCase))
            body.Append(CultureInfo.InvariantCulture, $"<Override PartName=\"{Escape(part)}\" ContentType=\"{Escape(type)}\"/>");
        body.Append("</Types>");

        using var output = new MemoryStream();
        using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Entry(string name, byte[] data, bool packed = true)
            {
                var entry = zip.CreateEntry(name, packed ? CompressionLevel.Optimal : CompressionLevel.NoCompression);
                entry.LastWriteTime = new DateTimeOffset(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);
                using var stream = entry.Open();
                stream.Write(data);
            }
            void Markup(string name, string markup) => Entry(name, Encoding.UTF8.GetBytes(markup));

            Markup("[Content_Types].xml", body.ToString());
            Markup("_rels/.rels", $"{Head}<Relationships xmlns=\"{PackageRelations}\"><Relationship Id=\"rId2\" Type=\"{Parts}downRev\" Target=\"drs/downrev.xml\"/>"
                + $"<Relationship Id=\"rId1\" Type=\"{Parts}{kind.Relationship}\" Target=\"drs/{kind.Part}\"/></Relationships>");
            foreach (var (name, data) in files.DistinctBy(f => f.Name, StringComparer.OrdinalIgnoreCase))
                Entry(name, data, !name.StartsWith("drs/media/", StringComparison.Ordinal));
            Markup($"drs/{kind.Part}", Head + root.ToString(SaveOptions.DisableFormatting));
            Markup("drs/downrev.xml", $"{Head}<a:downRevStg xmlns:a=\"{Main}\" shapeCheckSum=\"\" textCheckSum=\"\" shapeId=\"{Escape(number)}\" ver=\"1\">{stood}</a:downRevStg>");
            if (links.Length > 0)
                Markup($"drs/_rels/{kind.Part}.rels", Relationships(links));
        }
        return output.ToArray();
    }

    static string Escape(string text) => text.Replace("&", "&amp;", StringComparison.Ordinal).Replace("<", "&lt;", StringComparison.Ordinal).Replace("\"", "&quot;", StringComparison.Ordinal);
}
