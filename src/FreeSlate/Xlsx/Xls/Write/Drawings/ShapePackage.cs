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
    const string Main = "http://schemas.openxmlformats.org/drawingml/2006/main", Sheet = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    const string Relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>The largest package written, in bytes of what it holds.</summary>
    const long Largest = 64 << 20;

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
    public readonly record struct Place(int Column, long ColumnOffset, int Row, long RowOffset, int ToColumn, long ToColumnOffset, int ToRow, long ToRowOffset);

    /// <summary>The package of a shape; null for a kind that has none.</summary>
    /// <param name="shape">The shape's element.</param>
    /// <param name="alternatives">The alternatives the shape was chosen from, which are kept instead of it; null for none.</param>
    /// <param name="anchor">The anchor it stands in; null for a shape of a group.</param>
    /// <param name="place">Where it stands, which an anchor by one cell does not say itself.</param>
    /// <param name="relationships">The relationships of the drawing's part by their names.</param>
    /// <param name="read">The data of a part and what kind it is.</param>
    public static byte[]? Build(XElement shape, XElement? alternatives, XElement? anchor, Place place, Func<string, Relationship?> relationships, Func<string, (byte[] Data, string Type)?> read)
    {
        if (KindOf(shape.Name.LocalName) is not { } kind)
            return null;
        var copy = new XElement(alternatives ?? shape);
        // The shapes of a group have packages of their own.
        if (copy.Name.LocalName == "grpSp")
            copy.Elements().Where(e => e.Name.LocalName is not ("nvGrpSpPr" or "grpSpPr")).Remove();
        XNamespace xdr = Sheet;
        var root = new XElement(xdr + (anchor == null ? "object" : "anchor"), new XAttribute(XNamespace.Xmlns + "xdr", Sheet));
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
        foreach (var attribute in root.DescendantsAndSelf().Attributes().Where(a => a.Name.NamespaceName == Relations).ToList())
        {
            if (attribute.Value.Length == 0)
                continue;
            if (!names.TryGetValue(attribute.Value, out var id))
            {
                if (relationships(attribute.Value) is not { } relationship)
                    continue;
                id = $"rId{names.Count + 1}";
                var target = relationship.Target;
                if (!relationship.External)
                {
                    if (read(target) is not { } part || (size += part.Data.Length) > Largest)
                        continue;
                    var extension = Path.GetExtension(target).TrimStart('.').ToLowerInvariant();
                    var picture = part.Type.StartsWith("image/", StringComparison.OrdinalIgnoreCase);
                    target = picture ? $"media/image{names.Count + 1}.{extension}" : target.Contains("/diagrams/", StringComparison.Ordinal) ? $"diagrams/{Path.GetFileName(target)}" : $"embeddings/{Path.GetFileName(target)}";
                    if (picture)
                        extensions[extension] = part.Type;
                    else
                        types.Add(($"/drs/{target}", part.Type));
                    files.Add(($"drs/{target}", part.Data));
                }
                names[attribute.Value] = id;
                links.Append(CultureInfo.InvariantCulture, $"<Relationship Id=\"{id}\" Type=\"{Escape(relationship.Type)}\" Target=\"{Escape(target)}\"{(relationship.External ? " TargetMode=\"External\"" : "")}/>");
            }
            attribute.Value = id;
        }

        const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n", PackageRelations = "http://schemas.openxmlformats.org/package/2006/relationships";
        var number = BookWriter.Text(shape.Elements().FirstOrDefault()?.Elements().FirstOrDefault(e => e.Name.LocalName == "cNvPr"), "id") ?? "0";
        var stood = anchor == null ? "" : string.Create(CultureInfo.InvariantCulture,
            $"<a:xlAnchor><a:from row=\"{place.Row}\" col=\"{place.Column}\" rowOffset=\"{place.RowOffset}\" colOffset=\"{place.ColumnOffset}\"/><a:to row=\"{place.ToRow}\" col=\"{place.ToColumn}\" rowOffset=\"{place.ToRowOffset}\" colOffset=\"{place.ToColumnOffset}\"/></a:xlAnchor>");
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
                Markup($"drs/_rels/{kind.Part}.rels", $"{Head}<Relationships xmlns=\"{PackageRelations}\">{links}</Relationships>");
        }
        return output.ToArray();
    }

    static string Escape(string text) => text.Replace("&", "&amp;", StringComparison.Ordinal).Replace("<", "&lt;", StringComparison.Ordinal).Replace("\"", "&quot;", StringComparison.Ordinal);
}
