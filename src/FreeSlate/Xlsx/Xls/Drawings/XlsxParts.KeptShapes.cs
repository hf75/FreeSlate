using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    sealed partial class ShapeMarkup
    {
        /// <summary>The most bytes the markup or a picture of a kept shape may have.</summary>
        const int Largest = 1 << 27;

        static readonly XNamespace Related = OfficeRelationships;

        /// <summary>
        /// Shapes made with Excel 2007 or later stand twice in a file: with the properties older versions know, and as the
        /// markup of a newer file, in a small package among those properties ([MS-ODRAW] 2.3.4.41). Excel takes them from
        /// there (measured: all 110 in the test files), number and place included.
        /// </summary>
        /// <returns>The anchor with the shape in it, or null where the shape has no such package or one that cannot be read.</returns>
        public string? KeptAnchor(ArtShape shape) => Package(shape) is { } root && root.Name.LocalName == "anchor" ? Markup(root) : null;

        /// <summary>The markup of a shape of a group, which stands in its package without a place on the sheet.</summary>
        string? Kept(ArtShape shape, bool grouped) => grouped && Package(shape) is { } root && root.Name.LocalName == "object" ? Markup(root) : null;

        string? Markup(XElement root)
        {
            var element = root.Elements().FirstOrDefault();
            if (element == null || element.Name.Namespace != root.Name.Namespace && prefix == "xdr")
                return null;
            return element.ToString(SaveOptions.DisableFormatting);
        }

        XElement? Package(ArtShape shape)
        {
            if (shape.Properties.Data(0x3A9) is not { Length: > 22 } data)
                return null;
            try
            {
                using var zip = new ZipArchive(new MemoryStream(data), ZipArchiveMode.Read);
                foreach (var name in (string[])["shapexml", "picturexml", "connectorxml", DiagramPart])
                {
                    if (Part(zip, "drs/" + name + ".xml") is not { } part)
                        continue;
                    var root = Document(part).Root!;
                    return (name != DiagramPart || IsDiagram(root)) && Relate(root, zip, "drs/_rels/" + name + ".xml.rels") ? root : null;
                }
            }
            catch (Exception e) when (e is InvalidDataException or XmlException or IOException or NotSupportedException)
            {
                // A damaged package: the older properties say how the shape looks.
            }
            return null;

            // Gives the pictures and links the markup names relationships of the drawing in place of the package's own.
            bool Relate(XElement root, ZipArchive zip, string part)
            {
                var names = root.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace == Related).ToList();
                if (names.Count == 0)
                    return true;
                if (Targets(zip, part) is not { } targets)
                    return false;
                var diagram = new KeptDiagram(owner, relate, zip, targets);
                foreach (var name in names)
                {
                    if (name.Value.Length == 0)
                        continue;
                    if (!targets.TryGetValue(name.Value, out var to))
                        return false;
                    if (to.External || to.Target.StartsWith('#'))
                        name.Value = relate(to.Type, to.Target, to.External);
                    else if (Picture(zip, to) is { } picture)
                        name.Value = Embed(picture);
                    else if (diagram.Take(to) is { } own)
                        name.Value = own;
                    else
                        return false;
                }
                return true;
            }
        }

        static XDocument Document(byte[] part)
        {
            using var reader = XmlReader.Create(new MemoryStream(part), XmlOut.Document);
            return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
        }

        static byte[]? Part(ZipArchive zip, string name, int most = Largest)
        {
            if (zip.GetEntry(name) is not { } entry || entry.Length > most)
                return null;
            using var stream = entry.Open();
            using var bytes = new MemoryStream();
            var buffer = new byte[81920];
            int read;
            while ((read = stream.Read(buffer, 0, buffer.Length)) > 0)
            {
                bytes.Write(buffer, 0, read);
                if (bytes.Length > most)
                    return null;
            }
            return bytes.ToArray();
        }

        /// <summary>What a part of relationships leads to, by their names; null where the package has no such part.</summary>
        static Dictionary<string, (string Type, string Target, bool External)>? Targets(ZipArchive zip, string part)
        {
            if (Part(zip, part) is not { } relationships)
                return null;
            var targets = new Dictionary<string, (string Type, string Target, bool External)>();
            foreach (var r in Document(relationships).Root!.Elements())
            {
                if (((string?)r.Attribute("Id"), (string?)r.Attribute("Type"), (string?)r.Attribute("Target")) is ({ } id, { } type, { } target))
                    targets[id] = (type, target, (string?)r.Attribute("TargetMode") == "External");
            }
            return targets;
        }

        /// <summary>The picture a relationship of the package leads to; null where it is none or is missing.</summary>
        static ArtPicture? Picture(ZipArchive zip, (string Type, string Target, bool External) to) =>
            to.Type.EndsWith("/image", StringComparison.Ordinal) && Part(zip, "drs/" + to.Target.Replace("../", "", StringComparison.Ordinal)) is { } picture
                ? new ArtPicture(picture, Path.GetExtension(to.Target).TrimStart('.').ToLowerInvariant() is { Length: > 0 and < 6 } kind ? kind == "jpg" ? "jpeg" : kind : "png") : null;
    }
}
