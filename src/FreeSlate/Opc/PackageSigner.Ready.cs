using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Xlsx;

namespace FreeSlate.Opc;

// What a file gets before its first signature: what Office would change as soon as it opens it.
static partial class PackageSigner
{
    /// <summary>
    /// A file made ready to be signed: with what Office gives it as soon as it opens it, which it would take for a change made after the
    /// signature. A deck without a view's properties (LibreOffice writes none) gets them, else PowerPoint shows no signature at all; the
    /// content controls of a document get the texts of their data, else Word calls the signature broken; the maps of XML data in a workbook say that
    /// they have a file as Excel says it, and no sheet has the identity of another. And a link to a place within
    /// the file ("#Sheet2!A1", which Excel gives a shape) is written as one to the outside, as other programs do, since Office looks for a
    /// part of that name and finds an error in every signature (all measured; Excel reads both alike). For the same reason a relationship
    /// goes that leads to no part and that nothing names, as Office leaves it out when it saves. A file that has signatures was ready when
    /// it got the first, and a change would break them now.
    /// </summary>
    static byte[] Ready(byte[] file)
    {
        file = Named(Cleared(file));
        using var package = Opened(file);
        if (PackageSignatures.Any(package))
            return file;
        var parts = Docx.BoundTexts.Settled(package) ?? new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
        if (package.FirstRelationship("/", "officeDocument") is { External: false, Target: var main } && package.Exists(main) && package.ContentType(main) is var type)
        {
            if ((type.Contains("presentationml", StringComparison.OrdinalIgnoreCase) || type.Contains("ms-powerpoint", StringComparison.OrdinalIgnoreCase)) && package.FirstRelationship(main, "viewProps") == null)
            {
                var part = PackageParts.Sibling(main, "viewProps.xml");
                for (var number = 1; package.Exists(part); number++)
                    part = PackageParts.Sibling(main, $"viewProps{number.ToString(CultureInfo.InvariantCulture)}.xml");
                parts[part] = Encoding.UTF8.GetBytes("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<p:viewPr xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\"/>");
                PackageParts.Add(package, parts, main, part, "viewProps", "application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml");
            }
            if (type.Contains("spreadsheetml", StringComparison.OrdinalIgnoreCase) || type.Contains("ms-excel", StringComparison.OrdinalIgnoreCase))
                Apart(package, main, parts);
            // Excel takes a workbook for changed whose XML data are bound to a file by "1" and not by "true", as Dynamics NAV writes it (measured).
            if (package.FirstRelationship(main, "xmlMaps") is { External: false, Target: var maps } && package.Exists(maps) && package.ReadBytes(maps).AsSpan().IndexOf("FileBinding"u8) >= 0)
            {
                using var stream = new MemoryStream(package.ReadBytes(maps), false);
                var markup = BoundedXml.Load(stream, LoadOptions.PreserveWhitespace);
                var bound = markup.Descendants().Where(static e => e.Name.LocalName == "DataBinding" && (string?)e.Attribute("FileBinding") == "1").ToList();
                bound.ForEach(static e => e.SetAttributeValue("FileBinding", "true"));
                if (bound.Count > 0)
                    parts[maps] = PackageParts.Bytes(markup);
            }
        }
        foreach (var name in package.PartNames.Where(n => n.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)).ToList())
        {
            var source = OpcPackage.SourcePart(name);
            var astray = package.Relationships(source).Where(r => !r.External && !package.Exists(r.Target)).DistinctBy(r => r.Id).ToDictionary(r => r.Id, StringComparer.Ordinal);
            // Excel opens a file whose link has a space as such and not by its number, but not as one with a signature that holds.
            var spaced = package.Relationships(source).Any(r => !r.External && r.Target.Contains(' '));
            var bare = package.Relationships(source).Any(r => r.Id.Length == 0 || r.Target.Length == 0);
            if (astray.Count == 0 && !spaced && !bare)
                continue;
            using var stream = new MemoryStream(parts.GetValueOrDefault(name) ?? package.ReadBytes(name), false);
            var links = BoundedXml.Load(stream, LoadOptions.PreserveWhitespace);
            var (changed, leave) = (false, new HashSet<XNode>());
            var mentioned = new Lazy<HashSet<string>?>(() => Mentioned(package, source, [.. links.Root!.Elements().Select(static e => (string?)e.Attribute("Id") ?? "")]), false);
            foreach (var target in links.Root!.Elements().Where(e => spaced && (string?)e.Attribute("TargetMode") != "External").Select(e => e.Attribute("Target")))
            {
                if (target?.Value.Contains(' ') == true)
                    (target.Value, changed) = (target.Value.Replace(" ", "%20", StringComparison.Ordinal), true);
            }
            // A signature names relationships by their ids: one without gets one. One that does not say where it leads goes (Excel opens a
            // file with such a one, but calls a signature an error that names it).
            var (taken, number) = (bare ? links.Root!.Elements().Select(static e => (string?)e.Attribute("Id")).ToHashSet(StringComparer.Ordinal) : [], 1);
            foreach (var link in links.Root!.Elements().Where(e => bare && e.Name.LocalName == "Relationship").ToList())
            {
                var id = (string?)link.Attribute("Id") ?? "";
                if (link.Attribute("Target") == null && (id.Length == 0 || Idle(id)))
                    leave.Add(link);
                else if (id.Length == 0)
                {
                    while (!taken.Add($"rId{number.ToString(CultureInfo.InvariantCulture)}"))
                        number++;
                    link.SetAttributeValue("Id", $"rId{number.ToString(CultureInfo.InvariantCulture)}");
                }
                else
                    continue;
                changed = true;
            }
            foreach (var link in links.Root!.Elements().Where(e => astray.ContainsKey((string?)e.Attribute("Id") ?? "")).ToList())
            {
                if (((string?)link.Attribute("Target"))?.StartsWith('#') == true && astray[(string)link.Attribute("Id")!].Is("hyperlink"))
                    link.SetAttributeValue("TargetMode", "External");
                else if (Idle((string)link.Attribute("Id")!))
                    leave.Add(link);
                else
                    continue;
                changed = true;
            }
            if (leave.Count > 0)
            {
                // All at once: to take one out of very many is to look for it.
                var rest = links.Root!.Nodes().Where(n => !leave.Contains(n)).ToList();
                links.Root.RemoveNodes();
                links.Root.Add(rest);
            }
            if (changed)
                parts[name] = PackageParts.Bytes(links);

            // Whether nothing in the part names a relationship of it: a font table or a chain of formulas that is meant by its kind alone.
            bool Idle(string id) => mentioned.Value?.Contains(id) == false;
        }
        return parts.Count == 0 ? file : Saved(package, parts);
    }

    /// <summary>
    /// Every sheet of a workbook with an identity of its own (xr:uid). Excel gives one without the identity of its place and takes the workbook for changed where
    /// another sheet has that, as when one is put behind a sheet that was once the second (measured; notes, tables, pivot tables, links and the like may
    /// share theirs). One that says what another is called gets another name, as Excel gives it.
    /// </summary>
    static void Apart(OpcPackage package, string main, Dictionary<string, byte[]?> parts)
    {
        if (!package.ContentType(main).EndsWith("xml", StringComparison.OrdinalIgnoreCase))
            return;
        using var stream = new MemoryStream(package.ReadBytes(main), false);
        var links = package.Relationships(main).Where(static r => !r.External).DistinctBy(static r => r.Id).ToDictionary(static r => r.Id, static r => r.Target, StringComparer.Ordinal);
        var (sheets, seen) = (new List<(string Part, string? Own)>(), new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        foreach (var sheet in BoundedXml.Load(stream).Root!.Elements().Where(static e => e.Name.LocalName == "sheets").SelectMany(static e => e.Elements()))
        {
            var id = sheet.Attributes().FirstOrDefault(static a => a.Name.LocalName == "id" && a.Name.NamespaceName.Length > 0)?.Value ?? "";
            sheets.Add(links.GetValueOrDefault(id) is { } part && package.Exists(part) && seen.Add(part) ? (part, Identity(package.ReadBytes(part))) : ("", null));
        }
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < sheets.Count; i++)
        {
            if (sheets[i].Own == null)
                taken.Add($"{{00000000-0001-0000-{i & 0xFF:X2}{i >> 8 & 0xFF:X2}-000000000000}}");
        }
        foreach (var (part, own) in sheets)
        {
            if (own == null || taken.Add(own))
                continue;
            var other = new Guid(SignerCertificate.Hash("SHA256", Encoding.UTF8.GetBytes(part + own)).AsSpan(0, 16)).ToString("B").ToUpperInvariant();
            var bytes = (parts.GetValueOrDefault(part) ?? package.ReadBytes(part)).ToArray();
            var at = bytes.AsSpan().IndexOf(Encoding.ASCII.GetBytes(own));
            if (at < 0 || own.Length != other.Length || !taken.Add(other))
                continue;
            Encoding.ASCII.GetBytes(other).CopyTo(bytes, at);
            parts[part] = bytes;
        }

        static string? Identity(byte[] bytes)
        {
            using var reader = XmlReader.Create(new MemoryStream(bytes, false), BoundedXml.Rules(LoadOptions.None));
            try
            {
                if (reader.MoveToContent() != XmlNodeType.Element)
                    return null;
                while (reader.MoveToNextAttribute())
                {
                    if (reader.LocalName == "uid" && reader.NamespaceURI.StartsWith("http://schemas.microsoft.com/office/spreadsheetml/", StringComparison.Ordinal))
                        return reader.Value;
                }
            }
            catch (XmlException)
            {
                // A sheet that cannot be read has none that could be changed.
            }
            return null;
        }
    }

    /// <summary>Which of the relationships of a part stand in its markup, where it has one that can be read.</summary>
    static HashSet<string>? Mentioned(OpcPackage package, string part, HashSet<string> ids)
    {
        if (!package.Exists(part) || package.ReadBytes(part) is not { Length: > 0 } bytes || !package.ContentType(part).EndsWith("xml", StringComparison.OrdinalIgnoreCase))
            return null;
        try
        {
            using var stream = new MemoryStream(bytes, false);
            return BoundedXml.Load(stream).Descendants().SelectMany(static e => e.Attributes()).Select(static a => a.Value).Where(ids.Contains).ToHashSet(StringComparer.Ordinal);
        }
        catch (XmlException)
        {
            return null;
        }
    }

    /// <summary>A file without what is left of signatures Office does not see (a list of them that is damaged, two places where they begin): it would not see a new one either.</summary>
    static byte[] Cleared(byte[] file)
    {
        using var package = Opened(file);
        return !PackageSignatures.Any(package) && PackageSignatures.Without(package, null) is { } parts ? Saved(package, parts) : file;
    }

    /// <summary>
    /// A file whose parts have names Office finds: whichever way a signature writes an apostrophe, Word, Excel and PowerPoint find an error
    /// in it (measured), so that a part gets another name where its own has one.
    /// </summary>
    static byte[] Named(byte[] file)
    {
        using var package = Opened(file);
        var (names, given) = (new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase), new HashSet<string>(StringComparer.OrdinalIgnoreCase));
        foreach (var name in package.PartNames.Where(n => n.Contains('\'') && !n.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)))
        {
            var (plain, other) = (name.Replace('\'', '_'), name.Replace('\'', '_'));
            for (var number = 2; package.Exists(other) || !given.Add(other); number++)
                other = Path.GetExtension(plain) is { Length: > 0 } ending ? $"{plain[..^ending.Length]}{number.ToString(CultureInfo.InvariantCulture)}{ending}" : plain + number.ToString(CultureInfo.InvariantCulture);
            names[name] = other;
        }
        if (names.Count == 0 || PackageSignatures.Any(package))
            return file;
        var parts = new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase);
        PackageParts.Rename(package, parts, names);
        return Saved(package, parts);
    }
}
