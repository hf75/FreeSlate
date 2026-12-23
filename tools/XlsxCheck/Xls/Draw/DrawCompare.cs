using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml;
using System.Xml.Linq;

namespace XlsxCheck.Xls.Draw;

/// <summary>
/// Holds the drawings of two workbooks against each other, object by object: what Excel makes of the engine's .xls against
/// what it makes of its own. Every object becomes a list of facts by what they are about; what Excel numbers anew each
/// time (ids of parts and shapes) counts by what it points at.
/// </summary>
static class DrawCompare
{
    /// <summary>What is said of an object: what it is about, where it stands in the markup, and the value.</summary>
    readonly record struct Fact(string Kind, string Place, string Value);

    /// <summary>An object of a sheet with what is said of it.</summary>
    sealed record Thing(string Sheet, string Kind, string Name, List<Fact> Facts);

    public static int Run(List<string> filters, List<string> options)
    {
        var only = options.Where(o => o.StartsWith("--kind=", StringComparison.Ordinal)).Select(o => o[7..]).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var most = options.Where(o => o.StartsWith("--most=", StringComparison.Ordinal)).Select(o => int.Parse(o[7..], CultureInfo.InvariantCulture)).FirstOrDefault(only.Count > 0 ? 60 : 4);
        var against = options.Contains("--source");
        var kinds = new SortedDictionary<string, (int Same, int Different, List<string> Notes)>(StringComparer.Ordinal);
        var (books, alike, missing) = (0, 0, 0);
        void Count(string kind, bool same, string note)
        {
            if (!kinds.TryGetValue(kind, out var had))
                had = (0, 0, []);
            if (!same)
                had.Notes.Add(note);
            kinds[kind] = same ? (had.Same + 1, had.Different, had.Notes) : (had.Same, had.Different + 1, had.Notes);
        }
        foreach (var name in DrawTruth.Books(filters))
        {
            var (theirs, ours) = (against ? DrawTruth.FileOf(name) : DrawTruth.ExcelOf(name) + ".xlsx", DrawTruth.OursOf(name) + ".xlsx");
            if (!File.Exists(theirs) || !File.Exists(ours))
            {
                missing++;
                continue;
            }
            books++;
            List<Thing> first, second;
            try
            {
                (first, second) = (Read(theirs), Read(ours));
            }
            catch (Exception e) when (e is InvalidDataException or XmlException)
            {
                Count("file", false, $"{name}: {e.Message}");
                continue;
            }
            var equal = true;
            foreach (var sheet in first.Concat(second).Select(t => (t.Sheet, t.Kind)).Distinct().ToList())
            {
                var (a, b) = (first.Where(t => (t.Sheet, t.Kind) == sheet).ToList(), second.Where(t => (t.Sheet, t.Kind) == sheet).ToList());
                if (a.Count != b.Count)
                {
                    equal = false;
                    Count(sheet.Kind + " count", false, $"{name} [{sheet.Sheet}]: {b.Count} for {a.Count}: ours {string.Join(", ", b.Select(t => t.Name).Take(5))}; Excel's {string.Join(", ", a.Select(t => t.Name).Take(5))}");
                }
                else
                    Count(sheet.Kind + " count", true, "");
                foreach (var (x, y) in a.Zip(b))
                {
                    foreach (var kind in x.Facts.Concat(y.Facts).Select(f => f.Kind).Distinct())
                    {
                        var (p, q) = (x.Facts.Where(f => f.Kind == kind).Select(f => $"{f.Place}={f.Value}").ToList(), y.Facts.Where(f => f.Kind == kind).Select(f => $"{f.Place}={f.Value}").ToList());
                        var same = p.SequenceEqual(q);
                        equal &= same;
                        Count($"{sheet.Kind} {kind}", same, same ? "" : $"{name} [{sheet.Sheet}] {x.Name}: ours {Shown(q, p)}; Excel's {Shown(p, q)}");
                    }
                }
            }
            if (equal)
                alike++;
        }
        foreach (var (kind, (same, different, notes)) in kinds)
        {
            if (only.Count > 0 && !only.Contains(kind) && !only.Contains(kind.Split(' ')[0]))
                continue;
            Console.WriteLine($"{kind}: {same} the same, {different} otherwise");
            foreach (var note in notes.Take(most))
                Console.WriteLine($"  {note}");
        }
        Console.WriteLine($"xlsdraw: {alike} of {books} workbooks alike, {missing} not there");
        return 0;
    }

    static string Shown(List<string> facts, List<string> others)
    {
        var text = string.Join(" ", facts.Except(others));
        return text.Length > 400 ? text[..400] + "…" : text.Length == 0 ? "(as the other, in another order)" : text;
    }

    // ----------------------------------------------------------------------------------------------------------------
    // Reading

    static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", Package = "http://schemas.openxmlformats.org/package/2006/relationships";

    sealed class Zip(string file) : IDisposable
    {
        readonly ZipArchive zip = ZipFile.OpenRead(file);

        public byte[]? Bytes(string part)
        {
            var entry = zip.GetEntry(part) ?? zip.Entries.FirstOrDefault(e => string.Equals(e.FullName, part, StringComparison.OrdinalIgnoreCase));
            if (entry == null)
                return null;
            using var stream = entry.Open();
            using var memory = new MemoryStream();
            stream.CopyTo(memory);
            return memory.ToArray();
        }

        public XElement? Root(string part)
        {
            if (Bytes(part) is not { } bytes)
                return null;
            try
            {
                return XElement.Load(new MemoryStream(bytes));
            }
            catch (XmlException)
            {
                return null;
            }
        }

        public List<(string Id, string Type, string Target, bool External)> Relations(string part)
        {
            var slash = part.LastIndexOf('/');
            var folder = slash < 0 ? "" : part[..slash];
            var root = Root($"{(folder.Length > 0 ? folder + "/" : "")}_rels/{part[(slash + 1)..]}.rels");
            return [.. (root?.Elements(Package + "Relationship") ?? []).Select(r =>
            {
                var external = (string?)r.Attribute("TargetMode") == "External";
                var target = (string?)r.Attribute("Target") ?? "";
                if (!external)
                {
                    var path = new List<string>(target.StartsWith('/') ? [] : folder.Split('/', StringSplitOptions.RemoveEmptyEntries));
                    foreach (var piece in target.Split('/', StringSplitOptions.RemoveEmptyEntries))
                    {
                        if (piece == "..") { if (path.Count > 0) path.RemoveAt(path.Count - 1); }
                        else if (piece != ".") path.Add(piece);
                    }
                    target = string.Join('/', path);
                }
                var type = (string?)r.Attribute("Type") ?? "";
                return ((string?)r.Attribute("Id") ?? "", type[(type.LastIndexOf('/') + 1)..], target, external);
            })];
        }

        public void Dispose() => zip.Dispose();
    }

    static List<Thing> Read(string file)
    {
        using var zip = new Zip(file);
        var things = new List<Thing>();
        var book = zip.Relations("").FirstOrDefault(r => r.Type == "officeDocument").Target ?? "xl/workbook.xml";
        var links = zip.Relations(book);
        foreach (var sheet in zip.Root(book)?.Descendants().Where(e => e.Name.LocalName == "sheet") ?? [])
        {
            var name = (string?)sheet.Attribute("name") ?? "";
            var part = links.FirstOrDefault(l => l.Id == (string?)sheet.Attribute(R + "id")).Target;
            if (part == null)
                continue;
            foreach (var link in zip.Relations(part))
            {
                switch (link.Type)
                {
                    case "drawing":
                        Drawing(zip, things, name, link.Target);
                        break;
                    case "comments":
                        Comments(zip, things, name, link.Target);
                        break;
                    case "vmlDrawing":
                        Vml(zip, things, name, link.Target);
                        break;
                    case "image" or "ctrlProp" or "oleObject" or "package" or "control":
                        if (link.Type != "ctrlProp")
                            things.Add(new Thing(name, "embedded", link.Type, [new Fact("data", "", Hash(zip, link.Target))]));
                        break;
                }
            }
            if (zip.Root(part) is { } root)
            {
                foreach (var control in root.Descendants().Where(e => e.Name.LocalName is "control" or "oleObject"))
                    things.Add(new Thing(name, control.Name.LocalName, (string?)control.Attribute("name") ?? (string?)control.Attribute("progId") ?? "", Facts(zip, control, zip.Relations(part), "")));
            }
        }
        return things;
    }

    static string Hash(Zip zip, string part) => zip.Bytes(part) is { } bytes ? $"{bytes.Length}:{Convert.ToHexString(SHA256.HashData(bytes))[..8]}" : "none";

    static void Drawing(Zip zip, List<Thing> things, string sheet, string part)
    {
        var relations = zip.Relations(part);
        foreach (var anchor in zip.Root(part)?.Elements() ?? [])
        {
            var shape = anchor.Descendants().FirstOrDefault(e => e.Name.LocalName is "sp" or "pic" or "cxnSp" or "grpSp" or "graphicFrame");
            var facts = Facts(zip, anchor, relations, "");
            things.Add(new Thing(sheet, shape?.Name.LocalName ?? "anchor", (string?)shape?.Descendants().FirstOrDefault(e => e.Name.LocalName == "cNvPr")?.Attribute("name") ?? "", facts));
            foreach (var chart in anchor.Descendants().Where(e => e.Name.LocalName == "chart" && e.Attribute(R + "id") != null))
            {
                if (relations.FirstOrDefault(r => r.Id == (string?)chart.Attribute(R + "id")).Target is { } target && zip.Root(target) is { } root)
                    things.Add(new Thing(sheet, "chart", (string?)shape?.Descendants().FirstOrDefault(e => e.Name.LocalName == "cNvPr")?.Attribute("name") ?? "", Facts(zip, root, zip.Relations(target), "")));
            }
        }
    }

    static void Comments(Zip zip, List<Thing> things, string sheet, string part)
    {
        var root = zip.Root(part);
        var authors = root?.Descendants().Where(e => e.Name.LocalName == "author").Select(e => e.Value).ToList() ?? [];
        foreach (var comment in root?.Descendants().Where(e => e.Name.LocalName == "comment") ?? [])
        {
            var facts = Facts(zip, comment, [], "");
            facts.RemoveAll(f => f.Place.EndsWith("@authorId", StringComparison.Ordinal) || f.Place.EndsWith("@shapeId", StringComparison.Ordinal) || f.Place.EndsWith("uid", StringComparison.Ordinal));
            facts.Add(new Fact("author", "", int.TryParse((string?)comment.Attribute("authorId"), out var a) && a < authors.Count ? authors[a] : ""));
            things.Add(new Thing(sheet, "comment", (string?)comment.Attribute("ref") ?? "", facts));
        }
    }

    static void Vml(Zip zip, List<Thing> things, string sheet, string part)
    {
        var relations = zip.Relations(part);
        foreach (var shape in zip.Root(part)?.Elements().Where(e => e.Name.LocalName is "shape" or "rect" or "line" or "oval" or "group" or "roundrect") ?? [])
        {
            var kind = (string?)shape.Elements().FirstOrDefault(e => e.Name.LocalName == "ClientData")?.Attribute("ObjectType") ?? "";
            var facts = Facts(zip, shape, relations, "");
            facts.RemoveAll(f => f.Place.EndsWith("@id", StringComparison.Ordinal) || f.Place.EndsWith("spid", StringComparison.Ordinal) || f.Place.EndsWith("@type", StringComparison.Ordinal));
            things.Add(new Thing(sheet, "vml", kind, facts));
        }
    }

    /// <summary>The attributes and texts below an element by their places, those that name parts by what the parts hold.</summary>
    static List<Fact> Facts(Zip zip, XElement element, List<(string Id, string Type, string Target, bool External)> relations, string kind)
    {
        var facts = new List<Fact>();
        void Walk(XElement e, string place, string about)
        {
            var name = e.Name.LocalName;
            if (name is "extLst" or "ext" && e.Attribute("uri") != null && e.Descendants().All(d => d.Name.LocalName is "ext" or "creationId" or "useLocalDpi" or "extLst"))
                return;
            about = name switch
            {
                "from" or "to" or "pos" or "Anchor" => "anchor",
                "ext" or "xfrm" when e.Attribute("uri") == null => "size",
                "prstGeom" or "custGeom" or "path" => "outline",
                "ln" or "stroke" => "line",
                "solidFill" or "gradFill" or "noFill" or "pattFill" or "fill" or "grpFill" when about is not ("line" or "effects" or "text") => "fill",
                "effectLst" or "scene3d" or "sp3d" or "shadow" => "effects",
                "txBody" or "text" or "textbox" => "text",
                "style" or "lnRef" => "style",
                "blipFill" or "blip" or "imagedata" => "picture",
                "clientData" => "sheet",
                "cNvPr" => "name",
                _ => about,
            };
            var before = place.Length == 0 ? name : $"{place}/{name}";
            var same = e.ElementsBeforeSelf(e.Name).Count();
            if (place.Length > 0 && same > 0)
                before += $"[{same}]";
            if (!e.HasElements && !e.HasAttributes && e.Value.Length == 0)
                facts.Add(new Fact(about, before, ""));
            foreach (var attribute in e.Attributes().Where(a => !a.IsNamespaceDeclaration).OrderBy(a => a.Name.LocalName, StringComparer.Ordinal))
            {
                // Whether Excel says that a text runs from left to right depends on what it opened before (measured: the same file both ways).
                var value = attribute.Value.Replace(";direction:ltr", "", StringComparison.Ordinal);
                if (attribute.Name.LocalName is "shapeId" or "idmap" || name == "cNvPr" && attribute.Name.LocalName == "id")
                    continue;
                if (attribute.Name.Namespace == R || attribute.Name.LocalName == "relid")
                    value = relations.FirstOrDefault(r => r.Id == value) is { Target: not null } link ? link.External ? link.Target : link.Type is "image" or "oleObject" or "package" ? Hash(zip, link.Target) : link.Type : "?";
                facts.Add(new Fact(about, $"{before}@{attribute.Name.LocalName}", value));
            }
            if (!e.HasElements && e.Value.Length > 0)
                facts.Add(new Fact(about, before, e.Value.Trim()));
            foreach (var child in e.Elements())
                Walk(child, before, about);
        }
        Walk(element, "", kind.Length > 0 ? kind : "object");
        return facts;
    }
}
