using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate;

namespace XlsxCheck.Checks;

/// <summary>What Word and PowerPoint open no file with, each found with files of LibreOffice they refused: none of it stands in what is made of OpenDocument.</summary>
partial class OdfOfficeSteps
{
    static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main", A = "http://schemas.openxmlformats.org/drawingml/2006/main", P = "http://schemas.openxmlformats.org/presentationml/2006/main",
        R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    void Opens()
    {
        const string link = "xlink:type=\"simple\" xlink:show=\"embed\" xlink:actuate=\"onLoad\"";
        static string Stands(double x, double y, double width, double height) => string.Create(CultureInfo.InvariantCulture, $"v:x=\"{x}cm\" v:y=\"{y}cm\" v:width=\"{width}cm\" v:height=\"{height}cm\"");
        static string Page(string shapes) => $"<d:page d:name=\"p\" d:master-page-name=\"Standard\">{shapes}</d:page>";
        static byte[] Slides(string shapes, string size = "f:page-width=\"10cm\" f:page-height=\"8cm\" f:margin=\"0cm\"") => OdfPaintSteps.Whole("presentation", $"<o:presentation>{Page(shapes)}</o:presentation>", size: size);

        // A drawing of six meters by five: PowerPoint has fifty-six inches at most, the engine shows all of it.
        Taken("a page of six by five meters", OdfPaintSteps.Whole("graphics", $"<o:drawing>{Page($"<d:rect {Stands(590, 490, 5, 5)}/>")}</o:drawing>", size: "f:page-width=\"600cm\" f:page-height=\"500cm\" f:margin=\"0cm\""), ".fodg",
            file => $"{Xml(file, "ppt/presentation.xml").Element(P + "sldSz")!.Attribute("cx")!.Value} {View(file)}", "51206400 17008 x 14173");
        Taken("a page of a centimeter", Slides("", "f:page-width=\"1cm\" f:page-height=\"1cm\" f:margin=\"0cm\""), ".fodp", file => $"{Xml(file, "ppt/presentation.xml").Element(P + "sldSz")!.Attribute("cx")!.Value} {View(file)}", "914400 28 x 28");

        // Shapes beyond what 32 bits say, on their own and in a group.
        Taken("shapes sixty meters away", Slides($"<d:rect {Stands(2139324.7, 1, 1, 1)}/><d:g><d:rect {Stands(-7000, 1, 1, 1)}/><d:rect {Stands(1, 1, 9000, 1)}/></d:g>"), ".fodp",
            file => string.Join(' ', Xml(file, "ppt/slides/slide1.xml").Descendants(P + "sp").Elements(P + "spPr").Elements(A + "xfrm").Select(x => $"{x.Element(A + "off")!.Attribute("x")!.Value}+{x.Element(A + "ext")!.Attribute("cx")!.Value}")),
            "2147483647+360000 -2147483648+360000 360000+2147483647");
        Taken("a frame sixty meters away", OdfPaintSteps.Whole("text", $"<o:text><x:p>a<d:rect x:anchor-type=\"paragraph\" d:style-name=\"g\" {Stands(9000, 1, 1, 1)}/><d:rect x:anchor-type=\"paragraph\" d:style-name=\"g\" {Stands(0, 1, 9000, 1)}/></x:p></o:text>",
            "<s:style s:name=\"g\" s:family=\"graphic\"><s:graphic-properties s:run-through=\"foreground\" s:wrap=\"run-through\" s:horizontal-pos=\"from-left\" s:horizontal-rel=\"page\" s:vertical-pos=\"from-top\" s:vertical-rel=\"page\"/></s:style>"), ".fodt",
            file => string.Join(' ', Xml(file, "word/document.xml").Descendants().Where(e => e.Name.LocalName is "posOffset" or "extent").Select(e => (string?)e.Attribute("cx") ?? e.Value)), "3240000 360000 360000 0 360000 2147483647");

        // Connectors with a way PowerPoint has no kind of: curves of one bow, and ways around corners that are not at right angles. Those it has stay connectors.
        const string boxes = "<d:rect d:id=\"a\" v:x=\"1cm\" v:y=\"4cm\" v:width=\"2cm\" v:height=\"2cm\"/><d:rect d:id=\"b\" v:x=\"6cm\" v:y=\"1cm\" v:width=\"2cm\" v:height=\"2cm\"/>";
        static string Connector(string kind, string ends, string way) => $"<d:connector d:type=\"{kind}\" {ends} d:start-shape=\"a\" d:end-shape=\"b\" v:d=\"{way}\"/>";
        static string Kinds(byte[] file) => string.Join(' ', Xml(file, "ppt/slides/slide1.xml").Descendants(P + "spTree").Elements().Skip(4)
            .Select(e => e.Name.LocalName + ":" + (e.Descendants(A + "prstGeom").FirstOrDefault()?.Attribute("prst")?.Value ?? "way") + e.Descendants(A + "stCxn").Count() + e.Descendants(A + "endCxn").Count()));
        Taken("connectors", Slides(boxes + Connector("curve", "v:x1=\"2cm\" v:y1=\"4cm\" v:x2=\"6cm\" v:y2=\"2cm\"", "M2000 4000c0-1333 1333-2000 4000-2000") + Connector("lines", "v:x1=\"3cm\" v:y1=\"5cm\" v:x2=\"6cm\" v:y2=\"2cm\"", "M3000 5000h500l1500-3000h1000")
            + Connector("standard", "v:x1=\"3cm\" v:y1=\"5cm\" v:x2=\"6cm\" v:y2=\"2cm\"", "M3000 5000h1500v-3000h1500") + Connector("line", "v:x1=\"3cm\" v:y1=\"5cm\" v:x2=\"6cm\" v:y2=\"2cm\"", "M3000 5000l3000-3000")), ".fodp", Kinds,
            "sp:way00 sp:way00 cxnSp:bentConnector311 cxnSp:straightConnector111");

        // A solid said to be a film, one that is a film, and a sound.
        static string Plugin(string file, string type) => $"<d:frame {Stands(1, 1, 3, 3)}><d:plugin xlink:href=\"{file}\" {link} d:mime-type=\"{type}\"/><d:image><o:binary-data>{Convert.ToBase64String(OdfPaintSteps.Quarters())}</o:binary-data></d:image></d:frame>";
        var media = Package("presentation", $"<o:presentation>{Page(Plugin("Media/duck.json", "model/vnd.gltf+json") + Plugin("Media/a.webm", "application/vnd.sun.star.media") + Plugin("Media/b.wav", "application/vnd.sun.star.media"))}</o:presentation>",
            ("Media/duck.json", "{}"u8.ToArray()), ("Media/a.webm", "abc"u8.ToArray()), ("Media/b.wav", "RIFF"u8.ToArray()));
        Taken("a solid, a film and a sound", media, ".odp", file => string.Join(' ', Xml(file, "ppt/slides/slide1.xml").Descendants(P + "pic").Select(p => p.Descendants().FirstOrDefault(e => e.Name.LocalName.EndsWith("File", StringComparison.Ordinal))?.Name.LocalName ?? "picture")),
            "picture videoFile audioFile");

        // A chart and sheets in frames of their own: each has its own file, and the sheets stay what they are.
        const string chart = "<o:chart xmlns:chart=\"urn:oasis:names:tc:opendocument:xmlns:chart:1.0\"><chart:chart chart:class=\"chart:bar\" v:width=\"4cm\" v:height=\"3cm\"><chart:plot-area><chart:axis chart:dimension=\"x\"/><chart:axis chart:dimension=\"y\"/>"
            + "<chart:series chart:values-cell-range-address=\"local-table.B2:local-table.B2\"><chart:data-point/></chart:series></chart:plot-area><t:table t:name=\"local-table\"><t:table-header-rows><t:table-row><t:table-cell/><t:table-cell/></t:table-row></t:table-header-rows>"
            + "<t:table-rows><t:table-row><t:table-cell/><t:table-cell o:value-type=\"float\" o:value=\"4\"><x:p>4</x:p></t:table-cell></t:table-row></t:table-rows></t:table></chart:chart></o:chart>";
        const string sheets = "<o:spreadsheet><t:table t:name=\"Kept\"><t:table-row><t:table-cell o:value-type=\"float\" o:value=\"7\"><x:p>7</x:p></t:table-cell></t:table-row></t:table></o:spreadsheet>";
        (string, byte[])[] objects = [("Object 1/content.xml", Content("spreadsheet", sheets)), ("Object 2/content.xml", Content("chart", chart))];
        var framed = $"<d:frame {{a}} {Stands(0, 0, 4, 3)}><d:object xlink:href=\"./Object 1\" {link}/><d:image><o:binary-data>{Convert.ToBase64String(OdfPaintSteps.Quarters())}</o:binary-data></d:image></d:frame><d:frame {{a}} {Stands(5, 0, 4, 3)}><d:object xlink:href=\"./Object 2\" {link}/></d:frame>";
        static string Books(byte[] file)
        {
            using var package = new ZipArchive(new MemoryStream(file));
            return string.Join(' ', package.Entries.Where(e => e.FullName.EndsWith(".xlsx", StringComparison.Ordinal)).Select(e =>
            {
                using var held = new MemoryStream();
                using (var from = e.Open())
                    from.CopyTo(held);
                using var book = Workbook.Open(held.ToArray());
                return book.Sheets[0].Name;
            }).Order(StringComparer.Ordinal));
        }
        Taken("sheets and a chart on a slide", Package("presentation", $"<o:presentation>{Page(framed.Replace("{a}", "", StringComparison.Ordinal))}</o:presentation>", objects), ".odp", Books, "Kept Sheet1");
        Taken("sheets and a chart in a text", Package("text", $"<o:text><x:p>{framed.Replace("{a}", "x:anchor-type=\"as-char\"", StringComparison.Ordinal)}</x:p></o:text>", objects), ".odt", Books, "Kept Sheet1");

        // The sign of a list that is a drawing.
        const string svg = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"10\" height=\"10\"><rect width=\"10\" height=\"10\" fill=\"#f00\"/></svg>";
        Taken("a drawing as the sign of a list", OdfPaintSteps.Whole("text", "<o:text><x:list x:style-name=\"L\"><x:list-item><x:p>a</x:p></x:list-item></x:list></o:text>",
            $"<x:list-style s:name=\"L\"><x:list-level-style-image x:level=\"1\"><s:list-level-properties x:min-label-width=\"1cm\" f:width=\"0.5cm\" f:height=\"0.5cm\"/><o:binary-data>{Convert.ToBase64String(Encoding.UTF8.GetBytes(svg))}</o:binary-data></x:list-level-style-image></x:list-style>"),
            ".fodt", file => string.Join(' ', Xml(file, "word/numbering.xml").Elements(W + "numPicBullet").Elements().Select(e => e.Name.LocalName)), "drawing");

        // A picture behind the paragraphs of a named style, in the text and in a header.
        var picture = $"<d:fill-image d:name=\"F\"><o:binary-data>{Convert.ToBase64String(OdfPaintSteps.Quarters())}</o:binary-data></d:fill-image>"
            + "<s:style s:name=\"B\" s:family=\"paragraph\"><loext:graphic-properties d:fill=\"bitmap\" d:fill-image-name=\"F\" s:repeat=\"stretch\"/><s:paragraph-properties f:background-color=\"#808080\"/></s:style>";
        Taken("a picture behind the paragraphs of a style", OdfPaintSteps.Whole("text", "<o:text><x:p x:style-name=\"B\">a</x:p></o:text>", common: picture, master: "><s:header><x:p x:style-name=\"B\">b</x:p></s:header></s:master-page><s:master-page s:name=\"Other\" s:page-layout-name=\"PM\""),
            ".fodt", file => string.Join(' ', Xml(file, "word/styles.xml").Descendants().Where(e => e.Name.LocalName == "blip").Select(e => string.Join(',', e.Attributes().Select(a => a.Name.NamespaceName == R.NamespaceName ? "r" : "own")))), "own");

        // More styles than Word takes: those in use stay, with the ones they stand on.
        var many = string.Concat(Enumerable.Range(0, 5000).Select(i => $"<s:style s:name=\"s{i}\" s:family=\"{(i % 2 == 0 ? "text" : "paragraph")}\"{(i == 4998 ? " s:parent-style-name=\"s4996\"" : "")}><s:text-properties f:font-size=\"{10 + i % 7}pt\"/></s:style>"));
        Taken("five thousand styles", OdfPaintSteps.Whole("text", "<o:text><x:p x:style-name=\"s4999\"><x:span x:style-name=\"s4998\">a</x:span></x:p></o:text>", common: many), ".fodt", file =>
        {
            var styles = Xml(file, "word/styles.xml").Elements(W + "style").ToList();
            return $"{styles.Count} {string.Join(' ', styles.Select(s => (string)s.Attribute(W + "styleId")!).Where(i => i is "S0" or "S1" or "S4994" or "S4996" or "S4997" or "S4998" or "S4999"))}";
        }, "4091 S1 S4997 S4999 S0 S4996 S4998");
    }

    /// <summary>A file of OpenDocument saved as Office's: nothing in it that Office opens no file with, and what else is looked for.</summary>
    void Taken(string what, byte[] file, string ending, Func<byte[], string> looks, string wanted)
    {
        var made = ending is ".fodt" or ".odt" ? Document(file) : Deck(file);
        File.WriteAllBytes(Path.Combine(at, "taken" + (ending is ".fodt" or ".odt" ? ".docx" : ".pptx")), made);
        Is("For Office, " + what, wanted + " |", looks(made) + " |" + string.Concat(OfficeFaults.Of(made).Select(f => " " + f)));

        static byte[] Document(byte[] file)
        {
            using var document = WordDocument.Open(file);
            return document.ToArray(WordFormat.OpenXml);
        }
        static byte[] Deck(byte[] file)
        {
            using var document = PresentationDocument.Open(file);
            return document.ToArray(PresentationFormat.OpenXml);
        }
    }

    string View(byte[] file)
    {
        var path = Path.Combine(at, "view.pptx");
        File.WriteAllBytes(path, file);
        var scene = PptxConverter.ToScenes(path)[0];
        return $"{scene.Width:0} x {scene.Height:0}";
    }

    static XElement Xml(byte[] file, string part) => XElement.Parse(Part(file, part));

    /// <summary>A package of OpenDocument with a content and other files.</summary>
    static byte[] Package(string type, string body, params (string Name, byte[] Bytes)[] files)
    {
        using var kept = new MemoryStream();
        using (var package = new ZipArchive(kept, ZipArchiveMode.Create, leaveOpen: true))
        {
            var manifest = string.Concat(files.Select(f => $"<m:file-entry m:full-path=\"{f.Name}\" m:media-type=\"\"/>"));
            foreach (var (name, bytes) in files.Where(f => f.Name.EndsWith("/content.xml", StringComparison.Ordinal)))
                manifest += $"<m:file-entry m:full-path=\"{name[..^11]}\" m:media-type=\"{XElement.Load(new MemoryStream(bytes)).Attributes().First(a => a.Name.LocalName == "mimetype").Value}\"/>";
            foreach (var (name, bytes) in new[] { ("mimetype", Encoding.ASCII.GetBytes("application/vnd.oasis.opendocument." + type)), ("content.xml", Content(type, body)),
                ("META-INF/manifest.xml", Encoding.UTF8.GetBytes($"<m:manifest xmlns:m=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\"><m:file-entry m:full-path=\"/\" m:media-type=\"application/vnd.oasis.opendocument.{type}\"/><m:file-entry m:full-path=\"content.xml\" m:media-type=\"text/xml\"/>{manifest}</m:manifest>")) }
                .Concat(files))
            {
                using var into = package.CreateEntry(name, name == "mimetype" ? CompressionLevel.NoCompression : CompressionLevel.Fastest).Open();
                into.Write(bytes);
            }
        }
        return kept.ToArray();
    }

    static byte[] Content(string type, string body) => Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(OdfPaintSteps.Whole(type, body))
        .Replace("<office:document ", "<office:document-content ", StringComparison.Ordinal).Replace("</office:document>", "</office:document-content>", StringComparison.Ordinal));
}

/// <summary>What Word and PowerPoint open no file with, as far as it was met with files made of OpenDocument (each measured with files of our own).</summary>
static class OfficeFaults
{
    static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main", A = "http://schemas.openxmlformats.org/drawingml/2006/main", P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    const string Relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public static List<string> Of(byte[] file)
    {
        var faults = new List<string>();
        using var package = new ZipArchive(new MemoryStream(file));
        var held = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in package.Entries.Where(e => e.FullName.EndsWith(".xml", StringComparison.Ordinal) && !e.FullName.StartsWith('[')))
        {
            var root = Read(entry);
            var folder = Path.GetDirectoryName(entry.FullName)!.Replace('\\', '/');
            var relations = package.GetEntry($"{folder}/_rels/{entry.Name}.rels".TrimStart('/')) is { } said ? Read(said).Elements().ToList() : [];
            var ids = relations.Select(r => (string?)r.Attribute("Id")).ToHashSet();
            foreach (var named in root.Descendants().Attributes().Where(a => a.Name.NamespaceName == Relations && a.Value.Length > 0 && !ids.Contains(a.Value)))
                faults.Add($"{entry.Name}: {named.Name.LocalName} {named.Value} names nothing");
            foreach (var relation in relations)
            {
                var (target, kind) = ((string?)relation.Attribute("Target") ?? "", ((string?)relation.Attribute("Type") ?? "").Split('/')[^1]);
                if (target.Contains("embeddings/", StringComparison.Ordinal) && !held.TryAdd(target, entry.Name))
                    faults.Add($"{entry.Name} shares {target} with {held[target]}");
                if (kind == "video" && Path.GetExtension(target) is ".json" or ".gltf" or ".glb")
                    faults.Add($"{entry.Name}: {target} is no film");
                if (entry.Name == "numbering.xml" && target.EndsWith(".svg", StringComparison.Ordinal) && root.Descendants().Any(e => e.Name.LocalName == "imagedata" && e.Attributes().Any(a => a.Value == (string?)relation.Attribute("Id"))))
                    faults.Add("numbering.xml: a drawing in the older form");
            }
            faults.AddRange(root.Descendants(P + "cxnSp").Where(c => c.Element(P + "spPr")?.Element(A + "custGeom") != null).Select(_ => $"{entry.Name}: a connector with a way of its own"));
            faults.AddRange(root.Descendants().Where(e => e.Name.LocalName is "off" or "ext" or "chOff" or "chExt" or "extent" or "effectExtent").Attributes().Where(a => long.TryParse(a.Value, out var n) && n != (int)n).Select(a => $"{entry.Name}: {a.Name.LocalName} {a.Value}"));
            faults.AddRange(root.Descendants().Where(e => e.Name.LocalName == "posOffset" && long.TryParse(e.Value, out var n) && n != (int)n).Select(e => $"{entry.Name}: posOffset {e.Value}"));
            faults.AddRange(root.Descendants(P + "sldSz").Attributes().Where(a => a.Name.NamespaceName.Length == 0 && long.TryParse(a.Value, out var n) && n is < 914400 or > 51206400).Select(a => $"{entry.Name}: a slide of {a.Value}"));
            faults.AddRange(root.Descendants(W + "tbl").Concat(root.Descendants(W + "tr")).Elements(W + "r").Select(_ => $"{entry.Name}: letters in a table beside its cells"));
            if (root.Elements(W + "style").Count() is > 4091 and var count)
                faults.Add($"{entry.Name}: {count} styles");
        }
        return faults;

        static XElement Read(ZipArchiveEntry entry)
        {
            using var from = entry.Open();
            return XElement.Load(from);
        }
    }
}
