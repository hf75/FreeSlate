using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Odf;

namespace FreeSlate.Xlsx.Ods;

// The workbook package an OpenDocument spreadsheet becomes: its parts written from what was read.
sealed partial class OdsReader
{
    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string RelationshipsNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>The parts of the package by name, in the order they are written.</summary>
    readonly List<(string Name, byte[] Bytes)> parts = [];
    readonly List<(string Part, string Type)> overrides = [];

    byte[] Package(OdsSettings settings)
    {
        // The default font: what columns are measured in and what rows are high without a height of their own.
        var defaultText = styles.Resolved(formats.DefaultStyle, "text");
        var family = OdsCellFormats.FontName(defaultText) ?? formats.UsualFont;
        var size = OdsUnits.Points(defaultText.GetValueOrDefault("fo:font-size")) ?? formats.UsualSize;
        var kind = defaultText.GetValueOrDefault("style:font-family-generic") switch { "roman" => 1, "swiss" => 2, "modern" => 3, "script" => 4, "decorative" => 5, _ => 0 };
        var digit = fonts.Measurer.Font(family, kind, size, false, false).DigitWidth;
        var layout = new SheetLayout(digit, DefaultRowHeight(family, size));

        var active = settings.ActiveTable is { } activeName ? sheets.FindIndex(s => s.Source == activeName) : 0;
        if (active < 0 || sheets[active].Hidden)
            active = Math.Max(0, sheets.FindIndex(s => !s.Hidden));
        var sheetParts = new List<string>();
        for (var i = 0; i < sheets.Count; i++)
        {
            var name = $"xl/worksheets/sheet{i + 1}.xml";
            sheetParts.Add(name);
            parts.Add((name, Sheet(sheets[i], i, i == active, settings, layout)));
            overrides.Add(("/" + name, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"));
        }
        parts.Add(("xl/workbook.xml", Workbook(active, settings)));
        overrides.Add(("/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"));
        var relationships = new StringBuilder(XmlOut.Declaration).Append($"<Relationships xmlns=\"{PackageRelationships}\">");
        for (var i = 0; i < sheets.Count; i++)
            relationships.Append($"<Relationship Id=\"rId{i + 1}\" Type=\"{RelationshipsNs}/worksheet\" Target=\"worksheets/sheet{i + 1}.xml\"/>");
        var next = sheets.Count + 1;
        relationships.Append($"<Relationship Id=\"rId{next++}\" Type=\"{RelationshipsNs}/styles\" Target=\"styles.xml\"/>");
        if (strings.Count > 0)
            relationships.Append($"<Relationship Id=\"rId{next++}\" Type=\"{RelationshipsNs}/sharedStrings\" Target=\"sharedStrings.xml\"/>");
        Files(relationships, FirstFile);
        relationships.Append("</Relationships>");
        parts.Add(("xl/_rels/workbook.xml.rels", Encoding.UTF8.GetBytes(relationships.ToString())));
        parts.Add(("xl/styles.xml", xlsx.Part()));
        overrides.Add(("/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"));
        if (strings.Count > 0)
        {
            parts.Add(("xl/sharedStrings.xml", strings.Part()));
            overrides.Add(("/xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"));
        }
        Properties();

        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            var types = new StringBuilder(XmlOut.Declaration)
                .Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">")
                .Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>")
                .Append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>")
                .Append("<Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>");
            foreach (var extension in parts.Select(p => Path.GetExtension(p.Name).TrimStart('.').ToLowerInvariant()).Distinct().Where(e => MediaTypes.ContainsKey(e)))
                types.Append($"<Default Extension=\"{extension}\" ContentType=\"{MediaTypes[extension]}\"/>");
            foreach (var (part, type) in overrides)
                types.Append($"<Override PartName=\"{part}\" ContentType=\"{type}\"/>");
            types.Append("</Types>");
            Entry(zip, "[Content_Types].xml", Encoding.UTF8.GetBytes(types.ToString()));
            Entry(zip, "_rels/.rels", Encoding.UTF8.GetBytes(XmlOut.Declaration + $"<Relationships xmlns=\"{PackageRelationships}\">"
                + $"<Relationship Id=\"rId3\" Type=\"{RelationshipsNs}/extended-properties\" Target=\"docProps/app.xml\"/>"
                + (parts.Any(p => p.Name == "docProps/custom.xml") ? $"<Relationship Id=\"rId4\" Type=\"{RelationshipsNs}/custom-properties\" Target=\"docProps/custom.xml\"/>" : "")
                + "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/>"
                + $"<Relationship Id=\"rId1\" Type=\"{RelationshipsNs}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"));
            foreach (var (name, bytes) in parts)
                Entry(zip, name, bytes);
        }
        return buffer.ToArray();

        static void Entry(ZipArchive zip, string name, byte[] bytes)
        {
            using var stream = zip.CreateEntry(name, CompressionLevel.Optimal).Open();
            stream.Write(bytes);
        }
    }

    static readonly Dictionary<string, string> MediaTypes = new(StringComparer.Ordinal)
    {
        ["png"] = "image/png",
        ["jpeg"] = "image/jpeg",
        ["jpg"] = "image/jpeg",
        ["gif"] = "image/gif",
        ["bmp"] = "image/bmp",
        ["emf"] = "image/x-emf",
        ["wmf"] = "image/x-wmf",
        ["svg"] = "image/svg+xml",
        ["tif"] = "image/tiff",
        ["tiff"] = "image/tiff",
    };

    /// <summary>The height Excel gives rows of a font where they have none of their own, in points.</summary>
    /// <summary>
    /// The height Excel gives rows of the default font that fit their text, in points on its grid of pixels: the
    /// font's height and two pixels (measured: Arial and Liberation Sans 10, 11 and 12 points 17, 19 and 20 pixels;
    /// Calibri and Aptos Narrow 11 and 12 points 20 and 21; Clear Sans 8 points 15; Comic Sans MS 16 points 32).
    /// </summary>
    static double DefaultRowHeight(string family, double size)
    {
        var height = family.ToLowerInvariant() switch
        {
            "arial" or "liberation sans" or "arimo" or "albany" or "helvetica" or "dejavu sans" or "verdana" or "tahoma" => 1.15,
            "calibri" or "carlito" or "aptos" or "aptos narrow" => 1.2,
            "comic sans ms" => 1.39,
            _ => 1.22,
        };
        var pixels = (int)Math.Round(size * 96 / 72 * height, MidpointRounding.AwayFromZero) + 2;
        return Math.Min(pixels * 0.75, 409.5);
    }

    /// <summary>The number the ids of the relationships to other files begin with, behind those of the sheets, the styles and the texts.</summary>
    int FirstFile => sheets.Count + 3;

    /// <summary>What a sheet's columns and rows are measured with: the default font's widest digit, the default row height.</summary>
    sealed record SheetLayout(int Digit, double RowHeight);

    byte[] Workbook(int active, OdsSettings settings)
    {
        var xml = new StringBuilder(XmlOut.Declaration)
            .Append($"<workbook xmlns=\"{Main}\" xmlns:r=\"{RelationshipsNs}\">");
        if (settings.Document.GetValueOrDefault("LoadReadonly") == "true")
            xml.Append("<fileSharing readOnlyRecommended=\"1\"/>");
        if (Date1904)
            xml.Append("<workbookPr date1904=\"1\"/>");
        xml.Append("<bookViews><workbookView");
        if (active > 0)
            xml.Append(" activeTab=\"").Append(active.ToString(CultureInfo.InvariantCulture)).Append('"');
        xml.Append("/></bookViews><sheets>");
        for (var i = 0; i < sheets.Count; i++)
        {
            xml.Append("<sheet name=\"").Append(XmlOut.Escape(sheets[i].Name, attribute: true)).Append("\" sheetId=\"").Append((i + 1).ToString(CultureInfo.InvariantCulture)).Append('"');
            if (sheets[i].Hidden)
                xml.Append(" state=\"hidden\"");
            xml.Append(" r:id=\"rId").Append((i + 1).ToString(CultureInfo.InvariantCulture)).Append("\"/>");
        }
        xml.Append("</sheets>");
        var defined = DefinedNames();
        if (files.Count > 0)
            xml.Append("<externalReferences>").AppendJoin("", files.Select((_, i) => $"<externalReference r:id=\"rId{FirstFile + i}\"/>")).Append("</externalReferences>");
        if (defined.Count > 0)
        {
            xml.Append("<definedNames>");
            foreach (var (name, sheet, formula, hidden) in defined)
            {
                xml.Append("<definedName name=\"").Append(XmlOut.Escape(name, attribute: true)).Append('"');
                if (hidden)
                    xml.Append(" hidden=\"1\"");
                if (sheet >= 0)
                    xml.Append(" localSheetId=\"").Append(sheet.ToString(CultureInfo.InvariantCulture)).Append('"');
                xml.Append('>').Append(XmlOut.Escape(formula, attribute: false)).Append("</definedName>");
            }
            xml.Append("</definedNames>");
        }
        xml.Append("<calcPr calcId=\"0\"");
        // LibreOffice says this in its own settings.
        if (settings.Document.GetValueOrDefault("AutoCalculate") == "false")
            xml.Append(" calcMode=\"manual\"");
        if (asShown)
            xml.Append(" fullPrecision=\"0\"");
        if (iteration != null)
        {
            if ((string?)iteration.Attribute(OdsNs.XTable + "status") == "enable")
                xml.Append(" iterate=\"1\"");
            if (Whole((string?)iteration.Attribute(OdsNs.XTable + "steps")) is { } steps and not (0 or 100))
                xml.Append(" iterateCount=\"").Append(Math.Min(steps, 32767).ToString(CultureInfo.InvariantCulture)).Append('"');
            if (double.TryParse((string?)iteration.Attribute(OdsNs.XTable + "maximum-difference"), NumberStyles.Float, CultureInfo.InvariantCulture, out var change) && double.IsFinite(change) && change >= 0 && change != 0.001)
                xml.Append(" iterateDelta=\"").Append(Number(change)).Append('"');
        }
        xml.Append("/></workbook>");
        return Encoding.UTF8.GetBytes(xml.ToString());
    }

    /// <summary>The defined names in the order Excel writes them: by name, the workbook's before a sheet's of the same name.</summary>
    List<(string Name, int Sheet, string Formula, bool Hidden)> DefinedNames()
    {
        var list = new List<(string Name, int Sheet, string Formula, bool Hidden)>();
        var known = new HashSet<(int, string)>();
        foreach (var name in names)
        {
            var sheet = name.Sheet == null ? -1 : sheets.IndexOf(name.Sheet);
            // The names Excel has a use for itself it writes without their prefix here (measured: Print_Area is _xlnm.Print_Area).
            var called = Array.Exists(BuiltIn, b => b.Equals(name.Name, StringComparison.OrdinalIgnoreCase)) ? "_xlnm." + name.Name : Formulas.FormulaParser.Filed(Openable.Name(name.Name));
            if (OdsFormulas.Read(name.Formula, renamed, files: FileOf) is { } formula && known.Add((sheet, called.ToUpperInvariant())))
                list.Add((called, sheet, OdsFormulas.Anywhere(formula, name.Base), name.Hidden));
        }
        list.Sort((a, b) =>
        {
            var byName = string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase);
            return byName != 0 ? byName : a.Sheet.CompareTo(b.Sheet);
        });
        return list;
    }

    static readonly string[] BuiltIn = ["Print_Area", "Print_Titles", "Criteria", "Extract", "Database", "Consolidate_Area", "Sheet_Title"];

    /// <summary>The document's properties: title, subject, author, dates (docProps/core.xml), and the application's (docProps/app.xml).</summary>
    void Properties()
    {
        var core = new StringBuilder(XmlOut.Declaration)
            .Append("<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" ")
            .Append("xmlns:dcterms=\"http://purl.org/dc/terms/\" xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">");
        var program = new StringBuilder();
        if (package.TryRead("meta.xml") is { } meta)
        {
            try
            {
                using var reader = OdfPackage.Reader(meta);
                var root = XDocument.Load(reader).Root?.Element(OdsNs.XOffice + "meta");
                string? Text(XNamespace ns, string name) => root?.Element(ns + name)?.Value is { Length: > 0 } value ? value : null;
                // This engine's own words for what OpenDocument has none for.
                string[] ours = Ours ? ["Category", "Company", "Manager"] : [];
                string? Named(string name) => ours.Contains(name) ? root?.Elements(OdsNs.XMeta + "user-defined").FirstOrDefault(p => (string?)p.Attribute(OdsNs.XMeta + "name") == name)?.Value : null;
                void Add(string element, string? value, string? attributes = null)
                {
                    if (value != null)
                        core.Append('<').Append(element).Append(attributes).Append('>').Append(XmlOut.Escape(value, attribute: false)).Append("</").Append(element).Append('>');
                }
                Add("dc:title", Text(OdsNs.XDc, "title"));
                Add("dc:subject", Text(OdsNs.XDc, "subject"));
                Add("dc:creator", Text(OdsNs.XMeta, "initial-creator"));
                var keywords = root?.Elements(OdsNs.XMeta + "keyword").Select(k => k.Value).Where(k => k.Length > 0).ToList();
                // Excel joins its words with blanks (measured), all others with commas.
                Add("cp:keywords", keywords is { Count: > 0 } ? string.Join(ByExcel ? " " : ", ", keywords) : null);
                Add("dc:description", Text(OdsNs.XDc, "description"));
                Add("cp:lastModifiedBy", Text(OdsNs.XDc, "creator"));
                Add("cp:revision", Text(OdsNs.XMeta, "editing-cycles"));
                Add("cp:lastPrinted", Date(Text(OdsNs.XMeta, "print-date")));
                Add("dcterms:created", Date(Text(OdsNs.XMeta, "creation-date")), " xsi:type=\"dcterms:W3CDTF\"");
                Add("dcterms:modified", Date(Text(OdsNs.XDc, "date")), " xsi:type=\"dcterms:W3CDTF\"");
                Add("cp:category", Named("Category"));
                Add("dc:language", Text(OdsNs.XDc, "language"));
                if (OdfUnits.Seconds(Text(OdsNs.XMeta, "editing-duration")) is > 0 and < 1e10 and var seconds)
                    program.Append("<TotalTime>").Append(((long)Math.Round(seconds / 60)).ToString(CultureInfo.InvariantCulture)).Append("</TotalTime>");
                foreach (var name in new[] { "Manager", "Company" })
                {
                    if (Named(name) is { } value)
                        program.Append('<').Append(name).Append('>').Append(XmlOut.Escape(value, attribute: false)).Append("</").Append(name).Append('>');
                }
                if (OdfProperties.Own(root, ours) is { } own)
                {
                    parts.Add(("docProps/custom.xml", PackageParts.Bytes(new XDocument(own))));
                    overrides.Add(("/docProps/custom.xml", OdfProperties.CustomType));
                }
            }
            catch (System.Xml.XmlException)
            {
            }
        }
        core.Append("</cp:coreProperties>");
        parts.Add(("docProps/core.xml", Encoding.UTF8.GetBytes(core.ToString())));
        overrides.Add(("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"));
        var app = new StringBuilder(XmlOut.Declaration)
            .Append("<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">")
            .Append("<Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>")
            .Append("<TitlesOfParts><vt:vector size=\"").Append(sheets.Count.ToString(CultureInfo.InvariantCulture)).Append("\" baseType=\"lpstr\">");
        foreach (var sheet in sheets)
            app.Append("<vt:lpstr>").Append(XmlOut.Escape(sheet.Name, attribute: false)).Append("</vt:lpstr>");
        app.Append("</vt:vector></TitlesOfParts>").Append(program).Append("<LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0300</AppVersion></Properties>");
        parts.Add(("docProps/app.xml", Encoding.UTF8.GetBytes(app.ToString())));
        overrides.Add(("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml"));
    }

    /// <summary>A date of the document's properties as W3C's notation in universal time ("2024-09-18T18:27:00Z").</summary>
    static string? Date(string? text)
    {
        if (text == null || !DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var date))
            return null;
        return date.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
    }
}
