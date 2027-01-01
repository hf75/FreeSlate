using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Fonts;
using FreeSlate.Pdf;
using FreeSlate.Rendering;
using FreeSlate.Skia;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;
using SkiaSharp;

namespace XlsxCheck.Checks;

/// <summary>
/// Letters of a variable font as pictures and PDF files show them, in documents, slides and workbooks: its regular instance, its bold (the
/// weight axis at 700) and an instance with a name of its own ("Probe Light"). The font is made here: its H is an upright bar a tenth of
/// the size wide, 0.05 at the weight 300 and 0.3 at 700.
/// </summary>
public sealed class VariableFontSteps : SmallSteps
{
    public override string Name => "variablefonts";

    // ---------------------------------------------------------------- the font

    static byte[] Joined(params object[] parts)
    {
        var bytes = new List<byte>();
        foreach (var part in parts)
        {
            switch (part)
            {
                case byte b: bytes.Add(b); break;
                case short s: bytes.AddRange([(byte)(s >> 8), (byte)s]); break;
                case ushort u: bytes.AddRange([(byte)(u >> 8), (byte)u]); break;
                case int i: bytes.AddRange([(byte)(i >> 24), (byte)(i >> 16), (byte)(i >> 8), (byte)i]); break;
                case string t: bytes.AddRange(Encoding.ASCII.GetBytes(t)); break;
                case byte[] a: bytes.AddRange(a); break;
                case short[] a: bytes.AddRange(Joined([.. a.Cast<object>()])); break;
                default: throw new ArgumentException(part.GetType().Name);
            }
        }
        return [.. bytes];
    }

    static short[] Shorts(params short[] values) => values;

    /// <summary>A TrueType font of 1000 units with an axis of the weight from 300 over 400 to 700; glyph 1 is the H, glyph 2 the space, both 600 wide.</summary>
    static byte[] Font()
    {
        const int one = 0x10000;
        byte[] bar = Joined(Shorts(1, 100, 0, 200, 700, 3, 0), new byte[] { 1, 1, 1, 1 }, Shorts(100, 0, 100, 0), Shorts(0, 700, 0, -700));
        (int Id, string Text)[] names = [(1, "Probe"), (2, "Regular"), (3, "Probe 1.0"), (4, "Probe"), (6, "Probe-Regular"), (256, "Weight"), (257, "Light")];
        var texts = names.Select(n => Encoding.BigEndianUnicode.GetBytes(n.Text)).ToArray();
        // What the axis does to the H: its right edge moves by 200 towards 700 and by -50 towards 300 (points 2 and 3 of the four, four phantom points).
        byte[] Moved(params byte[] right) => [0, 0x81, .. right, 0x83, 0x87];
        var (bold, light) = (Moved(0x41, 0, 200, 0, 200), Moved(0x01, unchecked((byte)-50), unchecked((byte)-50)));
        var tuples = Joined(Shorts(2, 16, (short)bold.Length, unchecked((short)0xA000), 0x4000, (short)light.Length, unchecked((short)0xA000), unchecked((short)0xC000)), bold, light);
        if (tuples.Length % 2 != 0)
            tuples = [.. tuples, 0];
        var tables = new SortedDictionary<string, byte[]>(StringComparer.Ordinal)
        {
            ["head"] = Joined(one, one, 0, 0x5F0F3CF5, Shorts(3, 1000), new byte[16], Shorts(0, 0, 600, 700, 0, 8, 2, 1, 0)),
            ["hhea"] = Joined(one, Shorts(800, -200, 0, 600, 0, 0, 600, 1, 0, 0, 0, 0, 0, 0, 0, 3)),
            ["maxp"] = Joined(one, Shorts(3, 4, 1, 0, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0)),
            ["OS/2"] = Joined(Shorts(4, 600, 400, 5, 0, 650, 600, 0, 75, 650, 600, 0, 350, 50, 300, 0), new byte[10], new byte[16], "NONE", Shorts(0x40, 0x20, 0x48, 800, -200, 0, 800, 200), 1, 0, Shorts(500, 700, 0, 32, 0)),
            ["hmtx"] = Joined(Shorts(600, 0, 600, 100, 600, 0)),
            ["cmap"] = Joined(Shorts(0, 1, 3, 1), 12, Shorts(4, 40, 0, 6, 4, 1, 2, 0x20, 0x48, -1, 0, 0x20, 0x48, -1, 2 - 0x20, 1 - 0x48, 1, 0, 0, 0)),
            ["loca"] = Joined(0, 0, bar.Length, bar.Length),
            ["glyf"] = bar,
            ["name"] = Joined(Shorts(0, (short)names.Length, (short)(6 + 12 * names.Length)),
                Joined([.. names.Select((n, i) => (object)Shorts(3, 1, 0x409, (short)n.Id, (short)texts[i].Length, (short)texts.Take(i).Sum(t => t.Length)))]), Joined([.. texts])),
            ["post"] = Joined(3 * one, 0, Shorts(-100, 50), new byte[20]),
            ["fvar"] = Joined(one, Shorts(16, 2, 1, 20, 1, 8), "wght", 300 * one, 400 * one, 700 * one, Shorts(0, 256), Shorts(257, 0), 300 * one),
            ["gvar"] = Joined(one, Shorts(1, 0), 36, Shorts(3, 1), 36, 0, 0, tuples.Length, tuples.Length, tuples),
        };
        var directory = new List<byte>(Joined(one, Shorts((short)tables.Count, 128, 3, (short)(tables.Count * 16 - 128))));
        var body = new List<byte>();
        foreach (var (tag, table) in tables)
        {
            byte[] padded = [.. table, .. new byte[(4 - table.Length % 4) % 4]];
            var sum = 0u;
            for (var i = 0; i < padded.Length; i += 4)
                sum += BinaryPrimitives.ReadUInt32BigEndian(padded.AsSpan(i));
            directory.AddRange(Joined(tag, unchecked((int)sum), 12 + 16 * tables.Count + body.Count, table.Length));
            body.AddRange(padded);
        }
        return [.. directory, .. body];
    }

    // ---------------------------------------------------------------- files that use it

    internal static byte[] Package(params (string Name, string Text)[] parts)
    {
        using var file = new MemoryStream();
        using (var package = new ZipArchive(file, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, text) in parts)
            {
                using var writer = new StreamWriter(package.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(text);
            }
        }
        return file.ToArray();
    }

    const string Office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    static (string, string) Types(params (string Part, string Kind)[] parts) => ("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" "
        + "ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/>"
        + string.Concat(parts.Select(p => $"<Override PartName=\"/{p.Part}\" ContentType=\"application/vnd.openxmlformats-officedocument.{p.Kind}+xml\"/>")) + "</Types>");

    static (string, string) Relations(string part, params (string Kind, string Target)[] to) => (part, "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
        + string.Concat(to.Select((t, i) => $"<Relationship Id=\"rId{i + 1}\" Type=\"{Office}/{t.Kind}\" Target=\"{t.Target}\"/>")) + "</Relationships>");

    /// <summary>A document whose lines are an H each: regular, bold and light, so many points large.</summary>
    static byte[] Document(int points)
    {
        string Line(string font, string bold) => $"<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\"/>{bold}<w:sz w:val=\"{2 * points}\"/></w:rPr><w:t>H</w:t></w:r></w:p>";
        return Document(Line("Probe", "") + Line("Probe", "<w:b/>") + Line("Probe Light", ""));
    }

    /// <summary>A document of these paragraphs on a small page, of the newest mode: Word joins letters since that of 2010.</summary>
    internal static byte[] Document(string paragraphs)
    {
        const string mode = "<w:settings xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"15\"/></w:compat></w:settings>";
        const string spaces = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\" xmlns:w14=\"http://schemas.microsoft.com/office/word/2010/wordml\"";
        return Package(Types(("word/document.xml", "wordprocessingml.document.main"), ("word/settings.xml", "wordprocessingml.settings")), Relations("_rels/.rels", ("officeDocument", "word/document.xml")),
            Relations("word/_rels/document.xml.rels", ("settings", "settings.xml")), ("word/settings.xml", mode),
            ("word/document.xml", $"<w:document {spaces}><w:body>{paragraphs}"
                + "<w:sectPr><w:pgSz w:w=\"6000\" w:h=\"12000\"/><w:pgMar w:top=\"400\" w:right=\"400\" w:bottom=\"400\" w:left=\"400\" w:header=\"0\" w:footer=\"0\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>"));
    }

    /// <summary>The same on a slide.</summary>
    static byte[] Slide(int points)
    {
        string Line(string font, string bold) => $"<a:p><a:r><a:rPr lang=\"en-US\" sz=\"{100 * points}\"{bold}><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill><a:latin typeface=\"{font}\"/></a:rPr><a:t>H</a:t></a:r></a:p>";
        return Slide(Line("Probe", "") + Line("Probe", " b=\"1\"") + Line("Probe Light", ""));
    }

    /// <summary>A slide with a text box of these paragraphs, so many points wide.</summary>
    internal static byte[] Slide(string paragraphs, string look = "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/>", double width = 260)
    {
        const string spaces = "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:r=\"" + Office + "\"";
        const string group = "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>";
        const string colors = "<a:dk1><a:srgbClr val=\"000000\"/></a:dk1><a:lt1><a:srgbClr val=\"FFFFFF\"/></a:lt1><a:dk2><a:srgbClr val=\"000000\"/></a:dk2><a:lt2><a:srgbClr val=\"FFFFFF\"/></a:lt2>";
        var accents = string.Concat(new[] { "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink" }.Select(n => $"<a:{n}><a:srgbClr val=\"808080\"/></a:{n}>"));
        const string face = "<a:latin typeface=\"Probe\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/>", fill = "<a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill>", effect = "<a:effectStyle><a:effectLst/></a:effectStyle>";
        return Package(Types(("ppt/presentation.xml", "presentationml.presentation.main"), ("ppt/slides/slide1.xml", "presentationml.slide"), ("ppt/slideLayouts/slideLayout1.xml", "presentationml.slideLayout"),
                ("ppt/slideMasters/slideMaster1.xml", "presentationml.slideMaster"), ("ppt/theme/theme1.xml", "theme")),
            Relations("_rels/.rels", ("officeDocument", "ppt/presentation.xml")),
            Relations("ppt/_rels/presentation.xml.rels", ("slideMaster", "slideMasters/slideMaster1.xml"), ("slide", "slides/slide1.xml")),
            Relations("ppt/slides/_rels/slide1.xml.rels", ("slideLayout", "../slideLayouts/slideLayout1.xml")),
            Relations("ppt/slideLayouts/_rels/slideLayout1.xml.rels", ("slideMaster", "../slideMasters/slideMaster1.xml")),
            Relations("ppt/slideMasters/_rels/slideMaster1.xml.rels", ("slideLayout", "../slideLayouts/slideLayout1.xml"), ("theme", "../theme/theme1.xml")),
            ("ppt/presentation.xml", $"<p:presentation {spaces}><p:sldMasterIdLst><p:sldMasterId id=\"2147483648\" r:id=\"rId1\"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id=\"256\" r:id=\"rId2\"/></p:sldIdLst><p:sldSz cx=\"3810000\" cy=\"7620000\"/><p:notesSz cx=\"6858000\" cy=\"9144000\"/></p:presentation>"),
            ("ppt/slides/slide1.xml", $"<p:sld {spaces}><p:cSld><p:spTree>{group}<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Text\"/><p:cNvSpPr txBox=\"1\"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"254000\" y=\"254000\"/><a:ext cx=\"{Math.Round(width * 12700)}\" cy=\"7112000\"/></a:xfrm>"
                + $"{look}</p:spPr><p:txBody><a:bodyPr wrap=\"square\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"/><a:lstStyle/>{paragraphs}</p:txBody></p:sp></p:spTree></p:cSld></p:sld>"),
            ("ppt/slideLayouts/slideLayout1.xml", $"<p:sldLayout {spaces} type=\"blank\"><p:cSld name=\"Blank\"><p:spTree>{group}</p:spTree></p:cSld></p:sldLayout>"),
            ("ppt/slideMasters/slideMaster1.xml", $"<p:sldMaster {spaces}><p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>{group}</p:spTree></p:cSld><p:clrMap bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" "
                + "accent1=\"accent1\" accent2=\"accent2\" accent3=\"accent3\" accent4=\"accent4\" accent5=\"accent5\" accent6=\"accent6\" hlink=\"hlink\" folHlink=\"folHlink\"/><p:sldLayoutIdLst><p:sldLayoutId id=\"2147483649\" r:id=\"rId1\"/></p:sldLayoutIdLst></p:sldMaster>"),
            ("ppt/theme/theme1.xml", $"<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"Probe\"><a:themeElements><a:clrScheme name=\"Probe\">{colors}{accents}</a:clrScheme><a:fontScheme name=\"Probe\"><a:majorFont>{face}</a:majorFont><a:minorFont>{face}</a:minorFont></a:fontScheme>"
                + $"<a:fmtScheme name=\"Probe\"><a:fillStyleLst>{fill}{fill}{fill}</a:fillStyleLst><a:lnStyleLst>{string.Concat(Enumerable.Repeat($"<a:ln w=\"6350\">{fill}</a:ln>", 3))}</a:lnStyleLst><a:effectStyleLst>{effect}{effect}{effect}</a:effectStyleLst><a:bgFillStyleLst>{fill}{fill}{fill}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>"));
    }

    // ---------------------------------------------------------------- what is drawn

    /// <summary>A workbook with the same in three cells.</summary>
    static byte[] Book(int points)
    {
        var book = Workbook.Create();
        var sheet = book.Sheets[0];
        foreach (var (cell, font, bold) in new[] { ("A1", "Probe", false), ("A2", "Probe", true), ("A3", "Probe Light", false) })
        {
            sheet[cell] = "H";
            sheet.Format(cell, new FormatChange { FontName = font, FontSize = points, Bold = bold });
        }
        return book.ToArray();
    }

    /// <summary>
    /// How wide the bars of a page are from the top down, in hundredths of the letters' size to the nearest five: the ink of the row that has the
    /// most in each line.
    /// </summary>
    static string Bars(PageScene page, double points)
    {
        const double scale = 4;
        using var picture = SKBitmap.Decode(SkiaScene.Png(page, scale));
        var bars = new List<double>();
        var widest = 0.0;
        for (var y = 0; y <= picture.Height; y++)
        {
            var ink = 0.0;
            for (var x = 0; x < picture.Width && y < picture.Height; x++)
                ink += (255 - picture.GetPixel(x, y).Green) / 255.0;
            if (ink < 0.2 && widest > 0)
            {
                bars.Add(widest);
                widest = 0;
            }
            else
                widest = Math.Max(widest, ink);
        }
        return string.Join(' ', bars.Select(b => 5 * Math.Round(20 * b / (points * 96 / 72 * scale))));
    }

    public override void Run(string folder)
    {
        var fonts = Path.Combine(folder, "fonts");
        Directory.CreateDirectory(fonts);
        File.WriteAllBytes(Path.Combine(fonts, "Probe.ttf"), Font());
        var locator = new FontLocator([fonts], []);
        Is("the faces of the font", "Probe, Probe Light", string.Join(", ", locator.Faces("Probe").Concat(locator.Faces("Probe Light")).Select(f => f.Family)));
        void Look(string what, double points, IReadOnlyList<PageScene> pages, Action<Stream> export)
        {
            Is("the letters of " + what, "10 30 5", Bars(pages[0], points));
            using var pdf = new MemoryStream();
            export(pdf);
            // A font that varies no more is embedded as it is, not as drawings of its letters (Type 3).
            Is("fonts made of drawings in a PDF of " + what, false, Encoding.Latin1.GetString(pdf.ToArray()).Contains("/Type3"));
            pdf.Position = 0;
            using var document = PdfDocument.Open(pdf);
            var page = document.ReadPage(1);
            Is("the letters in a PDF of " + what, "10 30 5", Bars(page.Scene, points));
            Is("the text in a PDF of " + what, "HHH", string.Concat(page.Text.Where(c => !char.IsWhiteSpace(c))));
        }
        // Small letters of slides are set as text, large ones drawn from their outlines.
        foreach (var points in new[] { 12, 80 })
        {
            var (document, deck) = (Path.Combine(folder, $"letters{points}.docx"), Path.Combine(folder, $"letters{points}.pptx"));
            File.WriteAllBytes(document, Document(points));
            Look($"a document of {points} points", points, DocxConverter.ToScenes(document, locator), s => PdfExport.FromDocx(document, s, locator));
            File.WriteAllBytes(deck, Slide(points));
            Look($"a slide of {points} points", points, PptxConverter.ToScenes(deck, locator), s => PdfExport.FromPptx(deck, s, locator));
            var book = Path.Combine(folder, $"letters{points}.xlsx");
            File.WriteAllBytes(book, Book(points));
            Look($"a workbook of {points} points", points, XlsxConverter.ToScenes(book, fonts: locator), s => PdfExport.FromXlsx(book, s, fonts: locator));
        }
    }
}
