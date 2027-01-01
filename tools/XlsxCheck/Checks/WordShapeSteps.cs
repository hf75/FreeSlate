using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Rendering;

namespace XlsxCheck.Checks;

/// <summary>
/// Word's own way of sharing out the width of tables that fit themselves to their contents, and of building the formulas of EQ fields: the
/// widths of columns and the places of letters as Word 365 prints them (in points), on documents made by hand.
/// </summary>
public sealed partial class WordShapeSteps : SmallSteps
{
    public override string Name => "wordshapes";

    const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";

    internal static byte[] Document(string body)
    {
        using var file = new MemoryStream();
        using (var package = new ZipArchive(file, ZipArchiveMode.Create, leaveOpen: true))
        {
            void Part(string name, string text)
            {
                using var writer = new StreamWriter(package.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(text);
            }
            const string types = "application/vnd.openxmlformats-officedocument.wordprocessingml.", relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
            Part("[Content_Types].xml", "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" + $"<Override PartName=\"/word/document.xml\" ContentType=\"{types}document.main+xml\"/>"
                + $"<Override PartName=\"/word/styles.xml\" ContentType=\"{types}styles+xml\"/><Override PartName=\"/word/settings.xml\" ContentType=\"{types}settings+xml\"/></Types>");
            Part("_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + $"<Relationship Id=\"rId1\" Type=\"{relations}officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Part("word/_rels/document.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + $"<Relationship Id=\"rId1\" Type=\"{relations}styles\" Target=\"styles.xml\"/>"
                + $"<Relationship Id=\"rId2\" Type=\"{relations}settings\" Target=\"settings.xml\"/></Relationships>");
            Part("word/styles.xml", $"<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\" w:cs=\"Times New Roman\"/><w:sz w:val=\"22\"/></w:rPr></w:rPrDefault></w:docDefaults>"
                + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style><w:style w:type=\"table\" w:default=\"1\" w:styleId=\"TableNormal\"><w:name w:val=\"Normal Table\"/><w:tblPr><w:tblCellMar>"
                + "<w:left w:w=\"108\" w:type=\"dxa\"/><w:right w:w=\"108\" w:type=\"dxa\"/></w:tblCellMar></w:tblPr></w:style></w:styles>");
            Part("word/settings.xml", $"<w:settings {W}><w:compat><w:compatSetting w:name=\"compatibilityMode\" w:uri=\"http://schemas.microsoft.com/office/word\" w:val=\"15\"/></w:compat></w:settings>");
            Part("word/document.xml", $"<w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"1417\" w:right=\"1417\" w:bottom=\"1134\" w:left=\"1417\" w:header=\"708\" w:footer=\"708\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
        }
        return file.ToArray();
    }

    static IEnumerable<T> All<T>(IEnumerable<SceneItem> items) where T : SceneItem => items.SelectMany(i => i is IHoldsItems holder ? All<T>(holder.Items) : i is T one ? [one] : []);

    static List<SceneItem> Items(string folder, string body)
    {
        var path = Path.Combine(folder, "shapes.docx");
        File.WriteAllBytes(path, Document(body));
        return [.. DocxConverter.ToScenes(path, culture: CultureInfo.GetCultureInfo("de-DE")).SelectMany(p => p.Items)];
    }

    public override void Run(string folder)
    {
        foreach (var line in Tables.Split('\n', StringSplitOptions.RemoveEmptyEntries))
            Near(line, [.. Numbers(line[(line.IndexOf(" = ", StringComparison.Ordinal) + 3)..])], Columns(folder, line[..line.IndexOf(" = ", StringComparison.Ordinal)]), 0.35);
        foreach (var line in Formulas.Split('\n', StringSplitOptions.RemoveEmptyEntries))
        {
            var (code, places) = (line[..line.IndexOf(" = ", StringComparison.Ordinal)], line[(line.IndexOf(" = ", StringComparison.Ordinal) + 3)..].Trim());
            var drawn = Letters(folder, code);
            // Each letter of Word's has one of ours within a third of a point.
            var missing = places.Split(' ').Select(p => (Place: p, Off: drawn.Where(d => d.Letter == p[0]).Select(d => Numbers(p[1..]) is var at ? Math.Max(Math.Abs(d.X - at[0]), Math.Abs(d.Y - at[1])) : 0).DefaultIfEmpty(99).Min()))
                .Where(p => p.Off > 0.35).Select(p => string.Create(CultureInfo.InvariantCulture, $"{p.Place} (by {p.Off:0.00})"));
            Is(code, "", string.Join(' ', missing));
        }
        Is("an EQ field is one field of its paragraph", "A￼B", Words(folder, @"\f(1;2)"));
    }

    void Near(string what, double[] wanted, double[] got, double by) =>
        Is(what, "", wanted.Length == got.Length && wanted.Zip(got).All(p => Math.Abs(p.First - p.Second) < by) ? "" : string.Join(' ', got.Select(g => g.ToString("0.0", CultureInfo.InvariantCulture))));

    static double[] Numbers(string text) => [.. text.Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).Select(n => double.Parse(n, CultureInfo.InvariantCulture))];

    /// <summary>
    /// The widths of the columns of a table: "p100: a 20x1 | d200 5x3 s2 / …" is one as wide as the page ("a" by itself, "d300" 300 points)
    /// with a cell that says nothing of its width and holds a word of 20 letters, and one of 200 points over two columns with three words of five.
    /// </summary>
    static double[] Columns(string folder, string table)
    {
        static string Width(string name, string width) => width[0] switch
        {
            'a' => $"<w:{name} w:w=\"0\" w:type=\"auto\"/>",
            'p' => string.Create(CultureInfo.InvariantCulture, $"<w:{name} w:w=\"{Math.Round(double.Parse(width[1..], CultureInfo.InvariantCulture) * 50)}\" w:type=\"pct\"/>"),
            _ => string.Create(CultureInfo.InvariantCulture, $"<w:{name} w:w=\"{Math.Round(double.Parse(width[1..], CultureInfo.InvariantCulture) * 20)}\" w:type=\"dxa\"/>"),
        };
        static string Cell(string[] said)
        {
            var size = said[1].Split('x').Select(int.Parse).ToArray();
            return $"<w:tc><w:tcPr>{Width("tcW", said[0])}{(said.Length > 2 ? $"<w:gridSpan w:val=\"{said[2][1..]}\"/>" : "")}</w:tcPr><w:p><w:r><w:rPr><w:rFonts w:ascii=\"Courier New\" w:hAnsi=\"Courier New\"/><w:sz w:val=\"20\"/></w:rPr>"
                + $"<w:t>{string.Join(' ', Enumerable.Repeat(new string('x', size[0]), size[1]))}</w:t></w:r></w:p></w:tc>";
        }
        var width = table[..table.IndexOf(':')];
        var rows = table[(table.IndexOf(':') + 1)..].Split('/').Select(r => r.Split('|').Select(c => c.Trim().Split(' ')).ToList()).ToList();
        var columns = rows.Max(r => r.Sum(c => c.Length > 2 ? int.Parse(c[2][1..], CultureInfo.InvariantCulture) : 1));
        var body = $"<w:tbl><w:tblPr>{Width("tblW", width)}<w:tblBorders>" + string.Concat(new[] { "top", "left", "bottom", "right", "insideH", "insideV" }.Select(s => $"<w:{s} w:val=\"single\" w:sz=\"4\" w:space=\"0\" w:color=\"auto\"/>"))
            + "</w:tblBorders></w:tblPr><w:tblGrid>" + string.Concat(Enumerable.Repeat($"<w:gridCol w:w=\"{9000 / columns}\"/>", columns)) + "</w:tblGrid>"
            + string.Concat(rows.Select(r => $"<w:tr>{string.Concat(r.Select(Cell))}</w:tr>")) + "</w:tbl><w:p/>";
        var lines = new List<double>();
        foreach (var x in All<RectItem>(Items(folder, body)).Where(r => r.Width < 1.5 && r.Height > 4).Select(r => r.X + r.Width / 2).Order())
        {
            if (lines.Count == 0 || x - lines[^1] > 1.5)
                lines.Add(x);
        }
        return [.. lines.Zip(lines.Skip(1), (a, b) => b - a)];
    }

    /// <summary>A line with an EQ field between an A and a B, in Times New Roman of 20 points.</summary>
    static string Line(string code)
    {
        const string look = "<w:rPr><w:rFonts w:ascii=\"Times New Roman\" w:hAnsi=\"Times New Roman\" w:cs=\"Times New Roman\" w:eastAsia=\"Times New Roman\"/><w:sz w:val=\"40\"/><w:szCs w:val=\"40\"/></w:rPr>";
        static string Run(string content) => $"<w:r>{look}{content}</w:r>";
        return $"<w:p><w:pPr><w:spacing w:before=\"1200\" w:after=\"1200\"/>{look}</w:pPr>" + Run("<w:t>A</w:t>") + Run("<w:fldChar w:fldCharType=\"begin\"/>")
            + Run($"<w:instrText xml:space=\"preserve\"> EQ {new XText(code)}</w:instrText>") + Run("<w:fldChar w:fldCharType=\"end\"/>") + Run("<w:t>B</w:t>") + "</w:p>";
    }

    /// <summary>The letters of such a line, those of the formula too, from the A's place to the right and down.</summary>
    static List<(char Letter, double X, double Y)> Letters(string folder, string code)
    {
        var items = Items(folder, Line(code));
        var found = All<TextItem>(items).SelectMany(t => t.Text.Select((c, i) => (Letter: c, X: t.X + (i < t.Positions.Length ? t.Positions[i] : 0), t.Y)))
            .Concat(All<MathGlyphItem>(items).Where(g => g.Character is { Length: 1 }).Select(g => (Letter: g.Character![0], g.X, g.Y))).ToList();
        var first = found.Where(t => t.Letter == 'A').MinBy(t => t.X);
        return [.. found.Select(t => (t.Letter, t.X - first.X, t.Y - first.Y))];
    }

    static string Words(string folder, string code)
    {
        var path = Path.Combine(folder, "shapes.docx");
        File.WriteAllBytes(path, Document(Line(code)));
        using var document = WordDocument.Open(path);
        return document.Text(document.Beginning!.Value);
    }

    const string Tables = """
        p100: a 20x1 | p100 10x3 = 130.9 322.3
        p100: a 20x2 | p100 10x3 = 130.9 322.3
        p100: a 5x30 | p100 10x3 = 40.9 412.3
        p100: a 50x1 | p100 40x1 = 250.6 202.6
        p100: a 20x1 | p80 10x3 = 130.9 322.3
        p100: a 5x30 | p80 10x3 = 90.6 362.6
        p100: a 20x1 | a 10x2 | p90 10x3 = 130.9 70.8 251.5
        p100: p100 10x1 | p100 10x2 = 382.4 70.8
        a: a 20x1 | p100 10x3 = 130.9 322.3
        a: a 5x30 | p100 10x3 = 40.9 412.3
        a: a 20x1 | p50 10x3 = 202.9 202.9
        a: a 50x1 | p100 40x1 = 250.6 202.6
        d300: a 20x1 | d250 10x3 = 130.9 169.1
        d300: a 5x20 | d250 10x3 = 50.0 250.0
        d300: a 30x1 | d250 25x1 = 190.9 160.8
        d300: a 20x1 | d400 10x3 = 130.9 169.1
        a: a 20x1 | d400 10x3 = 130.9 322.3
        a: a 5x30 | d400 10x3 = 53.2 400.0
        a: a 5x30 | a 5x10 | d400 10x3 = 40.9 40.8 371.5
        p100: d200 10x1 | a 5x30 | p60 10x3 = 140.4 40.9 271.9
        a: a 5x30 | d300 10x3 | d200 10x3 = 40.9 243.9 168.4
        a: a 5x30 | d200 10x3 | d200 10x3 = 53.2 200.0 200.1
        a: a 20x1 | d200 10x3 | d200 10x3 = 130.9 161.1 161.2
        a: a 20x1 | d300 10x3 | d100 10x3 = 130.9 231.0 91.2
        a: a 20x1 | d300 20x3 | d100 10x3 = 130.9 233.7 88.6
        a: a 20x1 | p60 10x3 | p30 10x3 = 130.9 214.8 107.4
        a: a 20x1 | p60 20x3 | p30 10x3 = 130.9 214.8 107.4
        a: a 20x1 | d200 10x3 | p50 10x3 = 130.9 95.6 226.6
        a: d200 10x3 | p60 10x3 = 181.3 271.9
        a: a 5x30 | d100 10x3 | p50 10x3 = 126.6 100.0 226.6
        a: a 5x4 | a 5x30 | d200 10x3 = 56.9 196.3 200.1
        a: a 5x4 | a 10x3 | p50 5x30 = 92.5 134.1 226.6
        p100: a 5x1 | p30 5x1 | a 10x1 = 116.1 136.0 201.2
        p100: a 5x1 | p30 5x1 | a 10x1 | d60 4x1 = 94.1 136.0 163.1 60.0
        a: a 5x1 | p30 5x1 | a 10x1 = 40.9 47.8 70.9
        a: a 5x1 | p30 5x1 | p40 10x1 = 53.2 53.2 70.8
        a: p30 5x1 | p40 10x1 = 76.0 101.2
        a: p30 5x1 | p40 10x1 | d60 4x1 = 60.0 80.1 60.0
        p100: a 20x1 | p60 10x3 | p5 20x3 | p30 10x3 = 130.9 120.5 131.0 70.8
        p100: p60 10x3 | p10 20x3 | p30 10x3 = 229.1 130.8 93.3
        p100: p30 5x2 | p80 5x2 | p10 5x2 = 115.6 296.8 40.8
        p100: p30 10x3 | p80 10x3 = 136.0 317.2
        p100: p50 10x3 | p50 5x5 | p50 5x5 | a 5x3 = 185.8 185.7 40.9 40.8
        p100: a 5x30 | p60 5x5 | p60 5x5 = 40.9 247.2 165.0
        d300: p30 5x5 | d100 5x5 | a 5x20 = 90.0 100.0 110.1
        d300: p60 10x1 | d200 10x1 | a 5x20 = 180.0 79.2 40.8
        d300: p60 10x1 | d200 10x1 | d100 10x1 | a 5x1 = 117.5 70.8 70.9 40.8
        p100: p60 10x1 | p20 10x1 | d200 10x1 | d100 10x1 | a 5x1 = 199.7 70.9 70.8 71.0 40.8
        a: p30 5x5 | a 5x5 | d50 5x5 = 136.0 267.2 50.0
        a: p30 5x1 | d50 5x5 = 40.9 95.3
        d400: d100 5x5 | d50 5x5 = 266.7 133.3
        d400: p20 5x5 | p30 5x5 = 160.0 240.0
        d400: p20 5x5 | d50 5x5 = 80.0 320.0
        d400: a 5x2 | d50 5x5 | p20 5x5 = 270.0 50.0 79.9
        d400: a 0x0 | d50 5x5 | p20 5x5 = 270.0 50.0 79.9
        p100: p18 5x1 | p38 5x1 | p6.5 6x1 | p20 5x1 | p17.5 5x1 = 77.2 167.9 46.9 86.2 75.0
        p100: p18 5x1 | p38 5x1 | p6.5 12x1 | p20 5x1 | p17.5 5x1 = 68.2 158.9 82.9 77.2 66.0
        p100: p10 7x1 | p58 5x1 | p6.5 14x1 | p15 10x1 | p10.5 5x1 = 52.9 193.7 94.8 71.0 40.8
        a: a 5x10 | p30 5x2 / d100 5x2 | a 5x10 = 317.2 136.0
        a: a 5x20 | p50 5x5 / a 5x5 | d100 5x5 = 226.6 226.6
        a: a 5x20 | d100 5x5 / a 5x5 | p50 5x5 = 226.6 226.6
        a: a 5x20 | p20 5x5 / a 5x5 | p50 5x5 = 226.6 226.6
        a: a 5x20 | d100 5x5 / a 5x5 | d200 5x5 = 253.1 200.1
        a: a 5x20 | a 5x20 / d50 5x5 | a 5x5 = 50.0 403.2
        a: a 5x20 | a 5x2 / d50 5x5 | a 5x2 = 50.0 76.8
        a: a 5x2 | a 5x20 / p50 5x5 | a 5x2 = 226.6 226.6
        a: a 5x2 | a 5x20 / p50 5x5 | p20 5x2 = 323.7 129.5
        a: a 5x2 | p40 5x20 / p50 5x5 | a 5x2 = 251.8 201.4
        p100: a 5x2 | p80 5x20 / p50 5x5 | a 5x2 = 226.6 226.6
        a: a 5x2 | d300 5x20 / d200 5x5 | a 20x1 = 177.3 275.9
        a: a 5x20 s2 / d100 5x2 | a 5x2 = 410.0 43.2
        a: p50 5x20 s2 | a 5x20 / a 5x2 | a 5x2 | a 5x2 = 113.3 113.3 226.6
        a: p50 5x20 s2 | a 5x20 / a 5x2 | p10 5x2 | a 5x2 = 181.3 45.2 226.6
        a: d200 5x20 s2 | a 5x20 / a 5x2 | a 5x2 | a 5x2 = 65.3 65.2 322.7
        a: d200 5x20 s2 | a 5x20 / a 5x2 | a 5x8 | a 5x2 = 53.2 126.5 273.5
        a: d200 5x20 s2 | a 5x20 / a 5x2 | d150 5x8 | a 5x2 = 52.0 150.0 251.2
        p100: p100 5x20 s2 / a 5x2 | p80 5x8 = 90.6 362.6
        p100: p100 5x20 s3 / a 5x2 | p80 5x8 | a 10x1 = 40.9 341.5 70.8
        p100: p60 5x20 s2 | p40 5x5 / a 20x1 | p50 5x8 | p40 10x1 = 130.9 183.7 138.5
        a: a 50x1 s2 | a 5x5 / a 20x1 | a 5x8 | a 10x1 = 130.9 215.4 106.8
        a: a 50x1 s2 | d200 5x5 / a 20x1 | a 5x8 | a 10x1 = 130.9 180.0 142.2
        a: a 50x1 s2 | d300 5x5 / a 20x1 | a 5x8 | a 10x1 = 130.9 180.0 142.2
        """;

    const string Formulas = """
        \f(1;2) = A0,0 214.3,10 114.4,-13.5 B24.4,0
        \f(abc;2) = A0,0 a14.4,-13.6 223.2,9.9 b23.3,-13.6 c33.3,-13.6 B42.1,0
        \f(1;abc) = A0,-0.1 a14.3,9.9 b23.2,9.9 123.3,-13.6 c33.2,9.9 B42.1,-0.1
        \f(\f(1;2);3) = A0,0 214.3,-14.4 314.3,9.9 114.4,-38 B24.4,0
        \f(1;\f(2;3)) = A0,0 214.3,10 314.3,33.5 114.4,-13.5 B24.4,0
        \f(g;g) = A0,0 g14.3,9.9 g14.4,-13.6 B24.4,0
        \f(A;A) = A0,0 A14.3,10 A14.4,-13.5 B28.8,0
        \r(x) = A0,0 x28,0 B38,0
        \r(3;x) = A0,0 315.5,-12.9 x31.7,0 B41.8,0
        \r(\f(1;2)) = A0,0 141,-13.6 241,10 B51.2,0
        \r(abc) = A0,0 a27.8,0 b36.7,0 c46.8,0 B55.8,0
        \r(g) = A0,-0.1 g28,-0.1 B38,-0.1
        \r(A) = A0,0 A28,0 B42.5,0
        \r(\s\up10(A)) = A0,0 A31,-9.9 B45.5,0
        \r(100;x) = A0,0 115.4,-13 025.4,-13 035.4,-13 x51.6,0 B61.7,0
        \a(1;2) = A0,0 214.3,9.9 114.4,-13.5 B24.4,0
        \a(1;22;3) = A0,0 214.3,-1.8 319.2,21.6 119.3,-25.2 224.4,-1.8 B34.4,0
        \a\co2(1;22;33;4) = A0,-0.1 314.3,9.8 119.3,-13.6 324.4,9.8 234.3,-13.6 439.2,9.8 244.4,-13.6 B54.4,-0.1
        \a\al\co2\vs3\hs3(Axy;Bxy;A;B) = A0,-0.1 A14.4,-15.1 A14.4,11.4 x28.9,-15.1 y38.9,-15.1 B51.7,11.4 B51.8,-15.1 x65.2,-15.1 y75.2,-15.1 B88.2,-0.1
        \a\ar\co2\vs10\hs10(Axy;Bxy;A;B) = A0,0 A24.4,-18.5 x38.8,-18.5 A44.3,14.9 y48.8,-18.5 B68.8,-18.5 x82.1,-18.5 B88.6,14.9 y92.1,-18.5 B102.2,0
        \a\ac\co3(1;22;333;4;5) = A0,0 414.3,9.9 114.4,-13.5 224.4,-13.5 529.2,9.9 234.4,-13.5 344.4,-13.5 354.4,-13.5 364.4,-13.5 B74.4,0
        \a(\f(1;2);x) = A0,0 214.3,-2.1 x14.3,22.1 114.4,-25.7 B24.4,0
        \b(x) = A0,0 x19.1,0 B33.6,0
        \b\bc\{(x) = A0,0 x18.8,0 B33.2,0
        \b\bc\[(\f(1;2)) = A0,0 219,10 119.1,-13.5 B33.6,0
        \b\bc\{(\f(1;2)) = A0,0 220.3,9.9 120.4,-13.6 B36.2,0
        \b(\f(1;2)) = A0,0 219,10 119.1,-13.6 B33.6,0
        \b\bc\|(\f(1;2)) = A0,0 220.3,9.9 120.4,-13.6 B36.2,0
        \b\bc\<(\f(1;2)) = A0,0 240.8,10 140.9,-13.6 B77.4,0
        \b\lc\{(\a(1;2;3)) = A0,0 223.2,-1.8 323.2,21.6 123.3,-25.2 B33.2,0
        \b\rc\)(\a(1;2;3)) = A0,0 314.2,21.6 214.3,-1.8 114.4,-25.2 B31.3,0
        \b\bc\/(x) = A0,0 x20.9,0 B37.2,0
        \b\lc\[\rc\)(\r(3;x)) = A0,0 320,-13 x36.4,0 B50.9,0
        \d\fo10()t = A0,0 t24.4,0 B30,0
        \d\ba10()t = A0,0 t4.4,0 B10,0
        \d\fo10\li()t = A0,0 t24.4,0 B30,0
        \d()t = A0,0 t14.4,0 B19.9,0
        \d\fo20\li\ba5()t = A0,0 t9.4,0 B15,0
        \i(0;1;x) = A0,0 114.3,-22.4 014.4,24.1 x23.3,0 B33.5,0
        \i\su(1;5;3) = A0,0 517.4,-21.5 117.5,25.4 330.6,0 B40.8,0
        \i\pr(1;5;3) = A0,0 518.7,-21.5 118.8,25.5 333.1,0 B43.3,0
        \i\in(0;1;x) = A0,-0.1 122.6,-5.8 022.7,12.2 x32.5,-0.1 B42.6,-0.1
        \i\fc\A(0;1;x) = A0,0.1 A14.4,2 116.4,-20.6 016.4,25.4 x28.7,0.1 B38.9,0.1
        \i\vc\S(0;1;\f(1;2)) = A0,0 S14.4,12.5 122.3,-34 022.4,41.5 140.3,-13.6 240.4,9.9 B50.5,0
        \i(;;x) = A0,0 x22.7,0 B32.6,0
        \i(0;1;\f(1;2)) = A0,0 114.3,-35.8 014.4,34.7 123.3,-13.6 223.4,9.9 B33.5,0
        \i\su(abc;1;x) = A0,0 a14.4,25.4 123.2,-21.5 b23.3,25.4 c33.3,25.4 x36.2,0 B46.4,0
        \l(1;2;3) = A0,0 114.4,0 230,0 345.6,0 B55.6,0
        \o(a;/) = A0,0 a14.4,0 B23.3,0
        \o\al(AAA;i) = A0,0 A14.4,0 i14.4,0 A28.9,0 A43.3,0 B57.7,0
        \o\ac(AAA;i) = A0,0 A14.4,0 A28.9,0 i33.2,0 A43.3,0 B57.7,0
        \o\ar(AAA;i) = A0,0 A14.4,0 A28.9,0 A43.3,0 i52.1,0 B57.7,0
        \o(i;AAA) = A0,0 A14.3,0 A28.7,0 i33.2,0 A43.2,0 B57.7,0
        \o\ad(AAA;ii) = A0,0 A14.4,0 i14.4,0 A28.9,0 A43.3,0 i52.1,0 B57.7,0
        \o(A;\s\up8(~)) = A0,0 A14.4,0 B28.8,0
        \s\up8(U)\s\do8(2) = A0,0 U14.4,-8.1 228.8,8 B38.9,0
        \s(a;b;c) = A0,0 c14.3,21.6 a14.4,-25.2 b14.4,-1.8 B24.4,0
        \s\ai10(U) = A0,0 U14.4,-3 B28.8,0
        \s\di10(U) = A0,0 U14.4,-3 B28.8,0
        \s\up(U) = A0,0 U14.4,-2.1 B28.8,0
        \s\up8(a;b) = A0,0 a14.4,-13.6 b14.4,9.8 B24.4,0
        \s\up10\do10(a;b) = A0,0 a14.4,-13.5 b14.4,9.9 B24.4,0
        x\s\do6(1) = A0,0 x14.4,0 124.4,6 B34.4,0
        \x(5) = A0,0 518.5,0 B32.4,0
        \x\to(5) = A0,0 518.5,0 B32.4,0
        \x\bo(5) = A0,0 518.5,0 B32.4,0
        \x\le(5) = A0,0 518.5,0 B32.4,0
        \x\ri(5) = A0,0 518.5,0 B32.4,0
        \x\to\bo(abc) = A0,0 a18.5,0 b27.4,0 c37.4,0 B50.2,0
        \x(\f(1;2)) = A0,-0.1 218.4,10 118.5,-13.6 B32.4,-0.1
        \x\le\ri(g) = A0,0 g18.5,0 B32.4,0
        """;
}
