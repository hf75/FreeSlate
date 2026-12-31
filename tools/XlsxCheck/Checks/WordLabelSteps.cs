using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Rendering;

namespace XlsxCheck.Checks;

/// <summary>
/// The labels of lists in Word's own files, the tabs behind them and in struck text, and the signs of emphasis (measured with Word 365,
/// in the compatibility modes 12 and 15). The markup is made by hand.
/// </summary>
public sealed partial class WordLabelSteps : SmallSteps
{
    public override string Name => "wordlabels";

    const string W = "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"";
    const string Under = "<w:u w:val=\"single\"/>", Struck = "<w:strike/>", Twice = "<w:dstrike/>", Hidden = "<w:vanish/>", Red = "<w:color w:val=\"FF0000\"/>";
    const string Tab = "<w:tab/>";

    static string Run(string text, string look = "") => $"<w:r><w:rPr>{look}</w:rPr>{(text == Tab ? Tab : $"<w:t xml:space=\"preserve\">{new XText(text)}</w:t>")}</w:r>";

    /// <summary>A paragraph in a list, or in none for 0, with the look of its end.</summary>
    static string Paragraph(int list, string end, params string[] runs) =>
        $"<w:p><w:pPr>{(list > 0 ? $"<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{list}\"/></w:numPr>" : "<w:tabs><w:tab w:val=\"left\" w:pos=\"1440\"/><w:tab w:val=\"left\" w:pos=\"2880\"/></w:tabs>")}<w:rPr>{end}</w:rPr></w:pPr>{string.Concat(runs)}</w:p>";

    /// <summary>The lists: what is behind their labels and how the labels look.</summary>
    static readonly (string Behind, string Look)[] Lists = [("tab", ""), ("tab", Under), ("tab", Struck), ("space", Struck), ("tab", Hidden), ("tab", "<w:smallCaps/>")];

    static byte[] Document(string body)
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
                + $"<Override PartName=\"/word/styles.xml\" ContentType=\"{types}styles+xml\"/><Override PartName=\"/word/numbering.xml\" ContentType=\"{types}numbering+xml\"/></Types>");
            Part("_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + $"<Relationship Id=\"rId1\" Type=\"{relations}officeDocument\" Target=\"word/document.xml\"/></Relationships>");
            Part("word/_rels/document.xml.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + $"<Relationship Id=\"rId1\" Type=\"{relations}styles\" Target=\"styles.xml\"/>"
                + $"<Relationship Id=\"rId2\" Type=\"{relations}numbering\" Target=\"numbering.xml\"/></Relationships>");
            Part("word/styles.xml", $"<w:styles {W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/><w:sz w:val=\"22\"/></w:rPr></w:rPrDefault></w:docDefaults>"
                + "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style></w:styles>");
            Part("word/numbering.xml", $"<w:numbering {W}>" + string.Concat(Lists.Select((l, i) => $"<w:abstractNum w:abstractNumId=\"{i}\"><w:multiLevelType w:val=\"singleLevel\"/><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/>"
                + $"<w:numFmt w:val=\"decimal\"/><w:suff w:val=\"{l.Behind}\"/><w:lvlText w:val=\"n%1.\"/><w:lvlJc w:val=\"left\"/><w:pPr><w:ind w:left=\"720\" w:hanging=\"720\"/></w:pPr><w:rPr>{l.Look}</w:rPr></w:lvl></w:abstractNum>"))
                + string.Concat(Lists.Select((_, i) => $"<w:num w:numId=\"{i + 1}\"><w:abstractNumId w:val=\"{i}\"/></w:num>")) + "</w:numbering>");
            Part("word/document.xml", $"<w:document {W}><w:body>{body}<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/><w:pgMar w:top=\"720\" w:right=\"720\" w:bottom=\"720\" w:left=\"720\" w:header=\"360\" w:footer=\"360\" w:gutter=\"0\"/></w:sectPr></w:body></w:document>");
        }
        return file.ToArray();
    }

    static IEnumerable<T> All<T>(IEnumerable<SceneItem> items) where T : SceneItem => items.SelectMany(i => i is IHoldsItems holder ? All<T>(holder.Items) : i is T one ? [one] : []);

    /// <summary>Whether what is drawn went through a file of OpenDocument before.</summary>
    static bool copied;

    static List<SceneItem> Items(string folder, string body)
    {
        var path = Path.Combine(folder, copied ? "labels.odt" : "labels.docx");
        File.WriteAllBytes(path, copied ? Copy(Document(body)) : Document(body));
        return [.. DocxConverter.ToScenes(path, culture: CultureInfo.GetCultureInfo("de-DE"))[0].Items];
    }

    /// <summary>
    /// The lines of a document: their words, and in brackets behind each and for the rooms between them whether a line goes under (u),
    /// through (s) or twice through (d) their middle, red ones with an exclamation mark.
    /// </summary>
    static string Lines(string folder, params string[] paragraphs)
    {
        var items = Items(folder, string.Concat(paragraphs));
        var lines = All<RectItem>(items).ToList();
        return string.Join('|', All<TextItem>(items).Where(t => t.Text.Trim().Length > 0).GroupBy(t => Math.Round(t.Y)).OrderBy(g => g.Key).Select(g =>
        {
            var result = new StringBuilder();
            string Marks(double x, TextItem by)
            {
                var over = lines.Where(l => l.X <= x && x <= l.X + l.Width).ToList();
                var (through, under) = (over.Count(l => l.Y < by.Y - 0.1 * by.Size && l.Y > by.Y - 0.6 * by.Size), over.Any(l => l.Y > by.Y && l.Y < by.Y + 0.3 * by.Size));
                return (through, under) == (0, false) ? "" : "(" + (under ? "u" : "") + (through switch { 0 => "", 1 => "s", _ => "d" }) + ")";
            }
            double? end = null;
            TextItem? last = null;
            foreach (var text in g.OrderBy(t => t.X))
            {
                if (end is { } before && text.X - before > 2)
                    result.Append(' ').Append(Marks((before + text.X) / 2, last!) is { Length: > 0 } gap ? gap + " " : "");
                var width = text.Positions[^1];
                result.Append(text.Text.Trim()).Append(text.Color.ToHex().Contains("ff0000", StringComparison.OrdinalIgnoreCase) ? "!" : "").Append(Marks(text.X + width / 2, text));
                (end, last) = (text.X + width, text);
            }
            if (Marks(end!.Value + 6, last!) is { Length: > 0 } rest)
                result.Append(' ').Append(rest);
            return result.ToString();
        }));
    }

    public override void Run(string folder)
    {
        foreach (var by in new[] { false, true })
        {
            copied = by;
            Drawn(folder);
            LowRows(folder);
        }
        copied = false;
        Copies(folder);
    }

    /// <summary>What is drawn: of a file of Word, and of what our own OpenDocument file made of it.</summary>
    void Drawn(string folder)
    {
        void Is(string what, string wanted, string got) => base.Is(copied ? what + ", in a copy as OpenDocument" : what, wanted, got);
        Is("A line under the end of a paragraph is none under its label, only the level's own, which leaves out the tab", "n1. end|n2. both(u)|n1.(u) level|n2.(u) both(u)",
            Lines(folder, Paragraph(1, Under, Run("end")), Paragraph(1, Under, Run("both", Under)), Paragraph(2, "", Run("level")), Paragraph(2, Under, Run("both", Under))));
        Is("The tab behind a label struck through is so where the text behind it is", "n1.(s) end|n2.(s) (s) both(s)|n3. letters(s)|n4.(d) other(s)|n5.(d) (d) both(d)|n1.(s) (s) level(s)|n2.(s) plain",
            Lines(folder, Paragraph(1, Struck, Run("end")), Paragraph(1, Struck, Run("both", Struck)), Paragraph(1, "", Run("letters", Struck)), Paragraph(1, Twice, Run("other", Struck)), Paragraph(1, Twice, Run("both", Twice)),
                Paragraph(3, "", Run("level", Struck)), Paragraph(3, "", Run("plain"))));
        Is("Hidden letters do not count for that, nothing at all does by the paragraph's end", "n1.(s) (s) shown(s)|n2.(s) shown|n3.(s) (s)",
            Lines(folder, Paragraph(1, Struck, Run("no", Hidden), Run("shown", Struck)), Paragraph(1, Struck, Run("no", Struck + Hidden), Run("shown")), Paragraph(1, Struck)));
        Is("The same goes for a space behind the label", "n1.(s) (s) level(s)|n2.(s) plain", Lines(folder, Paragraph(4, "", Run("level", Struck + "<w:sz w:val=\"40\"/>")), Paragraph(4, "", Run("plain"))));
        Is("Labels have no small capitals, but capitals", "n1. end|n1. level|N2. capitals", Lines(folder, Paragraph(1, "<w:smallCaps/>", Run("end")), Paragraph(6, "", Run("level")), Paragraph(1, "<w:caps/>", Run("capitals"))));
        Is("The label of a paragraph whose end is hidden shows, and those of the ones joined with it count", "n1.! onetwo|n3. three|n4. four",
            Lines(folder, Paragraph(1, Hidden + Red, Run("one")), Paragraph(1, "", Run("two")), Paragraph(1, "", Run("three")), Paragraph(1, "", Run("four"))));
        Is("A label its level hides keeps its place", "hidden 72", string.Join(' ', All<TextItem>(Items(folder, Paragraph(5, "", Run("hidden")))).Select(t => FormattableString.Invariant($"{t.Text} {t.X:0}"))));
        Is("Tabs struck through", "both(s) (s) both(s)|both(s) both(s)|none (s) none|none (s) none|end(s) (s)", Lines(folder, Paragraph(0, "", Run("both", Struck), Run(Tab, Struck), Run("both", Struck)),
            Paragraph(0, "", Run("both", Struck), Run(Tab), Run("both", Struck)), Paragraph(0, "", Run("none"), Run(Tab, Struck), Run("none")), Paragraph(0, "", Run("none"), Run(Tab, Struck), Run(Tab, Struck), Run("none")),
            Paragraph(0, "", Run("end", Struck), Run(Tab, Struck))));
        Is("The line through a tab ends where the tab does", "108", string.Join(' ', All<RectItem>(Items(folder, Paragraph(0, "", Run("end", Struck), Run(Tab, Struck)))).Select(r => r.X + r.Width).DefaultIfEmpty(0).Max().ToString("0", CultureInfo.InvariantCulture)));
        // Signs the letters' own font does not have come from another one.
        foreach (var (kind, sign) in new[] { ("dot", '\uFF0E'), ("comma", '\u3001'), ("circle", '\u02DA'), ("underDot", '\uFF0E') })
        {
            var signs = All<TextItem>(Items(folder, Paragraph(0, "", Run("two words", $"<w:em w:val=\"{kind}\"/>")))).Where(t => t.Text == sign.ToString()).ToList();
            Is($"Emphasis by a {kind}", "8 True", $"{signs.Count} {signs.All(t => t.Font.HasGlyph(sign))}");
        }
    }
}
