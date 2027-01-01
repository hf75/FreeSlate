using System.IO.Compression;
using System.Xml.Linq;
using FreeSlate;

namespace XlsxCheck.Checks;

/// <summary>Notes, numbers, lists and the ends of paragraphs in <see cref="OdfWrittenSteps"/>.</summary>
public sealed partial class OdfWrittenSteps
{
    const string Raised = "<w:vertAlign w:val=\"superscript\"/>";

    static string Noted(string kind, params string[] notes) => string.Concat(notes.Select((n, i) => $"<w:{kind} w:id=\"{i + 2}\">{n}</w:{kind}>"));

    static string To(int note, string look = Raised, string kind = "footnote") => $"<w:r><w:rPr>{look}</w:rPr><w:{kind}Reference w:id=\"{note}\"/></w:r>";

    static string Sign(string look = Raised, string kind = "footnote") => $"<w:r><w:rPr>{look}</w:rPr><w:{kind}Ref/></w:r>";

    /// <summary>The signs of notes: how they look in the text and before the note, and what stands behind them there.</summary>
    void Notes()
    {
        const string named = "<w:rStyle w:val=\"Sign\"/>";
        foreach (var (what, look, looks, behind) in new[]
        {
            ("signs of one style", named, "", " "), ("signs with looks of their own", Raised + Sized(30), "", " "), ("a tab behind signs that hang", named, "<w:ind w:left=\"567\" w:hanging=\"567\"/>", "\t"),
            ("a tab behind signs that do not hang", named, "", "\t"), ("signs that hang without a tab", named, "<w:ind w:left=\"567\" w:hanging=\"567\"/>", ""),
        })
        {
            var made = Text(what, Word(Around(R("aa") + To(2, look) + R(" bb") + To(3, look)), Style("Sign", letters: Raised, kind: "character"), parts:
                ("footnotes", Noted("footnote", [.. new[] { "cc", "dd" }.Select(t => Around(Sign(look) + (behind == "\t" ? Tab + R(t) : R(behind + t)), looks))]))));
            Says(what, made.Said("text:notes-configuration", "text:note-class", "text:citation-style-name", "text:citation-body-style-name"), made.Said("style:style", "style:name", "style:parent-style-name", "fs:sign!"), made.Setting("NoGapAfterNoteNumber"));
        }
    }

    /// <summary>A list of one level that says what is given of its numbers, its place and its letters.</summary>
    static string Level(string format, string text, string looks = "<w:ind w:left=\"567\" w:hanging=\"567\"/>", string letters = "", string more = "", int list = 1) =>
        $"<w:abstractNum w:abstractNumId=\"{list}\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"{format}\"/>{more}<w:lvlText w:val=\"{text}\"/><w:lvlJc w:val=\"left\"/><w:pPr>{looks}</w:pPr><w:rPr>{letters}</w:rPr></w:lvl></w:abstractNum>";

    static string Lists(params string[] levels) => string.Concat(levels) + string.Concat(levels.Select((_, i) => $"<w:num w:numId=\"{i + 1}\"><w:abstractNumId w:val=\"{i + 1}\"/></w:num>"));

    static string Listed(int list = 1) => $"<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"{list}\"/></w:numPr>";

    /// <summary>What the numbers of lists look like, how they are counted, and where they and their text stand.</summary>
    void NumbersOfLists()
    {
        var formats = new[] { "lowerLetter", "ideographDigital", "chineseCounting", "chineseCountingThousand", "chineseLegalSimplified", "koreanCounting", "koreanLegal", "japaneseLegal", "decimalZero", "ideographTraditional" };
        var made = Text("ways to count", Word(string.Concat(formats.Select((_, i) => P($"a{i}", Listed(i + 1)) + P($"b{i}", Listed(i + 1)))) + string.Concat(Enumerable.Range(0, 10).Select(i => P($"c{i}", Listed(3)))),
            parts: ("numbering", Lists([.. formats.Select((f, i) => Level(f, "%1.", list: i + 1))]))));
        // By the signs and the examples of ECMA-376, 17.18.59.
        foreach (var (format, said) in new[]
        {
            ("chineseLegalSimplified", "壹 壹拾 壹拾壹 贰拾壹 壹佰零伍 壹仟零壹拾 壹万贰仟叁佰肆拾伍"), ("ideographLegalTraditional", "壹 壹拾 壹拾壹 貳拾壹 壹佰零伍 壹仟零壹拾 壹萬貳仟參佰肆拾伍"),
            ("japaneseLegal", "壱 壱拾 壱拾壱 弐拾壱 壱百伍 壱阡壱拾 壱萬弐阡参百四拾伍"), ("koreanCounting", "일 십 십일 이십일 백오 천십 만이천삼백사십오"), ("koreanLegal", "하나 열 열하나 스물하나 백오 천십 만이천삼백사십오"),
        })
            Is($"numbers as {format}", said, string.Join(' ', new[] { 1, 10, 11, 21, 105, 1010, 12345 }.Select(n => FreeSlate.Docx.NumberText.Format(n, format))));
        Says("ways to count", made.Said("text:list-level-style-number", "style:num-format", "style:num-letter-sync", "w:numFmt"));

        foreach (var (what, level, own) in new[]
        {
            ("a level of Word 6", Level("decimal", "%1.", more: "<w:legacy w:legacy=\"1\" w:legacySpace=\"120\" w:legacyIndent=\"360\"/>"), ""),
            ("a bullet without a sign", Level("bullet", ""), ""),
            ("a number without a sign whose text stands at its stop", Level("none", "", "<w:tabs><w:tab w:val=\"num\" w:pos=\"567\"/></w:tabs><w:ind w:left=\"567\" w:firstLine=\"0\"/>"), ""),
            ("a stop at the indent beside an indent of the paragraph's own", Level("decimal", "%1.", "<w:tabs><w:tab w:val=\"num\" w:pos=\"720\"/></w:tabs><w:ind w:left=\"720\" w:hanging=\"360\"/>"), "<w:ind w:left=\"0\" w:firstLine=\"0\"/>"),
            ("a paragraph's own stop of a number", Level("decimal", "%1."), "<w:tabs><w:tab w:val=\"num\" w:pos=\"1440\"/></w:tabs><w:ind w:left=\"0\" w:firstLine=\"0\"/>"),
            ("a label with letters of its own", Level("decimal", "%1.", letters: "<w:b/><w:color w:val=\"FF0000\"/>" + Sized(40)), ""),
            ("a bullet with letters of its own", Level("bullet", "x", letters: "<w:b/><w:color w:val=\"FF0000\"/>" + Sized(40)), ""),
        })
        {
            made = Text(what, Word(P("aa") + P("bb", Listed() + own) + P("cc", Listed() + own) + P("dd"), parts: ("numbering", Lists(level))));
            Says(what, made.Said("text:list-level-style-number", "text:style-name", "style:num-format", "w:numFmt"), made.Said("text:list-level-style-bullet", "text:style-name", "text:bullet-char"),
                made.Said("style:list-level-properties", "w:legacy"), made.Said("style:list-level-label-alignment", "text:label-followed-by", "text:list-tab-stop-position", "fo:margin-left", "w:suff"),
                made.Said("style:style", "style:name", "style:parent-style-name", "fs:sign!"), made.Looks("bb", "text:p", "style:paragraph-properties", "fo:margin-left"));
        }

        const string picture = "<w:numPicBullet w:numPicBulletId=\"0\"><w:pict><v:shape style=\"width:12pt;height:12pt\"><v:imagedata r:id=\"missing\"/></v:shape></w:pict></w:numPicBullet>";
        made = Text("a bullet whose picture is missing", Word(P("aa", Listed()) + P("bb"), parts: ("numbering", picture + Lists(Level("bullet", "x", more: "<w:lvlPicBulletId w:val=\"0\"/>")))));
        Says("a bullet whose picture is missing", made.Said("text:list-level-style-number", "style:num-format", "w:numFmt"), made.Said("text:list-level-style-bullet", "text:bullet-char"));
    }

    /// <summary>Fields that count for themselves, whose numbers Word never saves.</summary>
    void CountedFields()
    {
        var made = Text("fields that count", Word(P("aa") + Around(R("bb ") + Field("LISTNUM LegalDefault \\l 1") + R(" cc")) + Around(R("dd ") + Field("LISTNUM LegalDefault \\l 1") + R(" ee ") + Field("LISTNUM LegalDefault \\l 2") + R(" ff"))
            + Around(Field("AUTONUM") + R(" gg")) + Around(Field("AUTONUM") + R(" hh"))));
        Says("fields that count", made.Said("text:p", "="));
    }

    /// <summary>How large the end of a paragraph is, by which its number and the empty line behind its last break go.</summary>
    void ParagraphEnds()
    {
        static string Marked(string runs, int halves, string looks = "") => $"<w:p><w:pPr>{looks}<w:rPr>{Sized(halves)}</w:rPr></w:pPr>{runs}</w:p>";
        foreach (var (what, paragraph) in new[]
        {
            ("a number before larger letters", Marked(R("bb", Sized(48)), 16, Listed())), ("a line behind a last break", Marked($"<w:r><w:rPr>{Sized(48)}</w:rPr><w:t>bb</w:t><w:br/></w:r>", 16)),
            ("larger letters without either", Marked(R("bb", Sized(48)), 16)),
        })
        {
            var made = Text(what, Word(P("aa") + paragraph + P("cc"), parts: ("numbering", Lists(Level("decimal", "%1.")))));
            Says(what, made.Said("text:p", "loext:marker-style-name", "="), made.Said("style:text-properties", "fo:font-size"));
        }
    }

    /// <summary>
    /// Lines around letters, of which Word has more kinds than OpenDocument has words for: LibreOffice reads the one that is most like it, and here the line is what it was.
    /// </summary>
    void LinesAroundLetters()
    {
        foreach (var kind in new[] { "single", "dashed", "double", "wave", "dashDotStroked", "thinThickSmallGap" })
        {
            var what = $"letters in lines of the kind {kind}";
            var made = Text(what, Word(Around(R("aa ") + R("bb", $"<w:bdr w:val=\"{kind}\" w:sz=\"12\" w:space=\"1\" w:color=\"FF0000\"/>") + R(" cc"))));
            Is(what + ", the same at all sides", "", made.Said("style:text-properties", "loext:border-top!"));
            using var text = WordDocument.Open(Path.Combine(at, $"{number}.odt"));
            var word = Path.Combine(at, $"{number}-word.docx");
            text.Save(word);
            using var package = ZipFile.OpenRead(word);
            using var stream = package.GetEntry("word/document.xml")!.Open();
            var line = XDocument.Load(stream).Descendants(Prefixes["w"] + "bdr").First();
            Is(what + ", in Word again", $"{kind} 12", $"{(string?)line.Attribute(Prefixes["w"] + "val")} {(string?)line.Attribute(Prefixes["w"] + "sz")}");
        }
    }

    /// <summary>
    /// Runs that Word sets from right to left or from left to right against what their letters say: which way they go, and the font their digits, blanks and signs have there,
    /// for which OpenDocument has no words.
    /// </summary>
    void RunsFromTheRight()
    {
        const string fonts = "<w:rFonts w:ascii=\"Courier New\" w:hAnsi=\"Courier New\" w:cs=\"Tahoma\"/><w:sz w:val=\"24\"/><w:szCs w:val=\"36\"/>", right = fonts + "<w:rtl/>";
        foreach (var (what, looks) in new[] { ("", ""), (" of a paragraph from right to left", "<w:bidi/>") })
        {
            var made = Text("digits and signs in runs from right to left" + what, Word(Around(R("aa ", fonts) + R("\u05D0\u05D1 12, (34) \u05D2 ", right) + R("bb 56 ", fonts) + R("78 - ", right) + R("cc", fonts), looks) + P("zz")));
            Says("digits and signs in runs from right to left" + what, made.Said("style:text-properties", "w:rtl!"));
            Text("blanks in a row and alone in runs from right to left" + what, Word(Around(R("aa", fonts) + R("   ", right) + R("bb  cc", fonts) + R("  \u05D0   \u05D1  ", right) + R(" dd ", fonts) + R("\u05D2", right) + R(" ", right) + R("ee", fonts), looks) + P("zz")));
            // The second blank becomes an element of its own, which runs with the letters before it unless it says otherwise.
            Text("blanks of both ways beside each other" + what, Word(Around(R("aa ", fonts) + R("-", right) + R(" ", right) + R(" bb", fonts) + R(" ", fonts) + R(" ", right) + R("cc", fonts), looks) + P("zz")));
            Text("words and signs that Word sets from left to right" + what, Word(Around(R("\u05D0\u05D1 ", right) + R("12. ", fonts) + R("(aa) ", fonts) + R("\u05D2 ", right) + R("...", fonts) + R("\u05D3", right), looks) + P("zz")));
            Text("digits of Arabic and Hebrew runs" + what, Word(string.Concat(new[] { "ar-SA", "he-IL", "fa-IR" }.Select(l => Around(R("\u05D0 12 \u05D1 34", right + $"<w:lang w:bidi=\"{l}\"/>") + R(" aa", fonts), looks))) + P("zz")));
        }
        // In Word documents too: words set from left to right as a whole into a paragraph from right to left keep the space behind them where a line ends (measured with Word).
        var file = Path.Combine(at, $"{++number}.docx");
        System.IO.File.WriteAllBytes(file, Word(Around(R("\u05D0\u05D1\u05D2 ", right) + "<w:dir w:val=\"ltr\">" + R("\u05D3\u05D4", right) + R("aaaa ", fonts) + R(new string('b', 60), fonts) + "</w:dir>", "<w:bidi/>")));
        var pieces = OdfPlaceSteps.Pieces(DocxConverter.ToScenes(file), 1).ToList();
        double Left(string letters) => pieces.First(q => q.Text.Contains(letters)) is var piece ? piece.At(piece.Text.IndexOf(letters, StringComparison.Ordinal)).X : 0;
        Is("a line that ends within words set from left to right", "41.6", FormattableString.Invariant($"{Left("\u05D2") - Left("aaaa"):0.0}"));
    }
}
