using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate;

namespace XlsxCheck.Checks;

/// <summary>
/// Controls of forms in texts and on slides of OpenDocument files: their boxes, signs, values and words as LibreOffice prints them (measured
/// with version 26.8 under German regional settings), bound to the data of an XForms model, and changed and saved into the file.
/// </summary>
public sealed class OdfControlSteps : SmallSteps
{
    public override string Name => "odfcontrols";

    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main", P = "http://schemas.openxmlformats.org/presentationml/2006/main",
        Form = "urn:oasis:names:tc:opendocument:xmlns:form:1.0";

    const string Names = "xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" "
        + "xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" "
        + "xmlns:meta=\"urn:oasis:names:tc:opendocument:xmlns:meta:1.0\" xmlns:number=\"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0\" xmlns:presentation=\"urn:oasis:names:tc:opendocument:xmlns:presentation:1.0\" "
        + "xmlns:form=\"urn:oasis:names:tc:opendocument:xmlns:form:1.0\" xmlns:xforms=\"http://www.w3.org/2002/xforms\" xmlns:ooo=\"http://openoffice.org/2004/office\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" xmlns:fs=\"urn:freeslate:layout\"";

    string at = "";

    public override void Run(string folder)
    {
        at = folder;
        Looks();
        Values();
        Data();
        Saving();
    }

    /// <summary>A flat file whose controls stand one below the other, each 5 cm wide and 1 cm high (141.7 × 28.3 points).</summary>
    static byte[] File(bool slides, string[] controls, string look = "", string letters = "", string styles = "", string data = "", string generator = "LibreOffice/26.8")
    {
        var forms = $"<office:forms>{data}<form:form form:name=\"Form\">{string.Concat(controls.Select((c, i) => c.Insert(c.IndexOfAny([' ', '>', '/']), $" xml:id=\"c{i}\" form:id=\"c{i}\"")))}</form:form></office:forms>";
        var shapes = string.Concat(controls.Select((_, i) => string.Create(CultureInfo.InvariantCulture, $"<draw:control {(slides ? "" : "text:anchor-type=\"page\" text:anchor-page-number=\"1\" ")}draw:style-name=\"g\" draw:text-style-name=\"p\" svg:x=\"1cm\" svg:y=\"{1 + 2 * i}cm\" svg:width=\"5cm\" svg:height=\"1cm\" draw:control=\"c{i}\"/>")));
        var body = slides ? $"<office:presentation><draw:page draw:name=\"P\" draw:master-page-name=\"Standard\">{forms}{shapes}</draw:page></office:presentation>" : $"<office:text>{forms}{shapes}<text:p>Words</text:p></office:text>";
        return Encoding.UTF8.GetBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\"?><office:document {Names} office:version=\"1.3\" office:mimetype=\"application/vnd.oasis.opendocument.{(slides ? "presentation" : "text")}\"><office:meta><meta:generator>{generator}</meta:generator></office:meta>"
            + "<office:styles><style:default-style style:family=\"paragraph\"><style:text-properties fo:font-family=\"Arial\" fo:font-size=\"20pt\"/></style:default-style></office:styles>"
            + $"<office:automatic-styles>{styles}<style:style style:name=\"g\" style:family=\"graphic\"{(styles.Length > 0 ? " style:data-style-name=\"N\"" : "")}><style:graphic-properties {look} style:vertical-pos=\"from-top\" style:vertical-rel=\"page\" style:horizontal-pos=\"from-left\" style:horizontal-rel=\"page\" style:wrap=\"run-through\"/></style:style>"
            + $"<style:style style:name=\"p\" style:family=\"paragraph\">{letters}</style:style><style:page-layout style:name=\"pm\"><style:page-layout-properties fo:page-width=\"20cm\" fo:page-height=\"28cm\" fo:margin=\"1cm\"/></style:page-layout></office:automatic-styles>"
            + $"<office:master-styles><style:master-page style:name=\"Standard\" style:page-layout-name=\"pm\"/></office:master-styles><office:body>{body}</office:body></office:document>");
    }

    static string Points(XAttribute? emu) => ((double?)emu / 12700)?.ToString("0.#", CultureInfo.InvariantCulture) ?? "?";

    /// <summary>A shape as "form x,y w×h fill line: words", a group as what it holds in brackets.</summary>
    static string Told(XElement shape)
    {
        if (shape.Name == P + "grpSp")
            return "[" + string.Join(" | ", shape.Elements().Where(e => e.Name == P + "sp" || e.Name == P + "grpSp").Select(Told)) + "]";
        var properties = shape.Element(P + "spPr")!;
        var (box, line) = (properties.Element(A + "xfrm")!, properties.Element(A + "ln"));
        string Color(XElement? holder) => (string?)holder?.Element(A + "solidFill")?.Element(A + "srgbClr")?.Attribute("val") ?? "-";
        var body = shape.Element(P + "txBody");
        var words = string.Join("/", body?.Elements(A + "p").Select(p => string.Concat(p.Descendants(A + "t").Select(t => t.Value))) ?? []);
        if (words.Length > 0)
        {
            var (run, inset) = (body!.Descendants(A + "rPr").First(), body.Element(A + "bodyPr")!);
            words = $": \"{words}\" {(string?)run.Element(A + "latin")?.Attribute("typeface")} {(int?)run.Attribute("sz") / 100.0} {(Color(run) is var ink && ink == "-" ? "000000" : ink)} {(string?)body.Descendants(A + "pPr").FirstOrDefault()?.Attribute("algn") ?? "l"} {inset.Attribute("anchor")?.Value} {Points(inset.Attribute("lIns"))}{(inset.Attribute("wrap")?.Value == "none" ? "" : " wraps")}";
        }
        return $"{(string?)properties.Element(A + "prstGeom")?.Attribute("prst") ?? "path"} {Points(box.Element(A + "off")?.Attribute("x"))},{Points(box.Element(A + "off")?.Attribute("y"))} "
            + $"{Points(box.Element(A + "ext")?.Attribute("cx"))}×{Points(box.Element(A + "ext")?.Attribute("cy"))} {Color(properties)} {Color(line)}{(line?.Attribute("w") is { } thick ? " " + Points(thick) : "")}{words}";
    }

    static List<XElement> Shapes(byte[] file)
    {
        using var zip = new ZipArchive(new MemoryStream(PresentationDocument.Open(file).ToArray(PresentationFormat.OpenXml)));
        using var part = zip.GetEntry("ppt/slides/slide1.xml")!.Open();
        return [.. XDocument.Load(part).Descendants(P + "spTree").Single().Elements().Where(e => e.Name == P + "sp" || e.Name == P + "grpSp" || e.Name == P + "pic")];
    }

    static string Drawn(string control, string look = "", string letters = "") => Shapes(File(slides: true, [control], look, letters)) is [var shape] ? Told(shape) : "none";

    static string Choices(string kind, params string[] labels) => string.Concat(labels.Select(l => $"<form:{(kind == "listbox" ? "option" : "item")} form:label=\"{l.TrimStart('!')}\"{(l[0] == '!' ? " form:current-selected=\"true\"" : "")}/>"));

    void Looks()
    {
        const string bold = "<style:paragraph-properties fo:text-align=\"end\"/><style:text-properties fo:font-family=\"Arial\" fo:font-size=\"14pt\" fo:font-weight=\"bold\" fo:color=\"#c00000\"/>";
        const string box = "rect 28.3,28.3 141.7×28.3";
        // The letters of the document's paragraphs are not those of its controls: these have their own, of the program that shows them.
        Is("a field", $"{box} - 000000 0.2: \"Ada\" Segoe UI 8 000000 l ctr 2.1", Drawn("<form:text form:current-value=\"Ada\"/>"));
        Is("a field with letters of its own", $"{box} - 000000 0.2: \"Ada\" Arial 14 C00000 r ctr 2.1", Drawn("<form:text form:current-value=\"Ada\"/>", letters: bold));
        Is("a filled field without a border", $"{box} FFFF99 -: \"Ada\" Segoe UI 8 000000 l ctr 2.1", Drawn("<form:text form:current-value=\"Ada\"/>", "fo:background-color=\"#ffff99\" fo:border=\"none\""));
        Is("a field with a colored border", $"{box} - 00A933 0.2: \"Ada\" Segoe UI 8 000000 l ctr 2.1", Drawn("<form:text form:current-value=\"Ada\"/>", "fo:border=\"0.06pt solid #00a933\""));
        Is("a field of several lines", $"{box} - A0A0A0 0.2: \"Ada/Bob\" Segoe UI 8 000000 l t 2.1 wraps", Drawn("<form:textarea form:current-value=\"Ada&#10;Bob\"/>"));
        Is("a label", $"{box} - -: \"A label\" Segoe UI 8 000000 l t 0", Drawn("<form:fixed-text form:label=\"~A label\"/>"));
        Is("a label at the bottom that wraps", $"{box} - -: \"A label\" Segoe UI 8 000000 l b 0 wraps", Drawn("<form:fixed-text form:label=\"A label\" form:multi-line=\"true\"/>", "draw:textarea-vertical-align=\"bottom\""));
        Is("a button", $"{box} C0C0C0 A0A0A0 0.3: \"R~D\" Segoe UI 8 000000 ctr ctr 0.4", Drawn("<form:button form:label=\"~R~~D\"/>"));
        Is("a colored button", $"{box} FFFF99 A0A0A0 0.3: \"Go\" Segoe UI 8 000000 ctr t 0.4", Drawn("<form:button form:label=\"Go\"/>", "fo:background-color=\"#ffff99\" draw:textarea-vertical-align=\"top\""));
        const string whole = "rect 0,0 141.7×28.3 - -";
        Is("a check box", $"[{whole} | rect 0.3,0.3 7.9×7.9 FFFFFF 000000 0.6 | rect 11.5,-6.4 130.2×21.3 - -: \"Yes\" Segoe UI 8 000000 l ctr 0]", Drawn("<form:checkbox form:label=\"Yes\"/>", "fo:background-color=\"#ffff99\""));
        Is("a checked one in the middle", $"[{whole} | rect 0.3,10.2 7.9×7.9 FFFFFF 000000 0.6 | path 0,9.9 8.5×8.5 - 000000 0.6 | rect 11.5,3.5 130.2×21.3 - -: \"Yes\" Segoe UI 8 000000 l ctr 0]",
            Drawn("<form:checkbox form:label=\"Yes\" form:current-state=\"checked\"/>", "draw:textarea-vertical-align=\"middle\""));
        Is("one of an unknown state", "rect 0.3,0.3 7.9×7.9 C0C0C0 000000 0.6]", Drawn("<form:checkbox form:current-state=\"unknown\"/>").Split(" | ")[1]);
        Is("a radio button", $"[{whole} | ellipse 0.3,0.4 7.8×7.8 FFFFFF 000000 0.6 | rect 11.5,-6.4 130.2×21.3 - -: \"Yes\" Segoe UI 8 000000 l ctr 0]", Drawn("<form:radio form:label=\"Yes\"/>"));
        Is("a chosen one", $"[{whole} | ellipse 0.3,0.4 7.8×7.8 FFFFFF 000000 0.6 | ellipse 1.2,1.3 6×6 000000 -]", Drawn("<form:radio form:current-selected=\"true\"/>"));
        Is("a list that drops down", $"{box} - 000000 0.2: \"two\" Segoe UI 9 000000 l ctr 2.1", Drawn($"<form:listbox form:dropdown=\"true\">{Choices("listbox", "one", "!two")}</form:listbox>"));
        Is("a list", "[rect 0,0 141.7×28.3 - 000000 0.2: \"one/\" Segoe UI 8 000000 l t 2.1 | rect 0,10.6 141.7×12.1 000000 -: \"two\" Segoe UI 8 FFFFFF l t 2.1]", Drawn($"<form:listbox>{Choices("listbox", "one", "!two", "three")}</form:listbox>"));
        Is("a list with nothing chosen", $"{box} - 000000 0.2: \"one/two\" Segoe UI 8 000000 l t 2.1", Drawn($"<form:listbox>{Choices("listbox", "one", "two", "three")}</form:listbox>"));
        Is("a list with a field", "[rect 0,0 141.7×28.3 - 000000 0.2 | rect 0,0 141.7×14.6 - 000000 0.2: \"two\" Segoe UI 8 000000 l ctr 2.1 | rect 0,14.6 141.7×13.7 - -: \"one\" Segoe UI 8 000000 l t 2.1]",
            Drawn($"<form:combobox form:current-value=\"two\">{Choices("combobox", "one", "two")}</form:combobox>"));
        Is("a box around others", $"[{whole} | path 0,0 141.7×28.3 - 808080 0.3 | rect 1.3,0 139.2×10.6 - -: \"Group\" Segoe UI 8 000000 l ctr 0]", Drawn("<form:frame form:label=\"Group\"/>"));
        Is("a bar", "[rect 0,0 141.7×28.3 F7F7F7 - | rect 0,0 28.3×28.3 F0F0F0 A0A0A0 0.3 | rect 113.4,0 28.3×28.3 F0F0F0 A0A0A0 0.3 | rect 70.1,0 1.5×28.3 F0F0F0 A0A0A0 0.3 | path 8.1,2 12.2×24.4 000000 - | path 121.5,2 12.2×24.4 000000 -]",
            Drawn("<form:value-range form:control-implementation=\"ooo:com.sun.star.form.component.ScrollBar\" form:min-value=\"0\" form:max-value=\"100\" form:current-value=\"50\"/>"));
        Is("a bar at its beginning", "path 8.1,2 12.2×24.4 A0A0A0 -", Drawn("<form:value-range form:control-implementation=\"ooo:com.sun.star.form.component.ScrollBar\" form:value=\"50\"/>").Split(" | ")[4]);
        Is("buttons to count with", "[rect 0,0 141.7×28.3 F0F0F0 696969 0.3 | rect 0,14.2 141.7×14.2 F0F0F0 696969 0.3 | path 64.1,3.7 13.6×6.8 000000 - | path 64.1,17.9 13.6×6.8 A0A0A0 -]",
            Drawn("<form:value-range form:control-implementation=\"ooo:com.sun.star.form.component.SpinButton\" form:orientation=\"vertical\"/>"));
        // The rows of a grid are those of a database: whoever opened that puts them there.
        const string column = "<form:column form:label=\"First\"><form:text><form:properties><form:property form:property-name=\"Width\" office:value-type=\"float\" office:value=\"200\"/></form:properties></form:text></form:column><form:column form:label=\"Second\"><form:text/></form:column>";
        Is("a grid", "First 56.7 Second 37.8", string.Join(' ', Shapes(File(slides: true, [$"<form:grid>{column}</form:grid>"]))[0].Elements(P + "sp").Where(s => s.Element(P + "txBody") != null).Select(s => s.Value + " " + Points(s.Descendants(A + "ext").First().Attribute("cx")))));
        Is("a grid with a row", "First Second 1 zwei", string.Join(' ', Shapes(File(slides: true, [$"<form:grid>{column}<fs:row><fs:cell>1</fs:cell><fs:cell>zwei</fs:cell></fs:row></form:grid>"]))[0].Elements(P + "sp").Where(s => s.Element(P + "txBody") != null).Select(s => s.Value).Order(StringComparer.Ordinal).OrderBy(w => w is "1" or "zwei")));
        Is("hidden ones and bars to move with are not seen", "none none", Drawn("<form:hidden form:value=\"x\"/>") + " " + Drawn("<form:generic-control form:control-implementation=\"ooo:com.sun.star.form.component.NavigationToolBar\"/>"));
        Is("one that is not printed is there and not seen", "1", (string?)Shapes(File(slides: true, ["<form:text form:printable=\"false\"/>"]))[0].Descendants(P + "cNvPr").First().Attribute("hidden"));
    }

    /// <summary>The words a control shows in a text.</summary>
    static string Shown(string control, string styles = "", string generator = "LibreOffice/26.8", string data = "")
    {
        using var zip = new ZipArchive(new MemoryStream(WordDocument.Open(File(slides: false, [control], styles: styles, data: data, generator: generator)).ToArray()));
        using var part = zip.GetEntry("word/document.xml")!.Open();
        return string.Join("/", XDocument.Load(part).Descendants().Where(e => e.Name.LocalName == "txbxContent").SelectMany(b => b.Elements()).Select(p => p.Value.Replace('\u00A0', ' ')).Where(v => v.Length > 0));
    }

    void Values()
    {
        // What a field begins with is not what it holds: LibreOffice leaves out the value of an empty one.
        Is("a value to begin with, of LibreOffice", "", Shown("<form:text form:value=\"First\"/>"));
        Is("a value to begin with, of others", "First", Shown("<form:text form:value=\"First\"/>", generator: "Other"));
        Is("a password", "***", Shown("<form:password form:current-value=\"abc\"/>"));
        Is("a password with a sign of its own", "xxx", Shown("<form:password form:echo-char=\"x\" form:current-value=\"abc\"/>"));
        Is("a number", "1234,50", Shown("<form:number form:current-value=\"1234.5\"/>"));
        Is("a number of three places", "1234,500", Shown("<form:formatted-text form:control-implementation=\"ooo:com.sun.star.form.component.NumericField\" form:current-value=\"1234.5\"><form:properties><form:property form:property-name=\"DecimalAccuracy\" office:value-type=\"float\" office:value=\"3\"/></form:properties></form:formatted-text>"));
        Is("a value without a format", "1234,5", Shown("<form:formatted-text form:current-value=\"1234.5\"/>"));
        Is("an amount", "12,50 €", Shown("<form:generic-control form:control-implementation=\"ooo:com.sun.star.form.component.CurrencyField\"><form:properties><form:property form:property-name=\"DefaultValue\" office:value-type=\"float\" office:value=\"12.5\"/></form:properties></form:generic-control>"));
        Is("a pattern", "AB-12", Shown("<form:generic-control form:control-implementation=\"ooo:com.sun.star.form.component.PatternField\"><form:properties><form:property form:property-name=\"Text\" office:value-type=\"string\" office:string-value=\"AB-12\"/></form:properties></form:generic-control>"));
        Is("a day", "04.03.2020", Shown("<form:date form:current-value=\"2020-03-04\"/>"));
        Is("a day as older files have it", "04.03.2020", Shown("<form:date form:current-value=\"20200304\"/>"));
        Is("a day long ago", "10.12.1815", Shown("<form:date form:current-value=\"1815-12-10\"/>"));
        Is("a time", "15:07", Shown("<form:time form:current-value=\"PT15H7M9S\"/>"));
        Is("a time as older files have it", "15:07", Shown("<form:time form:current-value=\"15070900\"/>"));
        // The forms of LibreOffice's fields for days and times, and what it prints of them: the order is the style's, the signs are the reader's.
        static string Style(string parts, string kind = "date") => $"<number:{kind}-style style:name=\"N\">{string.Concat(parts.Select(c => c switch
        {
            'd' => "<number:day/>", 'D' => "<number:day number:style=\"long\"/>", 'm' => "<number:month/>", 'M' => "<number:month number:style=\"long\"/>", 'y' => "<number:year/>", 'Y' => "<number:year number:style=\"long\"/>",
            'W' => "<number:day-of-week number:style=\"long\"/>", 'B' => "<number:month number:style=\"long\" number:textual=\"true\"/>", 'h' => "<number:hours/>", 'n' => "<number:minutes number:style=\"long\"/>", 's' => "<number:seconds number:style=\"long\"/>", 'a' => "<number:am-pm/>",
            _ => $"<number:text>{c}</number:text>",
        }))}</number:{kind}-style>";
        foreach (var (form, wanted) in new[] { ("d-m-y", "04.03.20"), ("D-M-Y", "04.03.2020"), ("M/D/y", "03.04.20"), ("Y/M/D", "2020.03.04"), ("y-M-D", "20-03-04"), ("Y-M-D", "2020-03-04"), ("W, D. B Y", "Mittwoch, 4. März 2020") })
            Is($"a day as {form}", wanted, Shown("<form:date form:current-value=\"2020-03-04\"/>", Style(form)));
        foreach (var (form, wanted) in new[] { ("h:n", "06:05"), ("h:n:s", "06:05:09"), ("h:n a", "06:05AM"), ("h:n:s a", "06:05:09AM") })
            Is($"a time as {form}", wanted, Shown("<form:time form:current-value=\"06:05:09\"/>", Style(form, "time")));
        Is("a chosen entry", "two", Shown($"<form:listbox form:dropdown=\"true\">{Choices("listbox", "one", "!two")}</form:listbox>"));
        Is("words longer than the field", "Words that are longer than the box has room for", Shown("<form:text form:current-value=\"Words that are longer than the box has room for\"/>"));
    }

    /// <summary>Controls bound to the data of an XForms model.</summary>
    void Data()
    {
        const string model = "<xforms:model id=\"M\"><xforms:instance id=\"I\"><data xmlns=\"\"><name first=\"Ada\">Lovelace</name><born>1815-12-10</born><member>true</member><color>g</color><list><item>one</item><item>two</item></list><sum/></data></xforms:instance>"
            + "<xforms:bind id=\"name\" nodeset=\"/data/name\"/><xforms:bind id=\"first\" nodeset=\"/data/name/@first\"/><xforms:bind id=\"born\" nodeset=\"/data/born\"/><xforms:bind id=\"member\" nodeset=\"/data/member\"/><xforms:bind id=\"color\" nodeset=\"/data/color\"/>"
            + "<xforms:bind id=\"list\" nodeset=\"/data/list\"><xforms:bind id=\"items\" nodeset=\"item\"/><xforms:bind id=\"second\" nodeset=\"item[2]\"/></xforms:bind><xforms:bind id=\"sum\" nodeset=\"/data/sum\" calculate=\"concat(../name/@first, ' ', count(../list/item) * 2)\"/></xforms:model>";
        string Bound(string control) => Shown(control, data: model);
        Is("a bound field", "Lovelace", Bound("<form:text xforms:bind=\"name\" form:current-value=\"old\"/>"));
        // What a binding calculates comes from the file: whatever it holds, it does not end the program.
        foreach (var (what, path) in new[] { ("a long sum", "1" + string.Concat(Enumerable.Repeat(" + 1", 60_000))), ("many brackets", new string('(', 60_000) + "1" + new string(')', 60_000)), ("many steps", "/data" + string.Concat(Enumerable.Repeat("/..", 60_000))) })
            Is("a binding with " + what, "", Shown("<form:text xforms:bind=\"sum\"/>", data: model.Replace("concat(../name/@first, ' ', count(../list/item) * 2)", path)));
        Is("a field bound to an attribute", "Ada", Bound("<form:text xforms:bind=\"first\"/>"));
        Is("a bound day", "10.12.1815", Bound("<form:date xforms:bind=\"born\"/>"));
        Is("a binding within another", "two", Bound("<form:text xforms:bind=\"second\"/>"));
        Is("a calculated value", "Ada 4", Bound("<form:text xforms:bind=\"sum\"/>"));
        Is("a bound list", "green", Bound("<form:listbox form:dropdown=\"true\" xforms:bind=\"color\"><form:option form:label=\"red\" form:value=\"r\"/><form:option form:label=\"green\" form:value=\"g\"/></form:listbox>"));
        Is("a list whose entries are data", "one/two", Bound("<form:listbox form:xforms-list-source=\"items\"/>"));
        Is("a control bound to nothing there is", "own", Bound("<form:text xforms:bind=\"missing\" form:current-value=\"own\"/>"));
        int Parts(string control) => Shapes(File(slides: true, [control], data: model))[0].Elements(P + "sp").Count();
        Is("a bound box is checked", 3, Parts("<form:checkbox xforms:bind=\"member\"/>"));
        Is("a bound radio button is chosen", "3 2", $"{Parts("<form:radio xforms:bind=\"color\" form:value=\"g\"/>")} {Parts("<form:radio xforms:bind=\"color\" form:value=\"r\"/>")}");

        var changed = Changed(slides: true, "<form:text xforms:bind=\"name\"/>", "Byron", data: model);
        Is("changed words of a bound field are the data's", "Byron | ", (string?)changed.Descendants("name").Single() + " | " + (string?)changed.Descendants(Form + "text").Single().Attribute(Form + "current-value"));
    }

    /// <summary>A file with one control whose words were changed and that was saved, as text.</summary>
    XDocument Changed(bool slides, string control, string words, string data = "", string styles = "")
    {
        var file = File(slides, [control], data: data, styles: styles);
        var path = Path.Combine(at, slides ? "changed.fodp" : "changed.fodt");
        if (slides)
        {
            var deck = PresentationDocument.Open(file);
            var paragraph = deck.Slides[0].Bodies[0].Paragraphs[0];
            deck.Replace(paragraph, 0, deck.Text(paragraph).Length, words);
            deck.Save(path);
        }
        else
        {
            var document = WordDocument.Open(file);
            var (first, boxes) = (document.Beginning!.Value, new List<int>());
            for (var i = 0; i < document.Text(first).Length && boxes.Count == 0; i++)
                boxes = [.. document.TextBoxParagraphs(first, i), .. document.GroupTexts(first, i).SelectMany(g => g)];
            document.Replace(boxes[0], 0, document.Text(boxes[0]).Length, words);
            document.Save(path);
        }
        return XDocument.Load(path);
    }

    void Saving()
    {
        string Attribute(string control, string words, string name, bool slides, string styles = "")
        {
            var saved = Changed(slides, control, words, styles: styles);
            var held = saved.Descendants().First(e => e.Attribute(Form + "id")?.Value == "c0");
            return $"{(string?)held.Attribute(Form + name)} {saved.Descendants().Count(e => e.Name.LocalName == "control")}";
        }
        foreach (var slides in new[] { true, false })
        {
            var where = slides ? "on a slide" : "in a text";
            Is($"a changed field {where}", "Bob 1", Attribute("<form:text form:current-value=\"Ada\"/>", "Bob", "current-value", slides));
            Is($"a changed label {where}", "~~No 1", Attribute("<form:checkbox form:label=\"~Yes\" form:current-state=\"checked\"/>", "~No", "label", slides));
            Is($"a changed day {where}", "2023-05-04 1", Attribute("<form:date form:current-value=\"2020-03-04\"/>", "04.05.2023", "current-value", slides));
            Is($"a day written otherwise {where}", "2020-03-04 0", Attribute("<form:date form:current-value=\"2020-03-04\"/>", "4.5.2023", "current-value", slides));
            Is($"a changed time {where}", "PT16H08M00S 1", Attribute("<form:time form:current-value=\"PT15H7M9S\"/>", "16:08", "current-value", slides));
            Is($"a changed number {where}", "2345.25 1", Attribute("<form:number form:current-value=\"1234.5\"/>", "2345,25", "current-value", slides));
            Is($"no day any more {where}", "2020-03-04 0", Attribute("<form:date form:current-value=\"2020-03-04\"/>", "soon", "current-value", slides));
        }
        var other = Changed(slides: true, $"<form:listbox form:dropdown=\"true\">{Choices("listbox", "one", "!two")}</form:listbox>", "one");
        Is("another entry is chosen", "one", (string?)other.Descendants(Form + "option").Single(o => o.Attribute(Form + "current-selected") != null).Attribute(Form + "label"));
        var called = Changed(slides: true, $"<form:listbox form:dropdown=\"true\">{Choices("listbox", "one", "!two")}</form:listbox>", "three");
        Is("the chosen entry is called otherwise", "one three", string.Join(' ', called.Descendants(Form + "option").Select(o => (string?)o.Attribute(Form + "label"))));

        // Unchanged, and moved.
        var file = File(slides: true, ["<form:checkbox form:label=\"Yes\"/>", "<form:text form:current-value=\"Ada\"/>"]);
        var path = Path.Combine(at, "moved.fodp");
        PresentationDocument.Open(file).Save(path);
        Is("nothing changed", true, file.AsSpan().SequenceEqual(System.IO.File.ReadAllBytes(path)));
        var moved = PresentationDocument.Open(file);
        foreach (var shape in moved.Shapes(moved.Slides[0].Id).ToList())
            moved.PlaceShape(moved.Slides[0].Id, shape.Id, shape.Place!.Value.X + 72, shape.Place!.Value.Y + 36, shape.Place!.Value.Width * 2, shape.Place!.Value.Height);
        moved.Save(path);
        Is("moved controls stay controls", "3.54cm,2.27cm 10cm×1cm 3.54cm,4.27cm 10cm×1cm", string.Join(' ', XDocument.Load(path).Descendants().Where(e => e.Name.LocalName == "control")
            .Select(e => string.Join(' ', new[] { ("x", ","), ("y", " "), ("width", "×"), ("height", "") }.Select(n => (string?)e.Attributes().First(a => a.Name.LocalName == n.Item1) + n.Item2)).Replace(", ", ",").Replace("× ", "×").Replace("  ", " "))));
    }
}
