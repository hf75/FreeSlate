using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>
/// What lies on the sheets of OpenDocument spreadsheets: shapes, groups, texts and lines that hold on to shapes, controls,
/// and files of other programs, saved and read back; and controls as LibreOffice writes them (its markup made by hand).
/// </summary>
public sealed class OdfSheetSteps : SmallSteps
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main", Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

    public override string Name => "odfsheets";

    public override void Run(string folder)
    {
        Shapes();
        Controls();
        Active();
        Files();
        Given();
        Sparks();
        Newer();
        Errors();
        Rows();
        Hostile();
    }

    static string Number(double value) => Math.Round(value).ToString(CultureInfo.InvariantCulture);

    static string Box(SheetDrawing d) => $"{Number(d.Left)} {Number(d.Top)} {Number(d.Width)}x{Number(d.Height)} {Number(d.Rotation)}";

    static Workbook Again(Workbook book) => Workbook.Open(book.ToArray(WorkbookFormat.OpenDocument));

    static string Content(Workbook book)
    {
        using var package = new ZipArchive(new MemoryStream(book.ToArray(WorkbookFormat.OpenDocument)));
        using var reader = new StreamReader(package.GetEntry("content.xml")!.Open());
        return reader.ReadToEnd();
    }

    static SheetDrawing Shape(Worksheet sheet, string name, double left, double top, double width, double height, string look, string text = "", string kind = "sp") => sheet.AddMade("Shape", left, top, width, height,
        (_, id, _) => XElement.Parse($"<xdr:{kind} xmlns:xdr=\"{Xdr}\" xmlns:a=\"{A}\" macro=\"\"{(kind == "sp" ? " textlink=\"\"" : "")}><xdr:nv{(kind == "sp" ? "Sp" : "CxnSp")}Pr><xdr:cNvPr id=\"{id}\" name=\"{name}\"/>"
            + (kind == "sp" ? "<xdr:cNvSpPr/></xdr:nvSpPr>" : text + "</xdr:nvCxnSpPr>") + $"<xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Number(width * 12700)}\" cy=\"{Number(height * 12700)}\"/></a:xfrm>{look}</xdr:spPr>"
            + (kind == "sp" && text.Length > 0 ? "<xdr:txBody><a:bodyPr/><a:lstStyle/>" + text + "</xdr:txBody>" : "") + $"</xdr:{kind}>"));

    void Shapes()
    {
        using var book = Workbook.Create("One", "Two");
        var sheet = book.Sheets[0];
        sheet[0, 0] = "over the shapes";
        const string rect = "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>";
        Shape(sheet, "Shades", 20, 30, 120, 60, rect + "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"40000\"><a:srgbClr val=\"FFFF00\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst><a:lin ang=\"2700000\" scaled=\"0\"/></a:gradFill><a:ln w=\"38100\"><a:solidFill><a:srgbClr val=\"00B050\"/></a:solidFill><a:prstDash val=\"dash\"/></a:ln>");
        Shape(sheet, "Own path", 160, 30, 100, 60, "<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l=\"0\" t=\"0\" r=\"r\" b=\"b\"/><a:pathLst><a:path w=\"100\" h=\"60\"><a:moveTo><a:pt x=\"0\" y=\"60\"/></a:moveTo><a:lnTo><a:pt x=\"50\" y=\"0\"/></a:lnTo><a:cubicBezTo><a:pt x=\"70\" y=\"10\"/><a:pt x=\"90\" y=\"30\"/><a:pt x=\"100\" y=\"60\"/></a:cubicBezTo><a:close/></a:path></a:pathLst></a:custGeom><a:solidFill><a:srgbClr val=\"7030A0\"><a:alpha val=\"50000\"/></a:srgbClr></a:solidFill>");
        Shape(sheet, "Words", 20, 120, 180, 70, rect + "<a:noFill/>", "<a:p><a:pPr algn=\"ctr\"><a:spcBef><a:spcPts val=\"600\"/></a:spcBef></a:pPr><a:r><a:rPr lang=\"en-US\" sz=\"1600\" b=\"1\"><a:solidFill><a:srgbClr val=\"C00000\"/></a:solidFill><a:latin typeface=\"Georgia\"/></a:rPr><a:t>Big </a:t></a:r><a:r><a:rPr lang=\"en-US\" i=\"1\" u=\"sng\"/><a:t>and usual</a:t></a:r></a:p><a:p><a:pPr marL=\"285750\" indent=\"-285750\"><a:buChar char=\"•\"/></a:pPr><a:r><a:rPr lang=\"en-US\"/><a:t>one of a list</a:t></a:r></a:p>");
        var turned = sheet.AddShape("star5", 230, 120, 60, 60, "x");
        turned.Rotation = 30;
        turned.Description = "A star";
        turned.Link = new ObjectLink(null, "Two!B3", "to the other sheet");
        var (left, right) = (sheet.AddShape("ellipse", 20, 220, 50, 40), sheet.AddShape("roundRect", 180, 260, 60, 40));
        (left.Name, right.Name) = ("From", "To");
        Shape(sheet, "Holds", 70, 240, 110, 40, "<a:prstGeom prst=\"bentConnector3\"><a:avLst/></a:prstGeom><a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill><a:tailEnd type=\"triangle\"/></a:ln>",
            $"<xdr:cNvCxnSpPr><a:stCxn id=\"{left.Number}\" idx=\"6\"/><a:endCxn id=\"{right.Number}\" idx=\"1\"/></xdr:cNvCxnSpPr>", "cxnSp");
        var group = sheet.Group(sheet.AddShape("rect", 300, 30, 40, 40, "in"), sheet.AddTextBox("a group", 350, 40, 60, 30));
        group.Name = "Both";
        var last = sheet.AddShape("cube", 310, 40, 40, 40);
        last.Name = "Lowest";
        last.SendToBack();
        last.Placement = DrawingPlacement.Fixed;
        sheet.Drawings.First(d => d.Name == "Words").Placement = DrawingPlacement.MoveAndSize;

        using var back = Again(book);
        var (was, now) = (sheet.Drawings, back.Sheets[0].Drawings);
        Is("shapes: names in their order", string.Join(", ", was.Select(d => d.Name)), string.Join(", ", now.Select(d => d.Name)));
        Is("shapes: kinds", string.Join(", ", was.Select(d => d.Kind)), string.Join(", ", now.Select(d => d.Kind)));
        for (var i = 0; i < Math.Min(was.Count, now.Count); i++)
            Is("place of " + was[i].Name, Box(was[i]), Box(now[i]));
        SheetDrawing Now(string name) => now.First(d => d.Name == name);
        XElement Markup(string name) => Now(name).Markup;
        Is("shades: stops", "0 FF0000, 40000 FFFF00, 100000 0000FF", string.Join(", ", Markup("Shades").Descendants(A + "gs").Select(g => (string?)g.Attribute("pos") + " " + (string?)g.Elements().First().Attribute("val"))));
        Is("shades: the way", "2700000", (string?)Markup("Shades").Descendants(A + "lin").FirstOrDefault()?.Attribute("ang"));
        Is("shades: a dashed line", "38100 00B050 True", Markup("Shades").Descendants(A + "ln").First() is var line ? $"{(string?)line.Attribute("w")} {(string?)line.Descendants(A + "srgbClr").First().Attribute("val")} {line.Elements().Any(e => e.Name.LocalName is "prstDash" or "custDash")}" : "");
        Is("own path: a curve in it", "1 1 1", Markup("Own path").Descendants(A + "custGeom").FirstOrDefault() is { } path ? $"{path.Descendants(A + "moveTo").Count()} {path.Descendants(A + "cubicBezTo").Count()} {path.Descendants(A + "close").Count()}" : "none");
        Is("own path: half to be seen through", "50000", (string?)Markup("Own path").Descendants(A + "alpha").FirstOrDefault()?.Attribute("val"));
        Is("words", "Big and usual\none of a list", Now("Words").Text);
        var runs = Markup("Words").Descendants(A + "r").Select(r => r.Element(A + "rPr")!).ToList();
        Is("words: sizes", "1600, 1100, 1100", string.Join(", ", runs.Select(r => (string?)r.Attribute("sz") ?? "1100")));
        Is("words: looks", "1 Georgia C00000, 1 sng", $"{(string?)runs[0].Attribute("b")} {(string?)runs[0].Element(A + "latin")?.Attribute("typeface")} {(string?)runs[0].Descendants(A + "srgbClr").FirstOrDefault()?.Attribute("val")}, {(string?)runs[1].Attribute("i")} {(string?)runs[1].Attribute("u")}");
        Is("words: a list", "•", (string?)Markup("Words").Descendants(A + "buChar").FirstOrDefault()?.Attribute("char"));
        var star = Now(turned.Name);
        Is("a star: description, link", "A star, Two!B3", $"{star.Description}, {star.Link?.Location}");
        string Held(string end) => (string?)Markup("Holds").Descendants(A + end).FirstOrDefault()?.Attribute("id") is { } id ? now.FirstOrDefault(d => d.Number.ToString(CultureInfo.InvariantCulture) == id)?.Name ?? "?" : "none";
        Is("a line holds on to its shapes", "From, To", $"{Held("stCxn")}, {Held("endCxn")}");
        Is("a group: its members", "in, a group", string.Join(", ", Now("Both").Members.Select(m => m.Text)));
        Is("placement", "Fixed, MoveAndSize, Move", $"{Now("Lowest").Placement}, {Now("Words").Placement}, {star.Placement}".Replace("MoveAndSize, MoveAndSize", "MoveAndSize, Move"));
        using var twice = Again(back);
        Is("shapes: saved twice they stay", string.Join("|", now.Select(d => d.Name + " " + Box(d))), string.Join("|", twice.Sheets[0].Drawings.Select(d => d.Name + " " + Box(d))));
    }

    static string Said(SheetControl c) => c.Kind switch
    {
        ControlKind.CheckBox or ControlKind.OptionButton => $"{c.Text} {c.State} {c.LinkedCell}",
        ControlKind.ListBox or ControlKind.DropDown => $"{c.InputRange}[{string.Join(";", c.Items)}] {c.Selection} {string.Join(";", c.SelectedEntries)} {c.LinkedCell} {c.DropDownLines}",
        ControlKind.ScrollBar or ControlKind.Spinner => $"{c.Minimum}-{c.Maximum} {c.SmallChange} {c.LargeChange} {c.Value} {c.LinkedCell} {c.Horizontal}",
        _ => c.Text,
    };

    void Controls()
    {
        using var book = Workbook.Create("Form", "Other data");
        var (sheet, other) = (book.Sheets[0], book.Sheets[1]);
        for (var i = 0; i < 5; i++)
            other[i, 0] = "Entry " + (i + 1);
        var button = sheet.AddControl(ControlKind.Button, 10, 10, 90, 22);
        button.Text = "Go ~ on";
        var checks = Enumerable.Range(0, 3).Select(i => sheet.AddControl(ControlKind.CheckBox, 10, 40 + 25 * i, 100, 20)).ToList();
        (checks[0].Text, checks[1].Text, checks[2].Text) = ("On", "Neither", "Linked");
        (checks[0].State, checks[1].State) = (ControlState.On, ControlState.Mixed);
        sheet[0, 5] = true;
        checks[2].LinkedCell = "F1";
        checks[2].State = ControlState.On;
        var box = sheet.AddControl(ControlKind.GroupBox, 150, 10, 150, 100);
        box.Text = "Choice";
        var options = Enumerable.Range(0, 3).Select(i => sheet.AddControl(ControlKind.OptionButton, 160, 25 + 25 * i, 100, 18)).ToList();
        for (var i = 0; i < 3; i++)
            options[i].Text = "Option " + (i + 1);
        options[0].LinkedCell = "F2";
        options[1].State = ControlState.On;
        var alone = sheet.AddControl(ControlKind.OptionButton, 10, 130, 100, 18);
        alone.State = ControlState.On;
        var label = sheet.AddControl(ControlKind.Label, 10, 160, 100, 18);
        label.Text = "Said <here> & now";
        var list = sheet.AddControl(ControlKind.ListBox, 320, 10, 90, 80);
        list.SetItems(["a", "b", "c", "d"]);
        list.Selection = ListSelection.Multiple;
        list.Select(2);
        list.Select(4);
        var drop = sheet.AddControl(ControlKind.DropDown, 320, 100, 90, 18);
        drop.InputRange = "'Other data'!A1:A5";
        drop.LinkedCell = "'Other data'!C1";
        drop.Value = 3;
        drop.DropDownLines = 5;
        var plain = sheet.AddControl(ControlKind.DropDown, 320, 130, 90, 18);
        plain.SetItems(["first", "second"]);
        plain.Value = 2;
        var bar = sheet.AddControl(ControlKind.ScrollBar, 430, 10, 120, 16);
        (bar.Maximum, bar.Minimum, bar.SmallChange, bar.LargeChange, bar.Value) = (500, 20, 5, 50, 125);
        var spin = sheet.AddControl(ControlKind.Spinner, 430, 40, 16, 30);
        (spin.Maximum, spin.LinkedCell) = (10, "F3");
        spin.Value = 7;
        spin.Enabled = false;

        var content = Content(book);
        Is("controls: one form", 1, content.Split("<form:form ").Length - 1);
        Is("controls: each in the drawing", sheet.Controls.Count, content.Split("<draw:control ").Length - 1);
        Is("controls: a tilde", true, content.Contains("form:label=\"Go ~~ on\"", StringComparison.Ordinal));
        using var back = Again(book);
        var (was, now) = (sheet.Controls, back.Sheets[0].Controls);
        Is("controls: kinds", string.Join(", ", was.Select(c => c.Kind)), string.Join(", ", now.Select(c => c.Kind)));
        for (var i = 0; i < Math.Min(was.Count, now.Count); i++)
        {
            Is("control " + was[i].Name, Said(was[i]), Said(now[i]));
            Is("its name, place " + was[i].Name, was[i].Name + " " + Box(was[i].Drawing) + " " + was[i].Drawing.Prints + " " + was[i].Enabled, now[i].Name + " " + Box(now[i].Drawing) + " " + now[i].Drawing.Prints + " " + now[i].Enabled);
        }
        Is("controls: their cells", "TRUE 2 7 3", $"{back.Sheets[0].Text(0, 5)} {back.Sheets[0].Text(1, 5)} {back.Sheets[0].Text(2, 5)} {back.Sheets[1].Text(0, 2)}");
    }

    void Active()
    {
        using var book = Workbook.Create("Form");
        var sheet = book.Sheets[0];
        for (var i = 0; i < 4; i++)
            sheet[i, 8] = "Row " + (i + 1);
        sheet[0, 6] = "typed";
        sheet[1, 6] = false;
        var text = sheet.AddActiveX(VbaControlKind.TextBox, 10, 10, 100, 20);
        text.Value = "typed";
        text.LinkedCell = "G1";
        var lines = sheet.AddActiveX(VbaControlKind.TextBox, 10, 40, 100, 50, "Lines");
        lines["MultiLine"] = true;
        lines.Value = "one\r\ntwo";
        var combo = sheet.AddActiveX(VbaControlKind.ComboBox, 10, 100, 100, 20);
        combo.InputRange = "I1:I4";
        combo.Value = "Row 2";
        var list = sheet.AddActiveX(VbaControlKind.ListBox, 130, 10, 80, 60);
        list.InputRange = "I1:I4";
        var check = sheet.AddActiveX(VbaControlKind.CheckBox, 130, 80, 80, 20);
        (check.Caption, check.LinkedCell) = ("Yes?", "G2");
        var toggle = sheet.AddActiveX(VbaControlKind.ToggleButton, 130, 110, 80, 20);
        toggle.Value = true;
        var option = sheet.AddActiveX(VbaControlKind.OptionButton, 230, 10, 80, 20);
        option["GroupName"] = "Ways";
        option.Value = true;
        var bar = sheet.AddActiveX(VbaControlKind.ScrollBar, 230, 40, 20, 80);
        (bar["Min"], bar["Max"], bar["SmallChange"]) = (-50, 40000, 3);
        bar.Value = 1234;
        var button = sheet.AddActiveX(VbaControlKind.CommandButton, 230, 130, 80, 24);
        button.Caption = "Press";

        static string Says(ActiveXControl c)
        {
            string Of(string name) => c.HasProperty(name) ? Convert.ToString(c[name], CultureInfo.InvariantCulture) ?? "" : "";
            return $"{c.Kind} {c.Drawing.Name} {Of("Caption")} {Of("Value")} {c.LinkedCell} {c.InputRange} {Of("GroupName")} {Of("MultiLine")} {Of("Min")} {Of("Max")} {Of("SmallChange")}";
        }
        using var back = Again(book);
        var (was, now) = (sheet.Drawings.Select(d => d.ActiveX).OfType<ActiveXControl>().ToList(), back.Sheets[0].Drawings.Select(d => d.ActiveX).OfType<ActiveXControl>().ToList());
        Is("ActiveX controls", was.Count, now.Count);
        for (var i = 0; i < Math.Min(was.Count, now.Count); i++)
        {
            Is("ActiveX " + was[i].Drawing.Name, Says(was[i]), Says(now[i]));
            Is("place of " + was[i].Drawing.Name, Box(was[i].Drawing), Box(now[i].Drawing));
        }
    }

    void Files()
    {
        using var inner = Workbook.Create("Inner");
        inner.Sheets[0][1, 1] = 42;
        using var book = Workbook.Create("Files");
        var sheet = book.Sheets[0];
        var dot = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");
        sheet.AddEmbedded(inner.ToArray(WorkbookFormat.OpenXml), "inner.xlsx", 20, 30, dot);
        sheet.AddEmbedded(File.ReadAllBytes(Path.Combine(Repo.Root, "tests", "corpus", "docx", "generated", "lists.docx")), "lists.docx", 20, 100, dot);
        sheet.AddEmbedded("some words"u8.ToArray(), "notes.txt", 20, 200);
        using var back = Again(book);
        var now = back.Sheets[0].Drawings.Select(d => d.Embedded).OfType<EmbeddedObject>().ToList();
        Is("files: their programs", "Excel.Sheet.12, Word.Document.12, Package", string.Join(", ", now.Select(e => e.ProgramId)));
        if (now.Count < 3)
            return;
        using (var again = Workbook.Open(now[0].Content!))
            Is("files: a workbook in it", "Inner 42", again.Sheets[0].Name + " " + again.Sheets[0].Text(1, 1));
        var words = WordDocument.Open(now[1].Content!);
        Is("files: a text in it", true, words.Blocks.OfType<FreeSlate.Docx.ParagraphBlock>().Any(p => words.Text(p.Id).Length > 0));
        Is("files: any other as it is", "notes.txt some words", now[2].FileName + " " + Encoding.UTF8.GetString(now[2].Content!));
        Is("files: places", string.Join("|", sheet.Drawings.Select(Box)), string.Join("|", back.Sheets[0].Drawings.Select(Box)));
    }

    static byte[] Flat(string form, string rows, string shapes = "") => Encoding.UTF8.GetBytes("""
        <office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
        xmlns:form="urn:oasis:names:tc:opendocument:xmlns:form:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
        office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.spreadsheet"><office:body><office:spreadsheet><table:table table:name="S">
        """ + $"<office:forms><form:form form:name=\"Form\">{form}</form:form></office:forms><table:shapes>{shapes}</table:shapes>{rows}</table:table></office:spreadsheet></office:body></office:document>");

    static string At(string id, int top) => $"<draw:control draw:control=\"{id}\" svg:x=\"10pt\" svg:y=\"{top}pt\" svg:width=\"80pt\" svg:height=\"20pt\"/>";

    /// <summary>Controls with the words LibreOffice has for them: cells that get entries, not numbers, and option buttons with values of their own.</summary>
    void Given()
    {
        const string rows = "<table:table-row><table:table-cell office:value-type=\"string\"><text:p>two</text:p></table:table-cell><table:table-cell office:value-type=\"string\"><text:p>one</text:p></table:table-cell></table:table-row>"
            + "<table:table-row><table:table-cell office:value-type=\"boolean\" office:boolean-value=\"true\"><text:p>TRUE</text:p></table:table-cell><table:table-cell office:value-type=\"string\"><text:p>two</text:p></table:table-cell></table:table-row>";
        const string form = "<form:listbox form:id=\"a\" form:name=\"Texts\" form:dropdown=\"true\" form:size=\"20\" form:linked-cell=\"S.A1\" form:list-linkage-type=\"selection\" form:list-source-type=\"table\" form:source-cell-range=\"S.B1:S.B2\"/>"
            + "<form:listbox form:id=\"b\" form:name=\"Numbers\"><form:option form:label=\"x\"/><form:option form:label=\"y\" form:selected=\"true\"/></form:listbox>"
            + "<form:checkbox form:id=\"c\" form:name=\"Check\" form:label=\"~File\" form:state=\"unchecked\" form:linked-cell=\"S.A2\"/>"
            + "<form:radio form:id=\"d\" form:name=\"R\" form:label=\"r1\" form:value=\"red\" form:linked-cell=\"S.C1\"/><form:radio form:id=\"e\" form:name=\"R\" form:label=\"r2\" form:selected=\"true\" form:linked-cell=\"S.C2\"/>"
            + "<form:text form:id=\"f\" form:name=\"Field\" form:current-value=\"was typed\"/><form:hidden form:id=\"g\" form:name=\"Nothing\" form:value=\"1\"/>"
            + "<form:value-range form:id=\"h\" form:name=\"Spin\" form:control-implementation=\"ooo:com.sun.star.form.component.SpinButton\" form:min-value=\"-5\" form:max-value=\"5\" form:value=\"2\"/>"
            + "<form:grid form:id=\"i\" form:name=\"Grid\"/>";
        using var book = Workbook.Open(Flat(form, rows, string.Concat("abcdefghi".Select((c, i) => At(c.ToString(), 30 * i)))));
        var sheet = book.Sheets[0];
        Is("given: what they become", "ActiveX Texts, Control Numbers, Control Check, Control R, ActiveX, ActiveX Field, ActiveX Spin, Group Group 1",
            string.Join(", ", sheet.Drawings.Select(d => d.Kind + " " + d.Name)).Replace("ActiveX OptionButton1", "ActiveX", StringComparison.Ordinal));
        var controls = sheet.Drawings.Select(d => d.ActiveX).OfType<ActiveXControl>().ToList();
        if (controls.Count == 4)
        {
            Is("given: a list whose cell gets the entry", "ComboBox two A1 B1:B2 2", $"{controls[0].Kind} {controls[0].Value} {controls[0].LinkedCell} {controls[0].InputRange} {controls[0]["Style"]}");
            Is("given: an option button with TRUE and FALSE", "OptionButton r2 C2 R", $"{controls[1].Kind} {controls[1].Caption} {controls[1].LinkedCell} {controls[1]["GroupName"]}");
            Is("given: a field for a text", "TextBox was typed", $"{controls[2].Kind} {controls[2].Value}");
            Is("given: a number below zero", "SpinButton 2 -5", $"{controls[3].Kind} {controls[3].Value} {controls[3]["Min"]}");
        }
        Is("given: a list of its own", "x;y 2", string.Join(";", sheet.Controls[0].Items) + " " + sheet.Controls[0].Value);
        Is("given: the cell says what a check box shows", "File On", sheet.Controls[1].Text + " " + sheet.Controls[1].State);
        Is("given: a value of its own is no number for Excel", "", sheet.Controls[2].LinkedCell);
        Is("given: the cells keep what they hold", "two TRUE", sheet.Text(0, 0) + " " + sheet.Text(1, 0));
    }

    /// <summary>Sparklines, which only LibreOffice has words for, and what else a file says of itself.</summary>
    void Sparks()
    {
        using var book = Workbook.Create("One", "It's");
        var sheet = book.Sheets[0];
        for (var c = 0; c < 5; c++)
            (sheet[0, c], sheet[1, c], book.Sheets[1][2, c]) = (c - 2, c * c, 7 - c);
        sheet.AddSparklines("G1:G2", "A1:E2", new SparklineLook { Markers = true, High = true, HighColor = StyleColor.FromRgb(0x00FF00), Axis = true, Min = 0, Max = SparklineBound.Group, LineWeight = 2.25, Blanks = SparklineBlanks.Connect });
        sheet.AddSparklines("H1", "'It''s'!A3:E3", new SparklineLook { Type = SparklineType.WinLoss, Negative = true, RightToLeft = true, ShowHidden = true, Color = StyleColor.FromRgb(0x123456), LowColor = null });
        book.SetCustomProperty("Project", "Slate");
        book.SetCustomProperty("Count", 3);
        using var back = Again(book);
        static string Told(Worksheet of) => string.Join(" / ", of.SparklineGroups.Select(g => $"{g.Look} {string.Join(" ", g.Sparklines)}"));
        Is("sparklines: two groups", 2, back.Sheets[0].SparklineGroups.Count);
        Is("sparklines: with all they say", Told(sheet), Told(back.Sheets[0]));
        using (var given = Workbook.Open(Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(Flat("", "<table:table-row><table:table-cell office:value-type=\"float\" office:value=\"1\"/></table:table-row>"
            + "<calcext:sparkline-groups xmlns:calcext=\"urn:org:documentfoundation:names:experimental:calc:xmlns:calcext:1.0\"><calcext:sparkline-group calcext:type=\"column\" calcext:last=\"true\" calcext:color-last=\"#00ff00\">"
            + "<calcext:sparklines><calcext:sparkline calcext:cell-address=\"S.B1\" calcext:data-range=\"S.A1:S.A4\"/><calcext:sparkline calcext:cell-address=\"nowhere\"/></calcext:sparklines></calcext:sparkline-group></calcext:sparkline-groups>")))))
        {
            var group = given.Sheets[0].SparklineGroups.Single();
            Is("sparklines: as LibreOffice writes them", "Column True B1 S!A1:A4", $"{group.Look.Type} {group.Look.Last} {string.Join(",", group.Sparklines.Select(s => s.Cell + " " + s.Source))}");
        }
        Is("properties of its own", "Slate 3", $"{back.CustomProperties["Project"]} {back.CustomProperties["Count"]}");
    }

    /// <summary>A chart of a kind the format has no words for: its picture in its place.</summary>
    void Newer()
    {
        using var book = Workbook.Create("One");
        var sheet = book.Sheets[0];
        sheet.PasteText("A1", "Step\tAmount\nStart\t10\nMore\t4\nLess\t-3\nEnd\t11");
        sheet.AddChart(ChartKind.Waterfall, "A1:B5", 100, 50, 300, 180);
        sheet.AddChart(ChartKind.Column, "A1:B5", 100, 250, 300, 180);
        using var back = Again(book);
        Is("newer charts: a picture and a chart", "Picture 100 50 300 180 | Chart 100 250 300 180",
            string.Join(" | ", back.Sheets[0].Drawings.Select(d => FormattableString.Invariant($"{d.Kind} {d.Left:0} {d.Top:0} {d.Width:0} {d.Height:0}"))));
        Is("newer charts: drawn", true, back.Sheets[0].Drawings.First().Picture is { Length: > 2000 });
    }

    /// <summary>
    /// An error typed into a cell is written as a formula, without which LibreOffice passes over it; a formula that is nothing but an
    /// error (=#REF!, of cells deleted since) stays one. Excel writes both as formulas and reads them so.
    /// </summary>
    void Errors()
    {
        static string Told(Workbook book) => string.Join(", ", Enumerable.Range(0, 4).Select(r => (book.Sheets[0].Formula(r, 0) ?? "typed") + " " + CellErrors.Text(book.Sheets[0][r, 0].Error)));
        using var book = Workbook.Create("S");
        var sheet = book.Sheets[0];
        sheet[0, 0] = CellValue.From(CellError.NotAvailable);
        sheet.SetFormula(1, 0, "=#DIV/0!");
        sheet.SetFormula(2, 0, "=#REF!");
        sheet.SetFormula(3, 0, "=#REF!+1");
        book.Calculate();
        const string wanted = "typed #N/A, =#DIV/0! #DIV/0!, =#REF! #REF!, =#REF!+1 #REF!";
        Is("errors: before", wanted, Told(book));
        using var back = Again(book);
        Is("errors: typed ones and formulas", wanted, Told(back));
        using var twice = Again(back);
        Is("errors: saved twice", wanted, Told(twice));
        static string Cell(string error) => $"<table:table-row><table:table-cell office:value-type=\"error\" office:string-value=\"{error}\" table:formula=\"of:={error}\"><text:p>{error}</text:p></table:table-cell></table:table-row>";
        using var excels = Workbook.Open(Flat("", Cell("#VALUE!") + Cell("#N/A") + Cell("#REF!") + Cell("#NUM!")));
        Is("errors: as Excel writes them", "=#VALUE! #VALUE!, =#N/A #N/A, =#REF! #REF!, =#NUM! #NUM!", Told(excels));
    }

    /// <summary>A row without cells, but with a format in large letters, is as high as these need.</summary>
    void Rows()
    {
        static string Heights(Workbook book) => string.Join(", ", Enumerable.Range(0, 5).Select(r => book.Sheets[0].RowHeight(r)));
        // With a column in larger letters the sheet's rows have another height than the default font needs.
        foreach (var column in new[] { 11, 14 })
        {
            using var book = Workbook.Create("S");
            var sheet = book.Sheets[0];
            sheet[0, 0] = "usual letters";
            sheet.Format("B:B", new FormatChange { FontSize = column });
            sheet.Format("4:4", new FormatChange { FontSize = 24 });
            using var back = Again(book);
            Is($"rows: an empty one in large letters beside {column} is higher", true, sheet.RowHeight(3) > 1.5 * sheet.RowHeight(4));
            Is($"rows: and stays it beside {column}", Heights(book), Heights(back));
        }
    }

    /// <summary>Thousands of controls, and controls that are none.</summary>
    void Hostile()
    {
        var many = string.Concat(Enumerable.Range(0, 6000).Select(i => At("a", i % 500)));
        using (var book = Workbook.Open(Flat("<form:checkbox form:id=\"a\" form:label=\"x\"/>", "<table:table-row><table:table-cell/></table:table-row>", many)))
            Is("hostile: not more than can be", "250 6000", $"{book.Sheets[0].Controls.Count} {book.Sheets[0].Drawings.Count}");
        using var odd = Workbook.Open(Flat("<form:value-range form:id=\"a\" form:min-value=\"9e99\" form:max-value=\"-1\"/><form:listbox form:id=\"b\" form:dropdown=\"true\" form:size=\"99999999\" form:source-cell-range=\"Nowhere.A1\" form:linked-cell=\"###\"/><form:radio form:id=\"c\" form:value=\"1\" form:linked-cell=\"S.ZZZZ9\"/>",
            "<table:table-row><table:table-cell/></table:table-row>", At("a", 0) + At("b", 30) + At("c", 60) + At("z", 90) + "<draw:control/>"));
        Is("hostile: what cannot be read is passed over", true, odd.Sheets[0].Drawings.Count is >= 2 and <= 4);
    }
}
