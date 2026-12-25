using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// Texts of shapes that come from a cell (a shape's textlink, ECMA-376 Part 1, 20.5.2.29), as Excel 16 has them (measured):
/// the shape shows what the cell does, 1.234,50 or #NV, a number without a format with eleven characters at most, however
/// wide its column is, and a blank for an empty cell. In the file the text stands in a field of the type TxLink, which
/// alone is renewed when the workbook is opened: a text that is an ordinary run stays, whatever the shape is linked to.
/// </summary>
static class LinkedTexts
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main", Xdr = DrawingMarkup.DrawingNamespace;

    /// <summary>What a shape on a sheet shows of the first cell a reference names; null where it names none.</summary>
    public static string? Text(Worksheet home, string? reference) => ControlCells.Find(home, reference) is var (sheet, range) ? Text(sheet, range.Row, range.Column) : null;

    static string Text(Worksheet sheet, int row, int column) => sheet[row, column] is { IsEmpty: false } value && sheet.Whole(value, row, column).Text is { Length: > 0 } text ? text : " ";

    static IEnumerable<XElement> Fields(XElement shape) => shape.Elements().FirstOrDefault(e => e.Name.LocalName == "txBody")?.Descendants(A + "fld").Where(f => (string?)f.Attribute("type") == "TxLink") ?? [];

    /// <summary>Gives the fields of a shape, and of all shapes in a group, what their cells show now; whether one had something else.</summary>
    public static bool Renew(XElement within, Worksheet home)
    {
        var changed = false;
        foreach (var shape in within.DescendantsAndSelf().Where(e => e.Name.LocalName == "sp" && (string?)e.Attribute("textlink") is { Length: > 0 }))
        {
            var fields = Fields(shape).ToList();
            if (fields.Count == 0 || Text(home, (string?)shape.Attribute("textlink")) is not { } text)
                continue;
            foreach (var field in fields)
            {
                var said = field.Element(A + "t");
                if (said == null)
                    field.Add(said = new XElement(A + "t"));
                if (said.Value.Replace("\r\n", "\n", StringComparison.Ordinal) == text)
                    continue;
                said.Value = text;
                changed = true;
            }
        }
        return changed;
    }

    /// <summary>A shape with what its cell shows now: itself where it has no such text, else a copy.</summary>
    public static XElement Shown(XElement shape, Worksheet home)
    {
        if ((string?)shape.Attribute("textlink") is not { Length: > 0 } || !Fields(shape).Any())
            return shape;
        var shown = new XElement(shape);
        Renew(shown, home);
        return shown;
    }

    /// <summary>
    /// Links a shape to a cell: its text becomes one paragraph in the alignment it had, in the font the cell has now, which
    /// is the shape's own from then on (measured: a cell made bold later leaves the shape as it is). The end of the paragraph
    /// keeps the look the last letters had.
    /// </summary>
    public static void Link(XElement shape, Worksheet home, string reference, (Worksheet Sheet, RangeRef Range) cells)
    {
        var body = shape.Element(Xdr + "txBody");
        if (body == null)
        {
            DrawingMarkup.Write(shape, "");
            body = shape.Element(Xdr + "txBody")!;
        }
        var look = body.Element(A + "p")?.Element(A + "pPr");
        var end = End(body.Elements(A + "p").LastOrDefault());
        body.Elements(A + "p").Remove();
        body.Add(new XElement(A + "p", look, new XElement(A + "fld", new XAttribute("id", "{" + Guid.NewGuid().ToString("D").ToUpperInvariant() + "}"), new XAttribute("type", "TxLink"),
            Look(Font(cells.Sheet, cells.Range.Row, cells.Range.Column), home.Workbook), new XElement(A + "t", Text(cells.Sheet, cells.Range.Row, cells.Range.Column))), end));
        shape.SetAttributeValue("textlink", reference);
    }

    /// <summary>
    /// Makes a shape's text its own: what it shows now stays, in the look the shape's text had before it was linked (measured
    /// with shapes that had the usual one; of another Excel keeps next to nothing, here it comes back as well).
    /// </summary>
    public static void Unlink(XElement shape, Worksheet home)
    {
        Renew(shape, home);
        foreach (var field in Fields(shape).ToList())
        {
            var end = field.Parent!.Element(A + "endParaRPr");
            field.ReplaceWith(new XElement(A + "r", end == null ? field.Element(A + "rPr") : new XElement(A + "rPr", end.Attributes(), end.Elements()), field.Element(A + "t")));
            end?.Remove();
        }
        shape.SetAttributeValue("textlink", "");
    }

    /// <summary>The look at a paragraph's end: the one it says, else that of its last letters.</summary>
    static XElement? End(XElement? paragraph) => paragraph?.Element(A + "endParaRPr")
        ?? (paragraph?.Elements().LastOrDefault(e => e.Element(A + "rPr") != null)?.Element(A + "rPr") is { } last ? new XElement(A + "endParaRPr", last.Attributes(), last.Elements()) : null);

    /// <summary>The font a cell's text begins in.</summary>
    public static CellFont Font(Worksheet sheet, int row, int column) => sheet.TextRuns(row, column) is [var first, ..] ? first.Font : sheet.Style(row, column).Font;

    /// <summary>A cell's font as a shape has it, the color worked out.</summary>
    static XElement Look(CellFont font, Workbook book)
    {
        var name = Printing.PrintMetrics.FamilyOf(font, book.Styles);
        return new(A + "rPr", new XAttribute("lang", "en-US"), new XAttribute("sz", ((int)Math.Round(font.Size * 100)).ToString(CultureInfo.InvariantCulture)), new XAttribute("b", font.Bold ? "1" : "0"), new XAttribute("i", font.Italic ? "1" : "0"),
            new XAttribute("u", font.Underline switch { UnderlineStyle.None => "none", UnderlineStyle.Double or UnderlineStyle.DoubleAccounting => "dbl", _ => "sng" }), new XAttribute("strike", font.Strike ? "sngStrike" : "noStrike"),
            font.VerticalAlign == FontVerticalAlign.Baseline ? null : new XAttribute("baseline", font.VerticalAlign == FontVerticalAlign.Superscript ? "30000" : "-25000"),
            ShapeColors.Fill(StyleColor.FromRgb(font.Color is { } color ? book.Styles.Resolve(color) ?? 0 : 0)), Named(name));
    }

    /// <summary>
    /// A font as Excel names it in a drawing for a text it takes from cells or controls: for the scripts of Europe, and for
    /// those of East Asia and the complex ones where the font has letters of such (measured with 32 fonts; others are taken
    /// for fonts without).
    /// </summary>
    public static IEnumerable<XElement> Named(string font)
    {
        var (asian, complex) = font switch
        {
            "Calibri" or "Calibri Light" or "Tahoma" or "Nirmala UI" or "Ebrima" => (true, true),
            "Cambria" or "Verdana" or "MS Gothic" or "SimSun" or "Malgun Gothic" or "Yu Gothic" or "Microsoft YaHei" => (true, false),
            "Arial" or "Times New Roman" or "Courier New" or "Segoe UI" or "Leelawadee UI" => (false, true),
            _ => (false, false),
        };
        yield return new XElement(A + "latin", new XAttribute("typeface", font));
        if (asian)
            yield return new XElement(A + "ea", new XAttribute("typeface", font));
        if (complex)
            yield return new XElement(A + "cs", new XAttribute("typeface", font));
    }

    /// <summary>
    /// The drawings whose linked texts are no longer what their cells show, with those texts, for a workbook that is saved:
    /// programs other than Excel show what the file says.
    /// </summary>
    public static IEnumerable<(string Part, XDocument Drawing)> Stale(Workbook book)
    {
        foreach (var sheet in book.Sheets)
        {
            if (sheet.DrawingPart is not { } part)
                continue;
            var (shapes, buttons) = (Holds(book, part, "\"TxLink\""u8), book.Package.Relationships(sheet.Part!).Any(r => r.Is("vmlDrawing") && !r.External && book.Package.Exists(r.Target) && Holds(book, r.Target, "FmlaTxbx"u8)));
            if (!shapes && !buttons || book.Parts.Find(part)?.Root is not { } root)
                continue;
            var renewed = new XElement(root);
            if ((shapes && Renew(renewed, sheet)) | (buttons && Buttons(renewed, sheet)))
                yield return (part, new XDocument(renewed));
        }
        foreach (var (part, sheet) in Shapes.ChartCanvas.Parts(book).ToList())
        {
            if (!Holds(book, part, "\"TxLink\""u8) || book.Parts.Find(part)?.Root is not { } root)
                continue;
            var renewed = new XElement(root);
            if (Renew(renewed, sheet))
                yield return (part, new XDocument(renewed));
        }
    }

    static bool Holds(Workbook book, string part, ReadOnlySpan<byte> text) => book.Package.ReadBytes(part, keep: true).AsSpan().IndexOf(text) >= 0;

    /// <summary>The same for the buttons of a sheet, whose link the VML alone has.</summary>
    static bool Buttons(XElement drawing, Worksheet sheet)
    {
        var changed = false;
        foreach (var kept in sheet.Objects.All.Where(k => k.ControlKind == ControlKind.Button))
        {
            if (Text(sheet, kept.Shape?.Field("FmlaTxbx")) is not { } text || drawing.Descendants(Xdr + "sp").FirstOrDefault(e => SheetObjects.StandsFor(e) == kept.Id) is not { } shape || ControlText.Body(shape) is not { } body)
                continue;
            var said = ControlText.Read(body, sheet.Workbook);
            if (string.Concat(said.Select(r => r.Text)) == text)
                continue;
            ControlText.Write(shape, [new RichTextRun(text, said is [var first, ..] ? first.Font : ControlText.Font(sheet.Workbook, ControlKind.Button))], sheet.Workbook, ControlKind.Button);
            changed = true;
        }
        return changed;
    }

    /// <summary>Gives the objects what they show now, before an edit that may take their cells away: a text whose cell is gone stays (measured).</summary>
    public static void Keep(Workbook book)
    {
        foreach (var (part, drawing) in Stale(book).ToList())
            book.Parts.Write(part, drawing);
    }
}
