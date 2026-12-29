using System.Xml.Linq;
using FreeSlate.Models;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Odf;

/// <summary>The objects of a page: charts, formulas, other documents, scenes in three dimensions.</summary>
sealed partial class OdfPresentation
{
    const string ChartUri = "http://schemas.openxmlformats.org/drawingml/2006/chart", ObjectUri = "http://schemas.openxmlformats.org/presentationml/2006/ole";

    static readonly XNamespace A14 = "http://schemas.microsoft.com/office/drawing/2010/main", Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    IEnumerable<XElement> Object(XElement frame, XElement content, Sheet sheet, XElement? click, XElement? held)
    {
        var within = content.Name.LocalName == "object" ? document.Object(content) : null;
        if (within?.Kind == OdfKind.Chart && Charted(frame, within, sheet, click, held) is { } chart)
        {
            yield return chart;
            yield break;
        }
        var picture = Picture(frame, sheet, click, held);
        if (silent)
        {
            if (picture != null)
                yield return picture;
        }
        else if (within?.Kind == OdfKind.Formula && Formula(frame, within, sheet, click, picture) is { } formula)
            yield return formula;
        else if (picture?.Name == P + "pic" && Embedded(content, within) is var (program, name, type, bytes))
        {
            // The document itself lies beside the picture that shows it.
            var place = OdfPlace.Of(frame);
            var relation = parts.Relate(sheet.Part, type.Contains("oleObject", StringComparison.Ordinal) ? "oleObject" : "package", parts.Embedded(bytes, name, type));
            var shown = new XElement(picture);
            shown.Element(P + "nvPicPr")!.ReplaceWith(new XElement(P + "nvPicPr", new XElement(P + "cNvPr", new XAttribute("id", 0), new XAttribute("name", "")), new XElement(P + "cNvPicPr"), new XElement(P + "nvPr")));
            yield return GraphicFrame(frame, sheet, click, held, place, "Object", ObjectUri, new XElement(P + "oleObj", new XAttribute("name", program.Split('.') is [_, var kind, ..] ? kind : program), new XAttribute(R + "id", relation),
                new XAttribute("imgW", OdfUnits.Emu(place.Width)), new XAttribute("imgH", OdfUnits.Emu(place.Height)), new XAttribute("progId", program), new XElement(P + "embed"), shown));
        }
        else if (picture != null)
            yield return picture;
    }

    /// <summary>A document within the file as Office embeds it: its program, the name and type of its part, and its bytes; null where it cannot be.</summary>
    (string Program, string Name, string Type, byte[] Bytes)? Embedded(XElement content, OdfDocument? within)
    {
        try
        {
            if (within != null)
                return Translated(within);
            if (content.Name.LocalName != "object-ole" || document.Bytes(content) is not { Length: > 0 } bytes)
                return null;
            var held = OleContent.Read(bytes, "Object", "", "Package");
            // A newer file of Office that lies in a compound file is one by itself.
            if (OleContent.KindOf(held.Data) is { } kind)
                return (kind.Program, kind.Part + kind.Extension, kind.ContentType, held.Data);
            return CompoundFile.IsCompoundFile(bytes) ? (held.ProgramId.Length > 0 ? held.ProgramId : "Package", "oleObject.bin", "application/vnd.openxmlformats-officedocument.oleObject", bytes) : null;
        }
        catch (Exception e) when (e is InvalidDataException or NotSupportedException or FormatException or System.Xml.XmlException or ArgumentException or OverflowException)
        {
            return null;
        }
    }

    static (string Program, string Name, string Type, byte[] Bytes)? Translated(OdfDocument within)
    {
        const string office = "application/vnd.openxmlformats-officedocument.";
        switch (within.Kind)
        {
            case OdfKind.Spreadsheet when within.Folder.Length > 0:
                return ("Excel.Sheet.12", "Microsoft_Excel_Worksheet.xlsx", office + "spreadsheetml.sheet", Workbook.Open(within.Package!.Part(within.Folder)).ToArray(WorkbookFormat.OpenXml));
            case OdfKind.Text:
                return ("Word.Document.12", "Microsoft_Word_Document.docx", office + "wordprocessingml.document", OdfWords.Translate(within));
            case OdfKind.Presentation or OdfKind.Drawing:
                return ("PowerPoint.Show.12", "Microsoft_PowerPoint_Presentation.pptx", office + "presentationml.presentation", Translate(within));
            default:
                return null;
        }
    }

    XElement? Charted(XElement frame, OdfDocument chart, Sheet sheet, XElement? click, XElement? held)
    {
        var place = OdfPlace.Of(frame);
        var own = chart.Body.Element(OdfNs.Chart + "chart");
        var (width, height) = (OdfUnits.Points((string?)own?.Attribute(OdfNs.Svg + "width")) ?? 0, OdfUnits.Points((string?)own?.Attribute(OdfNs.Svg + "height")) ?? 0);
        // LibreOffice shows a chart of another size as a picture that is made larger or smaller, letters and all.
        var scale = !document.ByOffice && width > 0 && height > 0 && place.Width > 0 && place.Height > 0 ? Math.Sqrt(place.Width / width * place.Height / height) : 1;
        return OdfChart.Add(parts, folder, sheet.Part, chart, scale, cells) is { } id
            ? GraphicFrame(frame, sheet, click, held, place, "Chart", ChartUri, new XElement(Ns.C + "chart", new XAttribute(XNamespace.Xmlns + "c", Ns.C), new XAttribute(Ns.R + "id", id))) : null;
    }

    /// <summary>
    /// A formula that is an object of its own: a text box with the equation, its letters as large as the frame shows the
    /// formula. Its picture stands in for programs that know no equations.
    /// </summary>
    XElement? Formula(XElement frame, OdfDocument formula, Sheet sheet, XElement? click, XElement? picture)
    {
        double Set(string name) => OdfUnits.Number(formula.Setting(name)) ?? 0;
        var place = OdfPlace.Of(frame);
        // The size the formula has by itself, in hundredths of a millimeter.
        var (width, height) = (Set("ViewAreaWidth") * 72 / 2540, Set("ViewAreaHeight") * 72 / 2540);
        if ((width <= 0 || height <= 0) && frame.Elements(OdfNs.Draw + "image").Select(document.Bytes).FirstOrDefault(b => b is { Length: > 0 }) is { } drawn && OdfPictures.Size(OdfPictures.Shown(drawn)) is var (wide, high))
            (width, height) = (width > 0 ? width : wide, height > 0 ? height : high);
        var scale = width > 0 && height > 0 && place.Width > 0 && place.Height > 0 ? Math.Min(place.Width / width, place.Height / height) : 1;
        var size = (Set("BaseFontHeight") is > 0 and var points ? points : 12) * scale;
        var letters = new XElement(A + "rPr", new XAttribute("lang", "en-US"), new XAttribute("sz", Math.Clamp((long)Math.Round(size * 100), 100, 400000)), new XElement(A + "solidFill", OdfPaint.Color("000000", 1)));
        if (Equation(formula.Body, () => letters, formula.Setting("IsTextMode") == "true" ? null : "left") is not { } equation)
            return null;
        var properties = Properties(sheet, LookOf(frame, sheet.Master), place, Preset("rect"), "none", "none", held: false);
        var shape = new XElement(P + "sp",
            new XElement(P + "nvSpPr", Named(frame, sheet, "Formula", click), new XElement(P + "cNvSpPr", new XAttribute("txBox", 1)), new XElement(P + "nvPr")), properties,
            new XElement(P + "txBody", new XElement(A + "bodyPr", new XAttribute("wrap", "none"), new XAttribute("lIns", OdfUnits.Emu(Set("LeftMargin") * 72 / 2540 * scale)), new XAttribute("tIns", 0), new XAttribute("rIns", 0), new XAttribute("bIns", 0),
                new XAttribute("anchor", "ctr"), new XElement(A + "noAutofit")), new XElement(A + "lstStyle"), new XElement(A + "p", new XElement(A + "pPr", new XAttribute("algn", "l")), equation, new XElement(A + "endParaRPr", letters.Attributes()))));
        if (picture != null)
            shape.AddAnnotation(new StandIn(picture));
        return shape;
    }

    /// <summary>What shows a shape to programs that know not all of it.</summary>
    sealed record StandIn(XElement Shape);

    /// <summary>A formula that stands in a text, as PowerPoint puts all of its own.</summary>
    XElement? Held(XElement frame, Func<XElement> look) =>
        frame.Element(OdfNs.Draw + "object") is { } held && document.Object(held) is { Kind: OdfKind.Formula } formula
            ? Equation(formula.Body, look, null) : null;

    /// <summary>A formula as a slide's text holds it (a14:m).</summary>
    /// <param name="aligned">Where it stands in the lines it has for itself; null for one within a line.</param>
    static XElement? Equation(XElement formula, Func<XElement> look, string? aligned)
    {
        var usual = look();
        usual.Elements().Where(e => e.Name.LocalName is "latin" or "ea" or "cs" or "sym" or "hlinkClick" or "hlinkMouseOver" or "rtl").Remove();
        usual.Attributes().Where(a => a.Name.LocalName is "b" or "i" or "u" or "strike" or "baseline" or "cap" or "spc").Remove();
        usual.Name = A + "rPr";
        XElement Run(string? color)
        {
            var result = new XElement(usual);
            if (color != null)
            {
                result.Elements(A + "solidFill").Remove();
                result.AddFirst(new XElement(A + "solidFill", OdfPaint.Color(color, 1)));
            }
            result.Add(new XElement(A + "latin", new XAttribute("typeface", "Cambria Math")));
            return result;
        }
        if (OdfMath.Read(formula, Run, letters: true) is not { } math)
            return null;
        var m = OdfMath.M;
        return new XElement(A14 + "m", new XAttribute(XNamespace.Xmlns + "a14", A14.NamespaceName),
            aligned == null ? math : new XElement(m + "oMathPara", new XAttribute(XNamespace.Xmlns + "m", m.NamespaceName), new XElement(m + "oMathParaPr", new XElement(m + "jc", new XAttribute(m + "val", aligned))), math));
    }

    /// <summary>Shapes with equations as PowerPoint keeps them: beside each what older programs are to show in its place.</summary>
    static void SetAside(XElement tree)
    {
        foreach (var shape in tree.Descendants(P + "sp").Where(s => s.Element(P + "txBody")?.Descendants(A14 + "m").Any() == true).ToList())
        {
            var other = shape.Annotation<StandIn>()?.Shape;
            if (other == null)
            {
                other = new XElement(shape);
                other.Descendants(A14 + "m").Remove();
            }
            else if (other.Descendants(P + "cNvPr").FirstOrDefault() is { } named)
                named.SetAttributeValue("id", (string?)shape.Descendants(P + "cNvPr").First().Attribute("id"));
            shape.ReplaceWith(new XElement(Mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", Mc.NamespaceName),
                new XElement(Mc + "Choice", new XAttribute(XNamespace.Xmlns + "a14", A14.NamespaceName), new XAttribute("Requires", "a14"), new XElement(shape)), new XElement(Mc + "Fallback", other)));
        }
    }

    /// <summary>The scenes made so far, by what they hold.</summary>
    readonly Dictionary<string, OdfScene.Seen?> scenes = [];

    /// <summary>A scene in three dimensions as a model that can be turned as it can in its own program.</summary>
    IEnumerable<XElement> Scene(XElement scene, Sheet sheet, XElement? click)
    {
        var place = OdfPlace.Of(scene);
        if (OdfScene.Body(scene, place.Width, place.Height, shape => LookOf(shape, sheet.Master), Paint(sheet), scenes, sheet.Master) is not var (file, view, image))
            yield break;
        var (model, picture) = (parts.Relate(sheet.Part, ModelMarkup.Relationship, parts.Media(file, "model3d", "glb", ModelMarkup.ContentType)), parts.Picture(sheet.Part, image)!);
        yield return ModelMarkup.OnSlide(Named(scene, sheet, "Scene", click), place.Transform(), ModelMarkup.Element(view, model, picture), picture);
    }
}
