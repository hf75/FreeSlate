using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Rendering;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// The objects of a sheet that prints in black and white (pageSetup's blackAndWhite), as Excel 16 prints them (measured with
/// tests/corpus/xlsx/print/w-black):
/// <list type="bullet">
/// <item>What a shape, a text box or a connector is filled with becomes white, its line and its letters black; one without a
/// line or a fill still has none, and its shadow is black. The way its file names for black and white (bwMode) says nothing, but that a picture that is
/// hidden in it does not print.</item>
/// <item>Pictures become gray, those of headers and footers too, and so do charts with all they hold; the letters of the
/// charts of Office 2016 are black.</item>
/// </list>
/// </summary>
static class BlackShapes
{
    static readonly XName Black = Ns.A + "srgbClr";

    /// <summary>Changes a shape, or a group with all in it, before it is drawn; false for one that does not print.</summary>
    public static bool Change(XElement shape)
    {
        foreach (var picture in shape.DescendantsAndSelf().Where(e => e.Name.LocalName == "pic").ToList())
        {
            if ((string?)Properties(picture)?.Attribute("bwMode") == "hidden")
            {
                if (picture == shape)
                    return false;
                picture.Remove();
            }
        }
        // The fill of a group is looked up while the groups still have theirs.
        foreach (var each in shape.DescendantsAndSelf().Where(e => e.Name.LocalName is "sp" or "cxnSp").ToList())
            Shape(each);
        foreach (var each in shape.DescendantsAndSelf().Where(e => e.Name.LocalName == "pic").ToList())
            Line(each, black: false);
        foreach (var blip in shape.DescendantsAndSelf().Where(e => e.Name == Ns.A + "blip").ToList())
            Gray(blip);
        foreach (var shade in shape.Descendants(Ns.A + "effectLst").Elements().Where(e => e.Name.LocalName is "outerShdw" or "innerShdw" or "prstShdw" or "glow").Elements().ToList())
            shade.ReplaceWith(new XElement(Black, new XAttribute("val", "000000"), shade.Elements().Where(e => e.Name.LocalName.StartsWith("alpha", StringComparison.Ordinal))));
        return true;
    }

    /// <summary>Makes a picture gray, after what else its file does to its colors.</summary>
    public static void Gray(XElement blip)
    {
        if (blip.Element(Ns.A + "extLst") is { } more)
            more.AddBeforeSelf(new XElement(Ns.A + "grayscl"));
        else
            blip.Add(new XElement(Ns.A + "grayscl"));
    }

    /// <summary>
    /// Changes a chart before it is drawn, whose other colors turn gray with what is drawn: its pictures, and the lines around columns,
    /// areas and pieces, which are black where their file says nothing of them; in color there are none (measured with columns).
    /// </summary>
    public static void Chart(XDocument chart)
    {
        foreach (var blip in chart.Descendants(Ns.A + "blip").ToList())
            Gray(blip);
        foreach (var series in chart.Descendants(Ns.C + "ser").Where(s => s.Parent?.Name.LocalName is "barChart" or "areaChart" or "pieChart" or "doughnutChart" or "ofPieChart" or "bubbleChart").ToList())
        {
            if (series.Element(Ns.C + "spPr") == null)
                series.Elements().LastOrDefault(e => e.Name.LocalName is "idx" or "order" or "tx")?.AddAfterSelf(new XElement(Ns.C + "spPr"));
            foreach (var look in series.Elements(Ns.C + "dPt").Prepend(series).Select(p => p.Element(Ns.C + "spPr")).OfType<XElement>())
            {
                if (look.Element(Ns.A + "ln") == null)
                    look.Add(new XElement(Ns.A + "ln", new XAttribute("w", 9525), Solid("000000")));
            }
        }
    }

    static XElement? Properties(XElement shape) => shape.Elements().FirstOrDefault(e => e.Name.LocalName == "spPr");

    static XElement Solid(string color) => new(Ns.A + "solidFill", new XElement(Black, new XAttribute("val", color)));

    static bool Styled(XElement shape, string reference) =>
        shape.Elements().FirstOrDefault(e => e.Name.LocalName == "style")?.Element(Ns.A + reference)?.Long("idx") is > 0;

    static void Shape(XElement shape)
    {
        if (Properties(shape) is not { } look)
            return;
        if (Filled(shape, look))
        {
            FillReader.FindFill(look)?.Remove();
            look.Add(Solid("FFFFFF"));
        }
        Line(shape, black: true);
        if (shape.Elements().FirstOrDefault(e => e.Name.LocalName == "style")?.Element(Ns.A + "fontRef") is { } font)
            font.ReplaceNodes(new XElement(Black, new XAttribute("val", "000000")));
        foreach (var letters in shape.Descendants().Where(e => e.Name.Namespace == Ns.A && e.Name.LocalName is "rPr" or "endParaRPr" or "defRPr").ToList())
        {
            letters.Elements().Where(e => e.Name.LocalName is "highlight" or "uFill" or "uFillTx").Remove();
            FillReader.FindFill(letters)?.Remove();
            Blacken(letters.Element(Ns.A + "uLn"));
            Blacken(letters.Element(Ns.A + "ln"));
            letters.AddFirst(Solid("000000"));
        }
    }

    static bool Filled(XElement shape, XElement look) => FillReader.FindFill(look) is not { } fill ? Styled(shape, "fillRef") : fill.Name.LocalName switch
    {
        "noFill" => false,
        "grpFill" => Grouped(shape),
        _ => true,
    };

    /// <summary>Whether the group a shape takes its fill from has one, or the next around it that says.</summary>
    static bool Grouped(XElement shape)
    {
        for (var group = shape.Parent; group != null; group = group.Parent)
        {
            if (group.Elements().FirstOrDefault(e => e.Name.LocalName == "grpSpPr") is { } look && FillReader.FindFill(look) is { Name.LocalName: not "grpFill" and var kind })
                return kind != "noFill";
        }
        return false;
    }

    static void Line(XElement shape, bool black)
    {
        if (Properties(shape) is not { } look)
            return;
        if (look.Element(Ns.A + "ln") is { } line && FillReader.FindFill(line) != null)
            Blacken(line);
        else if (black && Styled(shape, "lnRef"))
        {
            if (look.Element(Ns.A + "ln") is not { } own)
                look.Add(own = new XElement(Ns.A + "ln"));
            own.AddFirst(Solid("000000"));
        }
    }

    static void Blacken(XElement? line)
    {
        if (line == null || FillReader.FindFill(line) is not { Name.LocalName: not "noFill" } fill)
            return;
        fill.ReplaceWith(Solid("000000"));
    }
}
