using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    int charts;

    /// <summary>Writes a chart as a part of its own, with the shapes that stand in it.</summary>
    /// <param name="sheet">The index of the sheet it stands on.</param>
    /// <returns>The name of the part, or null where the records are no chart.</returns>
    string? ChartPart(XlsChart chart, int sheet)
    {
        var name = "chart" + (charts + 1).ToString(CultureInfo.InvariantCulture) + ".xml";
        var page = new XlsxSheet(this, chart.Page, sheet, "charts/_rels/" + name + ".rels");
        // A sheet that is a chart says itself how it is printed.
        var writer = new ChartWriter(this, chart, sheet);
        var shapes = ChartShapes(chart, sheet) is { } drawn ? writer.Related.Add(OfficeRelationships + "/chartUserShapes", "../drawings/" + drawn, false) : null;
        var markup = writer.Write(shapes, chart.Page == book.Sheets[sheet] ? null : page.ChartPage());
        if (markup == null)
            return null;
        charts++;
        // The codes of formats, the names of fonts and sheets of a damaged file may hold what markup cannot.
        foreach (var element in markup.DescendantsAndSelf())
        {
            // What an element may ignore it names by a prefix, which has to be known where it stands: Excel refuses the
            // whole workbook otherwise (measured). Colors that come from a shape's fill say so of their place in the palette.
            if (element.Attribute(ChartWriter.Mc + "Ignorable") is { } ignorable)
            {
                foreach (var prefix in ignorable.Value.Split(' ', StringSplitOptions.RemoveEmptyEntries).Where(p => element.GetNamespaceOfPrefix(p) == null).ToList())
                {
                    if (prefix == "a14")
                        element.SetAttributeValue(XNamespace.Xmlns + prefix, "http://schemas.microsoft.com/office/drawing/2010/main");
                    else
                        ignorable.Value = string.Join(' ', ignorable.Value.Split(' ').Where(p => p != prefix));
                }
                element.SetAttributeValue(XNamespace.Xmlns + "mc", ChartWriter.Mc.NamespaceName);
            }
            foreach (var attribute in element.Attributes())
            {
                if (ShapeMarkup.Clean(attribute.Value) is var clean && clean.Length != attribute.Value.Length)
                    attribute.Value = clean;
            }
            foreach (var text in element.Nodes().OfType<XText>())
            {
                if (ShapeMarkup.Clean(text.Value) is var clean && clean.Length != text.Value.Length)
                    text.Value = clean;
            }
        }
        Entry("xl/charts/" + name, XmlOut.Declaration + markup.ToString(SaveOptions.DisableFormatting));
        Override("/xl/charts/" + name, "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
        if (writer.Related.Part is { } part)
            Entry("xl/charts/_rels/" + name + ".rels", part);
        return name;
    }

    /// <summary>
    /// Writes the shapes that stand in a chart as a part of their own. The corners of each are given in parts of 4000 of the chart
    /// without the four points at each side of it (measured from six charts Excel wrote), which has its size in the first of its
    /// records; one that does not go with the chart's size has its own.
    /// </summary>
    /// <returns>The name of the part, or null where there are none.</returns>
    string? ChartShapes(XlsChart chart, int sheet)
    {
        var drawn = chart.Drawing.Shapes();
        if (drawn.Count == 0 || chart.Records.Find(r => r.Type == ChartNode.Chart).Data is not { Length: >= 16 } size)
            return null;
        double width = Math.Max(BitConverter.ToInt32(size, 8), 0) / 65536.0 * 12700, height = Math.Max(BitConverter.ToInt32(size, 12), 0) / 65536.0 * 12700;
        var relationships = new Relationships();
        var markup = new ShapeMarkup(this, sheet, "cdr", relationships.Add);
        var anchors = new StringBuilder();
        foreach (var shape in drawn)
        {
            if (shape.Anchor is not { } anchor)
                continue;
            const double Margin = 4 * 12700;
            static double Part(int low, int high, double size) => size <= 2 * Margin ? 0 : Math.Clamp((Margin + (low | high << 16) / 4000.0 * (size - 2 * Margin)) / size, 0, 1);
            var (left, top, right, bottom) = (Part(anchor.Column1, anchor.Dx1, width), Part(anchor.Row1, anchor.Dy1, height), Part(anchor.Column2, anchor.Dx2, width), Part(anchor.Row2, anchor.Dy2, height));
            static string Corner(string name, double x, double y) => $"<cdr:{name}><cdr:x>{x.ToString("R", CultureInfo.InvariantCulture)}</cdr:x><cdr:y>{y.ToString("R", CultureInfo.InvariantCulture)}</cdr:y></cdr:{name}>";
            var (wide, high) = (Math.Max(right - left, 0) * width, Math.Max(bottom - top, 0) * height);
            var name = (anchor.Flags & 3) >= 2 ? "absSizeAnchor" : "relSizeAnchor";
            anchors.Append($"<cdr:{name}>").Append(Corner("from", left, top))
                .Append(name == "relSizeAnchor" ? Corner("to", right, bottom) : string.Create(CultureInfo.InvariantCulture, $"<cdr:ext cx=\"{(long)Math.Round(wide)}\" cy=\"{(long)Math.Round(high)}\"/>"))
                .Append(markup.Shape(shape, left * width, top * height, wide, high)).Append($"</cdr:{name}>");
        }
        if (anchors.Length == 0)
            return null;
        var part = "drawing" + (++drawings).ToString(CultureInfo.InvariantCulture) + ".xml";
        Entry("xl/drawings/" + part, XmlOut.Declaration + "<c:userShapes xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:cdr=\"http://schemas.openxmlformats.org/drawingml/2006/chartDrawing\""
            + " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"" + OfficeRelationships + "\""
            + " xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\">" + anchors + "</c:userShapes>");
        Override("/xl/drawings/" + part, "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml");
        if (relationships.Part is { } related)
            Entry("xl/drawings/_rels/" + part + ".rels", related);
        return part;
    }

    sealed partial class XlsxSheet
    {
        const string ChartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";

        /// <summary>The frame a chart stands in.</summary>
        /// <param name="named">Its number and name.</param>
        /// <param name="alone">Whether it is the chart of a sheet of its own.</param>
        static string ChartFrame(string named, string relationship, bool alone = false) =>
            "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr>" + named + "<xdr:cNvGraphicFramePr><a:graphicFrameLocks" + (alone ? " noGrp=\"1\"" : "") + "/></xdr:cNvGraphicFramePr></xdr:nvGraphicFramePr>"
            + "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"" + ChartNamespace + "\"><c:chart xmlns:c=\"" + ChartNamespace + "\" r:id=\""
            + relationship + "\"/></a:graphicData></a:graphic></xdr:graphicFrame>";

        /// <summary>Whether this is the page of a chart in a sheet, which has no part of its own for a printer's settings.</summary>
        bool loose;

        /// <summary>How a chart is printed, as its part says it.</summary>
        public XElement ChartPage()
        {
            var markup = new XmlOut();
            loose = true;
            markup.Raw("<page xmlns:r=\"").Raw(OfficeRelationships).Raw("\">");
            Printing(markup);
            markup.Raw("</page>");
            XNamespace c = ChartNamespace;
            var said = XElement.Parse(Encoding.UTF8.GetString(markup.ToArray()));
            var result = new XElement(c + "printSettings");
            foreach (var name in (ReadOnlySpan<string>)["headerFooter", "pageMargins", "pageSetup"])
            {
                var given = said.Element(name);
                var part = new XElement(c + name);
                // A scale or a resolution of nothing stands for none, as does a printer the file does not know; the settings of the printer
                // are not kept for charts (measured).
                var unknown = given?.Attribute("paperSize")?.Value == "0";
                bool Meant(XAttribute a) => a.Name.Namespace == XNamespace.None && a.Name.LocalName switch
                {
                    "scale" or "horizontalDpi" => a.Value != "0",
                    "paperSize" or "orientation" or "usePrinterDefaults" or "copies" or "verticalDpi" => !unknown,
                    _ => true,
                };
                // The resolution, without a sign for sheets, has one for charts: -3 is a printer's own best.
                static string Said(XAttribute a) => a.Name.LocalName is "horizontalDpi" or "verticalDpi" && uint.TryParse(a.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var dots) && dots > int.MaxValue
                    ? ((int)dots).ToString(CultureInfo.InvariantCulture) : a.Value;
                foreach (var attribute in given?.Attributes().Where(Meant).Select(a => new XAttribute(a.Name, Said(a))) ?? [])
                    part.Add(name == "pageMargins" && attribute.Name.LocalName is not ("header" or "footer") ? new XAttribute(attribute.Name.LocalName[..1], attribute.Value) : attribute);
                part.Add(given?.Elements().Select(e => new XElement(c + e.Name.LocalName, e.Attributes(), e.Value)));
                result.Add(part);
            }
            return result;
        }

        /// <summary>A sheet that is a chart: its window, how it is printed, and a drawing with nothing but the chart.</summary>
        void ChartSheet(XmlOut markup)
        {
            markup.Raw("<chartsheet xmlns=\"").Raw(Main).Raw("\" xmlns:r=\"").Raw(OfficeRelationships).Raw("\"><sheetPr");
            if (sheet.CodeName != null)
                markup.Attribute("codeName", sheet.CodeName);
            markup.Raw("/><sheetViews>");
            for (var i = 0; i < owner.book.Windows.Count && (i == 0 || i < sheet.Views.Count); i++)
            {
                var view = i < sheet.Views.Count ? sheet.Views[i] : new XlsView();
                markup.Raw("<sheetView");
                if (owner.Active(owner.book.Windows[i]) == index)
                    markup.Raw(" tabSelected=\"1\"");
                if (view.Zoom is { } zoom && zoom != 100)
                    markup.Attribute("zoomScale", zoom);
                markup.Attribute("workbookViewId", i);
                markup.Raw("/>");
            }
            markup.Raw("</sheetViews>");
            Printing(markup);
            if (sheet.Chart is { } chart && owner.ChartPart(chart, index) is { } part)
            {
                var relationships = new Relationships();
                var frame = ChartFrame("<xdr:cNvPr id=\"2\" name=\"Chart 1\"/>", relationships.Add(OfficeRelationships + "/chart", "../charts/" + part, false), alone: true);
                markup.Raw("<drawing r:id=\"").Raw(DrawingPart("<xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/><xdr:ext cx=\"9144000\" cy=\"5657850\"/>" + frame + "<xdr:clientData/></xdr:absoluteAnchor>", relationships)).Raw("\"/>");
            }
            markup.Raw("</chartsheet>");
        }
    }
}
