using System.Globalization;
using FreeSlate;
using FreeSlate.Drawing;
using FreeSlate.Pptx;
using FreeSlate.Rendering;

namespace XlsxCheck.Checks;

public sealed partial class ShapeLineSteps
{
    /// <summary>Marked text, the bullets before struck, raised and linked letters, and what fills the cells of tables: all as PowerPoint draws it.</summary>
    void MarksBulletsAndCells()
    {
        static string Text(string paragraphs) =>
            $"<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"t\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"1270000\" y=\"1270000\"/><a:ext cx=\"3810000\" cy=\"2540000\"/></a:xfrm>"
            + $"<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"/><a:lstStyle/>{paragraphs}</p:txBody></p:sp>";
        static string Run(string text, string attributes = "", string more = "") =>
            $"<a:r><a:rPr lang=\"en-US\" sz=\"1800\"{attributes}><a:solidFill><a:srgbClr val=\"102030\"/></a:solidFill>{more}</a:rPr><a:t>{text}</a:t></a:r>";
        static string Number(double value) => value.ToString("0.#", CultureInfo.InvariantCulture);

        // Marks are as high as Windows says their letters are, in whole pixels, whatever their line's spacing, and lie behind the letters of all the lines.
        const string Mark = "<a:highlight><a:srgbClr val=\"FFFF00\"/></a:highlight><a:latin typeface=\"Arial\"/>";
        var spaced = new[] { "<a:spcPct val=\"100000\"/>", "<a:spcPct val=\"50000\"/>", "<a:spcPct val=\"200000\"/>", "<a:spcPts val=\"1000\"/>", "<a:spcPts val=\"4000\"/>" };
        var drawn = Drawn(Text(string.Concat(spaced.Select(s => $"<a:p><a:pPr><a:lnSpc>{s}</a:lnSpc></a:pPr>{Run("marked", more: Mark)}</a:p>"))));
        static bool Marks(SceneItem item) => item is ShapeRectItem { Fill: SolidFill { Color: var color } } && color.ToHex().Equals("#FFFF00", StringComparison.OrdinalIgnoreCase);
        Is("the heights of marks in points", "19.5 19.5 19.5 19.5 19.5", string.Join(" ", drawn.Where(Marks).Select(m => Number(((ShapeRectItem)m).Height * 0.75))));
        Is("marks behind all letters", true, drawn.FindLastIndex(Marks) < drawn.FindIndex(i => i is SvgTextItem));

        // A bullet is as large before raised letters as before others, has the color a link's letters would have without it, and a line through
        // the letters begins with it.
        string Bullet(string run, string sign = "<a:buFont typeface=\"Arial\"/><a:buChar char=\"&#8226;\"/>")
        {
            var letters = Drawn(Text($"<a:p><a:pPr marL=\"457200\" indent=\"-457200\">{sign}</a:pPr>{run}</a:p>"));
            var shown = letters.OfType<SvgTextItem>().ToList();
            var line = letters.OfType<ShapeRectItem>().Where(r => r.Height < 4).ToList();
            var ends = line.Count == 0 ? "" : $" {Number(line.Min(r => r.X) * 0.75)} to {(Math.Abs(line.Max(r => r.X + r.Width) - shown[^1].Positions[^1]) < 15 ? "the last letter" : "elsewhere")}";
            return $"{Number(shown[0].Size * 0.75)} {shown[0].Color.ToHex()} {Number(shown[^1].Size * 0.75)}{ends}";
        }
        const string Arial = "<a:latin typeface=\"Arial\"/>", Link = Arial + "<a:hlinkClick xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"\" action=\"ppaction://hlinkshowjump?jump=nextslide\"/>";
        Is("a bullet", "18 #102030 18", Bullet(Run("plain", more: Arial)));
        Is("before raised letters", "18 #102030 12", Bullet(Run("raised", " baseline=\"30000\"", Arial)));
        Is("half as large before lowered ones", "9 #102030 12", Bullet(Run("lowered", " baseline=\"-25000\"", Arial), "<a:buSzPct val=\"50000\"/><a:buFont typeface=\"Arial\"/><a:buChar char=\"&#8226;\"/>"));
        Is("before a link", "18 #102030 18 35.8 to the last letter", Bullet(Run("linked", more: Link)));
        Is("before struck letters", "18 #102030 18 -0.3 to the last letter", Bullet(Run("struck", " strike=\"sngStrike\"", Arial)));
        Is("a number before struck letters", "18 #102030 18 -0.3 to the last letter", Bullet(Run("struck", " strike=\"sngStrike\"", Arial), "<a:buFont typeface=\"Arial\"/><a:buAutoNum type=\"arabicPeriod\"/>"));

        // What spans a cell begins at the cell's own corner.
        const string Gradient = "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst><a:lin ang=\"0\"/></a:gradFill>";
        static string Cell(string fill) => $"<a:tc><a:txBody><a:bodyPr/><a:p><a:endParaRPr sz=\"1800\"/></a:p></a:txBody><a:tcPr>{fill}</a:tcPr></a:tc>";
        var table = Drawn("<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id=\"2\" name=\"t\"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x=\"1270000\" y=\"1270000\"/><a:ext cx=\"2540000\" cy=\"1016000\"/></p:xfrm>"
            + "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/table\"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w=\"1270000\"/><a:gridCol w=\"1270000\"/></a:tblGrid>"
            + $"<a:tr h=\"508000\">{Cell("<a:noFill/>")}{Cell("<a:noFill/>")}</a:tr><a:tr h=\"508000\">{Cell("<a:noFill/>")}{Cell(Gradient)}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>");
        Is("a gradient in the last of four cells", "0 0 100 40", string.Join(" | ", table.OfType<ShapeRectItem>().Where(r => r.Fill is GradientFill)
            .Select(r => $"{Number(r.X * 0.75)} {Number(r.Y * 0.75)} {Number(r.Width * 0.75)} {Number(r.Height * 0.75)}")));
    }
}
