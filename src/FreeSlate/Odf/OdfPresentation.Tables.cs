using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>The tables of a presentation.</summary>
sealed partial class OdfPresentation
{
    /// <summary>A table's cell with the styles that bear on it, from the nearest to the farthest.</summary>
    sealed record Cell(XElement Element, int Row, int Column, int Rows, int Columns, string? Style);

    XElement Table(XElement frame, XElement table, Sheet sheet, XElement? click, XElement? held)
    {
        static string? Told(XElement element, string name) => (string?)element.Attribute(OdfNs.Table + name) is { Length: > 0 } value ? value : null;
        static int Times(XElement element, string name) => Math.Clamp(OdfUnits.Whole(Told(element, name)) ?? 1, 1, 1000);
        static IEnumerable<XElement> Flat(XElement holder, string name) => holder.Elements().Where(e => e.Name.Namespace == OdfNs.Table)
            .SelectMany(e => e.Name.LocalName == name ? [e] : e.Name.LocalName is "table-columns" or "table-header-columns" or "table-column-group" or "table-rows" or "table-header-rows" or "table-row-group" ? Flat(e, name) : []);

        var place = OdfPlace.Of(frame);
        var columns = new List<(double Width, string? Style)>();
        foreach (var column in Flat(table, "table-column"))
        {
            var look = styles.Look("table-column", Told(column, "style-name"), "table-column", sheet.Master);
            for (var i = Times(column, "number-columns-repeated"); i > 0 && columns.Count < 1000; i--)
                columns.Add((OdfUnits.Points(look[OdfNs.Style + "column-width"]) ?? 0, Told(column, "default-cell-style-name")));
        }
        var rows = new List<(double Height, List<Cell?> Cells)>();
        var sources = new List<XElement>();
        foreach (var row in Flat(table, "table-row"))
        {
            var look = styles.Look("table-row", Told(row, "style-name"), "table-row", sheet.Master);
            for (var again = Times(row, "number-rows-repeated"); again > 0 && rows.Count < 1000; again--)
            {
                var cells = new List<Cell?>();
                foreach (var cell in row.Elements().Where(e => e.Name.Namespace == OdfNs.Table && e.Name.LocalName is "table-cell" or "covered-table-cell"))
                {
                    for (var i = Times(cell, "number-columns-repeated"); i > 0 && cells.Count < 1000; i--)
                    {
                        cells.Add(cell.Name.LocalName == "covered-table-cell" ? null : new Cell(cell, rows.Count, cells.Count, Times(cell, "number-rows-spanned"), Times(cell, "number-columns-spanned"),
                            Told(cell, "style-name") ?? Told(row, "default-cell-style-name") ?? (cells.Count < columns.Count ? columns[cells.Count].Style : null)));
                    }
                }
                rows.Add((OdfUnits.Points(look[OdfNs.Style + "row-height"] ?? look[OdfNs.Style + "min-row-height"]) ?? 0, cells));
                sources.Add(row);
            }
        }
        var wide = Math.Max(columns.Count, rows.Count == 0 ? 0 : rows.Max(r => r.Cells.Count));
        while (columns.Count < wide)
            columns.Add((0, null));
        // Columns and rows without a size share what the frame has left.
        double Shared(IEnumerable<double> sizes, double whole) => sizes.Count(s => s <= 0) is > 0 and var free ? Math.Max(10, (whole - sizes.Sum()) / free) : 0;
        var (column0, row0) = (Shared(columns.Select(c => c.Width), place.Width), Shared(rows.Select(r => r.Height), place.Height));
        var (last, bottom) = (wide - 1, rows.Count - 1);
        bool Used(string name) => Told(table, name) == "true";
        var template = Told(table, "template-name") is { } named ? styles.TableTemplates.GetValueOrDefault(named) : null;
        // One of Office's own styles, which its files name and spell out besides.
        var office = Told(table, "template-name") is ['{', .., '}'] id && (template == null || document.ByOffice && Pptx.BuiltInTableStyles.Find(id) != null) ? id : null;
        var (firstRow, lastRow, firstColumn, lastColumn, bandRows, bandColumns) = (Used("use-first-row-styles"), Used("use-last-row-styles"), Used("use-first-column-styles"), Used("use-last-column-styles"), Used("use-banding-rows-styles"), Used("use-banding-columns-styles"));

        // The style names of a template's regions that hold a cell, the strongest first.
        IEnumerable<string> Regions(Cell cell)
        {
            if (template == null || office != null)
                yield break;
            string? Region(string name) => Told(template.Element(OdfNs.Table + name) ?? new XElement("none"), "style-name") ?? (string?)template.Element(OdfNs.Table + name)?.Attribute(OdfNs.Text + "style-name");
            var (row, column) = (cell.Row - (firstRow ? 1 : 0), cell.Column - (firstColumn ? 1 : 0));
            foreach (var (holds, name) in new[]
            {
                (firstRow && cell.Row == 0, "first-row"), (lastRow && cell.Row == bottom, "last-row"), (firstColumn && cell.Column == 0, "first-column"), (lastColumn && cell.Column == last, "last-column"),
                (bandRows && row % 2 == 1, "even-rows"), (bandRows && row % 2 == 0, "odd-rows"), (bandColumns && column % 2 == 1, "even-columns"), (bandColumns && column % 2 == 0, "odd-columns"), (true, "body"),
            })
            {
                if (holds && Region(name) is { } style)
                    yield return style;
            }
        }
        // The cells of other programs stand on the regions of the template their table names. Where the file does not have it, they stand on the shapes'
        // "standard" with its ground, distances and letters, or on LibreOffice's own; under the name "default" that is LibreOffice's own template: thin
        // black lines without a ground, the letters and distances those of the file's style of that name (all measured).
        var foreign = !document.ByOffice && !document.Ours;
        var bare = foreign && template == null && Told(table, "template-name") == "default";
        var below = !foreign || template != null ? null : bare ? styles.Find("table-cell", "default") : styles.Find("graphic", "standard") ?? styles.Below;
        // Common styles that cells name themselves count only beside such a template, what a cell's own style stands on not at all (measured).
        OdfLook Own(OdfLook look, Cell cell, string kind) => styles.Find("table-cell", cell.Style, sheet.Master) is not { } own ? look
            : !foreign || template != null && !own.Automatic ? styles.Over(look, own, kind, withParents: true) : own.Automatic ? styles.Over(look, own, kind) : look;
        // What a cell looks like: the template's regions one over the other, then its own style.
        OdfLook Look(Cell cell, string kind)
        {
            var look = styles.DefaultLook("table-cell", kind);
            if (kind is "text" or "paragraph" && styles.Default("table-cell") == null)
                look = styles.DefaultLook("graphic", kind);
            // How letters look that no style of the text speaks of is the table style's affair.
            if (kind == "text" && office != null)
                look = OdfLook.Empty;
            else if (foreign)
                look = styles.Over(look, below ?? (bare && kind == "text" ? styles.Below : null), kind, withParents: true);
            foreach (var region in Regions(cell).Reverse())
                look = styles.Over(look, styles.Find("table-cell", region, sheet.Master), kind, withParents: true);
            return Own(look, cell, kind);
        }
        // The line at a side of a cell, as its style says it.
        string? Edge(Cell cell, string side) => (bare ? Own(OdfLook.Empty, cell, "table-cell") : Look(cell, "table-cell"))[OdfNs.Fo + ("border-" + side)]
            ?? (bare ? Own(OdfLook.Empty, cell, "paragraph") : Look(cell, "paragraph"))[OdfNs.Fo + ("border-" + side)];
        var paint = Paint(sheet);
        XElement Drawn(Cell? cell, int row, int column)
        {
            if (cell == null)
            {
                // A covered cell belongs to the one that spans it: to its left, or above.
                var (across, down) = (false, false);
                foreach (var over in rows.Take(row + 1).SelectMany(r => r.Cells))
                {
                    if (over != null && over.Row <= row && row < over.Row + over.Rows && over.Column <= column && column < over.Column + over.Columns)
                        (across, down) = (over.Column < column, over.Row < row);
                }
                return new XElement(A + "tc", across ? new XAttribute("hMerge", 1) : null, down ? new XAttribute("vMerge", 1) : null,
                    new XElement(A + "txBody", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"), new XElement(A + "p")), new XElement(A + "tcPr"));
            }
            var (box, graphic, lines, letters) = (Look(cell, "table-cell"), Look(cell, "graphic"), Look(cell, "paragraph"), Look(cell, "text"));
            // Where nothing says how far the words stand from a cell's edges, they stand at them on "standard" and on a file's own "default", a millimetre away on
            // LibreOffice's own "default".
            long Room(string side, double otherwise)
            {
                var (one, other) = (box[OdfNs.Fo + ("padding-" + side)], graphic[OdfNs.Fo + ("padding-" + side)]);
                return OdfUnits.Emu(OdfUnits.Points(foreign ? other ?? one : one ?? other) ?? (!foreign ? otherwise : bare && below == null ? 2.8346 : 0));
            }
            var mode = box[OdfNs.Loext + "writing-mode"] ?? graphic[OdfNs.Loext + "writing-mode"] ?? box[OdfNs.Style + "writing-mode"] ?? graphic[OdfNs.Style + "writing-mode"];
            var turned = mode switch { "tb-rl90" or "sideways-rl" => "vert", "bt-lr" or "sideways-lr" => "vert270", "tb-rl" => "eaVert", _ => null };
            var stands = graphic[OdfNs.Draw + "textarea-vertical-align"] ?? box[OdfNs.Style + "vertical-align"];
            if (foreign)
            {
                // In LibreOffice only an angle turns the words of a cell, a quarter up or down, or the direction its paragraphs say, and what says where they
                // stand across the cell then says it across their lines (measured: 119 cells).
                var angle = OdfUnits.Degrees(box[OdfNs.Style + "rotation-angle"], 1) is { } degrees ? (degrees % 360 + 360) % 360 : 0;
                turned = angle > 0 ? angle < 180 ? "vert270" : "vert" : lines[OdfNs.Style + "writing-mode"] == "tb-rl" ? "eaVert" : null;
                if (turned != null)
                {
                    stands = graphic[OdfNs.Draw + "textarea-horizontal-align"] switch
                    {
                        "center" => "middle", "right" => turned == "vert270" ? "bottom" : "top", _ => turned == "vert270" ? "top" : "bottom",
                    };
                }
            }
            // The room beside turned words goes with them there: what is said for the left stands before their lines (measured).
            var (left, top, right, bottom) = (Room("left", 7.0866), Room("top", 3.5433), Room("right", 7.0866), Room("bottom", 3.5433));
            if (foreign && turned != null)
                (left, top, right, bottom) = turned == "vert270" ? (top, right, bottom, left) : (bottom, left, top, right);
            var properties = new XElement(A + "tcPr", new XAttribute("marL", left), new XAttribute("marR", right), new XAttribute("marT", top), new XAttribute("marB", bottom));
            if (turned != null)
                properties.Add(new XAttribute("vert", turned));
            properties.Add(new XAttribute("anchor", stands switch { "middle" => "ctr", "bottom" => "b", _ => "t" }));
            foreach (var (name, side) in new[] { ("lnL", "left"), ("lnR", "right"), ("lnT", "top"), ("lnB", "bottom") })
            {
                // The border between two cells is one line, which either of them says.
                var line = Border(Edge(cell, side), A + name);
                if (line == null)
                {
                    var (r, c, other) = side switch { "left" => (row, column - 1, "right"), "right" => (row, column + cell.Columns, "left"), "top" => (row - 1, column, "bottom"), _ => (row + cell.Rows, column, "top") };
                    if (r >= 0 && r < rows.Count && c >= 0 && c < rows[r].Cells.Count && rows[r].Cells[c] is { } next)
                        line = Border(Edge(next, other), A + name);
                }
                if (bare)
                    line ??= Border("0.01cm solid #000000", A + name);
                // A table of one of Office's own styles draws what the cells do not say.
                if (line != null || office == null)
                    properties.Add(line ?? new XElement(A + name, new XElement(A + "noFill")));
            }
            foreach (var (name, way) in new[] { ("lnTlToBr", "tl-br"), ("lnBlToTr", "bl-tr") })
            {
                if (Border(box[OdfNs.Style + ("diagonal-" + way)], A + name) is { } across && across.Element(A + "noFill") == null)
                    properties.Add(across);
            }
            var painted = bare ? Own(OdfLook.Empty, cell, "graphic") : graphic;
            var fill = OdfUnits.Color(box[OdfNs.Fo + "background-color"]) is { } ground ? new XElement(A + "solidFill", OdfPaint.Color(ground))
                : foreign && !bare && office == null || painted[OdfNs.Draw + "fill"] != null || painted[OdfNs.Draw + "fill-color"] != null ? paint.Fill(painted, columns.Skip(column).Take(cell.Columns).Sum(c => c.Width), rows[row].Height, "solid") : null;
            if (fill != null)
                properties.Add(fill);
            else if (office == null || box[OdfNs.Fo + "background-color"] == "transparent" && !document.ByOffice)
                properties.Add(new XElement(A + "noFill"));
            var place = new TextPlace
            {
                Part = sheet.Part, Master = sheet.Master, Below = _ => (lines, letters), Ground = Mean(fill) ?? sheet.Ground, Page = sheet.Number, Field = sheet.Field,
                // The color of letters in a table is never that of other texts by itself.
                Known = level => common[Math.Clamp(level, 0, 8)] is var known && office != null ? (known.Paragraph, new XElement(A + "rPr"))
                    : foreign ? (known.Paragraph, new XElement(known.Run.Name, known.Run.Attributes(), known.Run.Elements().Where(e => e.Name != A + "solidFill"))) : known, Styled = office != null,
            };
            var body = new XElement(A + "txBody", new XElement(A + "bodyPr", foreign && lines[OdfNs.Style + "font-independent-line-spacing"] == "true" ? EvenLines() : null), new XElement(A + "lstStyle"), text.Paragraphs(cell.Element, place));
            var made = new XElement(A + "tc", cell.Columns > 1 ? new XAttribute("gridSpan", Math.Min(cell.Columns, wide - column)) : null, cell.Rows > 1 ? new XAttribute("rowSpan", Math.Min(cell.Rows, rows.Count - row)) : null, body, properties);
            return marking ? OdfMarks.Hand(cell.Element, made) : made;
        }
        var turned0 = styles.Look("table", Told(table, "style-name"), "table", sheet.Master)[OdfNs.Style + "writing-mode"] is "rl-tb" or "rl";
        var result = new XElement(A + "tbl",
            new XElement(A + "tblPr", turned0 ? new XAttribute("rtl", 1) : null, firstRow ? new XAttribute("firstRow", 1) : null, firstColumn ? new XAttribute("firstCol", 1) : null, lastRow ? new XAttribute("lastRow", 1) : null, lastColumn ? new XAttribute("lastCol", 1) : null,
                bandRows ? new XAttribute("bandRow", 1) : null, bandColumns ? new XAttribute("bandCol", 1) : null, office != null ? new XElement(A + "tableStyleId", office) : null),
            new XElement(A + "tblGrid", columns.Select(c => new XElement(A + "gridCol", new XAttribute("w", OdfUnits.Emu(c.Width > 0 ? c.Width : column0))))),
            rows.Select((r, i) => new XElement(A + "tr", new XAttribute("h", OdfUnits.Emu(r.Height > 0 ? r.Height : row0)), Enumerable.Range(0, wide).Select(c => Drawn(c < r.Cells.Count ? r.Cells[c] : new Cell(new XElement(OdfNs.Table + "table-cell"), i, c, 1, 1, null), i, c)))));
        if (marking)
        {
            OdfMarks.Hand(table, result);
            foreach (var (made, source) in result.Elements(A + "tr").Zip(sources))
                OdfMarks.Hand(source, made);
        }
        return GraphicFrame(frame, sheet, click, held, place with { Turn = 0 }, "Table", "http://schemas.openxmlformats.org/drawingml/2006/table", result);
    }

    XElement GraphicFrame(XElement frame, Sheet sheet, XElement? click, XElement? held, OdfPlace place, string usual, string uri, XElement content) => new(P + "graphicFrame",
        new XElement(P + "nvGraphicFramePr", Named(frame, sheet, usual, click), new XElement(P + "cNvGraphicFramePr", new XElement(A + "graphicFrameLocks", new XAttribute("noGrp", 1))), new XElement(P + "nvPr", held)),
        place.Transform(P + "xfrm"), new XElement(A + "graphic", new XElement(A + "graphicData", new XAttribute("uri", uri), content)));

    /// <summary>A border as CSS writes it ("0.03pt solid #ffffff") as DrawingML's line; null where none is said.</summary>
    static XElement? Border(string? border, XName name)
    {
        if (border == null)
            return null;
        if (border.StartsWith("none", StringComparison.Ordinal) || border.StartsWith("hidden", StringComparison.Ordinal))
            return new XElement(name, new XElement(A + "noFill"));
        var said = border.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var width = said.Select(s => OdfUnits.Points(s)).FirstOrDefault(p => p != null) ?? 0.75;
        var color = said.Select(s => OdfUnits.Color(s)).FirstOrDefault(c => c != null) ?? "000000";
        var kind = said.FirstOrDefault(s => s is "solid" or "double" or "dotted" or "dashed" or "fine-dashed" or "dash-dot" or "dash-dot-dot" or "groove" or "ridge" or "inset" or "outset") ?? "solid";
        return new XElement(name, new XAttribute("w", OdfUnits.Emu(width)), new XAttribute("cap", "flat"), kind == "double" ? new XAttribute("cmpd", "dbl") : null, new XElement(A + "solidFill", OdfPaint.Color(color)),
            new XElement(A + "prstDash", new XAttribute("val", kind switch { "dotted" => "sysDot", "dashed" => "dash", "fine-dashed" => "sysDash", "dash-dot" => "dashDot", "dash-dot-dot" => "lgDashDotDot", _ => "solid" })));
    }
}
