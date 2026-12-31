using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;

namespace FreeSlate.Odf;

/// <summary>The tables of the text.</summary>
sealed partial class OdfWords
{
    sealed partial class Story
    {
        /// <summary>What the table before has below it in points, until the next block takes it.</summary>
        double under;

        /// <summary>A cell that reaches down over more rows: how many are left, how many columns it takes, and its properties.</summary>
        sealed class Reaching(int left, int span, XElement properties)
        {
            public int Left { get; set; } = left;
            public int Span { get; } = span;
            public XElement Properties { get; } = properties;
        }

        static IEnumerable<(XElement Row, bool Header)> Rows(XElement holder, bool header = false)
        {
            foreach (var element in holder.Elements())
            {
                if (element.Name.Namespace != OdfNs.Table)
                    continue;
                switch (element.Name.LocalName)
                {
                    case "table-row":
                        for (var i = Math.Clamp(OdfUnits.Whole((string?)element.Attribute(OdfNs.Table + "number-rows-repeated")) ?? 1, 1, 1000); i > 0; i--)
                            yield return (element, header);
                        break;
                    case "table-header-rows":
                        foreach (var row in Rows(element, header: true))
                            yield return row;
                        break;
                    case "table-rows" or "table-row-group":
                        foreach (var row in Rows(element, header))
                            yield return row;
                        break;
                }
            }
        }

        /// <summary>The widths of a table's columns, as shares or in points.</summary>
        List<(double? Width, double? Share)> ColumnsOf(XElement table, Place place)
        {
            var result = new List<(double?, double?)>();
            foreach (var column in table.Descendants(OdfNs.Table + "table-column").Where(c => c.Ancestors(OdfNs.Table + "table").First() == table))
            {
                var look = styles.Look("table-column", (string?)column.Attribute(OdfNs.Table + "style-name"), "table-column", place.Master);
                var said = (OdfUnits.Points(look[Style("column-width")]), OdfUnits.Number(look[Style("rel-column-width")]?.TrimEnd('*')));
                for (var i = Math.Clamp(OdfUnits.Whole((string?)column.Attribute(OdfNs.Table + "number-columns-repeated")) ?? 1, 1, 1000); i > 0 && result.Count < 1000; i--)
                    result.Add(said);
            }
            return result;
        }

        /// <summary>
        /// The widths of columns that are said as shares or not at all, as LibreOffice reads them (measured). A share is 23 at least, and one that
        /// says nothing has that. In a table as wide as its place, or as a part of it, columns said as lengths have a share by the narrowest of them. In one
        /// of a width of its own they are as wide as they say, and each other column takes its share of what the ones before it have left
        /// only, the last all of it; where all are said as lengths that make more than the table, be it a twentieth of a point, each has 23 of those
        /// and its share of the rest.
        /// </summary>
        static List<double> Shared(List<(double? Width, double? Share)> columns, double width, bool own)
        {
            bool Fixed((double? Width, double? Share) column) => column is { Share: null, Width: > 0 };
            double Part((double? Width, double? Share) column) => Math.Max(23, column.Share ?? 0);
            if (!own)
            {
                var (least, narrowest) = (columns.Where(c => !Fixed(c)).Min(Part), columns.Where(Fixed).Select(c => c.Width!.Value).DefaultIfEmpty(1).Min());
                return columns.Select(c => Fixed(c) ? c.Width!.Value / narrowest * least : Part(c)).ToList();
            }
            var sum = columns.Where(c => !Fixed(c)).Sum(Part);
            var rest = Math.Max(1, width - columns.Where(Fixed).Sum(c => c.Width!.Value));
            var last = columns.FindLastIndex(c => !Fixed(c));
            if (last < 0)
            {
                var (whole, all) = (Math.Round(width * 20), columns.Sum(c => Math.Round(c.Width!.Value * 20)));
                return columns.Select(c => all > whole && whole > 23 * columns.Count ? 23 + Math.Round(c.Width!.Value * 20) * (whole - 23 * columns.Count) / all : c.Width!.Value).ToList();
            }
            var result = new List<double>();
            for (var i = 0; i < columns.Count; i++)
            {
                result.Add(Fixed(columns[i]) ? columns[i].Width!.Value : i == last ? rest : rest * Part(columns[i]) / sum);
                if (!Fixed(columns[i]))
                    rest -= result[^1];
            }
            return result;
        }

        /// <param name="floats">Where it stands beside the text (w:tblpPr), and whether over others there; null for a table in the text.</param>
        /// <param name="begins">Whether a table beside the text begins a page.</param>
        void Table(XElement table, Place place, List<XElement>? floats = null, bool begins = false)
        {
            var rows = Rows(table).ToList();
            if (rows.Count == 0)
                return;
            Ended(table, place);
            var style = styles.Find("table", (string?)table.Attribute(OdfNs.Table + "style-name"), place.Master);
            var look = style != null ? styles.Look(style, "table") : styles.DefaultLook("table", "table");
            var broken = floats != null ? begins : Break(style, look, place);
            if (floats == null)
                place = Now(place);
            if (floats == null)
                breaks = null;
            var nested = (string?)table.Attribute(OdfNs.Table + "is-sub-table") == "true";

            // How wide it is, and where it stands.
            double Beside(string side) => nested ? 0 : OdfUnits.Points(look[Fo("margin-" + side)]) ?? 0;
            var align = nested ? "margins" : look[OdfNs.Table + "align"] ?? "margins";
            var (left, right) = (Beside("left"), Beside("right"));
            var said = OdfUnits.Percent(look[Style("rel-width")]) is > 0 and var share ? place.Width * share : OdfUnits.Points(look[Style("width")]);
            var free = Math.Max(10, place.Width - left - right);
            var width = nested || align == "margins" && !words.byOffice || said is not > 1 ? free : said.Value;
            var columns = ColumnsOf(table, place);
            var most = rows.Max(r => r.Row.Elements().Where(c => c.Name.Namespace == OdfNs.Table).Sum(c => Math.Max(1, OdfUnits.Whole((string?)c.Attribute(OdfNs.Table + "number-columns-repeated")) ?? 1)));
            // Cells beyond the columns the file names are left out as LibreOffice leaves them out, which has one where none is named (measured).
            var named = !words.byOffice && !words.document.Ours;
            if (named && columns.Count == 0)
                columns.Add((null, null));
            while (!named && columns.Count < Math.Min(most, 200))
                columns.Add((null, null));
            var alone = align != "margins" && look[Style("rel-width")] == null && said is > 1;
            var shares = named && (alone || columns.Any(c => c.Share != null || c.Width is not > 0)) ? Shared(columns, width, alone)
                : columns.All(c => c.Share is > 0) && !words.byOffice ? columns.Select(c => c.Share!.Value).ToList() : columns.All(c => c.Width is > 0) ? columns.Select(c => c.Width!.Value).ToList() : columns.Select(c => c.Width ?? width / columns.Count).ToList();
            var sum = Math.Max(1e-6, shares.Sum());
            if (words.byOffice && columns.All(c => c.Width is > 0) || said == null && align != "margins" && columns.All(c => c.Width is > 0))
                width = columns.Sum(c => c.Width!.Value);
            var edges = new long[columns.Count + 1];
            var running = 0.0;
            for (var i = 0; i < columns.Count; i++)
            {
                running += shares[i];
                edges[i + 1] = (long)Math.Round(running / sum * width * 20);
            }

            var result = OdfMarks.Hand(table, new XElement(W + "tbl"));
            // Where nothing at all is said of it a table runs as the text's common paragraphs do; where they say nothing either, or it is to go by
            // what holds it, as the place it stands in, and its columns as its cells (measured with 288 tables). Word goes by the page.
            var backwards = look[Style("writing-mode")] is "rl-tb" or "rl" || (look[Style("writing-mode")] == "page" || look[Style("writing-mode")] == null && words.byOffice) && words.backwards;
            if (named)
            {
                var way = Runs(look) ?? (look[Style("writing-mode")] == null ? Runs(styles.Look("paragraph", "Standard", "paragraph")) : null) ?? place.Backwards ?? words.backwards;
                var head = rows[0].Row.Elements().FirstOrDefault(c => c.Name.Namespace == OdfNs.Table);
                backwards = (head != null && StyleOf(head, rows[0].Row, place) is { } celled ? Runs(styles.Look(celled, "table-cell")) : null) ?? way;
                if (way != (place.Backwards ?? words.backwards))
                    place = place with { Backwards = way };
            }
            // Lines that are not one where cells meet: every cell has a frame of its own within its room. Where nothing says so they are not one
            // either, but in a file that is not packed and says nothing at all of its tables they are (measured with LibreOffice).
            var model = look[OdfNs.Table + "border-model"] ?? (words.byOffice || words.document.Ours || words.document.Package is { Flat: true } && words.styles.Default("table") == null ? null : "separating");
            var apart = nested ? place.Apart : !words.byOffice && model == "separating" && OdfUnits.Whole(look[W + "tblCellSpacing"]) is not > 0;
            // In a table that runs from right to left Word's right is the end, at the left.
            var side = align switch { "center" => "center", "right" => backwards && !words.byOffice ? null : "right", "left" when backwards && words.document.Ours => "right", "left" when named && !backwards => "left", _ => null };
            // What it leaves free where its lines begin: the sides of the page are meant, and where it stands at one of them what it says of the other counts for nothing.
            var beside = !backwards || words.byOffice ? left + place.Left : place.Right + (!named ? right : align switch { "left" => place.Width - width - left, "right" => 0, _ => right });
            var properties = new XElement(W + "tblPr", floats, backwards ? new XElement(W + "bidiVisual") : null, new XElement(W + "tblW", new XAttribute(W + "w", edges[^1]), new XAttribute(W + "type", "dxa")),
                side != null ? Said("jc", side) : null,
                words.document.Ours && OdfUnits.Whole(look[W + "tblCellSpacing"]) is > 0 and var gap ? new XElement(W + "tblCellSpacing", new XAttribute(W + "w", gap), new XAttribute(W + "type", "dxa"))
                    : apart ? new XElement(W + "tblCellSpacing", new XAttribute(W + "w", 0), new XAttribute(W + "type", "dxa")) : null,
                side is "center" or "right" || floats != null ? null : new XElement(W + "tblInd", new XAttribute(W + "w", Twips(beside)), new XAttribute(W + "type", "dxa")),
                new XElement(W + "tblLayout", new XAttribute(W + "type", "fixed")),
                (string?)table.Element(OdfNs.Table + "title") is { Length: > 0 } title ? Said("tblCaption", title) : null, (string?)table.Element(OdfNs.Table + "desc") is { Length: > 0 } described ? Said("tblDescription", described) : null);
            result.Add(properties, new XElement(W + "tblGrid", Enumerable.Range(0, columns.Count).Select(i => new XElement(W + "gridCol", new XAttribute(W + "w", edges[i + 1] - edges[i])))));

            var reaching = new Reaching?[columns.Count + 1];
            var whole = look[Style("may-break-between-rows")] == "false";
            var follows = look[Fo("keep-with-next")] == "always";
            if (!words.byOffice && !words.document.Ours)
            {
                if (whole)
                    properties.SetAttributeValue(Wml.Own + "undivided", 1);
                if (follows)
                    properties.SetAttributeValue(Wml.Own + "follows", 1);
            }
            var ground = words.Ground(look);
            var first = true;
            // Frames that wait for this page have nothing to stand at in a table, which may go over pages.
            var here = broken ? page - 1 : page;
            if (floats == null && place.Flows && !words.byOffice && !words.document.Ours && waiting.Any(w => w.Page <= here))
            {
                var holder = Tiny(0.1);
                Result.Add(holder);
                foreach (var (_, frame) in waiting.Where(w => w.Page <= here))
                    Stand(frame, holder);
                waiting.RemoveAll(w => w.Page <= here);
            }
            for (var r = 0; r < rows.Count; r++)
            {
                var made = Row(rows[r].Row, rows[r].Header, place, edges, reaching, ground, first && broken, apart);
                if (made == null)
                    continue;
                if (follows || whole && r + 1 < rows.Count)
                {
                    foreach (var paragraph in made.Descendants(W + "p").Where(p => p.Ancestors(W + "txbxContent").FirstOrDefault() == null))
                    {
                        var lines = paragraph.Element(W + "pPr");
                        if (lines == null)
                            paragraph.AddFirst(lines = new XElement(W + "pPr"));
                        lines.Elements(W + "keepNext").Remove();
                        lines.Add(new XElement(W + "keepNext"));
                        Order(lines, ParagraphOrder);
                    }
                }
                result.Add(made);
                first = false;
            }
            var shared = words.document.Ours && !nested ? SharedLines(look[W + "tblBorders"]) : null;
            if (shared != null)
                Parted(result, shared, before: true);
            if (!words.byOffice && !(nested && words.document.Ours) && properties.Element(W + "tblCellSpacing")?.Attribute(W + "w") is not { Value: not "0" })
                Settle(result, apart, nested);
            // Where our own files say its place in Word's words, that is what they mean already.
            if (words.older && !place.Celled && side == null && !(words.document.Ours && floats != null && table.Parent?.Parent?.Attribute(W + "tblpPr") != null))
                Older(result);
            if (shared != null)
            {
                Parted(result, shared, before: false);
                properties.Add(shared);
                Order(properties, TableOrder);
            }
            if (words.document.Ours && OdfUnits.Whole(look[W + "tblCellSpacing"]) is > 0 and var spacing && properties.Element(W + "tblW") is { } across)
            {
                // The columns are as wide as the cells: Word counts the room between them and round them too, and half the lines round the table.
                double Half(string line) => FreeSlate.Docx.BorderLine.Read(shared?.Element(W + line)) is { Visible: true } outer ? outer.Total * 10 : 0;
                across.SetAttributeValue(W + "w", edges[^1] + 2 * spacing * (columns.Count + 1) + (long)Math.Round(Half("left") + Half("right")));
            }
            // A share of the text's width is Word's own, so that it follows the page's margins as there.
            if (words.document.Ours && OdfUnits.Percent(look[W + "tblW"]) is > 0 and var ratio)
                properties.Element(W + "tblW")!.ReplaceAttributes(new XAttribute(W + "w", (long)Math.Round(ratio * 5000)), new XAttribute(W + "type", "pct"));
            if (words.document.Ours && floats == null && !nested)
            {
                if (look[W + "jc"] is { Length: > 0 } aside)
                {
                    properties.Elements().Where(e => e.Name == W + "jc" || e.Name == W + "tblInd").Remove();
                    properties.Add(Said("jc", aside));
                    Order(properties, TableOrder);
                }
                else if (look[W + "tblInd"] is { } indented && properties.Element(W + "tblInd") is { } own)
                    own.ReplaceAttributes(new XAttribute(W + "w", OdfUnits.Whole(indented) ?? 0), new XAttribute(W + "type", indented == "none" ? "auto" : "dxa"));
            }
            page += table.Descendants(Text("soft-page-break")).Count();
            if (first)
                return;
            if (floats != null)
            {
                Result.Add(result);
                any = true;
                shown |= !place.Hidden;
                return;
            }

            // The distances above and below: Word's tables have none of their own.
            var (above, below) = nested ? (0, 0) : (OdfUnits.Points(look[Fo("margin-top")]) ?? 0, OdfUnits.Points(look[Fo("margin-bottom")]) ?? 0);
            if (words.document.Ours && under + above < 0.05 && Result.LastOrDefault()?.Name == W + "tbl")
                broken = false;
            else if (Result.LastOrDefault() is { } last && last.Name == W + "tbl")
            {
                // The distance between two tables falls away where a page ends there, as that above a paragraph does.
                var apartBy = words.Sums ? under + above : Math.Max(under, above);
                var filler = Tiny(words.byOffice || words.document.Ours ? apartBy : Math.Min(apartBy, 0.1));
                if (!words.byOffice && !words.document.Ours && apartBy > 0.1)
                    filler.Element(W + "pPr")!.Element(W + "spacing")!.SetAttributeValue(W + "before", Twips(apartBy - 0.1));
                // A table that stays with what follows it stays with the table behind it.
                if (last.Elements(W + "tr").LastOrDefault()?.Descendants(W + "keepNext").Any() == true)
                    filler.Element(W + "pPr")!.AddFirst(new XElement(W + "keepNext"));
                Result.Add(filler);
            }
            else if (above > 0.05 && Result.LastOrDefault() is { } before && before.Name == W + "p" && any && shown && before.Annotation<Room>() is { } room
                && (words.byOffice || words.document.Ours || before.Element(W + "pPr")?.Element(W + "rPr")?.Element(W + "vanish") == null))
            {
                var more = words.Sums ? above : Math.Max(0, above - room.After);
                if (more > 0.05)
                    Distance(Result, after: true, more);
            }
            else if (above > 0.5 && !broken)
            {
                // What stands above the first table of a section with columns stands above all of them (measured with LibreOffice).
                var columned = place.Columned && !words.byOffice && !words.document.Ours;
                var filler = Tiny(columned ? 0.1 : above);
                if (columned)
                    filler.Element(W + "pPr")!.Element(W + "spacing")!.SetAttributeValue(W + "before", Twips(above - 0.1));
                Result.Add(filler);
            }
            under = below;
            Result.Add(result);
            any = true;
            shown |= !place.Hidden;
            if (place is { Flows: true, Unseen: false } && look[Fo("break-after")] is "page" or "column")
                breaks = look[Fo("break-after")];
        }

        static readonly string[] TableOrder =
        [
            "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription",
        ];

        /// <summary>The lines Word said of a table itself, of the paragraphs of a frame or between paragraphs, as our own files keep them: kind, width, the text's distance where there is one, and color.</summary>
        public static XElement? SharedLines(string? said, string holder = "tblBorders")
        {
            var lines = (said ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(part => part.Split('=', ',')).Where(part => part.Length is 4 or 5 && SideOrder.Contains(part[0])
                && part.Skip(1).All(p => p.Length > 0 && p.All(char.IsAsciiLetterOrDigit))).ToList();
            return lines.Count == 0 ? null : new XElement(W + holder, lines.Select(part => new XElement(W + part[0], Val(part[1]), new XAttribute(W + "sz", part[2]),
                new XAttribute(W + "space", part.Length == 5 ? part[3] : "0"), new XAttribute(W + "color", part[^1]))));
        }

        /// <summary>
        /// Parts what a table says of its lines from what its cells do. Before the rows' room is settled the sides of cells that have no
        /// line where the table has one say so; afterwards those that say the table's own line leave that to it.
        /// </summary>
        static void Parted(XElement table, XElement shared, bool before)
        {
            var lines = shared.Elements().ToDictionary(e => e.Name.LocalName, e => FreeSlate.Docx.BorderLine.Read(e)!, StringComparer.Ordinal);
            var rows = table.Elements(W + "tr").Select(row =>
            {
                var at = OdfUnits.Whole((string?)row.Element(W + "trPr")?.Element(W + "gridBefore")?.Attribute(W + "val")) ?? 0;
                var cells = new List<(int At, XElement Properties, bool GoesOn)>();
                foreach (var properties in row.Elements(W + "tc").Select(c => c.Element(W + "tcPr")!))
                {
                    cells.Add((at, properties, properties.Element(W + "vMerge") is { } merged && merged.Attribute(W + "val") == null));
                    at += OdfUnits.Whole((string?)properties.Element(W + "gridSpan")?.Attribute(W + "val")) ?? 1;
                }
                return cells;
            }).ToList();
            for (var r = 0; r < rows.Count; r++)
            {
                for (var c = 0; c < rows[r].Count; c++)
                {
                    var (at, properties, goesOn) = rows[r][c];
                    var ends = r + 1 == rows.Count || !rows[r + 1].Exists(under => under.At == at && under.GoesOn);
                    foreach (var (side, common) in new[]
                    {
                        ("top", goesOn ? null : r == 0 ? "top" : "insideH"), ("left", c == 0 ? "left" : "insideV"),
                        ("bottom", !ends ? null : r + 1 == rows.Count ? "bottom" : "insideH"), ("right", c + 1 == rows[r].Count ? "right" : "insideV"),
                    })
                    {
                        if (common == null || lines.GetValueOrDefault(common) is not { Visible: true } whole)
                            continue;
                        var own = properties.Element(W + "tcBorders");
                        if (before && own?.Element(W + side) == null)
                        {
                            if (own == null)
                            {
                                properties.Add(own = new XElement(W + "tcBorders"));
                                Order(properties, CellOrder);
                            }
                            own.Add(new XElement(W + side, Val("nil")));
                            Order(own, SideOrder);
                        }
                        else if (!before && own?.Element(W + side) is { } line && FreeSlate.Docx.BorderLine.Read(line) is { Visible: true } said && said.Style == whole.Style
                            && Math.Abs(said.Width - whole.Width) < 0.07 && said.Color == whole.Color)
                        {
                            line.Remove();
                            if (!own.HasElements)
                                own.Remove();
                        }
                    }
                }
            }
        }

        /// <summary>How wide the lines round a cell are as the file says them, in points.</summary>
        sealed record Around(double Top, double Left, double Bottom, double Right);

        /// <summary>
        /// Brings the room of the rows and the place of the lines into Word's terms (measured with LibreOffice: tables of lines from 0.5
        /// to 6 points above, below or round the cells, of heights least and exact). A row takes the widest line above it, the largest
        /// distances its cells keep above and below their text, and the text, its height counting all of these; the lines at the sides
        /// stand with their middle on the edges of the columns and move no text. In Word a line that only the cell above says lies in the
        /// margin of the one below, heights count without the margins, and a table's first line begins at its edge.
        /// </summary>
        /// <param name="apart">Whether every cell has a frame of its own, whose lines take their whole room.</param>
        /// <param name="nested">Whether the table fills a cell, which takes the lines round it (see <see cref="Outward"/>).</param>
        void Settle(XElement table, bool apart, bool nested)
        {
            static double Said(XElement? e, string name) => OdfUnits.Number((string?)e?.Attribute(W + name)) ?? 0;
            static XElement Margin(XElement cell, string side) => cell.Element(W + "tcPr")!.Element(W + "tcMar")!.Element(W + side)!;
            static void Widen(XElement margin, double more) => margin.SetAttributeValue(W + "w", Twips(Math.Max(0, Said(margin, "w") / 20 + more)));
            var above = new Dictionary<int, (double Width, FreeSlate.Docx.BorderLine? Line)>();
            var first = true;
            foreach (var row in table.Elements(W + "tr"))
            {
                var column = OdfUnits.Whole((string?)row.Element(W + "trPr")?.Element(W + "gridBefore")?.Attribute(W + "val")) ?? 0;
                var below = new Dictionary<int, (double, FreeSlate.Docx.BorderLine?)>();
                var (line, counted) = (0.0, 0.0);
                var cells = row.Elements(W + "tc").ToList();
                foreach (var cell in cells)
                {
                    var properties = cell.Element(W + "tcPr")!;
                    var span = OdfUnits.Whole((string?)properties.Element(W + "gridSpan")?.Attribute(W + "val")) ?? 1;
                    var goesOn = properties.Element(W + "vMerge") is { } merged && merged.Attribute(W + "val") == null;
                    var lines = cell.Annotation<Around>();
                    if (apart && lines != null)
                    {
                        Widen(Margin(cell, "left"), lines.Left / 2);
                        Widen(Margin(cell, "right"), lines.Right / 2);
                    }
                    var own = FreeSlate.Docx.BorderLine.Read(properties.Element(W + "tcBorders")?.Element(W + "top"));
                    for (var c = column; c < column + span; c++)
                    {
                        below[c] = (lines?.Bottom ?? 0, FreeSlate.Docx.BorderLine.Read(properties.Element(W + "tcBorders")?.Element(W + "bottom")));
                        if (goesOn)
                            continue;
                        var over = above.GetValueOrDefault(c);
                        line = Math.Max(line, Math.Max(over.Width, lines?.Top ?? 0));
                        if (first || own != null)
                            counted = Math.Max(counted, (words.byOffice || words.document.Ours ? FreeSlate.Docx.BorderLine.Resolve(over.Line, own) : FreeSlate.Docx.BorderLine.Joint(over.Line, own))?.Total ?? 0);
                    }
                    column += span;
                }
                if (apart)
                    (line, counted) = (0, 0);
                else if (Math.Abs(line - counted) > 0.01)
                {
                    foreach (var cell in cells)
                        Widen(Margin(cell, "top"), line - counted);
                }
                if (row.Element(W + "trPr")?.Element(W + "trHeight") is { } height)
                {
                    var (over, under) = (cells.Max(c => Said(Margin(c, "top"), "w")) / 20, cells.Max(c => Said(Margin(c, "bottom"), "w")) / 20);
                    var exact = (string?)height.Attribute(W + "hRule") == "exact";
                    // Where the settings want it the distances come on top of a height, as in Word, and so do the lines the cells say above themselves
                    // on top of a least one (measured with LibreOffice).
                    var left = Said(height, "val") / 20 - (exact, words.heightsBare) switch
                    {
                        (true, true) => apart ? -under : 0,
                        (true, false) => apart ? 0 : under,
                        (false, true) => line - cells.Where(c => c.Element(W + "tcPr")!.Element(W + "vMerge") is not { } merged || merged.Attribute(W + "val") != null).Select(c => c.Annotation<Around>()?.Top ?? 0).DefaultIfEmpty().Max(),
                        _ => counted + over + under,
                    };
                    if (left > 0.05)
                        height.SetAttributeValue(W + "val", Twips(left));
                    else if (!words.byOffice && !words.document.Ours && (string?)height.Attribute(W + "hRule") == "exact")
                    {
                        // A row lower than the padding of its cells is as low as it says: nothing of its text is to be seen.
                        foreach (var cell in cells)
                            Margin(cell, "bottom").SetAttributeValue(W + "w", 0);
                    }
                    else
                        height.Remove();
                }
                (above, first) = (below, false);
            }
            // The middle of the first line stands on the table's edge.
            if (!apart && !nested && table.Element(W + "tblPr")!.Element(W + "tblInd")?.Attribute(W + "w") is { } indent
                && FreeSlate.Docx.BorderLine.Read(table.Elements(W + "tr").FirstOrDefault()?.Element(W + "tc")?.Element(W + "tcPr")!.Element(W + "tcBorders")?.Element(W + "left")) is { Visible: true } left0)
                indent.Value = Twips(Said(indent.Parent, "w") / 20 - left0.Total / 2);
        }

        /// <summary>Before Word 2013 the text of a table's first cell stands where the table is to stand, not its edge: how far that is within it goes on top.</summary>
        static void Older(XElement table)
        {
            var (properties, cell) = (table.Element(W + "tblPr")!, table.Element(W + "tr")?.Element(W + "tc")?.Element(W + "tcPr"));
            static double Said(XElement? e, string name) => OdfUnits.Number((string?)e?.Attribute(W + name)) ?? 0;
            var (line, margin) = (FreeSlate.Docx.BorderLine.Read(cell?.Element(W + "tcBorders")?.Element(W + "left")) is { Visible: true } side ? side.Total : 0, Said(cell?.Element(W + "tcMar")?.Element(W + "left"), "w") / 20);
            var gap = Said(properties.Element(W + "tblCellSpacing"), "w") / 20;
            var within = gap > 0 ? 2 * gap + line / 2 + margin : line / 2 + Math.Max(margin, line / 2);
            if (properties.Element(W + "tblpPr")?.Attribute(W + "tblpX") is { } across)
                across.Value = Twips(Said(across.Parent, "tblpX") / 20 + within);
            else if (properties.Element(W + "tblInd")?.Attribute(W + "w") is { } indent)
                indent.Value = Twips(Said(indent.Parent, "w") / 20 + within);
        }

        XElement? Row(XElement row, bool header, Place place, long[] edges, Reaching?[] reaching, string? ground, bool broken, bool apart)
        {
            var look = styles.Look("table-row", (string?)row.Attribute(OdfNs.Table + "style-name"), "table-row", place.Master);
            var cells = new List<XElement>();
            foreach (var cell in row.Elements())
            {
                if (cell.Name != OdfNs.Table + "table-cell" && cell.Name != OdfNs.Table + "covered-table-cell")
                    continue;
                for (var n = Math.Clamp(OdfUnits.Whole((string?)cell.Attribute(OdfNs.Table + "number-columns-repeated")) ?? 1, 1, edges.Length); n > 0; n--)
                    cells.Add(cell);
            }
            static bool Covered(XElement cell) => cell.Name.LocalName == "covered-table-cell";
            var columns = edges.Length - 1;
            var result = OdfMarks.Hand(row, new XElement(W + "tr"));
            var properties = new XElement(W + "trPr");
            var rowGround = words.Ground(look) ?? ground;
            if (look[Fo("keep-together")] == "always")
                properties.Add(new XElement(W + "cantSplit"));
            var (least, exact) = (OdfUnits.Points(look[Style("min-row-height")]), OdfUnits.Points(look[Style("row-height")]));
            if (exact is > 0 && (look[Style("use-optimal-row-height")] != "true" || !words.byOffice))
                properties.Add(new XElement(W + "trHeight", new XAttribute(W + "val", Twips(exact.Value)), new XAttribute(W + "hRule", "exact")));
            else if (least is > 0)
                properties.Add(new XElement(W + "trHeight", new XAttribute(W + "val", Twips(least.Value))));
            if (header)
                properties.Add(new XElement(W + "tblHeader"));
            if (open.LastOrDefault(c => c.Kind == "insertion") is { } inserted)
                properties.Add(inserted.Markup("ins", ++words.revisions));
            if (gone != null)
                properties.Add(gone.Markup("del", ++words.revisions));

            XElement Going(Reaching area)
            {
                area.Left--;
                var copy = new XElement(area.Properties);
                copy.Element(W + "vMerge")!.ReplaceWith(new XElement(W + "vMerge"));
                return new XElement(W + "tc", copy, new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "spacing", new XAttribute(W + "before", 0), new XAttribute(W + "after", 0), new XAttribute(W + "line", 20), new XAttribute(W + "lineRule", "exact")))));
            }
            var (c, i, skipped) = (0, 0, 0);
            void Eat(int count)
            {
                for (; count > 0 && i < cells.Count && Covered(cells[i]); count--)
                    i++;
            }
            while (c < columns && (i < cells.Count || reaching[c] is { Left: > 0 }))
            {
                if (reaching[c] is { Left: > 0 } area)
                {
                    result.Add(Going(area));
                    c += area.Span;
                    Eat(area.Span);
                    continue;
                }
                var cell = cells[i++];
                if (words.document.Ours && cell.Attribute(W + "gridAfter") != null)
                    break;
                if (words.document.Ours && cell.Attribute(W + "gridBefore") != null && !result.HasElements)
                {
                    c++;
                    skipped = c;
                    continue;
                }
                var hidden = Covered(cell);
                var span = hidden ? 1 : Math.Clamp(OdfUnits.Whole((string?)cell.Attribute(OdfNs.Table + "number-columns-spanned")) ?? 1, 1, columns - c);
                var down = hidden ? 1 : Math.Clamp(OdfUnits.Whole((string?)cell.Attribute(OdfNs.Table + "number-rows-spanned")) ?? 1, 1, 10_000);
                var made = Cell(cell, row, place, edges[c + span] - edges[c], span, down, rowGround, hidden, broken && c == 0, apart);
                result.Add(made);
                if (down > 1)
                    reaching[c] = new Reaching(down - 1, span, made.Element(W + "tcPr")!);
                c += span;
                if (!hidden)
                    Eat(span - 1);
            }
            // Cells the file leaves out at a row's end are there all the same, without lines, but as high as an empty paragraph (measured with LibreOffice).
            for (; !words.byOffice && !words.document.Ours && c < columns; c++)
                result.Add(Cell(new XElement(OdfNs.Table + "table-cell", new XAttribute(OdfNs.Table + "style-name", "")), row, place, edges[c + 1] - edges[c], 1, 1, rowGround, false, false, apart));
            if (!result.HasElements)
                return null;
            if (skipped > 0)
                properties.AddFirst(new XElement(W + "gridBefore", Val(skipped.ToString(CultureInfo.InvariantCulture))), new XElement(W + "wBefore", new XAttribute(W + "w", edges[skipped]), new XAttribute(W + "type", "dxa")));
            if (c < columns)
                properties.AddFirst(new XElement(W + "gridAfter", Val((columns - c).ToString(CultureInfo.InvariantCulture))), new XElement(W + "wAfter", new XAttribute(W + "w", edges[^1] - edges[c]), new XAttribute(W + "type", "dxa")));
            // A row nobody is to see any of is not there.
            var marks = result.Descendants(W + "p").ToList();
            if (marks.All(p => p.Element(W + "pPr")?.Element(W + "rPr")?.Element(W + "vanish") != null) && result.Descendants(W + "r").All(r => r.Element(W + "rPr")?.Element(W + "vanish") != null))
                properties.Add(new XElement(W + "hidden"));
            if (properties.HasElements)
                result.AddFirst(properties);
            return result;
        }

        OdfStyle? StyleOf(XElement cell, XElement row, Place place) =>
            styles.Find("table-cell", (string?)cell.Attribute(OdfNs.Table + "style-name") ?? (string?)row.Attribute(OdfNs.Table + "default-cell-style-name"), place.Master);

        /// <summary>Makes a field of what a calculated cell shows: Word calculates in fields.</summary>
        static void Calculated(List<XElement> content, (string Code, string? Said) formula)
        {
            if (content is not [{ } p] || p.Name != W + "p")
                return;
            var shown = p.Elements().Where(e => e.Name != W + "pPr").ToList();
            var (first, last) = (shown.Find(e => e.Name == W + "r"), shown.FindLast(e => e.Name == W + "r"));
            if (first == null || p.Descendants().Any(e => e.Name.LocalName is "fldChar" or "drawing" or "pict" or "ins" or "del"))
                return;
            XElement Run(XElement sign) => new(W + "r", first.Element(W + "rPr") is { } look ? new XElement(look) : null, sign);
            XElement Char(string kind) => new(W + "fldChar", new XAttribute(W + "fldCharType", kind));
            var begin = Char("begin");
            if (formula.Said != null)
                begin.Add(new XAttribute(Wml.Own + "formula", formula.Said), new XAttribute(Wml.Own + "code", formula.Code));
            first.AddBeforeSelf(Run(begin), Run(new XElement(W + "instrText", new XAttribute(OdfNs.Xml + "space", "preserve"), " " + formula.Code + " ")), Run(Char("separate")));
            last!.AddAfterSelf(Run(Char("end")));
        }

        XElement Cell(XElement cell, XElement row, Place place, long width, int span, int down, string? ground, bool hidden, bool broken, bool apart)
        {
            var look = styles.Look("table-cell", (string?)cell.Attribute(OdfNs.Table + "style-name") ?? (string?)row.Attribute(OdfNs.Table + "default-cell-style-name"), "table-cell", place.Master);
            var nested = cell.Elements(OdfNs.Table + "table").Any(t => (string?)t.Attribute(OdfNs.Table + "is-sub-table") == "true");
            double Room(string side) => nested ? 0 : Padding(look, side);
            // Where every cell has lines of its own those of the table within have theirs, and the cell it fills has none (measured with LibreOffice).
            var bare = nested && apart && !words.document.Ours;
            var refused = words.document.Ours ? look[W + "nil"]?.Split(' ') : null;
            var borders = new XElement(W + "tcBorders", new[] { "top", "left", "bottom", "right" }.Select(s => !bare && EdgeOf(look, s) is { } edge ? edge.Word(s, 0) : refused?.Contains(s) == true ? new XElement(W + s, Val("nil")) : null));
            var direction = (look[OdfNs.Loext + "writing-mode"] ?? look[Style("writing-mode")]) switch { "tb-rl" or "tb" => "tbRl", "bt-lr" => "btLr", "tb-lr" => "tbLrV", _ => null };
            var properties = new XElement(W + "tcPr", new XElement(W + "tcW", new XAttribute(W + "w", width), new XAttribute(W + "type", "dxa")),
                span > 1 ? Said("gridSpan", span.ToString(CultureInfo.InvariantCulture)) : null, down > 1 ? Said("vMerge", "restart") : null, borders.HasElements ? borders : null,
                // What a section has behind its text is behind its tables too.
                (words.Ground(look) ?? ground ?? (words.byOffice || words.document.Ours ? null : place.Ground)) is { } color ? Shading(color) : null,
                new XElement(W + "tcMar", new[] { "top", "left", "bottom", "right" }.Select(s => new XElement(W + s, new XAttribute(W + "w", Twips(Room(s))), new XAttribute(W + "type", "dxa")))),
                direction != null ? Said("textDirection", direction) : null,
                look[Style("vertical-align")] switch { "middle" => Said("vAlign", "center"), "bottom" => Said("vAlign", "bottom"), _ => null });
            double Line(string side) => bare ? 0 : EdgeOf(look, side)?.Width ?? 0;
            if (bare)
                properties.SetAttributeValue(Wml.Own + "alone", 1);
            var inner = Within(place with
            {
                Apart = bare,
                Holders = place.Holders.Push(row.Parent?.Name == OdfNs.Table + "table-header-rows" ? "table-header()" : "table()"),
                Width = Math.Max(5, width / 20.0 - Room("left") - Room("right") - (words.byOffice ? (Line("left") + Line("right")) / 2 : apart ? Line("left") + Line("right") : 0)), Left = 0, Right = 0, Area = null, Columned = false, Flows = false, Celled = true, Rim = (Room("left"), Room("right")), Ground = null, Hidden = place.Hidden || hidden, Backwards = Runs(look) ?? place.Backwards,
            });
            inner.gone = gone;
            var content = cell.Elements().Any(e => e.Name.Namespace == OdfNs.Text && e.Name.LocalName is not "soft-page-break" || e.Name == OdfNs.Table + "table") ? cell : new XElement(cell.Name, cell.Elements(), new XElement(Text("p")));
            inner.Walk(content);
            inner.Finish();
            if (words.FormulaOf(cell, OdfNs.Table + "formula", styles.Data(StyleOf(cell, row, place)?.Element.Attribute(Style("data-style-name"))?.Value, place.Master)) is { } formula)
                Calculated(inner.Result, formula);
            if (broken && inner.Result.FirstOrDefault(p => p.Name == W + "p") is { } first)
            {
                var lines = first.Element(W + "pPr");
                if (lines == null)
                    first.AddFirst(lines = new XElement(W + "pPr"));
                lines.Elements(W + "pageBreakBefore").Remove();
                lines.Add(new XElement(W + "pageBreakBefore"));
                Order(lines, ParagraphOrder);
            }
            // What lies below the text of a cell at its foot counts here, as it does there.
            var result = OdfMarks.Hand(cell, new XElement(W + "tc", properties, inner.Result));
            var around = new Around(Line("top"), Line("left"), Line("bottom"), Line("right"));
            result.AddAnnotation(nested && !bare && !words.byOffice && !words.document.Ours && inner.Result.Find(e => e.Name == W + "tbl") is { } filling ? Outward(filling, properties, around) : around);
            return result;
        }

        /// <summary>
        /// A table that fills a cell as if its rows and columns were the outer table's (table:is-sub-table): the cell has no margins of its
        /// own, whatever the others of its row have, and takes the lines round the table where it has none (measured with LibreOffice).
        /// </summary>
        /// <returns>How wide the cell's lines are now.</returns>
        static Around Outward(XElement table, XElement properties, Around around)
        {
            properties.SetAttributeValue(Wml.Own + "alone", 1);
            var rows = table.Elements(W + "tr").ToList();
            double Take(string side, IEnumerable<XElement?> cells, double wide)
            {
                XElement? widest = null;
                foreach (var cell in cells.OfType<XElement>())
                {
                    if (cell.Element(W + "tcPr")?.Element(W + "tcBorders") is not { } borders || borders.Element(W + side) is not { } line)
                        continue;
                    if (wide > 0 || widest == null || (FreeSlate.Docx.BorderLine.Read(line)?.Total ?? 0) > (FreeSlate.Docx.BorderLine.Read(widest)?.Total ?? 0))
                        widest = line;
                    line.Remove();
                    if (!borders.HasElements)
                        borders.Remove();
                }
                if (wide > 0 || widest == null)
                    return wide;
                var own = properties.Element(W + "tcBorders");
                if (own == null)
                {
                    properties.Add(own = new XElement(W + "tcBorders"));
                    Order(properties, CellOrder);
                }
                own.Elements(W + side).Remove();
                own.Add(widest);
                Order(own, SideOrder);
                return FreeSlate.Docx.BorderLine.Read(widest)?.Total ?? 0;
            }
            return new(Take("top", rows.FirstOrDefault()?.Elements(W + "tc") ?? [], around.Top), Take("left", rows.Select(r => r.Elements(W + "tc").FirstOrDefault()), around.Left),
                Take("bottom", rows.LastOrDefault()?.Elements(W + "tc") ?? [], around.Bottom), Take("right", rows.Select(r => r.Elements(W + "tc").LastOrDefault()), around.Right));
        }

        static readonly string[] CellOrder = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark"];
        static readonly string[] SideOrder = ["top", "start", "left", "bottom", "end", "right", "insideH", "insideV", "tl2br", "tr2bl", "between"];
    }
}
