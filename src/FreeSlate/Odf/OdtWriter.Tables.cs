using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Docx.Layout;

namespace FreeSlate.Odf;

// Tables: what every cell comes to by the table's style, with the lines where cells meet said alike on both sides.
sealed partial class OdtWriter
{
    int tables;

    /// <summary>The layout of tables, for the widths their columns come to.</summary>
    TableLayout Tables => tableLayout ??= new TableLayout(context, new ParagraphLayout(context, fonts));
    TableLayout? tableLayout;

    /// <summary>Reads tables with all that stands in them, to measure it: a reader of its own, for the numbers of the lists go on with what is read.</summary>
    ModelReader Measured => measured ??= new ModelReader(context);
    ModelReader? measured;

    sealed partial class Flow
    {
        /// <summary>The frame a table's first paragraph stands in, which the whole table goes along with.</summary>
        static XElement? FrameOf(XElement tbl) => tbl.Descendants(W + "tc").FirstOrDefault()?.Elements().FirstOrDefault(e => e.Name != W + "tcPr") is { } first && first.Name == W + "p"
            && first.Child("pPr").Child("framePr") is { } frame && frame.Attr("yAlign") != "inline" ? frame : null;

        /// <summary>
        /// The lines Word says of a table rather than of its cells, which are written with every line they have: it draws them where a page
        /// cuts the table, and the cells an edit adds have them too.
        /// </summary>
        static XAttribute? LinesOf(BorderSet lines)
        {
            static string? Of(string name, BorderLine? line) => line is { Visible: true }
                ? string.Create(CultureInfo.InvariantCulture, $"{name}={line.Style},{Math.Round(line.Width * 8)},{(line.AutoColor ? "auto" : line.Color.ToHex().TrimStart('#').ToUpperInvariant())}") : null;
            var said = string.Join(' ', new[] { Of("top", lines.Top), Of("left", lines.Left), Of("bottom", lines.Bottom), Of("right", lines.Right), Of("insideH", lines.InsideH), Of("insideV", lines.InsideV) }.OfType<string>());
            return said.Length > 0 ? new XAttribute(W + "tblBorders", said) : null;
        }

        /// <summary>On which sides a cell refuses the table's lines where a page cuts the table there.</summary>
        static XAttribute? Cut(CellModel cell, TableFormat format, bool follows, bool goesOn)
        {
            var above = follows && format.Borders.Top is { Visible: true } && cell.CellBorders.Top is { Visible: false };
            var below = goesOn && format.Borders.Bottom is { Visible: true } && cell.CellBorders.Bottom is { Visible: false };
            return above || below ? new XAttribute(W + "nil", above && below ? "top bottom" : above ? "top" : "bottom") : null;
        }

        void Table(XElement tbl)
        {
            CloseChanges();
            var read = new Dictionary<CellModel, (XElement Cell, ParagraphFormat Paragraph, RunFormat Run)>(ReferenceEqualityComparer.Instance);
            var model = writer.reader.Table(tbl, (tc, cell, paragraph, run) => read[cell] = (tc, paragraph, run)).Table;
            var format = model.Format;
            var rows = model.Rows.Where(r => !r.Format.Hidden && r.Cells.Count > 0).ToList();
            if (rows.Count == 0)
            {
                // A table nothing is seen of is a hidden part of the text.
                var unseen = new XElement(tbl);
                unseen.Descendants(W + "hidden").Where(e => e.Parent!.Name == W + "trPr").ToList().ForEach(e => e.Remove());
                unseen.Descendants(W + "vanish").ToList().ForEach(e => e.Remove());
                if (unseen.Elements(W + "tr").Any(r => r.Elements(W + "tc").Any()))
                    Hide([unseen]);
                return;
            }
            if (format.Floating == null && Kind != FlowKind.Cell && FrameOf(tbl) is { } around)
                format.Floating = writer.reader.Floating(around);
            // In notes, comments and boxes a table stands in the text whatever it says.
            if (Kind is not (FlowKind.Body or FlowKind.Header or FlowKind.Cell))
                format.Floating = null;
            var columns = Math.Max(model.Grid.Count, rows.Max(r => r.Cells.Max(c => c.Column + c.Format.GridSpan) + r.Format.GridAfter));
            var (at, origin, span, horizontal, _, inMargin, vertical) = TableLayout.Meeting(format, rows, columns, writer.context.Profile.OpenDocument);
            // Where a table fits itself to its text the widths stored in it may be none; they come out as the layout finds them.
            var laid = writer.Tables.Widths(format.Layout == "fixed" ? model : writer.Measured.Table(tbl).Table, Width, Kind == FlowKind.Cell);
            var grid = laid.Length == columns && laid.Sum() > 1 ? [.. laid.Select(w => Math.Max(0.05, w))] : TableLayout.Columns(model, rows, columns, Width);
            // A frame that stands by the text before the table, or beside a long one, needs a paragraph to belong to: the smallest there is.
            if (beside.Count > 0 && format.Floating == null && (leaning || rows.Count > 15))
                Write(new XElement(W + "p", new XAttribute(Holds, 1), new XElement(W + "pPr", new XElement(W + "spacing", new XAttribute(W + "before", 0), new XAttribute(W + "after", 0), new XAttribute(W + "line", 20), new XAttribute(W + "lineRule", "exact")),
                    new XElement(W + "rPr", new XElement(W + "sz", new XAttribute(W + "val", 2)), new XElement(W + "szCs", new XAttribute(W + "val", 2))))));
            var number = (++writer.tables).ToString(CultureInfo.InvariantCulture);
            var sums = Calculation.Read(model, c => read.GetValueOrDefault(c).Cell, writer.context.Culture, writer.marking);

            // The table: how wide it is, and where it stands.
            var backwards = format.BidiVisual;
            var align = format.Justification switch { "center" => "center", "right" or "end" => backwards ? "left" : "right", _ => backwards ? "right" : "left" };
            var margins = TableLayout.Margins(rows[0], rows[0].Cells[0], format);
            var spaced = rows[0].Format.CellSpacing ?? format.CellSpacing;
            var width = grid.Sum();
            var indent = align == (backwards ? "right" : "left") && format.Floating == null ? format.Indent ?? 0 : 0;
            // Where Word goes by something else than the place other programs are told, its own word for it stands beside that.
            var place = new List<XAttribute>();
            var (half, end) = (Thick(spaced is > 0 ? format.Borders.Left : vertical[0, 0]) / 2, Thick(vertical[0, columns]) / 2);
            (double Left, double Right) insets = (half + Math.Max(margins.Left, half), end + Math.Max(TableLayout.Margins(rows[0], rows[0].Cells[^1], format).Right, end));
            if (writer.context.Profile.TablesIndentedByText && Kind != FlowKind.Cell && format.Floating == null && align != "center")
            {
                // In older documents the text of the first cell stands at the indent, not the table's edge, and without an
                // indent the middle of its line; a table at the far side ends with the text of its last cell.
                if (align == (backwards ? "right" : "left"))
                {
                    var before = spaced is > 0 ? half * 2 + spaced.Value * 2 + Thick(rows[0].Cells[0].CellBorders.Left ?? format.Borders.Left) / 2 + margins.Left : insets.Left;
                    indent -= format.Indent == null ? half : before;
                    if (format.Indent == null)
                        place.Add(new XAttribute(W + "tblInd", "none"));
                }
                else if (spaced is not > 0)
                {
                    place.Add(new XAttribute(W + "jc", align));
                    (align, indent) = (backwards ? "right" : "left", Width - width + insets.Right);
                }
            }
            // A table in a note stands in a frame that has its place (see InLine): Word's own words for it stand in the table's look.
            var lined = Kind == FlowKind.Note;
            if (lined)
            {
                place.Clear();
                place.Add(format.Justification is "center" or "right" or "end" ? new XAttribute(W + "jc", format.Justification) : new XAttribute(W + "tblInd", format.Indent is { } said ? Math.Round(said * 20) : "none"));
            }
            var own = new List<XObject?>();
            XObject? begins = null;
            // Lines that every cell has for itself take their room within it; where cells share them the middle of the first stands on the table's edge.
            var apart = spaced is <= 0;
            var edge = spaced == null ? half : 0;
            if (Kind == FlowKind.Body && format.Floating == null)
            {
                if (master != null)
                    own.Add(new XAttribute(Style("master-page-name"), master));
                else if (breaks != null || StartsPage(tbl))
                    begins = new XAttribute(Fo("break-before"), breaks ?? "page");
            }
            var style = output.Styles.Style("table", [.. own, new XElement(Style("table-properties"), new XAttribute(Style("width"), Points(width)),
                format.Width is { Type: "pct" } && format.Floating == null && !lined && width < Width + 0.05 ? new XAttribute(Style("rel-width"), OdfUnits.PercentText(Math.Clamp(width / Width, 0.01, 1))) : null,
                format.Width is { Type: "pct", Value: > 0 } share ? new XAttribute(W + "tblW", OdfUnits.PercentText(share.Value / 5000)) : null, begins, pageNumber != null && master != null ? new XAttribute(Style("page-number"), pageNumber.Value) : null, new XAttribute(OdfNs.Table + "align", lined ? backwards ? "right" : "left" : align),
                new XAttribute(Fo(backwards ? "margin-right" : "margin-left"), Points((lined ? 0 : indent) + edge)),
                new XAttribute(Fo("margin-top"), "0pt"), new XAttribute(Fo("margin-bottom"), "0pt"), new XAttribute(Style("may-break-between-rows"), "true"), new XAttribute(OdfNs.Table + "border-model", spaced != null ? "separating" : "collapsing"),
                new XAttribute(Style("writing-mode"), backwards ? "rl-tb" : "lr-tb"), spaced is > 0 ? new XAttribute(W + "tblCellSpacing", (int)Math.Round(spaced.Value * 20)) : null,
                place, LinesOf(format.Borders))]);
            if (Kind == FlowKind.Body && format.Floating == null)
                (master, breaks, pageNumber) = (null, null, null);
            var table = new XElement(OdfNs.Table + "table", new XAttribute(OdfNs.Table + "name", "Table" + number), new XAttribute(OdfNs.Table + "style-name", style),
                format.Caption is { Length: > 0 } caption ? new XElement(OdfNs.Table + "title", caption) : null, format.Description is { Length: > 0 } description ? new XElement(OdfNs.Table + "desc", description) : null,
                grid.Select(w => new XElement(OdfNs.Table + "table-column", new XAttribute(OdfNs.Table + "style-name", output.Styles.Style("table-column", new XElement(Style("table-column-properties"), new XAttribute(Style("column-width"), Points(w))))))));

            // The rows; those at the head that are repeated on every page stand together.
            var repeated = rows.TakeWhile(r => r.Format.Header).Count();
            var head = repeated > 0 && repeated < rows.Count ? new XElement(OdfNs.Table + "table-header-rows") : null;
            if (head != null)
                table.Add(head);
            if (writer.marking)
                OdfMarks.Tell(table, [tbl]);
            var flows = new List<(Flow Flow, XElement Cell)>();
            for (var r = 0; r < rows.Count; r++)
            {
                var row = rows[r];
                // What Word's row is made of, and what it takes in OpenDocument: there the widest line above it stands over the distances the
                // cells keep, wherever it is said, and heights count lines and distances (see OdfWords.Settle, which reads them back).
                var (over, under) = (row.Cells.Max(c => TableLayout.Margins(row, c, format).Top), row.Cells.Max(c => TableLayout.Margins(row, c, format).Bottom));
                var (widest, counted) = (0.0, 0.0);
                for (var k = 0; k < columns && spaced == null; k++)
                {
                    var line = Thick(horizontal[r, k]);
                    (widest, counted) = (Math.Max(widest, line), Math.Max(counted, inMargin[r, k] ? Math.Max(0, line - over) : line));
                }
                var height = row.Format.Height is > 0 and var high ? new XAttribute(Style(row.Format.HeightRule == "exact" ? "row-height" : "min-row-height"),
                    Points(spaced is > 0 ? high : row.Format.HeightRule == "exact" ? high + (apart ? 0 : under) : counted + over + high + under)) : null;
                var said = new XElement(OdfNs.Table + "table-row", new XAttribute(OdfNs.Table + "style-name", output.Styles.Style("table-row", new XElement(Style("table-row-properties"), height,
                    new XAttribute(Fo("keep-together"), row.Format.CantSplit ? "always" : "auto")))));
                (head != null && r < repeated ? head : table).Add(said);
                writer.Hand(read.GetValueOrDefault(row.Cells[0]).Cell?.Parent, said);
                for (var k = 0; k < columns; k++)
                {
                    if (at[r, k] is not { } cell)
                    {
                        // Where a row begins later or ends sooner than others there is a cell without anything.
                        said.Add(new XElement(OdfNs.Table + "table-cell", new XAttribute(OdfNs.Table + "style-name", output.Styles.Style("table-cell", new XElement(Style("table-cell-properties"), new XAttribute(Fo("padding"), "0pt"),
                            new XAttribute(Fo("border"), "none")))), k < row.Format.GridBefore ? new XAttribute(W + "gridBefore", 1) : row.Cells.All(c => c.Column < k) ? new XAttribute(W + "gridAfter", 1) : null, new XElement(Text("p"), new XAttribute(Text("style-name"), writer.Least()))));
                        continue;
                    }
                    if (origin.ContainsKey(cell) || k > cell.Column)
                    {
                        said.Add(new XElement(OdfNs.Table + "covered-table-cell"));
                        continue;
                    }
                    var (wide, down) = (Math.Min(cell.Format.GridSpan, columns - k), span.GetValueOrDefault(cell, 1));
                    var (top, left, bottom, right) = TableLayout.Margins(row, cell, format);
                    // Lines that take no room in this row are left to the cell above.
                    BorderLine? Line(string side) => spaced != null ? Loose(row, format, cell, side) : side switch
                    {
                        "top" => inMargin[r, k] ? null : horizontal[r, k], "bottom" => horizontal[Math.Min(rows.Count, r + down), k],
                        "left" => vertical[r, backwards ? k + wide : k], _ => vertical[r, backwards ? k : k + wide],
                    };
                    top = Math.Max(0, top - (widest - counted));
                    var (beside, beyond) = apart ? (Math.Max(0, left - Thick(Line("left")) / 2), Math.Max(0, right - Thick(Line("right")) / 2)) : (left, right);
                    var ground = cell.Format.OwnShading ? Shading.Color(cell.Format.Shading) : Shading.Color(cell.Format.Shading) ?? Shading.Color(row.ShadingException) ?? Shading.Color(format.Shading);
                    var mode = cell.Format.TextDirection switch { "tbRl" or "tbRlV" => "tb-rl", "btLr" => "bt-lr", "tbLrV" => "tb-lr", _ => null };
                    var properties = new XElement(Style("table-cell-properties"), Edges(Line, "", cell: true, padding: side => side switch { "top" => top, "left" => beside, "bottom" => bottom, _ => beyond }),
                        new XAttribute(Fo("background-color"), ground is { } color ? Hex(color) : "transparent"), new XAttribute(Style("vertical-align"), cell.Format.VerticalAlign switch { "center" => "middle", "bottom" => "bottom", _ => "top" }),
                        mode != null ? new XAttribute(mode == "bt-lr" ? Loext("writing-mode") : Style("writing-mode"), mode) : null,
                        cell.Format.NoWrap ? new XAttribute(Fo("wrap-option"), "no-wrap") : null, cell.Format.FitText ? new XAttribute(Style("shrink-to-fit"), "true") : null,
                        Diagonal(cell.CellBorders.TopLeftToBottomRight, "tl-br"), Diagonal(cell.CellBorders.TopRightToBottomLeft, "bl-tr"), Cut(cell, format, r > 0, r + down < rows.Count));
                    var worth = sums?.Of(cell);
                    var written = new XElement(OdfNs.Table + "table-cell", new XAttribute(OdfNs.Table + "style-name", output.Styles.Style("table-cell", worth?.Style is { } data ? new XAttribute(Style("data-style-name"), output.Styles.Data(data)) : null, properties)), wide > 1 ? new XAttribute(OdfNs.Table + "number-columns-spanned", wide) : null,
                        down > 1 ? new XAttribute(OdfNs.Table + "number-rows-spanned", down) : null, worth?.Attributes ?? [new XAttribute(OdfNs.Office + "value-type", "string")]);
                    said.Add(written);
                    if (!read.TryGetValue(cell, out var content))
                    {
                        written.Add(new XElement(Text("p"), new XAttribute(Text("style-name"), writer.Least())));
                        continue;
                    }
                    writer.Hand(content.Cell, written);
                    var inner = Enumerable.Range(k, wide).Sum(i => grid[i]) - left - right - (Edge.Of(Line("left"), "left", true).Width + Edge.Of(Line("right"), "right", true).Width) / 2;
                    var flow = new Flow(writer, Part, FlowKind.Cell, mode is "tb-rl" or "bt-lr" or "tb-lr" ? Math.Max(inner, row.Format.Height ?? 0) : inner, this, (content.Paragraph, content.Run))
                    {
                        Calculated = worth is { Live: true }, Rim = (Math.Max(0, left - Thick(Line("left")) / 2), Math.Max(0, right - Thick(Line("right")) / 2)),
                    };
                    flow.Walk(content.Cell.Elements());
                    flow.Finish();
                    written.Add(flow.Root.Nodes());
                }
            }
            if (format.Floating is { } floating)
            {
                beside.Add(writer.Hand(floating, FloatingTable(floating, table, width, number, format, insets), tbl));
                leaning |= VerticalAnchor(floating, "vertAnchor", "tblpY", "tblpYSpec") == "text";
                any = true;
                return;
            }
            table.SetAttributeValue(LeftOut, ended?.Style);
            Put(lined ? InLine(table, width, align, indent, backwards, number, any ? null : tbl.Descendants(W + "p").FirstOrDefault()) : table);
            (any, flowed, parted, lower, ended) = (true, true, null, 0, null);
        }

        /// <summary>
        /// A table as a frame that holds nothing else, in a line of its own: LibreOffice leaves out the tables that stand in a note themselves, and where it reads Word's
        /// files it has them so (measured). For this engine's own reading the frame says that the table stands in the text.
        /// </summary>
        /// <param name="first">The paragraph the text of a note begins with, where the table is the first in it: its number stands beside the table then.</param>
        XElement InLine(XElement table, double width, string align, double indent, bool backwards, string number, XElement? first)
        {
            var look = output.Styles.Style("graphic", OdfShapeWriter.Real, new XElement(Style("graphic-properties"), Bare(), Room(0, 0, 0, 0), new XAttribute(Style("horizontal-pos"), "from-left"), new XAttribute(Style("horizontal-rel"), "paragraph"),
                new XAttribute(Style("vertical-pos"), "top"), new XAttribute(Style("vertical-rel"), first != null ? "line" : "baseline")));
            var size = Points(first != null ? styles.Run(styles.Paragraph(first.Child("pPr").Child("pStyle").Val(), Direct(first)).Style, null, null, null).Size ?? 10 : 1);
            // LibreOffice moves a frame that is wider than its line, or sets it below the number.
            var line = output.Styles.Style("paragraph", new XElement(Style("paragraph-properties"), new XAttribute(Fo("margin-top"), "0pt"), new XAttribute(Fo("margin-bottom"), "0pt"),
                    new XAttribute(Fo(backwards ? "margin-right" : "margin-left"), Points(indent)), new XAttribute(Fo(backwards ? "margin-left" : "margin-right"), Points(Math.Min(0, Width - indent - width - (first != null ? 12 : 0)))),
                    new XAttribute(Fo("text-indent"), "0pt"), new XAttribute(Style("auto-text-indent"), "false"), new XAttribute(Fo("text-align"), align), new XAttribute(Fo("line-height"), "100%"), new XAttribute(Fo("orphans"), 0), new XAttribute(Fo("widows"), 0)),
                new XElement(Style("text-properties"), new XAttribute(Fo("font-size"), size), new XAttribute(Style("font-size-asian"), size), new XAttribute(Style("font-size-complex"), size)));
            return new XElement(Text("p"), new XAttribute(Text("style-name"), line), new XAttribute(Holds, 1), new XElement(Draw("frame"), new XAttribute(W + "tbl", 1), new XAttribute(Draw("style-name"), look),
                new XAttribute(Draw("name"), writer.FrameName(null, "Table frame " + number)), new XAttribute(Text("anchor-type"), "as-char"), new XAttribute(Svg("width"), Points(width)), new XAttribute(Loext("may-break-between-pages"), "true"),
                new XElement(Draw("text-box"), new XAttribute(Fo("min-height"), "0pt"), table)));
        }

        /// <summary>The room a line takes.</summary>
        static double Thick(BorderLine? line) => line is { Visible: true } ? line.Total : 0;

        /// <summary>Whether the first paragraph of a table begins a page, and the table with it.</summary>
        bool StartsPage(XElement tbl) => tbl.Descendants(W + "tc").FirstOrDefault()?.Elements(W + "p").FirstOrDefault() is { } first
            && styles.Paragraph(first.Child("pPr").Child("pStyle").Val(), Direct(first)).PageBreakBefore == true;

        static ParagraphFormat Direct(XElement p)
        {
            var format = new ParagraphFormat();
            format.Apply(p.Child("pPr"));
            return format;
        }

        /// <summary>The line of a cell that stands apart from the others: its own, or that between the table's cells.</summary>
        static BorderLine? Loose(RowModel row, TableFormat format, CellModel cell, string side)
        {
            var own = side switch { "top" => cell.CellBorders.Top, "left" => cell.CellBorders.Left, "bottom" => cell.CellBorders.Bottom, _ => cell.CellBorders.Right };
            BorderLine? Of(BorderSet? set) => side is "top" or "bottom" ? set?.InsideH : set?.InsideV;
            return own ?? Of(row.BorderExceptions) ?? Of(format.Borders);
        }

        static IEnumerable<XAttribute> Diagonal(BorderLine? line, string way)
        {
            var edge = Edge.Of(line, "top", cell: true);
            if (edge.Said == "none")
                yield break;
            yield return new XAttribute(Style("diagonal-" + way), edge.Said);
            if (edge.Widths != null)
                yield return new XAttribute(Style($"diagonal-{way}-widths"), edge.Widths);
        }
    }
}
