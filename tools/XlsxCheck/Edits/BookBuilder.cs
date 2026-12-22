using System.Globalization;
using System.IO.Compression;
using System.Text;
using FreeSlate.Xlsx;

namespace XlsxCheck.Edits;

/// <summary>
/// Writes small workbooks as plain markup, for the edits Excel and the engine are asked to make: cells with numbers,
/// texts and formulas (shared and array formulas among them), defined names, merged cells, conditional formats,
/// validations, hyperlinks, an autofilter, tables, column widths and row heights, page breaks, shapes and a chart
/// anchored to cells, notes. What a sheet does not name is left out.
/// </summary>
public sealed class BookBuilder
{
    public sealed class Sheet(string name)
    {
        public readonly string Name = name;
        public readonly SortedDictionary<CellRef, string> Cells = new(Comparer<CellRef>.Create((a, b) => a.CompareTo(b)));
        public readonly List<(string Range, string Formula)> Shared = [];
        public readonly List<(string Range, string Formula)> Arrays = [];
        public readonly List<string> Merges = [];
        public readonly List<(string Sqref, string Type, string? Operator, string[] Formulas)> Conditions = [];
        public readonly List<(string Sqref, string Type, string? Operator, string Formula1, string? Formula2)> Validations = [];
        public readonly List<(string Ref, string Location)> Links = [];
        public string? AutoFilter;
        public readonly List<(string Name, string Ref, string[] Columns, string?[] Formulas)> Tables = [];
        public readonly List<(string Name, string EditAs, int Column1, int Row1, int Column2, int Row2)> Shapes = [];
        public readonly List<(string Name, int Column1, int Row1, int Column2, int Row2, string[] Formulas)> Charts = [];
        public readonly List<string> Notes = [];
        public readonly List<(int Min, int Max, double Width)> Columns = [];
        public readonly List<(int Row, double Height)> Rows = [];
        public readonly List<int> RowBreaks = [], ColumnBreaks = [];

        /// <summary>Cells, rows (by number) and columns (by number) given the second cell format of the workbook (bold).</summary>
        public readonly List<string> Bold = [];
        public readonly List<int> BoldRows = [], BoldColumns = [];

        /// <summary>Fills cells: a text beginning with "=" is a formula, one that reads as a number a number, any other a text.</summary>
        public Sheet Set(string cell, string content)
        {
            Cells[CellRef.Parse(cell)] = content;
            return this;
        }

        /// <summary>Fills a range with numbers counting up from one, row by row.</summary>
        public Sheet Numbers(string range)
        {
            var area = RangeRef.Parse(range);
            var n = 1;
            for (var r = area.Row; r <= area.LastRow; r++)
                for (var c = area.Column; c <= area.LastColumn; c++)
                    Cells[new CellRef(r, c)] = (n++).ToString(CultureInfo.InvariantCulture);
            return this;
        }
    }

    public readonly List<Sheet> Sheets = [];
    public readonly List<(string Name, string? Sheet, string Formula)> Names = [];

    public Sheet Add(string name)
    {
        var sheet = new Sheet(name);
        Sheets.Add(sheet);
        return sheet;
    }

    public BookBuilder Name(string name, string formula, string? sheet = null)
    {
        Names.Add((name, sheet, formula));
        return this;
    }

    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string Relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string Package = "http://schemas.openxmlformats.org/package/2006/relationships";
    const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";

    static string X(string text) => text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");

    static string N(double value) => value.ToString("R", CultureInfo.InvariantCulture);

    public byte[] Build()
    {
        var parts = new List<(string Name, string Content)>();
        var types = new StringBuilder(Head)
            .Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">")
            .Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>")
            .Append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>")
            .Append("<Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>")
            .Append("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>")
            .Append("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
        var book = new StringBuilder(Head).Append($"<workbook xmlns=\"{Main}\" xmlns:r=\"{Relations}\"><bookViews><workbookView/></bookViews><sheets>");
        var bookRelations = new StringBuilder(Head).Append($"<Relationships xmlns=\"{Package}\">");
        var (tables, drawings, charts, comments) = (0, 0, 0, 0);
        for (var i = 0; i < Sheets.Count; i++)
        {
            var sheet = Sheets[i];
            var number = i + 1;
            types.Append($"<Override PartName=\"/xl/worksheets/sheet{number}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
            book.Append($"<sheet name=\"{X(sheet.Name)}\" sheetId=\"{number}\" r:id=\"rId{number}\"/>");
            bookRelations.Append($"<Relationship Id=\"rId{number}\" Type=\"{Relations}/worksheet\" Target=\"worksheets/sheet{number}.xml\"/>");
            var relations = new StringBuilder();
            var relationId = 0;
            string Relate(string type, string target, bool external = false)
            {
                var id = "rId" + ++relationId;
                relations.Append($"<Relationship Id=\"{id}\" Type=\"{Relations}/{type}\" Target=\"{X(target)}\"{(external ? " TargetMode=\"External\"" : "")}/>");
                return id;
            }

            var xml = new StringBuilder(Head).Append($"<worksheet xmlns=\"{Main}\" xmlns:r=\"{Relations}\">");
            xml.Append("<sheetViews><sheetView workbookViewId=\"0\"/></sheetViews><sheetFormatPr defaultRowHeight=\"15\"/>");
            if (sheet.Columns.Count + sheet.BoldColumns.Count > 0)
            {
                xml.Append("<cols>");
                foreach (var (min, max, width) in sheet.Columns)
                    xml.Append($"<col min=\"{min}\" max=\"{max}\" width=\"{N(width)}\" customWidth=\"1\"/>");
                foreach (var column in sheet.BoldColumns)
                    xml.Append($"<col min=\"{column}\" max=\"{column}\" width=\"9.140625\" style=\"1\"/>");
                xml.Append("</cols>");
            }
            var bold = new HashSet<CellRef>(sheet.Bold.SelectMany(r => { var a = RangeRef.Parse(r); return Enumerable.Range(a.Row, a.Rows).SelectMany(row => Enumerable.Range(a.Column, a.Columns).Select(c => new CellRef(row, c))); }));
            xml.Append("<sheetData>");
            var formulas = new Dictionary<CellRef, string>();
            var index = 0;
            foreach (var (range, formula) in sheet.Shared)
            {
                var area = RangeRef.Parse(range);
                for (var r = area.Row; r <= area.LastRow; r++)
                    for (var c = area.Column; c <= area.LastColumn; c++)
                        formulas[new CellRef(r, c)] = r == area.Row && c == area.Column
                            ? $"<f t=\"shared\" ref=\"{area.ToMarkup()}\" si=\"{index}\">{X(formula)}</f>"
                            : $"<f t=\"shared\" si=\"{index}\"/>";
                index++;
            }
            foreach (var (range, formula) in sheet.Arrays)
            {
                var area = RangeRef.Parse(range);
                formulas[area.First] = $"<f t=\"array\" ref=\"{area.ToMarkup()}\">{X(formula)}</f>";
                for (var r = area.Row; r <= area.LastRow; r++)
                    for (var c = area.Column; c <= area.LastColumn; c++)
                        formulas.TryAdd(new CellRef(r, c), "");
            }
            var rows = new SortedSet<int>(sheet.Cells.Keys.Select(k => k.Row).Concat(formulas.Keys.Select(k => k.Row)).Concat(sheet.Rows.Select(r => r.Row - 1))
                .Concat(bold.Select(b => b.Row)).Concat(sheet.BoldRows.Select(r => r - 1)));
            foreach (var r in rows)
            {
                xml.Append($"<row r=\"{r + 1}\"");
                if (sheet.BoldRows.Contains(r + 1))
                    xml.Append(" s=\"1\" customFormat=\"1\"");
                foreach (var (row, height) in sheet.Rows)
                {
                    if (row - 1 == r)
                        xml.Append($" ht=\"{N(height)}\" customHeight=\"1\"");
                }
                xml.Append('>');
                var columns = new SortedSet<int>(sheet.Cells.Keys.Where(k => k.Row == r).Select(k => k.Column).Concat(formulas.Keys.Where(k => k.Row == r).Select(k => k.Column))
                    .Concat(bold.Where(b => b.Row == r).Select(b => b.Column)));
                foreach (var c in columns)
                {
                    var place = new CellRef(r, c);
                    var content = sheet.Cells.GetValueOrDefault(place);
                    var style = bold.Contains(place) ? " s=\"1\"" : "";
                    if (formulas.TryGetValue(place, out var shared))
                    {
                        xml.Append($"<c r=\"{place}\"{style}>{shared}<v>0</v></c>");
                        continue;
                    }
                    if (content == null)
                    {
                        if (style.Length > 0)
                            xml.Append($"<c r=\"{place}\"{style}/>");
                        continue;
                    }
                    if (content.StartsWith('='))
                        xml.Append($"<c r=\"{place}\"{style}><f>{X(content[1..])}</f><v>0</v></c>");
                    else if (double.TryParse(content, NumberStyles.Float, CultureInfo.InvariantCulture, out var value))
                        xml.Append($"<c r=\"{place}\"{style}><v>{N(value)}</v></c>");
                    else
                        xml.Append($"<c r=\"{place}\"{style} t=\"inlineStr\"><is><t>{X(content)}</t></is></c>");
                }
                xml.Append("</row>");
            }
            xml.Append("</sheetData>");
            if (sheet.AutoFilter != null)
                xml.Append($"<autoFilter ref=\"{sheet.AutoFilter}\"/>");
            if (sheet.Merges.Count > 0)
            {
                xml.Append($"<mergeCells count=\"{sheet.Merges.Count}\">");
                foreach (var merge in sheet.Merges)
                    xml.Append($"<mergeCell ref=\"{merge}\"/>");
                xml.Append("</mergeCells>");
            }
            var priority = 1;
            foreach (var (sqref, type, op, conditionFormulas) in sheet.Conditions)
            {
                xml.Append($"<conditionalFormatting sqref=\"{sqref}\"><cfRule type=\"{type}\" dxfId=\"0\" priority=\"{priority++}\"");
                if (op != null)
                    xml.Append($" operator=\"{op}\"");
                xml.Append('>');
                foreach (var formula in conditionFormulas)
                    xml.Append($"<formula>{X(formula)}</formula>");
                xml.Append("</cfRule></conditionalFormatting>");
            }
            if (sheet.Validations.Count > 0)
            {
                xml.Append($"<dataValidations count=\"{sheet.Validations.Count}\">");
                foreach (var (sqref, type, op, formula1, formula2) in sheet.Validations)
                {
                    xml.Append($"<dataValidation type=\"{type}\"");
                    if (op != null)
                        xml.Append($" operator=\"{op}\"");
                    xml.Append($" allowBlank=\"1\" showInputMessage=\"1\" showErrorMessage=\"1\" sqref=\"{sqref}\"><formula1>{X(formula1)}</formula1>");
                    if (formula2 != null)
                        xml.Append($"<formula2>{X(formula2)}</formula2>");
                    xml.Append("</dataValidation>");
                }
                xml.Append("</dataValidations>");
            }
            if (sheet.Links.Count > 0)
            {
                xml.Append("<hyperlinks>");
                foreach (var (reference, location) in sheet.Links)
                {
                    if (location.StartsWith("http", StringComparison.Ordinal))
                        xml.Append($"<hyperlink ref=\"{reference}\" r:id=\"{Relate("hyperlink", location, external: true)}\"/>");
                    else
                        xml.Append($"<hyperlink ref=\"{reference}\" location=\"{X(location)}\" display=\"{X(location)}\"/>");
                }
                xml.Append("</hyperlinks>");
            }
            xml.Append("<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>");
            if (sheet.RowBreaks.Count > 0)
            {
                xml.Append($"<rowBreaks count=\"{sheet.RowBreaks.Count}\" manualBreakCount=\"{sheet.RowBreaks.Count}\">");
                foreach (var row in sheet.RowBreaks)
                    xml.Append($"<brk id=\"{row}\" max=\"16383\" man=\"1\"/>");
                xml.Append("</rowBreaks>");
            }
            if (sheet.ColumnBreaks.Count > 0)
            {
                xml.Append($"<colBreaks count=\"{sheet.ColumnBreaks.Count}\" manualBreakCount=\"{sheet.ColumnBreaks.Count}\">");
                foreach (var column in sheet.ColumnBreaks)
                    xml.Append($"<brk id=\"{column}\" max=\"1048575\" man=\"1\"/>");
                xml.Append("</colBreaks>");
            }
            if (sheet.Shapes.Count + sheet.Charts.Count > 0)
            {
                var drawing = ++drawings;
                xml.Append($"<drawing r:id=\"{Relate("drawing", $"../drawings/drawing{drawing}.xml")}\"/>");
                types.Append($"<Override PartName=\"/xl/drawings/drawing{drawing}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>");
                var shapes = new StringBuilder(Head).Append("<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">");
                var drawingRelations = new StringBuilder();
                var id = 2;
                foreach (var (name, editAs, c1, r1, c2, r2) in sheet.Shapes)
                {
                    shapes.Append($"<xdr:twoCellAnchor editAs=\"{editAs}\">{Anchor(c1, r1, c2, r2)}<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"{id++}\" name=\"{X(name)}\"/><xdr:cNvSpPr/></xdr:nvSpPr>")
                        .Append("<xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>");
                }
                var chartIndex = 0;
                foreach (var (name, c1, r1, c2, r2, series) in sheet.Charts)
                {
                    var chart = ++charts;
                    var relation = "rId" + ++chartIndex;
                    drawingRelations.Append($"<Relationship Id=\"{relation}\" Type=\"{Relations}/chart\" Target=\"../charts/chart{chart}.xml\"/>");
                    types.Append($"<Override PartName=\"/xl/charts/chart{chart}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/>");
                    shapes.Append($"<xdr:twoCellAnchor>{Anchor(c1, r1, c2, r2)}<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{id++}\" name=\"{X(name)}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>")
                        .Append("<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">")
                        .Append($"<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:r=\"{Relations}\" r:id=\"{relation}\"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>");
                    parts.Add(($"xl/charts/chart{chart}.xml", Chart(series)));
                }
                shapes.Append("</xdr:wsDr>");
                parts.Add(($"xl/drawings/drawing{drawing}.xml", shapes.ToString()));
                if (drawingRelations.Length > 0)
                    parts.Add(($"xl/drawings/_rels/drawing{drawing}.xml.rels", $"{Head}<Relationships xmlns=\"{Package}\">{drawingRelations}</Relationships>"));
            }
            if (sheet.Notes.Count > 0)
            {
                var number2 = ++comments;
                xml.Append($"<legacyDrawing r:id=\"{Relate("vmlDrawing", $"../drawings/vmlDrawing{number2}.vml")}\"/>");
                Relate("comments", $"../comments{number2}.xml");
                types.Append($"<Override PartName=\"/xl/comments{number2}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml\"/>");
                var list = new StringBuilder(Head).Append($"<comments xmlns=\"{Main}\"><authors><author>Author</author></authors><commentList>");
                var vml = new StringBuilder("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">")
                    .Append($"<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"{number2}\"/></o:shapelayout>")
                    .Append("<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>");
                var shape = 1024 * number2;
                foreach (var note in sheet.Notes)
                {
                    var cell = CellRef.Parse(note);
                    list.Append($"<comment ref=\"{note}\" authorId=\"0\"><text><r><t>Note</t></r></text></comment>");
                    vml.Append($"<v:shape id=\"_x0000_s{++shape}\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:1;visibility:hidden\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\">")
                        .Append("<v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/><v:path o:connecttype=\"none\"/><v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"></div></v:textbox>")
                        .Append($"<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{cell.Column + 1}, 15, {Math.Max(0, cell.Row - 1)}, 2, {cell.Column + 3}, 15, {cell.Row + 3}, 2</x:Anchor><x:AutoFill>False</x:AutoFill>")
                        .Append($"<x:Row>{cell.Row}</x:Row><x:Column>{cell.Column}</x:Column></x:ClientData></v:shape>");
                }
                list.Append("</commentList></comments>");
                vml.Append("</xml>");
                parts.Add(($"xl/comments{number2}.xml", list.ToString()));
                parts.Add(($"xl/drawings/vmlDrawing{number2}.vml", vml.ToString()));
            }
            if (sheet.Tables.Count > 0)
            {
                xml.Append($"<tableParts count=\"{sheet.Tables.Count}\">");
                foreach (var (name, reference, columns, columnFormulas) in sheet.Tables)
                {
                    var table = ++tables;
                    xml.Append($"<tablePart r:id=\"{Relate("table", $"../tables/table{table}.xml")}\"/>");
                    types.Append($"<Override PartName=\"/xl/tables/table{table}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\"/>");
                    var markup = new StringBuilder(Head).Append($"<table xmlns=\"{Main}\" id=\"{table}\" name=\"{name}\" displayName=\"{name}\" ref=\"{reference}\" totalsRowShown=\"0\">")
                        .Append($"<autoFilter ref=\"{reference}\"/><tableColumns count=\"{columns.Length}\">");
                    for (var c = 0; c < columns.Length; c++)
                    {
                        markup.Append($"<tableColumn id=\"{c + 1}\" name=\"{X(columns[c])}\"");
                        markup.Append(columnFormulas[c] is { } formula ? $"><calculatedColumnFormula>{X(formula)}</calculatedColumnFormula></tableColumn>" : "/>");
                    }
                    markup.Append("</tableColumns><tableStyleInfo name=\"TableStyleMedium2\" showFirstColumn=\"0\" showLastColumn=\"0\" showRowStripes=\"1\" showColumnStripes=\"0\"/></table>");
                    parts.Add(($"xl/tables/table{table}.xml", markup.ToString()));
                }
                xml.Append("</tableParts>");
            }
            xml.Append("</worksheet>");
            parts.Add(($"xl/worksheets/sheet{number}.xml", xml.ToString()));
            if (relations.Length > 0)
                parts.Add(($"xl/worksheets/_rels/sheet{number}.xml.rels", $"{Head}<Relationships xmlns=\"{Package}\">{relations}</Relationships>"));
        }
        book.Append("</sheets>");
        if (Names.Count > 0)
        {
            book.Append("<definedNames>");
            foreach (var (name, sheet, formula) in Names)
            {
                book.Append($"<definedName name=\"{X(name)}\"");
                if (sheet != null)
                    book.Append($" localSheetId=\"{Sheets.FindIndex(s => s.Name == sheet)}\"");
                book.Append($">{X(formula)}</definedName>");
            }
            book.Append("</definedNames>");
        }
        book.Append("<calcPr calcId=\"191029\"/></workbook>");
        bookRelations.Append($"<Relationship Id=\"rId{Sheets.Count + 1}\" Type=\"{Relations}/styles\" Target=\"styles.xml\"/></Relationships>");
        types.Append("</Types>");
        parts.Add(("[Content_Types].xml", types.ToString()));
        parts.Add(("_rels/.rels", $"{Head}<Relationships xmlns=\"{Package}\"><Relationship Id=\"rId1\" Type=\"{Relations}/officeDocument\" Target=\"xl/workbook.xml\"/></Relationships>"));
        parts.Add(("xl/workbook.xml", book.ToString()));
        parts.Add(("xl/_rels/workbook.xml.rels", bookRelations.ToString()));
        parts.Add(("xl/styles.xml", $"{Head}<styleSheet xmlns=\"{Main}\">"
            + "<fonts count=\"2\"><font><sz val=\"11\"/><name val=\"Calibri\"/><family val=\"2\"/></font><font><b/><sz val=\"11\"/><name val=\"Calibri\"/><family val=\"2\"/></font></fonts>"
            + "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>"
            + "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>"
            + "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>"
            + "<cellXfs count=\"2\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/><xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/></cellXfs>"
            + "<cellStyles count=\"1\"><cellStyle name=\"Standard\" xfId=\"0\" builtinId=\"0\"/></cellStyles>"
            + "<dxfs count=\"1\"><dxf><font><b/></font></dxf></dxfs>"
            + "</styleSheet>"));
        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (name, content) in parts)
            {
                using var stream = zip.CreateEntry(name, CompressionLevel.Optimal).Open();
                stream.Write(Encoding.UTF8.GetBytes(content));
            }
        }
        return buffer.ToArray();
    }

    static string Anchor(int c1, int r1, int c2, int r2) =>
        $"<xdr:from><xdr:col>{c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
        + $"<xdr:to><xdr:col>{c2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>";

    static string Chart(string[] formulas)
    {
        var chart = new StringBuilder(Head)
            .Append($"<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"{Relations}\">")
            .Append("<c:chart><c:autoTitleDeleted val=\"1\"/><c:plotArea><c:layout/><c:barChart><c:barDir val=\"col\"/><c:grouping val=\"clustered\"/><c:varyColors val=\"0\"/>");
        // Each series: its name, categories and values, separated by '|'.
        for (var i = 0; i < formulas.Length; i++)
        {
            var parts = formulas[i].Split('|');
            chart.Append($"<c:ser><c:idx val=\"{i}\"/><c:order val=\"{i}\"/>");
            if (parts[0].Length > 0)
                chart.Append($"<c:tx><c:strRef><c:f>{X(parts[0])}</c:f></c:strRef></c:tx>");
            if (parts[1].Length > 0)
                chart.Append($"<c:cat><c:numRef><c:f>{X(parts[1])}</c:f></c:numRef></c:cat>");
            chart.Append($"<c:val><c:numRef><c:f>{X(parts[2])}</c:f></c:numRef></c:val></c:ser>");
        }
        chart.Append("<c:axId val=\"1\"/><c:axId val=\"2\"/></c:barChart>")
            .Append("<c:catAx><c:axId val=\"1\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"b\"/><c:crossAx val=\"2\"/></c:catAx>")
            .Append("<c:valAx><c:axId val=\"2\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"l\"/><c:crossAx val=\"1\"/></c:valAx>")
            .Append("</c:plotArea><c:plotVisOnly val=\"1\"/></c:chart></c:chartSpace>");
        return chart.ToString();
    }
}
